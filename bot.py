import asyncio
import html
import json
import logging
import os
import re
from datetime import datetime, timezone
from typing import Optional

import openpyxl
from aiogram import Bot, Dispatcher, F, types
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    FSInputFile,
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
)
from dotenv import load_dotenv
from gigachat import GigaChat
from gigachat.models import Chat, Messages, MessagesRole

# ---------------------------------------------------------------------------
# Конфигурация
# ---------------------------------------------------------------------------

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)
logger = logging.getLogger("hr-bot")

load_dotenv()

BOT_TOKEN = os.getenv("TELEGRAM_TOKEN") or os.getenv("BOT_TOKEN")
GIGACHAT_CREDENTIALS = os.getenv("GIGACHAT_CREDENTIALS")

_raw_admin_id = os.getenv("ADMIN_ID", "0").strip()
try:
    ADMIN_ID = int(_raw_admin_id) if _raw_admin_id else 0
except ValueError:
    logger.warning("ADMIN_ID='%s' не является числом, уведомления отключены", _raw_admin_id)
    ADMIN_ID = 0

if not BOT_TOKEN:
    raise RuntimeError("Не задан TELEGRAM_TOKEN / BOT_TOKEN")
if not GIGACHAT_CREDENTIALS:
    raise RuntimeError("Не задан GIGACHAT_CREDENTIALS")

REGISTRY_FILE = "roles_registry.xlsx"
STAFF_FILE = "staffing_1c.xlsx"
PROFILE_PROMPT_FILE = "prompt_profile.txt"
POLICY_FILE = "policy.txt"

# Пороги расчёта премии
BONUS_CUTOFF_PCT = 80.0       # ниже — премия не начисляется
BONUS_TARGET_MAX_PCT = 100.0  # выше — повышающий коэффициент
BONUS_COEF_BASE = 1.0
BONUS_COEF_OVER = 1.2

# ---------------------------------------------------------------------------
# Глобальное состояние
# ---------------------------------------------------------------------------

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

user_sessions: dict[int, list[Messages]] = {}
user_modes: dict[int, str] = {}
calc_data: dict[int, dict] = {}
draft_profiles: dict[int, dict] = {}

# Блокировка для записи в Excel (защита от одновременных утверждений)
registry_lock = asyncio.Lock()

# ---------------------------------------------------------------------------
# Клавиатуры
# ---------------------------------------------------------------------------

main_menu = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📋 Описать должность")],
        [KeyboardButton(text="💰 Вопрос по льготам и премиям")],
        [
            KeyboardButton(text="🧮 Калькулятор премии"),
            KeyboardButton(text="📥 Скачать реестр ролей"),
        ],
    ],
    resize_keyboard=True,
    is_persistent=True,
    input_field_placeholder="Выберите инструмент или напишите сообщение…",
)

confirm_keyboard = InlineKeyboardMarkup(
    inline_keyboard=[
        [
            InlineKeyboardButton(
                text="✅ Утвердить и сохранить в реестр",
                callback_data="approve_role",
            ),
            InlineKeyboardButton(
                text="✏️ Внести правки",
                callback_data="edit_role",
            ),
        ]
    ]
)

# ---------------------------------------------------------------------------
# Утилиты
# ---------------------------------------------------------------------------

def esc(value: object) -> str:
    """HTML-экранирование для безопасной вставки в parse_mode=HTML."""
    return html.escape("" if value is None else str(value), quote=False)


def read_file(filename: str) -> str:
    with open(filename, "r", encoding="utf-8") as file:
        return file.read()


def extract_json_object(text: str) -> Optional[dict]:
    """
    Извлекает первый сбалансированный JSON-объект из текста.
    Устойчиво к вложенным фигурным скобкам и мусору вокруг.
    """
    start = text.find("{")
    if start == -1:
        return None
    depth = 0
    in_string = False
    escape = False
    for i in range(start, len(text)):
        ch = text[i]
        if in_string:
            if escape:
                escape = False
            elif ch == "\\":
                escape = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == "{":
            depth += 1
        elif ch == "}":
            depth -= 1
            if depth == 0:
                candidate = text[start : i + 1]
                try:
                    return json.loads(candidate)
                except json.JSONDecodeError:
                    return None
    return None


# ---------------------------------------------------------------------------
# Excel
# ---------------------------------------------------------------------------

REGISTRY_HEADERS = [
    "Дата утверждения",
    "Кто создал",
    "Должность",
    "Подразделение",
    "Главная цель",
    "Ключевые задачи",
    "Ожидаемые результаты",
    "Подчинение и полномочия",
    "Обязательные навыки",
    "Рекомендация C&B (мотивация)",
]


def save_role_to_excel(data: dict, author_name: str = "", filename: str = REGISTRY_FILE) -> None:
    if os.path.exists(filename):
        wb = openpyxl.load_workbook(filename)
        sheet = wb.active
        # Проверяем, что шапка есть
        if sheet.max_row == 0 or sheet.cell(row=1, column=1).value is None:
            sheet.append(REGISTRY_HEADERS)
    else:
        wb = openpyxl.Workbook()
        sheet = wb.active
        sheet.title = "Реестр должностей"
        sheet.append(REGISTRY_HEADERS)

    row = [
        datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC"),
        author_name,
        data.get("role_name", ""),
        data.get("department", ""),
        data.get("main_goal", ""),
        data.get("tasks", ""),
        data.get("expected_results", ""),
        data.get("authority", ""),
        data.get("hard_skills", ""),
        data.get("cb_recommendation", ""),
    ]
    sheet.append(row)
    wb.save(filename)
    wb.close()


def load_1c_data(filename: str = STAFF_FILE) -> list[dict]:
    wb = openpyxl.load_workbook(filename, data_only=True)
    try:
        sheet = wb.active
        rows = list(sheet.iter_rows(values_only=True))
    finally:
        wb.close()

    staff_list: list[dict] = []
    for row in rows[1:]:
        if not row or row[0] is None:
            continue
        try:
            salary = float(row[2]) if row[2] is not None else 0.0
            target_pct = float(row[3]) if row[3] is not None else 0.0
        except (TypeError, ValueError) as e:
            logger.warning("Пропущена строка ШР (некорректные числа): %s — %s", row, e)
            continue
        staff_list.append(
            {
                "role": str(row[0]).strip(),
                "dept": str(row[1]).strip() if row[1] else "",
                "salary": salary,
                "target_pct": target_pct,
            }
        )
    return staff_list


# ---------------------------------------------------------------------------
# Форматирование карточки
# ---------------------------------------------------------------------------

def format_role_card(data: dict, is_draft: bool = True) -> str:
    header = (
        "📝 <b>ЧЕРНОВИК ПРОФИЛЯ ДОЛЖНОСТИ</b> <i>(проверьте перед отправкой)</i>"
        if is_draft
        else "✅ <b>ПРОФИЛЬ ДОЛЖНОСТИ УТВЕРЖДЕН</b> <i>(добавлен в единый реестр)</i>"
    )
    return (
        f"{header}\n\n"
        f"<b>Должность:</b> {esc(data.get('role_name', ''))}\n"
        f"<b>Подразделение:</b> {esc(data.get('department', ''))}\n\n"
        f"🎯 <b>Главная цель:</b>\n{esc(data.get('main_goal', ''))}\n\n"
        f"⚙️ <b>Ключевые задачи:</b>\n{esc(data.get('tasks', ''))}\n\n"
        f"📈 <b>Ожидаемые результаты:</b>\n{esc(data.get('expected_results', ''))}\n\n"
        f"🧭 <b>Подчинение и полномочия:</b>\n{esc(data.get('authority', ''))}\n\n"
        f"🛠 <b>Обязательные требования:</b>\n{esc(data.get('hard_skills', ''))}\n\n"
        f"💡 <b>Рекомендация C&B (мотивация):</b>\n{esc(data.get('cb_recommendation', ''))}"
    )


# ---------------------------------------------------------------------------
# GigaChat
# ---------------------------------------------------------------------------

def ask_gigachat(history: list[Messages], temp: float = 0.2) -> str:
    payload = Chat(messages=history, temperature=temp)
    with GigaChat(
        credentials=GIGACHAT_CREDENTIALS,
        model="GigaChat-2",
        verify_ssl_certs=False,
        timeout=60,
    ) as giga:
        response = giga.chat(payload)
        return response.choices[0].message.content


# ---------------------------------------------------------------------------
# Расчёт премии
# ---------------------------------------------------------------------------

def calculate_bonus_math(salary: float, target_pct: float, plan_fact: float) -> tuple[float, float, str]:
    if plan_fact < BONUS_CUTOFF_PCT:
        coef = 0.0
        comment = (
            f"Выполнение ниже порога отсечения ({BONUS_CUTOFF_PCT:.0f} %) — "
            "премия не начисляется."
        )
    elif plan_fact <= BONUS_TARGET_MAX_PCT:
        coef = BONUS_COEF_BASE
        comment = (
            "Базовый коэффициент 1.0 (план выполнен в целевом диапазоне "
            f"{BONUS_CUTOFF_PCT:.0f}–{BONUS_TARGET_MAX_PCT:.0f} %)."
        )
    else:
        coef = BONUS_COEF_OVER
        comment = (
            f"Повышающий коэффициент {BONUS_COEF_OVER} "
            f"(перевыполнение плана свыше {BONUS_TARGET_MAX_PCT:.0f} %)."
        )
    bonus = salary * (target_pct / 100.0) * coef
    return bonus, coef, comment


# ---------------------------------------------------------------------------
# Режимы
# ---------------------------------------------------------------------------

async def start_profile_mode(message: types.Message) -> None:
    user_id = message.from_user.id

    if not os.path.exists(PROFILE_PROMPT_FILE):
        await message.answer(f"Файл с инструкцией {PROFILE_PROMPT_FILE} не найден.")
        return

    try:
        prompt_text = read_file(PROFILE_PROMPT_FILE)
    except OSError as e:
        await message.answer(f"Не удалось прочитать {PROFILE_PROMPT_FILE}: {e}")
        return

    user_modes[user_id] = "profile"
    draft_profiles.pop(user_id, None)
    user_sessions[user_id] = [
        Messages(role=MessagesRole.SYSTEM, content=prompt_text)
    ]

    await message.answer(
        "Режим <b>«Конструктор должностей»</b> включен.\n\n"
        "<b>Шаг 1.</b> Назовите должность, отдел и главную цель — "
        "зачем компании нужен этот сотрудник?",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu,
    )


async def start_policy_mode(message: types.Message) -> None:
    user_id = message.from_user.id

    if not os.path.exists(POLICY_FILE):
        await message.answer(f"Ошибка: не найден файл {POLICY_FILE}")
        return

    try:
        policy_text = read_file(POLICY_FILE)
    except OSError as e:
        await message.answer(f"Ошибка чтения {POLICY_FILE}: {e}")
        return

    system_prompt = (
        "Ты — вежливый HR-консультант отдела компенсаций и льгот (C&B). "
        "Отвечай на вопросы сотрудников строго на основе приведенного ниже документа. "
        "Отвечай кратко, по делу и простым языком. "
        "Если ответа нет в документе, напиши: 'В текущем положении нет информации по этому вопросу. "
        "Обратитесь к специалисту C&B.' Не придумывай правила сам.\n\n"
        f"ДОКУМЕНТ:\n{policy_text}"
    )

    user_modes[user_id] = "policy"
    user_sessions[user_id] = [
        Messages(role=MessagesRole.SYSTEM, content=system_prompt)
    ]

    await message.answer(
        "Режим <b>«Консультант по льготам и премиям»</b> включен.\n\n"
        "Задайте любой вопрос по соцпакету, ДМС, выплатам или условиям премирования.",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu,
    )


async def start_calc_mode(message: types.Message) -> None:
    user_id = message.from_user.id

    if not os.path.exists(STAFF_FILE):
        await message.answer(f"Ошибка: файл {STAFF_FILE} не найден на сервере.")
        return

    user_modes[user_id] = "calc_role"
    calc_data.pop(user_id, None)

    await message.answer(
        "Режим <b>«Калькулятор премии (по штатному расписанию 1С)»</b> включен.\n\n"
        "Напишите <b>название вашей должности</b> "
        "(например: <i>ведущий аналитик</i> или <i>менеджер по продажам</i>):",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu,
    )


# ---------------------------------------------------------------------------
# Callback-и утверждения/правки
# ---------------------------------------------------------------------------

@dp.callback_query(F.data == "approve_role")
async def handle_approve_role(callback: types.CallbackQuery) -> None:
    user_id = callback.from_user.id
    role_data = draft_profiles.get(user_id)

    if not role_data:
        await callback.answer("Черновик устарел. Начните описание заново.", show_alert=True)
        return

    author = callback.from_user.full_name or str(user_id)

    async with registry_lock:
        try:
            await asyncio.to_thread(save_role_to_excel, role_data, author)
        except Exception as e:
            logger.exception("Не удалось сохранить роль в Excel")
            await callback.answer(f"Ошибка сохранения: {e}", show_alert=True)
            return

    final_text = format_role_card(role_data, is_draft=False)
    draft_profiles.pop(user_id, None)
    user_modes.pop(user_id, None)
    user_sessions.pop(user_id, None)

    try:
        await callback.message.edit_text(final_text, parse_mode=ParseMode.HTML)
    except Exception as e:
        logger.warning("Не удалось отредактировать карточку: %s", e)
        await callback.message.answer(final_text, parse_mode=ParseMode.HTML)

    await callback.answer("Сохранено в единый реестр!")

    if ADMIN_ID:
        try:
            doc = FSInputFile(REGISTRY_FILE)
            await bot.send_document(
                chat_id=ADMIN_ID,
                document=doc,
                caption=(
                    f"🔔 <b>Новая должность добавлена в реестр!</b>\n"
                    f"• <b>Роль:</b> {esc(role_data.get('role_name', ''))}\n"
                    f"• <b>Отдел:</b> {esc(role_data.get('department', ''))}\n"
                    f"• <b>Заполнил:</b> {esc(author)}\n\n"
                    f"Во вложении — обновленный единый реестр."
                ),
                parse_mode=ParseMode.HTML,
            )
        except Exception as e:
            logger.exception("Не удалось отправить уведомление админу: %s", e)


@dp.callback_query(F.data == "edit_role")
async def handle_edit_role(callback: types.CallbackQuery) -> None:
    user_id = callback.from_user.id

    if user_id not in draft_profiles:
        await callback.answer("Черновик не найден. Начните описание заново.", show_alert=True)
        return

    user_modes[user_id] = "profile_edit"
    await callback.message.answer(
        "✏️ Напишите в свободной форме, <b>что именно нужно поправить, "
        "убрать или добавить</b> в карточку:",
        parse_mode=ParseMode.HTML,
    )
    await callback.answer()


# ---------------------------------------------------------------------------
# Команды и кнопки меню
# ---------------------------------------------------------------------------

@dp.message(CommandStart())
async def cmd_start(message: types.Message) -> None:
    await message.answer(
        "Здравствуйте! Я HR-ассистент направления C&B.\n"
        "Выберите нужный инструмент в меню ниже:",
        reply_markup=main_menu,
    )


@dp.message(Command("myid"))
async def cmd_myid(message: types.Message) -> None:
    await message.answer(
        f"Ваш числовой Telegram ID: <code>{message.from_user.id}</code>\n"
        "Добавьте его в настройки Bothost под именем <b>ADMIN_ID</b>, "
        "чтобы получать уведомления о новых ролях.",
        parse_mode=ParseMode.HTML,
    )


@dp.message(Command("profile"))
@dp.message(F.text == "📋 Описать должность")
async def select_profile(message: types.Message) -> None:
    await start_profile_mode(message)


@dp.message(Command("policy"))
@dp.message(F.text == "💰 Вопрос по льготам и премиям")
async def select_policy(message: types.Message) -> None:
    await start_policy_mode(message)


@dp.message(Command("calc"))
@dp.message(F.text == "🧮 Калькулятор премии")
async def select_calc(message: types.Message) -> None:
    await start_calc_mode(message)


@dp.message(Command("export"))
@dp.message(F.text == "📥 Скачать реестр ролей")
async def export_registry(message: types.Message) -> None:
    if not os.path.exists(REGISTRY_FILE):
        await message.answer(
            "Реестр пока пуст. Сначала утвердите хотя бы одну должность "
            "через кнопку «📋 Описать должность»."
        )
        return

    doc = FSInputFile(REGISTRY_FILE)
    await message.answer_document(
        doc,
        caption="📊 Единый накопительный реестр утвержденных должностей.",
    )


# ---------------------------------------------------------------------------
# Обработчики диалога (разбиты по режимам)
# ---------------------------------------------------------------------------

async def handle_profile_edit(message: types.Message, user_id: int) -> None:
    wait_msg = await message.answer("Обновляю черновик по вашим правкам...")
    current_draft = draft_profiles.get(user_id, {})

    edit_prompt = (
        "Вот текущий JSON-черновик профиля должности:\n"
        f"{json.dumps(current_draft, ensure_ascii=False, indent=2)}\n\n"
        f"Руководитель попросил внести следующие правки: «{message.text}».\n"
        "Обнови JSON с учетом этих правок, сохранив прежнюю структуру и все ключи. "
        "Верни ТОЛЬКО обновленный JSON без пояснений."
    )

    try:
        reply = await asyncio.to_thread(
            ask_gigachat,
            [Messages(role=MessagesRole.USER, content=edit_prompt)],
            0.2,
        )
    except Exception as e:
        logger.exception("Ошибка GigaChat при правке черновика")
        await wait_msg.edit_text(f"Ошибка при обновлении черновика: {e}")
        user_modes[user_id] = "profile"
        return

    updated_data = extract_json_object(reply)
    if not updated_data:
        await wait_msg.edit_text(
            "Не удалось обновить структуру. Попробуйте сформулировать правку чуть конкретнее:"
        )
        # Остаёмся в profile_edit — пользователь может повторить
        return

    draft_profiles[user_id] = updated_data
    user_modes[user_id] = "profile"
    card_text = format_role_card(updated_data, is_draft=True)
    await wait_msg.edit_text(
        card_text,
        parse_mode=ParseMode.HTML,
        reply_markup=confirm_keyboard,
    )


async def handle_calc_role(message: types.Message, user_id: int) -> None:
    wait_msg = await message.answer("Ищу должность в выгрузке 1С...")

    try:
        staff_list = await asyncio.to_thread(load_1c_data, STAFF_FILE)
    except Exception as e:
        logger.exception("Ошибка чтения ШР")
        await wait_msg.edit_text(f"Ошибка при чтении таблицы 1С: {e}")
        user_modes.pop(user_id, None)
        return

    if not staff_list:
        await wait_msg.edit_text("Штатное расписание пусто или не содержит данных.")
        user_modes.pop(user_id, None)
        return

    roles_names = [item["role"] for item in staff_list]

    match_prompt = (
        "У тебя есть точный список должностей из штатного расписания 1С:\n"
        f"{', '.join(roles_names)}\n\n"
        f"Пользователь написал свою должность так: '{message.text}'.\n"
        "Верни ТОЛЬКО одно точное название должности из списка выше, "
        "которое лучше всего подходит. Никаких точек, пояснений и лишних слов. "
        "Если подходящей должности в списке точно нет, верни слово: НЕТ"
    )

    try:
        matched_role = await asyncio.to_thread(
            ask_gigachat,
            [Messages(role=MessagesRole.USER, content=match_prompt)],
            0.1,
        )
    except Exception as e:
        logger.exception("Ошибка GigaChat при матчинге роли")
        await wait_msg.edit_text(f"Ошибка при обращении к GigaChat: {e}")
        return

    matched_role = matched_role.strip().strip('"').strip("'").strip()

    if matched_role.upper() == "НЕТ":
        await wait_msg.edit_text(
            f"Должность «{esc(message.text)}» не найдена в штатном расписании.\n"
            f"Доступные роли: {esc(', '.join(roles_names))}.\n\n"
            "Попробуйте ввести название еще раз:",
            parse_mode=ParseMode.HTML,
        )
        return

    found_item = next(
        (item for item in staff_list if item["role"].lower() == matched_role.lower()),
        None,
    )

    if not found_item:
        await wait_msg.edit_text(
            f"Должность «{esc(message.text)}» не найдена в штатном расписании.\n"
            f"Доступные роли: {esc(', '.join(roles_names))}.\n\n"
            "Попробуйте ввести название еще раз:",
            parse_mode=ParseMode.HTML,
        )
        return

    calc_data[user_id] = found_item
    user_modes[user_id] = "calc_plan"

    await wait_msg.edit_text(
        f"✅ Найдено в 1С: <b>{esc(found_item['role'])}</b> ({esc(found_item['dept'])})\n"
        f"• Оклад по ШР: <b>{found_item['salary']:,.0f} ₽</b>\n"
        f"• Целевой размер премии: <b>{found_item['target_pct']:.0f} %</b>\n\n"
        "Теперь введите <b>процент выполнения плана</b> за период "
        "(только число, например: <i>95</i> или <i>115</i>):",
        parse_mode=ParseMode.HTML,
    )


async def handle_calc_plan(message: types.Message, user_id: int) -> None:
    try:
        clean_num = message.text.replace("%", "").replace(",", ".").strip()
        plan_fact = float(clean_num)
    except ValueError:
        await message.answer(
            "Пожалуйста, введите процент выполнения плана числом "
            "(например: 100 или 85.5)."
        )
        return

    emp = calc_data.get(user_id)
    if not emp:
        await message.answer(
            "Данные по должности потеряны. Начните расчёт заново: /calc"
        )
        user_modes.pop(user_id, None)
        return

    bonus, coef, comment = calculate_bonus_math(
        emp["salary"], emp["target_pct"], plan_fact
    )
    user_modes.pop(user_id, None)
    calc_data.pop(user_id, None)

    await message.answer(
        f"📊 <b>РАСЧЕТ ПРЕМИИ ЗА ПЕРИОД</b>\n\n"
        f"<b>Должность:</b> {esc(emp['role'])}\n"
        f"<b>Оклад по ШР:</b> {emp['salary']:,.0f} ₽\n"
        f"<b>Целевой бонус:</b> {emp['target_pct']:.0f} %\n"
        f"<b>Выполнение плана:</b> {plan_fact:.1f} %\n"
        f"<b>Примененный коэффициент:</b> {coef}\n\n"
        f"💰 <b>Итоговая сумма премии (gross): {bonus:,.2f} ₽</b>\n"
        f"<i>Примечание: {esc(comment)}</i>",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu,
    )


async def handle_llm_dialog(message: types.Message, user_id: int, mode: str) -> None:
    session = user_sessions.get(user_id)
    if session is None:
        await message.answer(
            "Сессия потеряна. Пожалуйста, выберите режим заново:",
            reply_markup=main_menu,
        )
        user_modes.pop(user_id, None)
        return

    session.append(Messages(role=MessagesRole.USER, content=message.text))

    wait_msg = await message.answer("Думаю...")
    current_temp = 0.2 if mode == "profile" else 0.1
    reply: Optional[str] = None

    try:
        reply = await asyncio.to_thread(ask_gigachat, session, current_temp)
    except Exception as e:
        logger.exception("Ошибка GigaChat в handle_llm_dialog")
        await wait_msg.edit_text(f"Произошла ошибка при обращении к GigaChat: {e}")
        # Убираем последнее сообщение пользователя из истории, чтобы не копить мусор
        if session and session[-1].role == MessagesRole.USER:
            session.pop()
        return

    session.append(Messages(role=MessagesRole.ASSISTANT, content=reply))

    # Проверяем, не завершён ли профиль
    if mode == "profile":
        role_data = extract_json_object(reply)
        if role_data and role_data.get("status") == "complete":
            draft_profiles[user_id] = role_data
            card_text = format_role_card(role_data, is_draft=True)
            await wait_msg.edit_text(
                card_text,
                parse_mode=ParseMode.HTML,
                reply_markup=confirm_keyboard,
            )
            return

    try:
        await wait_msg.edit_text(reply, parse_mode=ParseMode.HTML)
    except Exception as e:
        # Если HTML невалиден — отправим как plain text
        logger.warning("Не удалось отправить ответ как HTML: %s", e)
        await wait_msg.edit_text(reply or "Пустой ответ от модели.")


@dp.message()
async def handle_dialog(message: types.Message) -> None:
    if not message.text:
        await message.answer(
            "Я работаю только с текстовыми сообщениями. Выберите инструмент в меню.",
            reply_markup=main_menu,
        )
        return

    user_id = message.from_user.id
    mode = user_modes.get(user_id)

    if not mode:
        await message.answer(
            "Пожалуйста, выберите режим работы в меню ниже:",
            reply_markup=main_menu,
        )
        return

    if mode == "profile_edit":
        await handle_profile_edit(message, user_id)
    elif mode == "calc_role":
        await handle_calc_role(message, user_id)
    elif mode == "calc_plan":
        await handle_calc_plan(message, user_id)
    elif mode in ("profile", "policy"):
        await handle_llm_dialog(message, user_id, mode)
    else:
        # Неизвестный режим — сбрасываем
        logger.warning("Неизвестный режим %s для пользователя %s", mode, user_id)
        user_modes.pop(user_id, None)
        await message.answer(
            "Что-то пошло не так. Выберите инструмент заново:",
            reply_markup=main_menu,
        )


# ---------------------------------------------------------------------------
# Точка входа
# ---------------------------------------------------------------------------

async def main() -> None:
    logger.info("HR-бот (реестр Excel + уведомления + калькулятор 1С) запущен!")
    try:
        await dp.start_polling(bot)
    except Exception as e:
        logger.exception("Бот упал с ошибкой: %s", e)
        raise


if __name__ == "__main__":
    asyncio.run(main())
