import asyncio
from datetime import datetime
import json
import os
import re
from aiogram import Bot, Dispatcher, F, types
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.types import (
    InlineKeyboardButton,
    InlineKeyboardMarkup,
    KeyboardButton,
    ReplyKeyboardMarkup,
)
from dotenv import load_dotenv
from gigachat import GigaChat
from gigachat.models import Chat, Messages, MessagesRole
import openpyxl

load_dotenv()

BOT_TOKEN = os.getenv("TELEGRAM_TOKEN") or os.getenv("BOT_TOKEN")
GIGACHAT_CREDENTIALS = os.getenv("GIGACHAT_CREDENTIALS")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

user_sessions: dict[int, list[Messages]] = {}
user_modes: dict[int, str] = {}
calc_data: dict[int, dict] = {}
draft_profiles: dict[int, dict] = (
    {}
)  # Храним черновик должности до утверждения

REGISTRY_FILE = "roles_registry.xlsx"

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
)

# Кнопки согласования прямо под черновиком карточки
confirm_keyboard = InlineKeyboardMarkup(
    inline_keyboard=[[
        InlineKeyboardButton(
            text="✅ Утвердить и сохранить в Excel",
            callback_data="approve_role",
        ),
        InlineKeyboardButton(
            text="✏️ Внести правки", callback_data="edit_role"
        ),
    ]]
)


def read_file(filename: str) -> str:
  with open(filename, "r", encoding="utf-8") as file:
    return file.read()


def save_role_to_excel(data: dict, filename: str = REGISTRY_FILE):
  if os.path.exists(filename):
    wb = openpyxl.load_workbook(filename)
    sheet = wb.active
  else:
    wb = openpyxl.Workbook()
    sheet = wb.active
    sheet.title = "Реестр должностей"
    headers = [
        "Дата утверждения",
        "Должность",
        "Подразделение",
        "Главная цель",
        "Ключевые задачи",
        "Ожидаемые результаты",
        "Подчинение и полномочия",
        "Обязательные навыки",
        "Рекомендация C&B (мотивация)",
    ]
    sheet.append(headers)

  row = [
      datetime.now().strftime("%Y-%m-%d %H:%M"),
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


def format_role_card(data: dict, is_draft: bool = True) -> str:
  header = (
      "📝 <b>ЧЕРНОВИК ПРОФИЛЯ ДОЛЖНОСТИ</b> <i>(проверьте перед отправкой)</i>"
      if is_draft
      else (
          "✅ <b>ПРОФИЛЬ ДОЛЖНОСТИ УТВЕРЖДЕН</b> <i>(записано в реестр Excel)</i>"
      )
  )
  return (
      f"{header}\n\n"
      f"<b>Должность:</b> {data.get('role_name', '')}\n"
      f"<b>Подразделение:</b> {data.get('department', '')}\n\n"
      f"🎯 <b>Главная цель:</b>\n{data.get('main_goal', '')}\n\n"
      f"⚙️ <b>Ключевые задачи:</b>\n{data.get('tasks', '')}\n\n"
      f"📈 <b>Ожидаемые результаты:</b>\n{data.get('expected_results', '')}\n\n"
      f"🧭 <b>Подчинение и полномочия:</b>\n{data.get('authority', '')}\n\n"
      f"🛠 <b>Обязательные требования:</b>\n{data.get('hard_skills', '')}\n\n"
      f"💡 <b>Рекомендация C&B (мотивация):</b>\n{data.get('cb_recommendation', '')}"
  )


def load_1c_data(filename: str = "staffing_1c.xlsx") -> list[dict]:
  wb = openpyxl.load_workbook(filename, data_only=True)
  sheet = wb.active
  rows = list(sheet.iter_rows(values_only=True))

  staff_list = []
  for row in rows[1:]:
    if row[0]:
      staff_list.append({
          "role": str(row[0]).strip(),
          "dept": str(row[1]).strip() if row[1] else "",
          "salary": float(row[2]),
          "target_pct": float(row[3]),
      })
  return staff_list


def ask_gigachat(history: list[Messages], temp: float = 0.2) -> str:
  payload = Chat(
      messages=history,
      temperature=temp,
  )
  with GigaChat(
      credentials=GIGACHAT_CREDENTIALS,
      model="GigaChat-2",
      verify_ssl_certs=False,
  ) as giga:
    response = giga.chat(payload)
    return response.choices[0].message.content


def calculate_bonus_math(
    salary: float, target_pct: float, plan_fact: float
) -> tuple[float, float, str]:
  if plan_fact < 80:
    coef = 0.0
    comment = (
        "Выполнение ниже порога отсечения (80 %) — премия не начисляется."
    )
  elif plan_fact <= 100:
    coef = 1.0
    comment = (
        "Базовый коэффициент 1.0 (план выполнен в целевом диапазоне 80–100 %)."
    )
  else:
    coef = 1.2
    comment = (
        "Повышающий коэффициент 1.2 (перевыполнение плана свыше 100 %)."
    )

  bonus = salary * (target_pct / 100) * coef
  return bonus, coef, comment


# --- РЕЖИМ 1: КОНСТРУКТОР ДОЛЖНОСТЕЙ ---
async def start_profile_mode(message: types.Message):
  user_id = message.from_user.id
  user_modes[user_id] = "profile"
  draft_profiles.pop(user_id, None)
  prompt_text = None

  for fname in ["promt_profile.txt", "prompt_profile.txt"]:
    if os.path.exists(fname):
      prompt_text = read_file(fname)
      break

  if not prompt_text:
    await message.answer("Файл с инструкцией promt_profile.txt не найден.")
    return

  user_sessions[user_id] = [
      Messages(role=MessagesRole.SYSTEM, content=prompt_text)
  ]

  await message.answer(
      "Режим <b>«Конструктор должностей»</b> включен.\n\n"
      "<b>Шаг 1.</b> Назовите должность, отдел и главную цель — зачем компании"
      " нужен этот сотрудник?",
      parse_mode=ParseMode.HTML,
      reply_markup=main_menu,
  )


# --- ОБРАБОТКА КНОПОК ПОД ЧЕРНОВИКОМ ---
@dp.callback_query(F.data == "approve_role")
async def handle_approve_role(callback: types.CallbackQuery):
  user_id = callback.from_user.id
  role_data = draft_profiles.get(user_id)

  if not role_data:
    await callback.answer(
        "Черновик устарел. Начните описание заново.", show_alert=True
    )
    return

  save_role_to_excel(role_data)
  final_text = format_role_card(role_data, is_draft=False)
  draft_profiles.pop(user_id, None)
  user_modes[user_id] = None

  await callback.message.edit_text(final_text, parse_mode=ParseMode.HTML)
  await callback.answer("Сохранено в реестр Excel!")


@dp.callback_query(F.data == "edit_role")
async def handle_edit_role(callback: types.CallbackQuery):
  user_id = callback.from_user.id
  if user_id not in draft_profiles:
    await callback.answer(
        "Черновик не найден. Начните описание заново.", show_alert=True
    )
    return

  user_modes[user_id] = "profile_edit"
  await callback.message.answer(
      "✏️ Напишите в свободной форме, <b>что именно нужно поправить, убрать или"
      " добавить</b> в карточку:",
      parse_mode=ParseMode.HTML,
  )
  await callback.answer()


# --- РЕЖИМ 2: КОНСУЛЬТАНТ ПО ЛЬГОТАМ И ПРЕМИЯМ ---
async def start_policy_mode(message: types.Message):
  user_id = message.from_user.id
  user_modes[user_id] = "policy"
  try:
    policy_text = read_file("policy.txt")
  except Exception as e:
    await message.answer(f"Ошибка: не найден файл policy.txt ({e})")
    return

  system_prompt = (
      "Ты — вежливый HR-консультант отдела компенсаций и льгот (C&B). "
      "Отвечай на вопросы сотрудников строго на основе приведенного ниже"
      " документа. Отвечай кратко, по делу и простым языком. Если ответа нет"
      " в документе, напиши: 'В текущем положении нет информации по этому"
      " вопросу. Обратитесь к специалисту C&B.' Не придумывай правила сам.\n\n"
      f"ДОКУМЕНТ:\n{policy_text}"
  )

  user_sessions[user_id] = [
      Messages(role=MessagesRole.SYSTEM, content=system_prompt)
  ]

  await message.answer(
      "Режим <b>«Консультант по льготам и премиям»</b> включен.\n\n"
      "Задайте любой вопрос по соцпакету, ДМС, выплатам или условиям"
      " премирования.",
      parse_mode=ParseMode.HTML,
      reply_markup=main_menu,
  )


# --- РЕЖИМ 3: КАЛЬКУЛЯТОР ПРЕМИИ ПО ВЫГРУЗКЕ ИЗ 1С ---
async def start_calc_mode(message: types.Message):
  user_id = message.from_user.id
  if not os.path.exists("staffing_1c.xlsx"):
    await message.answer("Ошибка: файл staffing_1c.xlsx не найден на сервере.")
    return

  user_modes[user_id] = "calc_role"
  calc_data[user_id] = {}

  await message.answer(
      "Режим <b>«Калькулятор премии (по штатному расписанию 1С)»</b>"
      " включен.\n\nНапишите <b>название вашей должности</b> (например:"
      " <i>ведущий аналитик</i> или <i>менеджер по продажам</i>):",
      parse_mode=ParseMode.HTML,
      reply_markup=main_menu,
  )


@dp.message(CommandStart())
async def cmd_start(message: types.Message):
  await message.answer(
      "Здравствуйте! Я HR-ассистент направления C&B.\n"
      "Выберите нужный инструмент в меню ниже:",
      reply_markup=main_menu,
  )


@dp.message(Command("profile"))
@dp.message(F.text == "📋 Описать должность")
async def select_profile(message: types.Message):
  await start_profile_mode(message)


@dp.message(Command("policy"))
@dp.message(F.text == "💰 Вопрос по льготам и премиям")
async def select_policy(message: types.Message):
  await start_policy_mode(message)


@dp.message(Command("calc"))
@dp.message(F.text == "🧮 Калькулятор премии")
async def select_calc(message: types.Message):
  await start_calc_mode(message)


@dp.message(Command("export"))
@dp.message(F.text == "📥 Скачать реестр ролей")
async def export_registry(message: types.Message):
  if not os.path.exists(REGISTRY_FILE):
    await message.answer(
        "Реестр пока пуст. Сначала утвердите хотя бы одну должность через"
        " кнопку «📋 Описать должность»."
    )
    return

  doc = FSInputFile(REGISTRY_FILE)
  await message.answer_document(
      doc,
      caption="📊 Актуальный реестр утвержденных должностей (по столбцам).",
  )
