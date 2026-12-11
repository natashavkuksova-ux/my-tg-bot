import asyncio
import os
from aiogram import Bot, Dispatcher, F, types
from aiogram.enums import ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.types import KeyboardButton, ReplyKeyboardMarkup
from dotenv import load_dotenv
from gigachat import GigaChat
from gigachat.models import Chat, Messages, MessagesRole

load_dotenv()

BOT_TOKEN = os.getenv("TELEGRAM_TOKEN") or os.getenv("BOT_TOKEN")
GIGACHAT_CREDENTIALS = os.getenv("GIGACHAT_CREDENTIALS")

bot = Bot(token=BOT_TOKEN)
dp = Dispatcher()

user_sessions: dict[int, list[Messages]] = {}
user_modes: dict[int, str] = {}

main_menu = ReplyKeyboardMarkup(
    keyboard=[
        [KeyboardButton(text="📋 Описать должность")],
        [KeyboardButton(text="💰 Вопрос по льготам и премиям")]
    ],
    resize_keyboard=True
)

def read_file(filename: str) -> str:
    with open(filename, "r", encoding="utf-8") as file:
        return file.read()

def ask_gigachat(history: list[Messages], temp: float = 0.2) -> str:
    payload = Chat(
        messages=history,
        temperature=temp,
    )
    with GigaChat(
        credentials=GIGACHAT_CREDENTIALS,
        model="GigaChat-2",
        verify_ssl_certs=False
    ) as giga:
        response = giga.chat(payload)
        return response.choices[0].message.content

async def start_profile_mode(message: types.Message):
    user_id = message.from_user.id
    user_modes[user_id] = "profile"
    prompt_text = None

    # Перебираем возможные варианты названия файла
    for fname in ["Promt_profile.txt", "Promt_profile", "prompt_profile.txt", "Prompt_profile.txt"]:
        if os.path.exists(fname):
            prompt_text = read_file(fname)
            break

    if not prompt_text:
        files_in_dir = ", ".join(os.listdir("."))
        await message.answer(f"Файл с инструкцией не найден. Сейчас в папке лежат: {files_in_dir}")
        return

    user_sessions[user_id] = [
        Messages(role=MessagesRole.SYSTEM, content=prompt_text)
    ]

    await message.answer(
        "Режим <b>«Конструктор должностей»</b> включен.\n\n"
        "<b>Шаг 1.</b> Назовите должность, отдел и главную цель — зачем компании нужен этот сотрудник?",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu
    )

async def start_policy_mode(message: types.Message):
    user_id = message.from_user.id
    user_modes[user_id] = "policy"
    policy_text = None

    for fname in ["policy.txt", "Policy.txt", "policy"]:
        if os.path.exists(fname):
            policy_text = read_file(fname)
            break

    if not policy_text:
        files_in_dir = ", ".join(os.listdir("."))
        await message.answer(f"Файл с положением не найден. Сейчас в папке лежат: {files_in_dir}")
        return

    system_prompt = (
        "Ты — вежливый HR-консультант отдела компенсаций и льгот (C&B). "
        "Отвечай на вопросы сотрудников строго на основе приведенного ниже документа. "
        "Отвечай кратко, по делу и простым языком. "
        "Если ответа нет в документе, напиши: 'В текущем положении нет информации по этому вопросу. "
        "Обратитесь к специалисту C&B.' Не придумывай правила сам.\n\n"
        f"ДОКУМЕНТ:\n{policy_text}"
    )

    user_sessions[user_id] = [
        Messages(role=MessagesRole.SYSTEM, content=system_prompt)
    ]

    await message.answer(
        "Режим <b>«Консультант по льготам и премиям»</b> включен.\n\n"
        "Задайте любой вопрос по соцпакету, ДМС, выплатам или условиям премирования.",
        parse_mode=ParseMode.HTML,
        reply_markup=main_menu
    )

@dp.message(CommandStart())
async def cmd_start(message: types.Message):
    await message.answer(
        "Здравствуйте! Я HR-ассистент направления C&B.\n"
        "Выберите нужный инструмент в меню ниже:",
        reply_markup=main_menu
    )

@dp.message(Command("profile"))
@dp.message(F.text == "📋 Описать должность")
async def select_profile(message: types.Message):
    await start_profile_mode(message)

@dp.message(Command("policy"))
@dp.message(F.text == "💰 Вопрос по льготам и премиям")
async def select_policy(message: types.Message):
    await start_policy_mode(message)

@dp.message()
async def handle_dialog(message: types.Message):
    if not message.text:
        return

    user_id = message.from_user.id

    if user_id not in user_sessions:
        await message.answer(
            "Пожалуйста, сначала выберите режим работы в меню ниже:",
            reply_markup=main_menu
        )
        return

    user_sessions[user_id].append(
        Messages(role=MessagesRole.USER, content=message.text)
    )

    wait_msg = await message.answer("Думаю...")
    current_temp = 0.3 if user_modes.get(user_id) == "profile" else 0.1

    try:
        reply = await asyncio.to_thread(ask_gigachat, user_sessions[user_id], current_temp)

        user_sessions[user_id].append(
            Messages(role=MessagesRole.ASSISTANT, content=reply)
        )

        await wait_msg.edit_text(reply, parse_mode=ParseMode.HTML)
    except Exception as e:
        try:
            await wait_msg.edit_text(reply)
        except Exception:
            await wait_msg.edit_text(f"Произошла ошибка: {e}")

async def main():
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
