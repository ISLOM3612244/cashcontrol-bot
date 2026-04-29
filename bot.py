import logging
from aiogram import Bot, Dispatcher, types
from aiogram.utils import executor
import json
import os
from datetime import datetime
from aiogram.types import ReplyKeyboardMarkup, KeyboardButton
from aiogram.types import ReplyKeyboardRemove
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side
from datetime import datetime, timedelta
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_FILE = os.path.join(BASE_DIR, "data.json")

def format_money(amount):
    return f"{amount:,.2f}".replace(",", " ").replace(".", ",")

def parse_amount(text):
    import re

    text = text.lower().replace(" ", "")

    multiplier = 1

    if "k" in text or "тыс" in text:
        multiplier = 1_000
    elif "m" in text or "млн" in text:
        multiplier = 1_000_000

    numbers = re.findall(r"\d+", text)

    if not numbers:
        return None

    amount = int("".join(numbers))

    return amount * multiplier

def smart_split_amount(text):
    parts = text.split()

    if not parts:
        return None, []

    sign = parts[0][0]

    if sign not in ["+", "-"]:
        return None, parts

    amount_parts = []

    first = parts[0][1:]
    if first:
        amount_parts.append(first)

    index = 1

    while index < len(parts):
        clean = parts[index].lower()

        if clean.isdigit() or clean in ["k", "m", "тыс", "млн"]:
            amount_parts.append(parts[index])
            index += 1
        else:
            break

    amount_text = sign + "".join(amount_parts)
    rest_parts = parts[index:]

    return amount_text, rest_parts

CURRENCY_MAP = {
    "uzs": "uzs",
    "сум": "uzs",
    "сумы": "uzs",

    "usd": "usd",
    "$": "usd",
    "доллар": "usd",
    "доллары": "usd",

    "eur": "eur",
    "€": "eur",
    "евро": "eur",

    "rub": "rub",
    "₽": "rub",
    "руб": "rub",
    "рубли": "rub"
}

PAYMENT_MAP = {
    "нал": "cash",
    "наличка": "cash",
    "cash": "cash",

    "карта": "card",
    "карточка": "card",
    "card": "card",

    "karta": "card",
    "naqd": "cash",
    "otkazma": "transfer",

    "перевод": "transfer",
    "transfer": "transfer"
}

payment_names_ru = {
    "cash": "Наличные",
    "card": "Карта",
    "transfer": "Перевод"
}

payment_names_uz = {
    "cash": "Naqd",
    "card": "Karta",
    "transfer": "O‘tkazma"
}

API_TOKEN = '8764851624:AAFu-5A2hkczMHmmRVlPBXhMGKPsCB9iZe8'

logging.basicConfig(level=logging.INFO)

bot = Bot(token=API_TOKEN)
dp = Dispatcher(bot)

language_kb = ReplyKeyboardMarkup(resize_keyboard=True)
language_kb.add(
    KeyboardButton("🇺🇿 Uzbek"),
    KeyboardButton("🇷🇺 Русский")
)

currency_kb = ReplyKeyboardMarkup(resize_keyboard=True)
currency_kb.add(
    KeyboardButton("UZS"),
    KeyboardButton("USD"),
    KeyboardButton("EUR"),
    KeyboardButton("RUB")
)

# Простая база (в памяти)
if os.path.exists(DATA_FILE):
    with open(DATA_FILE, "r", encoding="utf-8") as f:
        user_data = json.load(f)
else:
    user_data = {}

@dp.message_handler(commands=['start'])
async def start(message: types.Message):
    await message.answer(
        "Tilni tanlang / Выберите язык 👇",
        reply_markup=language_kb
    )

@dp.message_handler(lambda message: message.text in ["🇺🇿 Uzbek", "🇷🇺 Русский"])
async def set_language(message: types.Message):
    user_id = message.from_user.id

    if user_id not in user_data:
        user_data[user_id] = {
            "income": {},
            "expense": {},
            "categories": {},
            "has_income": False,
            "history": [],
            "lang": "ru"
        }

    
    if message.text == "🇺🇿 Uzbek":
        user_data[user_id]["lang"] = "uz"
        await message.answer(
            "Salom! 👋\n"
            "Siz CashControl botidan foydalanmoqdasiz 💸\n\n"

            "📊 Bu bot sizga yordam beradi:\n"
            "• Pul qayerga ketayotganini tushunish\n"
            "• Xarajatlarni nazorat qilish\n"
            "• Balansni kuzatish\n"
            "• Moliyaviy intizomni oshirish\n\n"

            "📌 Qanday foydalaniladi:\n"
            "➕ Daromad qo‘shish:\n"
            "+1000000 karta ish haqi\n\n"

            "➖ Xarajat qo‘shish:\n"
            "-200000 naqd taksi\n\n"

            "📊 Buyruqlar:\n"
            "• balans — balansni ko‘rish\n"
            "• итог — umumiy hisob\n\n"

            "💡 Eslatma:\n"
            "Agar siz 2 yoki undan ortiq valyutada ishlasangiz,\n"
            "asosiy valyutani tanlaysiz.\n\n"

            "Asosiy valyutada operatsiyalarni valyutasiz yozishingiz mumkin:\n"
            "+100000 oylik\n"
            "-50000 taksi\n\n"

            "Boshqa valyutalarda esa valyutani oxirida yozing:\n"
            "+100 USD xizmat\n"
            "-50 EUR restoran\n\n"

            "Boshlash uchun daromad kiriting 🚀",
            reply_markup=ReplyKeyboardRemove()
        )

        await message.answer(
            "Asosiy valyutani tanlang 💱",
            reply_markup=currency_kb
        )

    else:
        user_data[user_id]["lang"] = "ru"
        await message.answer(
            "Здравствуйте! 👋\n"
            "Вы используете CashControl 💸\n\n"

            "📊 Этот бот поможет вам:\n"
            "• Понять, куда уходят деньги\n"
            "• Контролировать расходы\n"
            "• Следить за балансом\n"
            "• Улучшить финансовую дисциплину\n\n"

            "📌 Как пользоваться:\n"
            "➕ Добавить доход:\n"
            "+1000000 карта зарплата\n\n"

            "➖ Добавить расход:\n"
            "-200000 наличка такси\n\n"

            "📊 Команды:\n"
            "• баланс — посмотреть баланс\n"
            "• итог — общий итог\n\n"

            "💡 Важно:\n"
            "Если вы работаете с 2 или более валютами,\n"
            "выберите одну валюту основной.\n\n"

            "В основной валюте можно писать операции без указания валюты:\n"
            "+100000 зарплата\n"
            "-50000 такси\n\n"

            "Для других валют добавляйте валюту в конце:\n"
            "+100 USD услуги\n"
            "-50 EUR ресторан\n\n"

            "Начните с добавления дохода 🚀",
            reply_markup=ReplyKeyboardRemove()
        )  

        await message.answer(
            "Выберите основную валюту 💱",
            reply_markup=currency_kb
        )

@dp.message_handler(lambda message: message.text in ["UZS", "USD", "EUR", "RUB"])
async def set_currency(message: types.Message):
    user_id = message.from_user.id

    if user_id not in user_data:
        user_data[user_id] = {
            "income": {},
            "expense": {},
            "categories": {},
            "has_income": False,
            "history": [],
            "lang": "ru"
        }

    currency = message.text.lower()
    user_data[user_id]["main_currency"] = currency

    lang = user_data[user_id].get("lang", "ru")

    if lang == "uz":
        await message.answer(
            f"✅ Asosiy valyuta: {currency.upper()}\n\nEndi yozishingiz mumkin:",
            reply_markup=ReplyKeyboardRemove()
        )
    else:
        await message.answer(
            f"✅ Основная валюта: {currency.upper()}\n\nТеперь можете вводить:",
            reply_markup=ReplyKeyboardRemove()
        )

@dp.message_handler(commands=['obnovit'])
async def update_info(message: types.Message):
    user_id = message.from_user.id

    if user_id not in user_data:
        user_data[user_id] = {
            "income": {},
            "expense": {},
            "categories": {},
            "has_income": False,
            "history": [],
            "lang": "ru"
        }

    lang = user_data[user_id].get("lang", "ru")

    if lang == "uz":
        await message.answer(
            "✅ Bot yangilandi!\n\n"
            "Sizning daromad va xarajatlaringiz saqlanib qolgan.\n"
            "Endi yangi funksiyalardan foydalanishingiz mumkin 🚀"
        )
    else:
        await message.answer(
            "✅ Бот обновлён!\n\n"
            "Ваши доходы и расходы сохранены.\n"
            "Теперь вы можете пользоваться новыми функциями 🚀"
        )
        
@dp.message_handler()
async def handle_message(message: types.Message):
    text = message.text.lower().strip()
    user_id = message.from_user.id

    if user_id not in user_data:
        user_data[user_id] = {
            "income": {},
            "expense": {},
            "categories": {},
            "has_income": False,
            "history": [],
            "lang": "ru"
        }

    lang = user_data[user_id].get("lang", "ru")

    try:
        if text.startswith('-'):
            if not user_data[user_id]["has_income"]:
                await message.answer("⚠️ Сначала укажи доход!\nПример: +100000 зарплата")
                return

            amount_text, parts = smart_split_amount(text)

            amount = parse_amount(amount_text)

            if amount is None:
                if lang == "uz":
                    await message.answer("❗ Summani to‘g‘ri kiriting")
                else:
                    await message.answer("❗ Введите сумму правильно")
                return

            currency = None
            payment = None
            category_words = []

            for word in parts:
                w = word.lower()

                if not currency and w in CURRENCY_MAP:
                    currency = CURRENCY_MAP[w]
                elif not payment and w in PAYMENT_MAP:
                    payment = PAYMENT_MAP[w]
                else:
                    category_words.append(word)

            if not currency:
                currency = user_data[user_id].get("main_currency", "uzs")

            if not payment:
                payment = "cash"

            category = " ".join(category_words) if category_words else (
                "прочее" if lang == "ru" else "boshqa"
            )

            if not currency:
                if lang == "uz":
                    currency = "uzs"
                else:
                    await message.answer("❗ Неизвестная валюта\n\nДоступные:\nuzs, usd, eur, rub")
                    return

            current_income = user_data[user_id]["income"].get(currency, 0)
            current_expense = user_data[user_id]["expense"].get(currency, 0)

            balance = current_income - current_expense

            if not currency:
                await message.answer("❗ Неизвестная валюта\n\nДоступные:\nuzs, usd, eur, rub")
                return
            
            if amount > balance:
                if lang == "uz":
                    await message.answer(
                        f"❌ Mablag‘ yetarli emas\n\n"
                        f"💰 Balans: {format_money(balance)} {currency.upper()}\n"
                        f"Siz sarflamoqchisiz: {format_money(amount)} {currency.upper()}"
                    )
                else:
                    await message.answer(
                        f"❌ Недостаточно средств\n\n"
                        f"💰 Баланс: {format_money(balance)} {currency.upper()}\n"
                        f"Вы хотите потратить: {format_money(amount)} {currency.upper()}"
                    )
                return

            if currency not in user_data[user_id]["expense"]:
                user_data[user_id]["expense"][currency] = 0

            user_data[user_id]["expense"][currency] += amount

            if category not in user_data[user_id]["categories"]:
                user_data[user_id]["categories"][category] = 0

            user_data[user_id]["categories"][category] += amount
            
            user_data[user_id]["history"].append({
                "type": "expense",
                "amount": amount,
                "currency": currency,
                "payment": payment,
                "category": category,
                "date": datetime.now().strftime("%d.%m.%Y")
            })

            if lang == "uz":
                text_msg = "Harajat yozildi ✅"
                pay_name = payment_names_uz.get(payment, payment)
            else:
                text_msg = "Расход записан ✅"
                pay_name = payment_names_ru.get(payment, payment)

            await message.answer(
                f"{text_msg}\n\n"
                f"💸 {format_money(amount)} {currency.upper()}\n"
                f"📂 {category}\n"
                f"💳 {pay_name}"
            )

        elif text.startswith('+'):
            amount_text, parts = smart_split_amount(text)

            amount = parse_amount(amount_text)

            if amount is None:
                if lang == "uz":
                    await message.answer("❗ Summani to‘g‘ri kiriting")
                else:
                    await message.answer("❗ Введите сумму правильно")
                return

            currency = None
            payment = None
            category_words = []

            for word in parts:
                w = word.lower()

                if not currency and w in CURRENCY_MAP:
                    currency = CURRENCY_MAP[w]
                elif not payment and w in PAYMENT_MAP:
                    payment = PAYMENT_MAP[w]
                else:
                    category_words.append(word)

            if not currency:
                currency = user_data[user_id].get("main_currency", "uzs")

            if not payment:
                payment = "cash"

            category = " ".join(category_words) if category_words else (
                "прочее" if lang == "ru" else "boshqa"
            )

            source = category

            if currency not in user_data[user_id]["income"]:
                user_data[user_id]["income"][currency] = 0

            user_data[user_id]["income"][currency] += amount

            user_data[user_id]["history"].append({
                "type": "income",
                "amount": amount,
                "currency": currency,
                "payment": payment,
                "category": source,
                "date": datetime.now().strftime("%d.%m.%Y")
            })
            
            user_data[user_id]["has_income"] = True

            if lang == "uz":
                text_msg = "Daromad yozildi ✅"
                pay_name = payment_names_uz.get(payment, payment)
            else:
                text_msg = "Доход записан ✅"
                pay_name = payment_names_ru.get(payment, payment)

            await message.answer(
                f"{text_msg}\n\n"
                f"💰 +{format_money(amount)} {currency.upper()}\n"
                f"📂 {source}\n"
                f"💳 {pay_name}"
            )

        elif text in ["баланс", "balans"]:
            history = user_data[user_id]["history"]

            balances = {}

            for item in history:
                cur = item.get("currency", "uzs")

                if cur not in balances:
                    balances[cur] = 0

                if item["type"] == "income":
                    balances[cur] += item["amount"]
                else:
                    balances[cur] -= item["amount"]

            if lang == "uz":
                text_msg = "💰 Sizning balansingiz:\n\n"
            else:
                text_msg = "💰 Ваш баланс:\n\n"

            for cur, total in balances.items():
                text_msg += f"{cur.upper()}: {format_money(total)}\n"

            await message.answer(text_msg)

        elif text.startswith("itog") or text.startswith("итог"):

            parts = text.split()

            if len(parts) == 1:
                period = "all"
            else:
                period_word = parts[1]

                if period_word in ["bugun", "сегодня", "kun", "день"]:
                    period = "day"
                elif period_word in ["hafta", "неделя"]:
                    period = "week"
                elif period_word in ["oy", "месяц"]:
                    period = "month"
                elif period_word in ["yil", "год"]:
                    period = "year"
                elif period_word in ["barchasi", "все", "общий"]:
                    period = "all"
                else:
                    await message.answer("❗ Неверный период")
                    return

            history = user_data[user_id]["history"]
            now = datetime.now()

            if period == "day":
                start_date = now - timedelta(days=1)
            elif period == "week":
                start_date = now - timedelta(days=7)
            elif period == "month":
                start_date = now - timedelta(days=30)
            elif period == "year":
                start_date = now - timedelta(days=365)
            else:
                start_date = datetime.min

            filtered = []

            for item in history:
                item_date = datetime.strptime(item["date"], "%d.%m.%Y")
                if item_date >= start_date:
                    filtered.append(item)

            if not filtered:
                if lang == "uz":
                    await message.answer("📭 Hozircha operatsiyalar yo‘q")
                else:
                    await message.answer("📭 Пока нет операций")
                return

            wb = Workbook()
            wb.remove(wb.active)

            currencies = {}

            for item in filtered:
                cur = item.get("currency", "uzs").upper()

                if cur not in currencies:
                    currencies[cur] = []

                currencies[cur].append(item)

            for cur, items in currencies.items():
                ws = wb.create_sheet(title=cur)

                if lang == "uz":
                    headers = ["Sana", "Turi", "Kategoriya", "Summa", "Valyuta"]
                else:
                    headers = ["Дата", "Тип", "Категория", "Сумма", "Валюта"]

                ws.append(headers)

                for cell in ws[1]:
                    cell.font = Font(bold=True)

                for item in items:
                    if lang == "uz":
                        t = "Daromad" if item["type"] == "income" else "Xarajat"
                    else:
                        t = "Доход" if item["type"] == "income" else "Расход"

                    row = [
                        item["date"],
                        t,
                        item["category"],
                        format_money(item["amount"]),
                        item["currency"].upper()
                    ]

                    ws.append(row)

                    current_row = ws.max_row

                    if item["type"] == "income":
                        fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
                    else:
                        fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

                    for col in range(1, 6):
                        ws.cell(row=current_row, column=col).fill = fill

                for row in range(2, ws.max_row + 1):
                    ws.cell(row=row, column=4).font = Font(bold=True)

                thin_border = Border(
                    left=Side(style="thin"),
                    right=Side(style="thin"),
                    top=Side(style="thin"),
                    bottom=Side(style="thin")
                )

                for row in ws.iter_rows(
                    min_row=1,
                    max_row=ws.max_row,
                    min_col=1,
                    max_col=ws.max_column
                ):
                    for cell in row:
                        cell.border = thin_border

                for column_cells in ws.columns:
                    length = max(len(str(cell.value)) if cell.value else 0 for cell in column_cells)
                    ws.column_dimensions[column_cells[0].column_letter].width = length + 2
            
            file_name = f"CashControl_{datetime.now().strftime('%d_%m_%Y')}.xlsx"
            wb.save(file_name)

            with open(file_name, "rb") as f:
                await message.answer_document(f)

        elif not text.startswith('+') and not text.startswith('-') and text not in ["итог", "itog", "баланс", "balans"]:
            parts = text.split()

            keyword = parts[0]  # например "такси"
            year = None

            if len(parts) > 1:
                year = parts[1]  # например "2026"

            history = user_data[user_id]["history"]

            results = []
            total = 0

            for item in history:
                if keyword in item["category"]:
            
                    if year:
                        if year not in item["date"]:
                            continue

                    results.append(item)
                    total += item["amount"]

            if not results:
                await message.answer("❌ Ничего не найдено")
                return

            text_msg = f"📊 Итог по '{keyword}'\n\n"

            for r in results:
                text_msg += f"{r['date']} — {r['amount']} сум ({r['category']})\n"

            text_msg += f"\n💰 Всего: {total}"

            await message.answer(text_msg)

        else:
            await message.answer(
                "Не понял 😅\n\n"
                "Пиши так:\n"
                "-50000 еда\n"
                "+100000 зарплата\n"
                "или 'итог'"
            )

        with open(DATA_FILE, "w", encoding="utf-8") as f:
            json.dump(user_data, f, ensure_ascii=False, indent=4)

    except Exception as e:
        print("ERROR:", e)
        await message.answer("Ошибка ввода 😅 Попробуй ещё раз")

if __name__ == '__main__':
    executor.start_polling(dp, skip_updates=True)