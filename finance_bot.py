"""
Moliyaviy hisobot Telegram boti
- Ovozli xabarni matnga o'giradi (Groq Whisper)
- AI yordamida daromad/xarajatni ajratadi
- Excel faylga saqlaydi
- Har oyda tayyor Excel faylni yuboradi

O'rnatish:
  pip install aiogram groq openpyxl python-dotenv

Ishga tushirish:
  python finance_bot.py
"""

import asyncio
import logging
import os
import json
from datetime import datetime
from pathlib import Path

from aiogram import Bot, Dispatcher, F
from aiogram.filters import CommandStart, Command
from aiogram.types import Message, FSInputFile
from aiogram.fsm.storage.memory import MemoryStorage

import groq
from groq import Groq

from excel_manager import ExcelManager

# ===================== SOZLAMALAR =====================
BOT_TOKEN   = "YOUR_BOT_TOKEN"         # @BotFather dan
GROQ_API_KEY = "YOUR_GROQ_API_KEY"     # console.groq.com dan (bepul)
EXCEL_FILE  = "moliya.xlsx"

logging.basicConfig(level=logging.INFO, format="%(asctime)s - %(message)s")

bot      = Bot(token=BOT_TOKEN)
dp       = Dispatcher(storage=MemoryStorage())
groq_client = Groq(api_key=GROQ_API_KEY)
excel    = ExcelManager(EXCEL_FILE)

# ===================== YORDAMCHI FUNKSIYALAR =====================

async def voice_to_text(file_path: str) -> str:
    """Groq Whisper orqali ovozni matnga o'giradi"""
    with open(file_path, "rb") as audio_file:
        transcription = groq_client.audio.transcriptions.create(
            file=audio_file,
            model="whisper-large-v3",
            language="uz",
            response_format="text"
        )
    return transcription

async def parse_finance_text(text: str) -> dict:
    """
    AI yordamida matndan moliyaviy ma'lumotni ajratadi.
    Qaytaradi: {type, amount, currency, description, category}
    """
    prompt = f"""
Quyidagi o'zbek tilidagi matndan moliyaviy ma'lumotni ajrat va faqat JSON qaytardir.

Matn: "{text}"

JSON formatı:
{{
  "type": "daromad" yoki "xarajat",
  "amount": raqam (faqat son),
  "currency": "USD" yoki "UZS" yoki "EUR",
  "description": "qisqa tavsif",
  "category": "chipta-sotuv" yoki "ish-haqi" yoki "ijara" yoki "transport" yoki "oziq-ovqat" yoki "kommunal" yoki "boshqa"
}}

Faqat JSON qaytardir, boshqa hech narsa yozma.
"""
    response = groq_client.chat.completions.create(
        model="llama-3.3-70b-versatile",
        messages=[{"role": "user", "content": prompt}],
        temperature=0.1,
        max_tokens=200
    )
    raw = response.choices[0].message.content.strip()
    # JSON tozalash
    raw = raw.replace("```json", "").replace("```", "").strip()
    return json.loads(raw)

# ===================== HANDLERS =====================

@dp.message(CommandStart())
async def cmd_start(message: Message):
    await message.answer(
        "👋 Salom! Men sizning <b>moliyaviy yordamchingizman</b>!\n\n"
        "🎤 Menga ovozli xabar yuboring, masalan:\n"
        "• <i>\"Bugun Istanbul chiptasidan 500 dollar tushdi\"</i>\n"
        "• <i>\"Ofis ijarasi uchun 2 million so'm to'ladim\"</i>\n"
        "• <i>\"Moskva chiptasi 300 dollar daromad\"</i>\n\n"
        "Men avtomatik Excel faylga yozib boraman! 📊\n\n"
        "<b>Buyruqlar:</b>\n"
        "/excel — Excel faylni yuklash\n"
        "/hisobot — Joriy oy xisoboti\n"
        "/help — Yordam",
        parse_mode="HTML"
    )

@dp.message(Command("help"))
async def cmd_help(message: Message):
    await message.answer(
        "❓ <b>Qanday ishlatiladi?</b>\n\n"
        "1️⃣ Ovozli xabar yuboring\n"
        "2️⃣ Bot matnni o'qib, daromad/xarajat ekanini tushunadi\n"
        "3️⃣ Excel faylga avtomatik yozadi\n\n"
        "📌 <b>Misol gaplar:</b>\n"
        "• \"Bugun 3 ta chipta sotdim, 750 dollar tushdi\"\n"
        "• \"Xodim ish haqiga 5 million to'ladim\"\n"
        "• \"Reklama uchun 200 dollar xarajat\"\n\n"
        "/excel — Excel faylni olish\n"
        "/hisobot — Oy xisoboti",
        parse_mode="HTML"
    )

@dp.message(Command("excel"))
async def send_excel(message: Message):
    if not Path(EXCEL_FILE).exists():
        await message.answer("📭 Hali hech qanday yozuv yo'q. Ovozli xabar yuboring!")
        return
    await message.answer("📊 Excel fayl tayyorlanmoqda...")
    file = FSInputFile(EXCEL_FILE, filename=f"moliya_{datetime.now().strftime('%Y_%m')}.xlsx")
    await message.answer_document(file, caption="✅ Moliyaviy hisobotingiz!")

@dp.message(Command("hisobot"))
async def monthly_report(message: Message):
    report = excel.get_monthly_summary()
    if not report:
        await message.answer("📭 Bu oy hali yozuv yo'q.")
        return
    text = (
        f"📊 <b>{report['month']} — Oy xisoboti</b>\n"
        f"{'─' * 30}\n\n"
        f"✅ <b>Daromad:</b> {report['income']:,.0f} {report['currency']}\n"
        f"❌ <b>Xarajat:</b> {report['expense']:,.0f} {report['currency']}\n"
        f"💰 <b>Sof foyda:</b> {report['profit']:,.0f} {report['currency']}\n\n"
        f"📝 <b>Jami yozuvlar:</b> {report['count']} ta"
    )
    await message.answer(text, parse_mode="HTML")

@dp.message(F.voice)
async def handle_voice(message: Message):
    processing_msg = await message.answer("🎤 Ovoz tinglanmoqda...")

    # 1. Ovoz faylini yuklab olish
    voice = message.voice
    file_info = await bot.get_file(voice.file_id)
    file_path = f"/tmp/voice_{message.from_user.id}_{voice.file_id}.ogg"
    await bot.download_file(file_info.file_path, file_path)

    try:
        # 2. Ovozni matnga o'girish
        await processing_msg.edit_text("🔄 Matn ajratilmoqda...")
        text = await voice_to_text(file_path)

        # 3. Moliyaviy ma'lumotni ajratish
        await processing_msg.edit_text("🧠 Ma'lumot tahlil qilinmoqda...")
        data = await parse_finance_text(text)

        # 4. Excelga yozish
        row_num = excel.add_entry(
            entry_type=data.get("type", "noma'lum"),
            amount=data.get("amount", 0),
            currency=data.get("currency", "USD"),
            description=data.get("description", text[:50]),
            category=data.get("category", "boshqa")
        )

        # 5. Foydalanuvchiga javob
        emoji = "✅" if data.get("type") == "daromad" else "❌"
        await processing_msg.edit_text(
            f"{emoji} <b>Yozib olindi!</b> (#{row_num})\n\n"
            f"🗣 <i>{text}</i>\n\n"
            f"📌 <b>Tur:</b> {data.get('type', '?').capitalize()}\n"
            f"💰 <b>Summa:</b> {data.get('amount', 0):,} {data.get('currency', '')}\n"
            f"📂 <b>Kategoriya:</b> {data.get('category', '?')}\n"
            f"📝 <b>Tavsif:</b> {data.get('description', '')}\n\n"
            f"📊 /excel — Excel olish | /hisobot — Oy xisoboti",
            parse_mode="HTML"
        )

    except json.JSONDecodeError:
        await processing_msg.edit_text(
            "⚠️ Moliyaviy ma'lumot tushunilmadi.\n\n"
            "Iltimos, aniqroq ayting. Masalan:\n"
            "<i>\"500 dollar daromad, chipta sotuvi\"</i>",
            parse_mode="HTML"
        )
    except Exception as e:
        logging.error(f"Xato: {e}")
        await processing_msg.edit_text(
            "❌ Xato yuz berdi. Iltimos qayta urinib ko'ring."
        )
    finally:
        # Vaqtinchalik faylni o'chirish
        if os.path.exists(file_path):
            os.remove(file_path)

@dp.message(F.text & ~F.text.startswith("/"))
async def handle_text(message: Message):
    await message.answer(
        "🎤 Iltimos, <b>ovozli xabar</b> yuboring!\n\n"
        "Mikrofon tugmasini bosib gapirishingiz kifoya.",
        parse_mode="HTML"
    )

# ===================== ISHGA TUSHIRISH =====================
async def main():
    print("💰 Moliya boti ishga tushdi!")
    await dp.start_polling(bot)

if __name__ == "__main__":
    asyncio.run(main())
