"""Telegram bot: bir nechta Oson Excel fayllarini bitta faylga birlashtiradi."""

from __future__ import annotations

import logging
import os
import tempfile
from pathlib import Path

from dotenv import load_dotenv
from telegram import Document, ReplyKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CommandHandler,
    ContextTypes,
    MessageHandler,
    filters,
)

from excel_merge import merge_excel_sources, merged_filename

_ROOT_ENV = Path(__file__).resolve().parent.parent / ".env"
_BOT_ENV = Path(__file__).resolve().parent / ".env"
load_dotenv(_ROOT_ENV)
load_dotenv(_BOT_ENV, override=True)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO,
)
logger = logging.getLogger(__name__)

BTN_SEND_EXCEL = "📎 Excel fayl yuborish"
BTN_MERGE = "✅ Barchasini birlashtirish"
BTN_CANCEL = "❌ Bekor qilish"

EXCEL_EXTENSIONS = {".xlsx", ".xls"}

WELCOME = (
    "Salom! Men Oson savatdan chiqqan Excel fayllarni bitta faylga birlashtiraman.\n\n"
    "Pastdagi «Excel fayl yuborish» tugmasini bosing, keyin barcha .xlsx fayllaringizni "
    "yuboring. Tayyor bo‘lgach «Barchasini birlashtirish» ni bosing."
)

WAIT_FILES = (
    "Endi Excel fayllaringizni yuboring (.xlsx).\n"
    "Bir nechta fayl yuborishingiz mumkin.\n\n"
    "Hammasi tayyor bo‘lsa «Barchasini birlashtirish» tugmasini bosing."
)


def main_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [[BTN_SEND_EXCEL]],
        resize_keyboard=True,
    )


def upload_keyboard() -> ReplyKeyboardMarkup:
    return ReplyKeyboardMarkup(
        [[BTN_MERGE], [BTN_CANCEL]],
        resize_keyboard=True,
    )


def _user_dir(user_id: int) -> Path:
    base = Path(tempfile.gettempdir()) / "oson-excel-bot" / str(user_id)
    base.mkdir(parents=True, exist_ok=True)
    return base


def _clear_user_files(user_id: int) -> None:
    folder = _user_dir(user_id)
    for path in folder.glob("*"):
        if path.is_file():
            path.unlink()


def _list_user_files(user_id: int) -> list[Path]:
    folder = _user_dir(user_id)
    files = sorted(folder.glob("*.xlsx"), key=lambda p: p.stat().st_mtime)
    files.extend(sorted(folder.glob("*.xls"), key=lambda p: p.stat().st_mtime))
    return files


def _is_excel_document(doc: Document) -> bool:
    name = (doc.file_name or "").lower()
    return any(name.endswith(ext) for ext in EXCEL_EXTENSIONS)


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data.pop("awaiting_excel", None)
    _clear_user_files(update.effective_user.id)
    await update.message.reply_text(WELCOME, reply_markup=main_keyboard())


async def cancel_flow(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data.pop("awaiting_excel", None)
    _clear_user_files(update.effective_user.id)
    await update.message.reply_text(
        "Bekor qilindi. Qayta boshlash uchun /start bosing.",
        reply_markup=main_keyboard(),
    )


async def begin_upload(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    context.user_data["awaiting_excel"] = True
    _clear_user_files(update.effective_user.id)
    await update.message.reply_text(WAIT_FILES, reply_markup=upload_keyboard())


async def merge_and_send(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    user_id = update.effective_user.id
    files = _list_user_files(user_id)

    if not files:
        await update.message.reply_text(
            "Hali hech qanday Excel fayl qabul qilinmadi. Avval .xlsx fayl yuboring.",
            reply_markup=upload_keyboard(),
        )
        return

    await update.message.reply_text(
        f"{len(files)} ta fayl birlashtirilmoqda, biroz kuting…",
        reply_markup=upload_keyboard(),
    )

    try:
        merged = merge_excel_sources(files)
    except Exception:
        logger.exception("Excel birlashtirishda xato")
        await update.message.reply_text(
            "Fayllarni birlashtirib bo‘lmadi. Fayllar Oson formatidagi .xlsx ekanligini tekshiring.",
            reply_markup=upload_keyboard(),
        )
        return

    filename = merged_filename()
    await update.message.reply_document(
        document=merged,
        filename=filename,
        caption=f"✅ {len(files)} ta fayl bitta Excelga birlashtirildi.",
    )

    context.user_data.pop("awaiting_excel", None)
    _clear_user_files(user_id)
    await update.message.reply_text(
        "Yana birlashtirish uchun «Excel fayl yuborish» ni bosing yoki /start.",
        reply_markup=main_keyboard(),
    )


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    if not context.user_data.get("awaiting_excel"):
        await update.message.reply_text(
            "Avval «Excel fayl yuborish» tugmasini bosing.",
            reply_markup=main_keyboard(),
        )
        return

    doc = update.message.document
    if not doc or not _is_excel_document(doc):
        await update.message.reply_text(
            "Faqat Excel fayl (.xlsx) yuboring.",
            reply_markup=upload_keyboard(),
        )
        return

    user_id = update.effective_user.id
    folder = _user_dir(user_id)
    safe_name = Path(doc.file_name or "file.xlsx").name
    dest = folder / f"{len(_list_user_files(user_id)) + 1:03d}_{safe_name}"

    tg_file = await doc.get_file()
    await tg_file.download_to_drive(custom_path=str(dest))

    total = len(_list_user_files(user_id))
    await update.message.reply_text(
        f"✓ Qabul qilindi: {safe_name}\n"
        f"Jami: {total} ta fayl.\n"
        "Yana fayl yuborishingiz yoki «Barchasini birlashtirish» ni bosishingiz mumkin.",
        reply_markup=upload_keyboard(),
    )


async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    text = (update.message.text or "").strip()

    if text == BTN_SEND_EXCEL:
        await begin_upload(update, context)
        return

    if text == BTN_MERGE:
        if context.user_data.get("awaiting_excel"):
            await merge_and_send(update, context)
        else:
            await update.message.reply_text(
                "Avval «Excel fayl yuborish» tugmasini bosing va fayllarni yuboring.",
                reply_markup=main_keyboard(),
            )
        return

    if text == BTN_CANCEL:
        await cancel_flow(update, context)
        return

    if context.user_data.get("awaiting_excel"):
        await update.message.reply_text(
            "Excel faylni hujjat sifatida yuboring (qog‘ozcha tugmasi yonidagi 📎).",
            reply_markup=upload_keyboard(),
        )
        return

    await update.message.reply_text(WELCOME, reply_markup=main_keyboard())


async def help_command(update: Update, context: ContextTypes.DEFAULT_TYPE) -> None:
    await update.message.reply_text(
        "/start — botni boshlash\n\n"
        "1. «Excel fayl yuborish»\n"
        "2. Barcha .xlsx fayllarni yuboring\n"
        "3. «Barchasini birlashtirish»",
        reply_markup=main_keyboard(),
    )


def main() -> None:
    token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
    if not token:
        raise SystemExit(
            "TELEGRAM_BOT_TOKEN topilmadi. bot-server/.env faylida token kiriting."
        )

    app = (
        Application.builder()
        .token(token)
        .build()
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("help", help_command))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_document))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    logger.info("Bot ishga tushdi…")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
