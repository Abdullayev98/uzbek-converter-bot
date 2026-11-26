"""O‘zbek lotin matnlarini (O‘, G‘, Sh, Ch -> Ö, Ğ, Ş, Ç) o‘giruvchi Telegram bot."""

from __future__ import annotations

import asyncio
import hashlib
import logging
import os
import re
import tempfile
from contextlib import suppress
from pathlib import Path
from zipfile import BadZipFile

from aiogram import Bot, Dispatcher, F, Router
from aiogram.client.default import DefaultBotProperties
from aiogram.enums import ChatAction, ParseMode
from aiogram.filters import Command, CommandStart
from aiogram.types import FSInputFile, Message
from aiogram.webhook.aiohttp_server import SimpleRequestHandler, setup_application
from aiohttp import web
from docx.opc.exceptions import PackageNotFoundError
from dotenv import load_dotenv

from converter import convert_docx, convert_text

TELEGRAM_MAX_MESSAGE_LENGTH = 4096
TELEGRAM_MAX_DOWNLOAD_BYTES = 20 * 1024 * 1024  # Bot API standart yuklab olish limiti (20 MB)
DEFAULT_HOST = "0.0.0.0"
DEFAULT_PORT = 8080
DEFAULT_WEBHOOK_PATH = "/webhook"
WEBHOOK_SECRET_PATTERN = re.compile(r"^[A-Za-z0-9_-]{1,256}$")
# 512 MB RAM bilan bir vaqtning o‘zida bir nechta og‘ir .docx fayllar xotirani to‘ldirib yubormasligi uchun
_DOCX_SEMAPHORE = asyncio.Semaphore(1)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(name)s | %(message)s",
)
logger = logging.getLogger(__name__)

router = Router()


def split_message(text: str, max_length: int = TELEGRAM_MAX_MESSAGE_LENGTH) -> list[str]:
    """Uzun matnni Telegram xabar chegarasidan oshmaydigan bo‘laklarga ajratadi."""
    if len(text) <= max_length:
        return [text]

    chunks: list[str] = []
    remaining = text
    while len(remaining) > max_length:
        split_at = remaining.rfind("\n", 0, max_length + 1)
        if split_at <= 0:
            split_at = remaining.rfind(" ", 0, max_length + 1)
        if split_at <= 0:
            split_at = max_length

        chunk = remaining[:split_at].rstrip()
        if not chunk:
            chunk = remaining[:max_length]
            split_at = max_length

        chunks.append(chunk)
        remaining = remaining[split_at:].lstrip("\n ")

    if remaining:
        chunks.append(remaining)
    return chunks


def build_output_filename(original_name: str | None) -> str:
    """Chiquvchi .docx fayl nomini ham yangi harflarga o‘girib tayyorlaydi."""
    if not original_name:
        return "natija_yangi.docx"
    safe_name = Path(original_name).name
    stem = Path(safe_name).stem or "natija"
    converted_stem = convert_text(stem).strip() or "natija"
    return f"{converted_stem}_yangi.docx"


@router.message(CommandStart())
async def handle_start(message: Message) -> None:
    """Bot haqida qisqacha ma'lumot va namuna ko‘rsatadi."""
    text = (
        "Assalomu alaykum! 👋\n\n"
        "Men lotin yozuvidagi o‘zbek matnlarida ishlatiladigan "
        "<b>O‘, G‘, Sh, Ch</b> harf birikmalarini yangi ko‘rinishdagi "
        "<b>Ö, Ğ, Ş, Ç</b> belgilariga (katta va kichik harflarda) almashtirib beraman.\n\n"
        "<b>Namuna:</b>\n"
        "• <code>O‘zbekiston, G‘alla, Shahar, Chiroyli</code>\n"
        "• <code>Özbekiston, Ğalla, Şahar, Çiroyli</code>\n\n"
        "Menga oddiy matn yoki <code>.docx</code> (Word) fayl yuboring.\n"
        "Qo‘llanma uchun: /help"
    )
    await message.answer(text)


@router.message(Command("help"))
async def handle_help(message: Message) -> None:
    """Botdan foydalanish bo‘yicha qo‘llanma yuboradi."""
    text = (
        "📖 <b>Foydalanish qo‘llanmasi</b>\n\n"
        "1️⃣ <b>Matn yuborish:</b>\n"
        "Istalgan matnni yuboring — men darhol konvertatsiya qilib qaytaraman. "
        "Uzun matnlar avtomatik qismlarga bo‘lib yuboriladi.\n\n"
        "2️⃣ <b>Word (.docx) fayl yuborish:</b>\n"
        "<code>.docx</code> hujjat yuborsangiz, barcha paragraflar, jadvallar, "
        "sarlavha va kolontitullardagi matnlar asl formatlash (shrift, o‘lcham, qalinlik) "
        "saqlangan holda almashtirilib qaytariladi.\n\n"
        "🔤 <b>Almashtiriladigan belgilar:</b>\n"
        "• <code>O‘ / O' / o‘ / o'</code> → <b>Ö / ö</b>\n"
        "• <code>G‘ / G' / g‘ / g'</code> → <b>Ğ / ğ</b>\n"
        "• <code>Sh / SH / sh</code> → <b>Ş / ş</b>\n"
        "• <code>Ch / CH / ch</code> → <b>Ç / ç</b>\n\n"
        "ℹ️ Apostrofning barcha turlari (<code>'</code>, <code>’</code>, <code>‘</code>, "
        "<code>`</code>, <code>ʻ</code>, <code>ʼ</code>, <code>´</code>) qo‘llab-quvvatlanadi.\n"
        "⚠️ Fayl hajmi 20 MB dan oshmasligi va formati faqat <code>.docx</code> bo‘lishi kerak."
    )
    await message.answer(text)


@router.message(F.document)
async def handle_document(message: Message, bot: Bot) -> None:
    """Foydalanuvchi yuborgan .docx faylni konvertatsiya qilib qaytaradi."""
    document = message.document
    if document is None:
        return

    file_name = document.file_name or ""
    if not file_name.lower().endswith(".docx"):
        await message.answer(
            "⚠️ Iltimos, faqat <code>.docx</code> formatidagi Word fayl yoki oddiy matn yuboring.\n"
            "Eski <code>.doc</code> yoki boshqa formatdagi fayllar qo‘llab-quvvatlanmaydi."
        )
        return

    if document.file_size and document.file_size > TELEGRAM_MAX_DOWNLOAD_BYTES:
        await message.answer(
            "⚠️ Fayl hajmi juda katta (20 MB dan ortiq).\n"
            "Telegram cheklovi sababli 20 MB gacha bo‘lgan <code>.docx</code> fayllarni yuboring."
        )
        return

    status_msg = await message.answer("⏳ Fayl qayta ishlanmoqda, biroz kuting...")

    try:
        async with _DOCX_SEMAPHORE:
            with tempfile.TemporaryDirectory(prefix="uzb_conv_") as tmp_dir:
                tmp_path = Path(tmp_dir)
                input_path = tmp_path / "input.docx"
                output_name = build_output_filename(file_name)
                output_path = tmp_path / "output.docx"

                await bot.download(document, destination=input_path)

                if not input_path.exists() or input_path.stat().st_size == 0:
                    await status_msg.edit_text("⚠️ Yuborilgan fayl bo‘sh ko‘rinadi. Boshqa fayl yuborib ko‘ring.")
                    return

                try:
                    await asyncio.to_thread(convert_docx, input_path, output_path)
                finally:
                    # Kirish fayli endi kerak emas — yuklashdan oldin disk/tmpfs dan darhol o‘chiramiz
                    input_path.unlink(missing_ok=True)

                try:
                    await bot.send_chat_action(chat_id=message.chat.id, action=ChatAction.UPLOAD_DOCUMENT)
                    result_file = FSInputFile(path=output_path, filename=output_name)
                    await message.answer_document(
                        document=result_file,
                        caption="✅ Tayyor! Matnlar yangi belgilarga (Ö, Ğ, Ş, Ç) o‘girildi.",
                    )
                finally:
                    # Chiquvchi faylni yuborib bo‘lishimiz bilan darhol o‘chiramiz
                    output_path.unlink(missing_ok=True)

        with suppress(Exception):
            await status_msg.delete()
    except (BadZipFile, PackageNotFoundError):
        logger.warning("Yaroqsiz yoki shikastlangan .docx fayl: %s", file_name)
        await status_msg.edit_text(
            "❌ Faylni ochib bo‘lmadi. Hujjat shikastlangan, parol bilan himoyalangan "
            "yoki haqiqiy <code>.docx</code> fayl emas."
        )
    except Exception:
        logger.exception(".docx faylni qayta ishlashda kutilmagan xato yuz berdi")
        await status_msg.edit_text(
            "❌ Faylni qayta ishlashda kutilmagan xato yuz berdi. "
            "Iltimos, faylni tekshirib qayta yuboring."
        )


@router.message(F.text)
async def handle_text(message: Message) -> None:
    """Oddiy matnli xabarni konvertatsiya qilib qaytaradi."""
    text = message.text
    if not text or not text.strip():
        await message.answer("⚠️ Bo‘sh matn yuborildi. Iltimos, matn kiriting.")
        return

    try:
        converted = convert_text(text)
        chunks = split_message(converted)
        for chunk in chunks:
            await message.answer(chunk, parse_mode=None)
    except Exception:
        logger.exception("Matnni konvertatsiya qilishda xato yuz berdi")
        await message.answer("❌ Matnni qayta ishlashda xato yuz berdi. Qaytadan urinib ko‘ring.")


@router.message()
async def handle_unsupported(message: Message) -> None:
    """Qo‘llab-quvvatlanmaydigan xabar turlari uchun javob beradi."""
    await message.answer(
        "ℹ️ Iltimos, o‘girish uchun oddiy matn yoki <code>.docx</code> (Word) fayl yuboring.\n"
        "Qo‘llanma: /help"
    )


def normalize_webhook_path(raw_path: str | None) -> str:
    """Webhook yo‘lini boshida '/' bo‘ladigan ko‘rinishga keltiradi."""
    path = (raw_path or "").strip()
    if not path:
        return DEFAULT_WEBHOOK_PATH
    return path if path.startswith("/") else f"/{path}"


def normalize_webhook_secret(raw_secret: str | None) -> str | None:
    """Telegram secret_token talablariga mos (A-Z, a-z, 0-9, _, -) token qaytaradi."""
    secret = (raw_secret or "").strip()
    if not secret:
        return None
    if WEBHOOK_SECRET_PATTERN.fullmatch(secret):
        return secret
    return hashlib.sha256(secret.encode("utf-8")).hexdigest()


def resolve_webhook_base_url() -> str | None:
    """WEBHOOK_BASE_URL yoki Render'ning RENDER_EXTERNAL_URL qiymatini qaytaradi."""
    raw = os.getenv("WEBHOOK_BASE_URL", "").strip() or os.getenv("RENDER_EXTERNAL_URL", "").strip()
    cleaned = raw.rstrip("/")
    return cleaned or None


def build_webhook_url(base_url: str, path: str) -> str:
    """To‘liq webhook URL manzilini yig‘adi."""
    return f"{base_url.rstrip('/')}{normalize_webhook_path(path)}"


async def health_handler(_request: web.Request) -> web.Response:
    """Render healthcheck va uptime monitoring uchun javob qaytaradi."""
    return web.json_response({"status": "ok"})


def create_webhook_app(
    bot: Bot,
    dp: Dispatcher,
    webhook_url: str,
    webhook_path: str,
    secret_token: str | None = None,
) -> web.Application:
    """Webhook va /health endpointlariga ega aiohttp ilovasini yaratadi."""
    app = web.Application()
    app.router.add_get("/", health_handler)
    app.router.add_get("/health", health_handler)

    async def on_startup(bot: Bot) -> None:
        logger.info("Webhook o‘rnatilmoqda: %s", webhook_url)
        await bot.set_webhook(
            url=webhook_url,
            secret_token=secret_token,
            allowed_updates=dp.resolve_used_update_types(),
        )

    # Render container uxlaganda webhook o‘chib ketmasligi uchun shutdown'da delete_webhook chaqirilmaydi.
    dp.startup.register(on_startup)

    request_handler = SimpleRequestHandler(
        dispatcher=dp,
        bot=bot,
        handle_in_background=True,
        secret_token=secret_token,
    )
    request_handler.register(app, path=normalize_webhook_path(webhook_path))
    setup_application(app, dp, bot=bot)
    return app


async def run_polling(bot: Bot, dp: Dispatcher) -> None:
    """Lokal ishga tushirish uchun long-polling rejimini yurgizadi."""
    logger.info("Bot polling rejimida ishga tushmoqda...")
    try:
        await bot.delete_webhook(drop_pending_updates=False)
        await dp.start_polling(bot)
    finally:
        await bot.session.close()


def main() -> None:
    """Botni muhit o‘zgaruvchilariga qarab webhook yoki polling rejimida ishga tushiradi."""
    load_dotenv()
    token = os.getenv("BOT_TOKEN", "").strip()
    if not token or token == "your_telegram_bot_token_here":
        raise RuntimeError(
            "BOT_TOKEN topilmadi! .env faylini yarating va unga haqiqiy BOT_TOKEN yozing "
            "(namuna: .env.example)."
        )

    bot = Bot(
        token=token,
        default=DefaultBotProperties(parse_mode=ParseMode.HTML),
    )
    dp = Dispatcher()
    dp.include_router(router)

    webhook_base_url = resolve_webhook_base_url()
    if webhook_base_url:
        webhook_path = normalize_webhook_path(os.getenv("WEBHOOK_PATH"))
        secret_token = normalize_webhook_secret(os.getenv("WEBHOOK_SECRET"))
        webhook_url = build_webhook_url(webhook_base_url, webhook_path)
        host = os.getenv("HOST", DEFAULT_HOST).strip() or DEFAULT_HOST
        port = int(os.getenv("PORT", str(DEFAULT_PORT)))

        app = create_webhook_app(
            bot=bot,
            dp=dp,
            webhook_url=webhook_url,
            webhook_path=webhook_path,
            secret_token=secret_token,
        )
        logger.info("Bot webhook rejimida %s:%s da ishga tushmoqda...", host, port)
        web.run_app(app, host=host, port=port)
        return

    asyncio.run(run_polling(bot, dp))


if __name__ == "__main__":
    main()
