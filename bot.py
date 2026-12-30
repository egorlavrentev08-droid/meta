import io
import os
import logging
import zipfile
import tarfile
import hashlib

import exifread
from PIL import Image, ExifTags
from dotenv import load_dotenv
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    filters,
    ContextTypes,
)

# ---------- .env ----------
load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN")
if not BOT_TOKEN:
    raise SystemExit("❌ BOT_TOKEN не задан. Проверьте .env")

MAX_FILE_SIZE = int(os.getenv("MAX_FILE_SIZE", 20 * 1024 * 1024))
LOG_LEVEL = os.getenv("LOG_LEVEL", "INFO").upper()

_allowed = os.getenv("ALLOWED_USERS", "").strip()
ALLOWED_USERS: set[int] = (
    {int(x) for x in _allowed.split(",") if x.strip()} if _allowed else set()
)

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=getattr(logging, LOG_LEVEL, logging.INFO),
)
logger = logging.getLogger(__name__)

# ---------- Опциональные парсеры ----------
try:
    from pypdf import PdfReader
except ImportError:
    PdfReader = None

try:
    import docx
except ImportError:
    docx = None

try:
    import openpyxl
except ImportError:
    openpyxl = None

try:
    from mutagen import File as MutagenFile
except ImportError:
    MutagenFile = None

try:
    from hachoir.parser import createParser
    from hachoir.metadata import extractMetadata
except ImportError:
    createParser = None
    extractMetadata = None


# ---------- Утилиты ----------
def human_size(n: int) -> str:
    for u in ["Б", "КБ", "МБ", "ГБ", "ТБ"]:
        if n < 1024:
            return f"{n:.2f} {u}"
        n /= 1024
    return f"{n:.2f} ПБ"


def truncate(s, n: int = 150) -> str:
    s = str(s)
    return s if len(s) <= n else s[: n - 3] + "..."


def guess_kind(name: str, mime: str | None) -> str:
    ext = os.path.splitext(name)[1].lower()
    if mime:
        if mime.startswith("image/"):
            return "image"
        if mime.startswith("video/"):
            return "video"
        if mime.startswith("audio/"):
            return "audio"
        if mime == "application/pdf":
            return "pdf"
    if ext in {".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tiff", ".heic"}:
        return "image"
    if ext in {".mp4", ".mkv", ".mov", ".avi", ".webm", ".flv"}:
        return "video"
    if ext in {".mp3", ".flac", ".ogg", ".wav", ".m4a", ".aac", ".opus"}:
        return "audio"
    if ext == ".pdf":
        return "pdf"
    if ext == ".docx":
        return "docx"
    if ext in {".xlsx", ".xlsm"}:
        return "xlsx"
    if ext in {".zip", ".jar", ".apk", ".epub"}:
        return "zip"
    if ext in {".tar", ".gz", ".tgz", ".bz2", ".xz"}:
        return "tar"
    return "unknown"


def basic_info(name: str, raw: bytes, mime: str | None, lines: list[str]):
    lines.append("📊 <b>Основное</b>")
    lines.append(f"📁 Имя: {name}")
    if mime:
        lines.append(f"🧾 MIME: {mime}")
    lines.append(f"📦 Размер: {human_size(len(raw))}")
    lines.append(f"🔐 MD5: {hashlib.md5(raw).hexdigest()}")
    lines.append(f"🔐 SHA1: {hashlib.sha1(raw).hexdigest()}")
    lines.append(f"🔐 SHA256: {hashlib.sha256(raw).hexdigest()}")


# ---------- EXIF helpers ----------
def _clean(v) -> str | None:
    if v is None:
        return None
    s = str(v).strip().strip("\x00").strip()
    return s or None


def extract_device(exif) -> str | None:
    """Make + Model, без дублирования."""
    if not exif:
        return None
    make = _clean(exif.get(0x010F))
    model = _clean(exif.get(0x0110))
    if not make and not model:
        try:
            sub = exif.get_ifd(0x8769)
            make = make or _clean(sub.get(0x010F))
            model = model or _clean(sub.get(0x0110))
        except Exception:
            pass
    if not make and not model:
        return None
    if make and model:
        if model.lower().startswith(make.lower()):
            return model
        return f"{make} {model}"
    return model or make


def _format_exif_datetime(v) -> str | None:
    """
    EXIF-дата обычно вида '2024:06:15 14:23:11'.
    Возвращаем '2024-06-15 14:23:11' (ISO-подобно), если удалось,
    иначе строку как есть.
    """
    s = _clean(v)
    if not s:
        return None
    try:
        date_part, time_part = s.split(" ", 1)
        y, m, d = date_part.split(":")
        return f"{y}-{m}-{d} {time_part}"
    except Exception:
        return s


def extract_datetime(exif) -> str | None:
    """Дата и время съёмки: DateTimeOriginal → DateTimeDigitized → DateTime."""
    if not exif:
        return None

    # 0x9003 DateTimeOriginal (в ExifIFD), 0x9004 DateTimeDigitized,
    # 0x0132 DateTime (в IFD0)
    candidates = []

    try:
        sub = exif.get_ifd(0x8769)
        candidates.append(sub.get(0x9003))  # DateTimeOriginal
        candidates.append(sub.get(0x9004))  # DateTimeDigitized
    except Exception:
        pass

    candidates.append(exif.get(0x9003))
    candidates.append(exif.get(0x9004))
    candidates.append(exif.get(0x0132))  # DateTime

    for c in candidates:
        dt = _format_exif_datetime(c)
        if dt:
            return dt
    return None


def extract_lens(exif) -> str | None:
    if not exif:
        return None
    try:
        sub = exif.get_ifd(0x8769)
        lens = _clean(sub.get(0xA434))  # LensModel
        if lens:
            return lens
    except Exception:
        pass
    return _clean(exif.get(0xA434))


def extract_image_source(exif) -> dict:
    return {
        "device": extract_device(exif),
        "datetime": extract_datetime(exif),
        "lens": extract_lens(exif),
    }


# ---------- Парсеры ----------
def parse_image(raw: bytes, lines: list[str]):
    try:
        img = Image.open(io.BytesIO(raw))
        lines.append("")
        lines.append("🖼 <b>Изображение (Pillow)</b>")
        lines.append(f"Формат: {img.format}")
        lines.append(f"Размер: {img.width} × {img.height}")
        lines.append(f"Режим: {img.mode}")
        lines.append(f"Кадров: {getattr(img, 'n_frames', 1)}")

        exif = img.getexif()

        # 📱 Устройство
        src = extract_image_source(exif)
        if src["device"]:
            lines.append("")
            lines.append("📱 <b>Устройство</b>")
            lines.append(f"Модель: {src['device']}")
            if src["lens"]:
                lines.append(f"Объектив: {src['lens']}")

        # 📅 Дата съёмки
        if src["datetime"]:
            lines.append("")
            lines.append("📅 <b>Дата съёмки</b>")
            lines.append(f"Время: {src['datetime']}")

        # 🔍 Полный EXIF
        if exif:
            lines.append("")
            lines.append("🔍 <b>EXIF (Pillow)</b>")
            for tag_id, value in exif.items():
                tag = ExifTags.TAGS.get(tag_id, tag_id)
                lines.append(f"• {tag}: {truncate(value)}")
            try:
                sub = exif.get_ifd(0x8769)
                if sub:
                    lines.append("")
                    lines.append("🔍 <b>EXIF IFD</b>")
                    for tag_id, value in sub.items():
                        tag = ExifTags.TAGS.get(tag_id, tag_id)
                        lines.append(f"• {tag}: {truncate(value)}")
            except Exception:
                pass
    except Exception as e:
        lines.append(f"⚠️ Pillow: {e}")

    try:
        tags = exifread.process_file(io.BytesIO(raw), details=False)
        if tags:
            lines.append("")
            lines.append("🔍 <b>EXIF (exifread)</b>")
            for k, v in tags.items():
                if "Thumbnail" in k:
                    continue
                lines.append(f"• {k}: {truncate(v)}")
    except Exception as e:
        lines.append(f"⚠️ exifread: {e}")


def parse_pdf(raw: bytes, lines: list[str]):
    if not PdfReader:
        lines.append("⚠️ pypdf не установлен")
        return
    try:
        reader = PdfReader(io.BytesIO(raw))
        meta = reader.metadata or {}
        lines.append("")
        lines.append("📄 <b>PDF</b>")
        lines.append(f"Страниц: {len(reader.pages)}")
        for k, v in meta.items():
            lines.append(f"• {k}: {truncate(v)}")
        if reader.pages:
            try:
                mb = reader.pages[0].mediabox
                lines.append(
                    f"Первая страница: {float(mb.width):.0f} × {float(mb.height):.0f} pt"
                )
            except Exception:
                pass
    except Exception as e:
        lines.append(f"⚠️ PDF: {e}")


def parse_docx(raw: bytes, lines: list[str]):
    if not docx:
        lines.append("⚠️ python-docx не установлен")
        return
    try:
        d = docx.Document(io.BytesIO(raw))
        cp = d.core_properties
        lines.append("")
        lines.append("📝 <b>DOCX</b>")
        lines.append(f"Параграфов: {len(d.paragraphs)}")
        lines.append(f"Таблиц: {len(d.tables)}")
        for attr in [
            "author", "category", "comments", "content_status",
            "created", "identifier", "keywords", "language",
            "last_modified_by", "last_printed", "modified",
            "revision", "subject", "title", "version",
        ]:
            val = getattr(cp, attr, None)
            if val:
                lines.append(f"• {attr}: {truncate(val)}")
    except Exception as e:
        lines.append(f"⚠️ DOCX: {e}")


def parse_xlsx(raw: bytes, lines: list[str]):
    if not openpyxl:
        lines.append("⚠️ openpyxl не установлен")
        return
    try:
        wb = openpyxl.load_workbook(io.BytesIO(raw), read_only=True)
        p = wb.properties
        lines.append("")
        lines.append("📊 <b>XLSX</b>")
        lines.append(
            f"Листов: {len(wb.sheetnames)} ({', '.join(wb.sheetnames[:10])})"
        )
        for attr in [
            "creator", "title", "subject", "description", "keywords",
            "category", "created", "modified", "lastModifiedBy",
        ]:
            val = getattr(p, attr, None)
            if val:
                lines.append(f"• {attr}: {truncate(val)}")
        wb.close()
    except Exception as e:
        lines.append(f"⚠️ XLSX: {e}")


def parse_media(raw: bytes, name: str, lines: list[str]):
    if MutagenFile:
        try:
            f = MutagenFile(io.BytesIO(raw), filename=name)
            if f is not None:
                lines.append("")
                lines.append(f"🎵 <b>Аудио (mutagen — {type(f).__name__})</b>")
                if f.info:
                    for attr in [
                        "length", "bitrate", "sample_rate",
                        "channels", "bits_per_sample",
                    ]:
                        v = getattr(f.info, attr, None)
                        if v is not None:
                            lines.append(f"• {attr}: {v}")
                if f.tags:
                    for k, v in list(f.tags.items())[:40]:
                        lines.append(f"• {k}: {truncate(v)}")
        except Exception:
            pass

    if createParser and extractMetadata:
        try:
            parser = createParser(io.BytesIO(raw), name)
            if parser:
                meta = extractMetadata(parser)
                if meta:
                    lines.append("")
                    lines.append("🎬 <b>Медиа (hachoir)</b>")
                    for k, v in sorted(meta.exportDictionary().items()):
                        if k == "Metadata":
                            for mk, mv in v.items():
                                lines.append(f"• {mk}: {truncate(mv)}")
                        else:
                            lines.append(f"• {k}: {truncate(v)}")
        except Exception as e:
            lines.append(f"⚠️ hachoir: {e}")


def parse_archive(raw: bytes, lines: list[str]):
    try:
        if zipfile.is_zipfile(io.BytesIO(raw)):
            with zipfile.ZipFile(io.BytesIO(raw)) as z:
                infos = z.infolist()
                lines.append("")
                lines.append("🗜 <b>ZIP-архив</b>")
                lines.append(f"Файлов: {len(infos)}")
                total = sum(i.file_size for i in infos)
                lines.append(f"Распакованный размер: {human_size(total)}")
                for i in infos[:30]:
                    lines.append(
                        f"• {truncate(i.filename, 60)} — {human_size(i.file_size)}"
                    )
                if len(infos) > 30:
                    lines.append(f"… ещё {len(infos) - 30}")
            return
        try:
            with tarfile.open(fileobj=io.BytesIO(raw)) as t:
                members = t.getmembers()
                lines.append("")
                lines.append("🗜 <b>TAR-архив</b>")
                lines.append(f"Файлов: {len(members)}")
                for m in members[:30]:
                    lines.append(f"• {truncate(m.name, 60)} — {human_size(m.size)}")
                if len(members) > 30:
                    lines.append(f"… ещё {len(members) - 30}")
        except tarfile.TarError:
            lines.append("⚠️ Не удалось открыть как ZIP/TAR")
    except Exception as e:
        lines.append(f"⚠️ Архив: {e}")


def parse_generic_hachoir(raw: bytes, name: str, lines: list[str]):
    if not createParser or not extractMetadata:
        return
    try:
        parser = createParser(io.BytesIO(raw), name)
        if not parser:
            return
        meta = extractMetadata(parser)
        if not meta:
            return
        lines.append("")
        lines.append(f"🔎 <b>hachoir ({parser.__class__.__name__})</b>")
        for k, v in sorted(meta.exportDictionary().items()):
            if k == "Metadata":
                for mk, mv in v.items():
                    lines.append(f"• {mk}: {truncate(mv)}")
            else:
                lines.append(f"• {k}: {truncate(v)}")
    except Exception:
        pass


# ---------- Хендлеры ----------
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Привет! Пришли <b>любой файл</b> — извлеку метаданные:\n\n"
        "🖼 Фото: модель устройства, дата съёмки, объектив, EXIF\n"
        "📄 PDF, 📝 DOCX, 📊 XLSX\n"
        "🎵 Аудио, 🎬 Видео\n"
        "🗜 Архивы (ZIP, TAR)\n"
        "❓ Прочее — через hachoir\n\n"
        "Плюс: MIME, размер, MD5/SHA1/SHA256.\n\n"
        f"⚠️ Лимит скачивания: {human_size(MAX_FILE_SIZE)}.",
        parse_mode="HTML",
    )


async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.message
    user = update.effective_user

    if ALLOWED_USERS and (not user or user.id not in ALLOWED_USERS):
        await msg.reply_text("🚫 Доступ запрещён.")
        return

    doc = msg.document

    if msg.photo and not doc:
        tg_file = await msg.photo[-1].get_file()
        name = "photo.jpg"
        mime = "image/jpeg"
    elif doc:
        if doc.file_size and doc.file_size > MAX_FILE_SIZE:
            await msg.reply_text(
                f"❌ Файл {human_size(doc.file_size)} — больше лимита "
                f"{human_size(MAX_FILE_SIZE)}."
            )
            return
        tg_file = await doc.get_file()
        name = doc.file_name or "file.bin"
        mime = doc.mime_type
    else:
        await msg.reply_text("❌ Пришли файл или фото.")
        return

    try:
        raw = bytes(await tg_file.download_as_bytearray())
    except Exception as e:
        logger.exception("download failed")
        await msg.reply_text(f"❌ Не удалось скачать файл: {e}")
        return

    kind = guess_kind(name, mime)
    logger.info(
        "user=%s file=%s kind=%s size=%s",
        user.id if user else "?", name, kind, len(raw)
    )

    lines: list[str] = []
    basic_info(name, raw, mime, lines)

    if kind == "image":
        parse_image(raw, lines)
    elif kind == "pdf":
        parse_pdf(raw, lines)
    elif kind == "docx":
        parse_docx(raw, lines)
    elif kind == "xlsx":
        parse_xlsx(raw, lines)
    elif kind in {"audio", "video"}:
        parse_media(raw, name, lines)
    elif kind in {"zip", "tar"}:
        parse_archive(raw, lines)

    if kind in {"unknown", "video", "audio"}:
        parse_generic_hachoir(raw, name, lines)

    text = "\n".join(lines)

    if len(text) <= 4000:
        await msg.reply_text(text, parse_mode="HTML")
    else:
        await msg.reply_text(
            f"📄 Метаданных много ({len(text)} символов) — отправляю файлом.\n"
            f"Тип: {kind}, размер: {human_size(len(raw))}"
        )
        buf = io.BytesIO(text.encode("utf-8"))
        buf.name = f"metadata_{os.path.splitext(name)[0]}.txt"
        await msg.reply_document(document=buf, caption="Полные метаданные")


def main():
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.PHOTO, handle_file))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    logger.info("Бот запущен. Лимит файла: %s", human_size(MAX_FILE_SIZE))
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
