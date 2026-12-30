import io
import os
import logging
import zipfile
import tarfile
import hashlib
import json
import urllib.request
import urllib.parse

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


# ---------- Разбивка длинного текста на сообщения ----------
def split_message(text: str, limit: int = 3900) -> list[str]:
    """
    Режет текст на куски <= limit символов.
    Старается резать по переводам строк, чтобы не рвать блоки.
    """
    if len(text) <= limit:
        return [text]

    chunks: list[str] = []
    current_lines: list[str] = []
    current_len = 0

    for line in text.split("\n"):
        # Строка сама длиннее лимита — режем принудительно
        if len(line) > limit:
            if current_lines:
                chunks.append("\n".join(current_lines))
                current_lines, current_len = [], 0
            for i in range(0, len(line), limit):
                chunks.append(line[i:i + limit])
            continue

        add_len = len(line) + (1 if current_lines else 0)
        if current_len + add_len > limit:
            chunks.append("\n".join(current_lines))
            current_lines, current_len = [line], len(line)
        else:
            current_lines.append(line)
            current_len += add_len

    if current_lines:
        chunks.append("\n".join(current_lines))
    return chunks


async def send_long_text(msg, text: str):
    """Отправляет текст одним или несколькими сообщениями (всегда текстом)."""
    parts = split_message(text, limit=3900)
    total = len(parts)
    for idx, part in enumerate(parts, 1):
        if total > 1:
            header = f"<i>Часть {idx}/{total}</i>\n\n"
        else:
            header = ""
        await msg.reply_text(header + part, parse_mode="HTML")


# ---------- EXIF helpers ----------
def _clean(v) -> str | None:
    if v is None:
        return None
    s = str(v).strip().strip("\x00").strip()
    return s or None


def _fmt_fraction(v) -> float | None:
    try:
        s = str(v).strip()
        if "/" in s:
            a, b = s.split("/", 1)
            return float(a) / float(b)
        return float(s)
    except Exception:
        return None


def extract_device(exif) -> str | None:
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


def extract_lens(exif) -> str | None:
    if not exif:
        return None
    try:
        sub = exif.get_ifd(0x8769)
        lens = _clean(sub.get(0xA434))
        if lens:
            return lens
    except Exception:
        pass
    return _clean(exif.get(0xA434))


def _format_exif_datetime(v) -> str | None:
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
    if not exif:
        return None
    try:
        sub = exif.get_ifd(0x8769)
    except Exception:
        sub = {}

    dt = ms = tz = None
    for tag, mtag, ttag in [
        (0x9003, 0x9291, 0x9011),
        (0x9004, 0x9292, 0x9012),
        (0x0132, 0x9290, 0x9010),
    ]:
        raw_val = sub.get(tag) or exif.get(tag)
        if raw_val:
            dt = _format_exif_datetime(raw_val)
            ms = _clean(sub.get(mtag) or exif.get(mtag))
            tz = _clean(sub.get(ttag) or exif.get(ttag))
            if dt:
                break

    if not dt:
        return None
    if ms:
        dt += f".{ms.ljust(3, '0')[:3]}"
    if tz:
        dt += f" ({tz})"
    return dt


def extract_image_source(exif) -> dict:
    return {
        "device": extract_device(exif),
        "datetime": extract_datetime(exif),
        "lens": extract_lens(exif),
    }


# ---------- Человекочитаемые форматы ----------
def _fmt_exposure(v) -> str | None:
    f = _fmt_fraction(v)
    if f is None or f <= 0:
        return None
    if f >= 1:
        return f"{f:.1f} с"
    return f"1/{round(1 / f)} с"


def _fmt_fnumber(v) -> str | None:
    f = _fmt_fraction(v)
    return f"f/{f:.1f}" if f else None


def _fmt_focal(v) -> str | None:
    f = _fmt_fraction(v)
    return f"{f:.2f} мм" if f else None


def _fmt_iso(v) -> str | None:
    try:
        return str(int(float(v)))
    except Exception:
        return _clean(v)


def _fmt_flash(v) -> str | None:
    try:
        n = int(v)
    except Exception:
        return _clean(v)
    if n == 0:
        return "не сработала"
    if n == 16:
        return "не сработала (принудительно)"
    if n & 1:
        return "сработала"
    return f"код {n}"


def _fmt_wb(v) -> str | None:
    try:
        n = int(v)
    except Exception:
        return _clean(v)
    return {0: "авто", 1: "ручной"}.get(n, str(n))


def _fmt_exposure_prog(v) -> str | None:
    try:
        n = int(v)
    except Exception:
        return _clean(v)
    return {
        0: "не задано", 1: "ручной", 2: "программный",
        3: "диафрагма", 4: "выдержка", 5: "творческий",
        6: "спортивный", 7: "портрет", 8: "пейзаж",
    }.get(n, str(n))


def _fmt_metering(v) -> str | None:
    try:
        n = int(v)
    except Exception:
        return _clean(v)
    return {
        0: "неизвестно", 1: "средневзвешенный", 2: "центр", 3: "точечный",
        4: "мультиточечный", 5: "матричный", 6: "частичный",
    }.get(n, str(n))


def _fmt_orientation(v) -> str | None:
    try:
        n = int(v)
    except Exception:
        return _clean(v)
    return {
        0: "не задано", 1: "нормально", 2: "отражено по горизонтали",
        3: "поворот 180°", 4: "отражено по вертикали",
        5: "поворот 90° + отражение", 6: "поворот 90°",
        7: "поворот 270° + отражение", 8: "поворот 270°",
    }.get(n, str(n))


# ---------- Геолокация ----------
def _to_float_deg(coord) -> float | None:
    try:
        if hasattr(coord, "__len__"):
            d = float(coord[0])
            m = float(coord[1])
            s = float(coord[2]) if len(coord) > 2 else 0.0
            return d + m / 60.0 + s / 3600.0
        return float(coord)
    except Exception:
        return None


def _ref_letter(ref) -> str:
    s = _clean(ref) or ""
    return s.upper()[:1] if s else ""


def extract_gps(exif) -> dict | None:
    if not exif:
        return None
    try:
        gps = exif.get_ifd(0x8825)
    except Exception:
        gps = None
    if not gps:
        return None

    lat = _to_float_deg(gps.get(2))
    lon = _to_float_deg(gps.get(4))
    lat_ref = _ref_letter(gps.get(1))
    lon_ref = _ref_letter(gps.get(3))
    if lat is None or lon is None:
        return None

    if lat_ref == "S":
        lat = -lat
    if lon_ref == "W":
        lon = -lon

    alt = _fmt_fraction(gps.get(6))
    try:
        alt_ref = int(gps.get(5))
    except Exception:
        alt_ref = 0
    if alt is not None and alt_ref == 1:
        alt = -alt

    return {
        "lat": lat,
        "lon": lon,
        "alt": alt,
        "lat_ref": lat_ref,
        "lon_ref": lon_ref,
        "dms_lat": gps.get(2),
        "dms_lon": gps.get(4),
        "ts": _clean(gps.get(29)) or _clean(gps.get(7)),
        "direction": _fmt_fraction(gps.get(17)),
    }


def reverse_geocode(lat: float, lon: float) -> str | None:
    try:
        url = (
            "https://nominatim.openstreetmap.org/reverse?"
            + urllib.parse.urlencode(
                {
                    "format": "jsonv2",
                    "lat": f"{lat:.6f}",
                    "lon": f"{lon:.6f}",
                    "accept-language": "ru",
                    "zoom": 16,
                }
            )
        )
        req = urllib.request.Request(
            url, headers={"User-Agent": "tg-metadata-bot/1.0"}
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            data = json.loads(resp.read().decode("utf-8", "ignore"))
        return _clean(data.get("display_name"))
    except Exception:
        return None


def format_gps(gps: dict, with_address: bool = True) -> list[str]:
    out: list[str] = []
    lat, lon = gps["lat"], gps["lon"]

    out.append(f"Широта: {lat:.6f}°")
    out.append(f"Долгота: {lon:.6f}°")

    def _dms(triple) -> str | None:
        try:
            d, m, s = float(triple[0]), float(triple[1]), float(triple[2])
            return f"{int(d)}°{int(m)}′{s:.1f}″"
        except Exception:
            return None

    dms_lat = _dms(gps.get("dms_lat"))
    dms_lon = _dms(gps.get("dms_lon"))
    if dms_lat and dms_lon:
        out.append(f"DMS: {dms_lat} {gps['lat_ref']}, {dms_lon} {gps['lon_ref']}")

    if gps.get("alt") is not None:
        out.append(f"Высота: {gps['alt']:.1f} м")
    if gps.get("direction") is not None:
        out.append(f"Направление: {gps['direction']:.1f}°")
    if gps.get("ts"):
        out.append(f"GPS-дата: {gps['ts']}")

    out.append(f"🗺 Google Maps: https://www.google.com/maps?q={lat:.6f},{lon:.6f}")
    out.append(f"🗺 Яндекс.Карты: https://yandex.ru/maps/?pt={lon:.6f},{lat:.6f}&z=16")
    out.append(
        f"🗺 OpenStreetMap: https://www.openstreetmap.org/?mlat={lat:.6f}&mlon={lon:.6f}#map=16/{lat:.6f}/{lon:.6f}"
    )

    if with_address:
        addr = reverse_geocode(lat, lon)
        if addr:
            out.append(f"🏠 Адрес (≈): {truncate(addr, 300)}")
    return out


# ---------- Парсеры ----------
def parse_image(raw: bytes, lines: list[str], with_address: bool = True):
    try:
        img = Image.open(io.BytesIO(raw))
        lines.append("")
        lines.append("🖼 <b>Изображение (Pillow)</b>")
        lines.append(f"Формат: {img.format}")
        lines.append(f"Размер: {img.width} × {img.height}")
        lines.append(f"Режим: {img.mode}")
        lines.append(f"Кадров: {getattr(img, 'n_frames', 1)}")

        exif = img.getexif()
        src = extract_image_source(exif)

        if src["device"]:
            lines.append("")
            lines.append("📱 <b>Устройство</b>")
            lines.append(f"Модель: {src['device']}")
            if src["lens"]:
                lines.append(f"Объектив: {src['lens']}")

        if src["datetime"]:
            lines.append("")
            lines.append("📅 <b>Дата съёмки</b>")
            lines.append(f"Время: {src['datetime']}")

        if exif:
            try:
                sub = exif.get_ifd(0x8769)
            except Exception:
                sub = {}

            def g(tag_id):
                return sub.get(tag_id) or exif.get(tag_id)

            params = []
            exposure = _fmt_exposure(g(0x829A))
            fnumber = _fmt_fnumber(g(0x829D))
            iso = _fmt_iso(g(0x8827))
            focal = _fmt_focal(g(0x920A))
            focal35 = g(0xA405)
            flash = _fmt_flash(g(0x9209))
            wb = _fmt_wb(g(0xA403))
            prog = _fmt_exposure_prog(g(0x8822))
            metering = _fmt_metering(g(0x9207))
            orientation = _fmt_orientation(exif.get(0x0112))

            if exposure:  params.append(f"Выдержка: {exposure}")
            if fnumber:   params.append(f"Диафрагма: {fnumber}")
            if iso:       params.append(f"ISO: {iso}")
            if focal and focal35:
                params.append(f"Фокусное: {focal} ({focal35} мм в 35-мм экв.)")
            elif focal:
                params.append(f"Фокусное: {focal}")
            if flash:     params.append(f"Вспышка: {flash}")
            if wb:        params.append(f"Баланс белого: {wb}")
            if prog:      params.append(f"Программа: {prog}")
            if metering:  params.append(f"Замер: {metering}")
            if orientation: params.append(f"Ориентация: {orientation}")

            if params:
                lines.append("")
                lines.append("📸 <b>Параметры съёмки</b>")
                lines.extend(f"• {p}" for p in params)

        gps = extract_gps(exif)
        if gps:
            lines.append("")
            lines.append("📍 <b>Геолокация</b>")
            for line in format_gps(gps, with_address=with_address):
                lines.append(line)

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
        else:
            lines.append("")
            lines.append("ℹ️ EXIF-метаданные отсутствуют (фото пересжато или отправлено как картинка).")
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
        lines.append(f"Листов: {len(wb.sheetnames)} ({', '.join(wb.sheetnames[:10])})")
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
        "🖼 Фото: модель, дата съёмки, параметры (ISO/выдержка/диафрагма), "
        "<b>геолокация с картой и адресом</b>\n"
        "📄 PDF, 📝 DOCX, 📊 XLSX\n"
        "🎵 Аудио, 🎬 Видео\n"
        "🗜 Архивы (ZIP, TAR)\n"
        "❓ Прочее — через hachoir\n\n"
        "Плюс: MIME, размер, MD5/SHA1/SHA256.\n\n"
        f"⚠️ Лимит скачивания: {human_size(MAX_FILE_SIZE)}.\n"
        "💡 EXIF сохраняется только при отправке <b>файлом</b> (📎).",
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
        parse_image(raw, lines, with_address=True)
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

    # ВСЕГДА текстом — при необходимости несколькими сообщениями
    await send_long_text(msg, "\n".join(lines))


def main():
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.PHOTO, handle_file))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    logger.info("Бот запущен. Лимит файла: %s", human_size(MAX_FILE_SIZE))
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()
