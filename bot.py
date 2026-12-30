import io
import logging
import exifread
from PIL import Image, ExifTags
from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

# Замените на свой токен от @BotFather
BOT_TOKEN = "ВАШ_ТОКЕН_ЗДЕСЬ"

logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)


def human_readable_size(size_bytes: int) -> str:
    for unit in ["Б", "КБ", "МБ", "ГБ"]:
        if size_bytes < 1024:
            return f"{size_bytes:.2f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.2f} ТБ"


async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "👋 Привет! Отправь мне фото (как файл или как картинку), "
        "и я пришлю его метаданные.\n\n"
        "Лучше отправляй **как файл** — так сохраняется полный EXIF."
    )


async def handle_photo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.message

    # Скачиваем файл: либо document (файл), либо photo (сжатая картинка)
    if msg.document:
        tg_file = await msg.document.get_file()
        file_size = msg.document.file_size
        original_name = msg.document.file_name
    elif msg.photo:
        tg_file = await msg.photo[-1].get_file()
        file_size = msg.photo[-1].file_size
        original_name = "photo.jpg"
    else:
        await msg.reply_text("❌ Это не фото.")
        return

    data = await tg_file.download_as_bytearray()
    raw = bytes(data)

    lines = []
    lines.append("📊 <b>Основная информация</b>")
    lines.append(f"📁 Имя: {original_name}")
    lines.append(f"📦 Размер: {human_readable_size(len(raw))}")

    # --- Pillow: размеры, формат, EXIF ---
    try:
        img = Image.open(io.BytesIO(raw))
        lines.append(f"🖼 Формат: {img.format}")
        lines.append(f"📐 Разрешение: {img.width} × {img.height}")
        lines.append(f"🎨 Режим: {img.mode}")
        lines.append(f"🧩 Кол-во кадров: {getattr(img, 'n_frames', 1)}")

        exif = img.getexif()
        if exif:
            lines.append("")
            lines.append("🔍 <b>EXIF (Pillow)</b>")
            for tag_id, value in exif.items():
                tag = ExifTags.TAGS.get(tag_id, tag_id)
                # Обрезаем слишком длинные значения
                sval = str(value)
                if len(sval) > 120:
                    sval = sval[:117] + "..."
                lines.append(f"• {tag}: {sval}")

        # Вложенные IFD (дата съёмки и т.п.)
        try:
            exif_ifd = exif.get_ifd(0x8769)
            if exif_ifd:
                lines.append("")
                lines.append("🔍 <b>EXIF (ExifIFD)</b>")
                for tag_id, value in exif_ifd.items():
                    tag = ExifTags.TAGS.get(tag_id, tag_id)
                    sval = str(value)
                    if len(sval) > 120:
                        sval = sval[:117] + "..."
                    lines.append(f"• {tag}: {sval}")
        except Exception:
            pass
    except Exception as e:
        lines.append(f"⚠️ Pillow не смог разобрать: {e}")

    # --- exifread: дополнительно читаем EXIF ---
    try:
        tags = exifread.process_file(io.BytesIO(raw), details=False)
        if tags:
            lines.append("")
            lines.append("🔍 <b>EXIF (exifread)</b>")
            for tag, value in tags.items():
                if tag.startswith("JPEGThumbnail") or tag.startswith("TIFFThumbnail"):
                    continue
                sval = str(value)
                if len(sval) > 120:
                    sval = sval[:117] + "..."
                lines.append(f"• {tag}: {sval}")
    except Exception as e:
        lines.append(f"⚠️ exifread не смог разобрать: {e}")

    if not any("EXIF" in l for l in lines):
        lines.append("")
        lines.append("ℹ️ EXIF-метаданные не найдены (фото могло быть сжато Telegram или очищено).")

    text = "\n".join(lines)

    # Telegram ограничивает сообщение 4096 символами
    if len(text) > 4000:
        text = text[:4000] + "\n\n… (обрезано)"

    await msg.reply_text(text, parse_mode="HTML")

    # Отдельно — если файл слишком большой для текста, шлём как .txt
    if len("\n".join(lines)) > 4000:
        buf = io.BytesIO("\n".join(lines).encode("utf-8"))
        buf.name = "metadata.txt"
        await msg.reply_document(document=buf, caption="Полные метаданные")


async def handle_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if doc and doc.mime_type and doc.mime_type.startswith("image/"):
        await handle_photo(update, context)
    else:
        await update.message.reply_text("❌ Пришли изображение.")


def main():
    app = Application.builder().token(BOT_TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.PHOTO, handle_photo))
    app.add_handler(MessageHandler(filters.Document.IMAGE, handle_document))
    print("Бот запущен...")
    app.run_polling()


if __name__ == "__main__":
    main()
