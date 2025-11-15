import os
import re
import unicodedata
import tempfile
from pathlib import Path

from telegram import Update
from telegram.ext import Application, CommandHandler, MessageHandler, filters, ContextTypes

# Поддержка форматов
try:
    from docx import Document
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

try:
    from openpyxl import load_workbook
    HAS_XLSX = True
except ImportError:
    HAS_XLSX = False

# Все Unicode пробелы, кроме обычного (U+0020)
ALL_SPACES = [chr(i) for i in range(0x110000) if unicodedata.category(chr(i)) == 'Zs']
TO_REMOVE = [c for c in ALL_SPACES if c != '\u0020']
PATTERN = '[' + ''.join(re.escape(c) for c in TO_REMOVE) + ']'

def clean_text(text: str) -> str:
    """Replace all non-standard spaces with normal space (U+0020)."""
    return re.sub(PATTERN, ' ', text)

def process_docx(input_path: str, output_path: str) -> bool:
    doc = Document(input_path)
    changed = False
    for para in doc.paragraphs:
        if para.text:
            new_text = clean_text(para.text)
            if new_text != para.text:
                para.text = new_text
                changed = True
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    if para.text:
                        new_text = clean_text(para.text)
                        if new_text != para.text:
                            para.text = new_text
                            changed = True
    if changed:
        doc.save(output_path)
    return changed

def process_xlsx(input_path: str, output_path: str) -> bool:
    wb = load_workbook(input_path)
    changed = False
    for sheet in wb.worksheets:
        for row in sheet.iter_rows():
            for cell in row:
                if cell.value and isinstance(cell.value, str):
                    new_val = clean_text(cell.value)
                    if new_val != cell.value:
                        cell.value = new_val
                        changed = True
    if changed:
        wb.save(output_path)
    return changed

def process_text_file(input_path: str, output_path: str) -> bool:
    # Определяем кодировку
    with open(input_path, 'rb') as f:
        raw = f.read()
    for encoding in ('utf-8', 'utf-16', 'cp1251', 'latin1'):
        try:
            text = raw.decode(encoding)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode('utf-8', errors='replace')
        encoding = 'utf-8'

    cleaned = clean_text(text)
    if cleaned != text:
        with open(output_path, 'w', encoding=encoding) as f:
            f.write(cleaned)
        return True
    return False

# Telegram handlers
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Отправьте файл (txt, docx, xlsx, md, html, csv, json и др.).\n"
        "Бот удалит все специальные пробелы, оставив только обычные (U+0020)."
    )

async def handle_file(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    filename = doc.file_name or "file"
    ext = Path(filename).suffix.lower()

    supported = {'.txt', '.md', '.csv', '.json', '.xml', '.html', '.htm',
                 '.py', '.js', '.css', '.log', '.ini', '.yml', '.yaml'}
    if HAS_DOCX:
        supported.add('.docx')
    if HAS_XLSX:
        supported.add('.xlsx')

    if ext not in supported:
        await update.message.reply_text(
            f"Формат {ext} не поддерживается.\n"
            f"Поддерживаются: {', '.join(sorted(supported))}"
        )
        return

    await update.message.reply_text("Обрабатываю файл...")

    try:
        file = await context.bot.get_file(doc.file_id)
        with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
            input_path = tmp.name
        await file.download_to_drive(input_path)
        output_path = input_path.replace(ext, f"_cleaned{ext}")

        # Process based on extension
        if ext == '.docx' and HAS_DOCX:
            changed = process_docx(input_path, output_path)
        elif ext == '.xlsx' and HAS_XLSX:
            changed = process_xlsx(input_path, output_path)
        else:
            changed = process_text_file(input_path, output_path)

        if changed:
            await update.message.reply_document(
                document=output_path,
                caption="Файл очищен: все специальные пробелы заменены на обычные (U+0020)."
            )
        else:
            await update.message.reply_text("Файл не содержит специальных пробелов.")

    except Exception as e:
        await update.message.reply_text("Произошла ошибка при обработке файла.")
    finally:
        for path in (input_path, output_path):
            if os.path.exists(path):
                os.remove(path)

# Run bot
def main():
    token = "8568503260:AAFClPNQ6CHzm-Nl5L9FHSC8__Fe99hPgdU"
    if not token:
        raise ValueError("TELEGRAM_BOT_TOKEN не установлен")

    app = Application.builder().token(token).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    print("Бот запущен. Отправьте файл для очистки пробелов.")
    app.run_polling()

if __name__ == "__main__":
    main()