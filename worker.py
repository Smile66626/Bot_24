import logging
from telegram.ext import (
    ApplicationBuilder,
    CommandHandler,
    MessageHandler,
    filters,
)
from telegram import Update, Document
from datetime import datetime
from openpyxl import load_workbook, Workbook
import os

logging.basicConfig(level=logging.INFO)

TOKEN = "7613979426:AAEyeSfvLlLmvsXzpFOoB8d0KFbE4K27wnc"

# локальные пути — работают на сервере
INPUT = "input.xlsx"
OUTPUT = "razdelenniy_spisok.xlsx"


async def start(update, context):
    await update.message.reply_text("Бот работает. Команда: /spisok")


async def spisok(update, context):
    await update.message.reply_text("Пришли .xlsx файл")


async def handle_file(update: Update, context):
    doc: Document = update.message.document

    if not doc.file_name.lower().endswith(".xlsx"):
        await update.message.reply_text("Нужен .xlsx файл")
        return

    tgfile = await doc.get_file()
    await tgfile.download_to_drive(INPUT)

    try:
        run_split(INPUT, OUTPUT)
    except Exception as e:
        await update.message.reply_text(f"Ошибка: {e}")
        return

    dt = datetime.now().strftime("%d.%m.%Y %H:%M")

    if not os.path.exists(OUTPUT):
        await update.message.reply_text("Файл не создан, ошибка обработки")
        return

    await update.message.reply_document(
        document=open(OUTPUT, "rb"),
        caption=f"Готово: {dt}"
    )


def run_split(input_file, output_file):
    wb = load_workbook(input_file)
    sheet = wb.active

    job_idx = 1
    salary_idx = sheet.max_column - 1
    second_last_idx = sheet.max_column - 2

    out_wb = Workbook()
    out_wb.remove(out_wb.active)

    sheets = {
        "Сантехники": [],
        "Вентиляционщики": [],
        "Сварщики": [],
        "Прочие": []
    }

    headers_rows = [tuple(sheet[row]) for row in range(1, 5)]

    def match_job(job_str, keywords):
        job_clean = str(job_str).strip().lower()
        return any(k in job_clean for k in keywords)

    def is_active(row):
        return not (row[salary_idx] in (None, "") and row[second_last_idx] in (None, ""))

    for row in sheet.iter_rows(min_row=5, values_only=True):
        if not is_active(row):
            continue
        job = row[job_idx]
        if match_job(job, ["санитарно", "подсобн"]):
            sheets["Сантехники"].append(row)
        elif match_job(job, ["вентиляци", "жестян"]):
            sheets["Вентиляционщики"].append(row)
        elif match_job(job, ["сварщик"]):
            sheets["Сварщики"].append(row)
        else:
            sheets["Прочие"].append(row)

    def sort_by_salary(rows):
        def salary_value(x):
            try:
                return float(str(x[salary_idx]).replace(",", "."))
            except:
                return 0
        return sorted(rows, key=salary_value, reverse=True)

    for name, rows in sheets.items():
        ws = out_wb.create_sheet(name)
        for row_cells in headers_rows:
            ws.append([cell.value for cell in row_cells])
        sorted_rows = sort_by_salary(rows)
        for idx, r in enumerate(sorted_rows, start=1):
            if name == "Прочие":
                ws.append(list(r))
            else:
                ws.append([idx] + list(r))

    stat_ws = out_wb.create_sheet("Статистика")
    stat_ws.append(["Должность", "Количество", "Средняя зарплата"])
    for name in ["Сантехники", "Вентиляционщики", "Сварщики"]:
        rows = sheets[name]
        count = len(rows)
        total_salary = sum(
            float(str(r[salary_idx]).replace(",", ".")) 
            for r in rows 
            if r[salary_idx] not in (None, "")
            and str(r[salary_idx]).replace(".", "", 1).isdigit()
        )
        avg_salary = round(total_salary / count, 2) if count > 0 else 0
        stat_ws.append([name, count, avg_salary])

    if os.path.exists(output_file):
        os.remove(output_file)
    out_wb.save(output_file)


def main():
    app = ApplicationBuilder().token(TOKEN).build()
    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("spisok", spisok))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_file))
    app.run_polling()


if __name__ == "__main__":
    main()
