#!/usr/bin/env python
# coding: utf-8

import os
import re
from datetime import datetime
from dotenv import load_dotenv
from docx import Document
import pandas as pd
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters,
)
from openpyxl import load_workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo

# .env dan tokenni olish
load_dotenv()
TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")


# Har bir foydalanuvchi uchun alohida fayl nomi
def get_data_file(chat_id):
    return f"data_{chat_id}.docx"


# Excel faylga format va formulalar qo‘shish
def add_formulas_to_excel(filename):
    wb = load_workbook(filename)
    ws = wb.active

    # Format
    default_font = Font(name="Arial", size=14, bold=True)
    center = Alignment(horizontal="center", vertical="center")
    thin = Side(border_style="thin", color="000000")

    # Kataklarga format qo‘yish
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.font = default_font
            cell.alignment = center
            cell.border = Border(top=thin, left=thin, right=thin, bottom=thin)
        ws.row_dimensions[row[0].row].height = 25

    last_row = ws.max_row

    # 1. 1,1 KG ustuni
    ws["I1"] = "1,1 KG"
    for r in range(2, last_row + 1):
        ws[f"I{r}"] = f"=H{r}*1.1"

    # 2. KARGO ustuni (1,1 KG * kurs*7)
    ws["L1"] = "1$ kurs"
    ws["L2"] = 12500  # default qiymat
    ws["M1"] = "kurs*7"
    ws["M2"] = "=L2*7"
    for r in range(2, last_row + 1):
        ws[f"J{r}"] = f"=I{r}*$M$2"

    # 3. KARGO sotilishi (yig‘indi)
    ws["K1"] = "KARGO sotilishi"
    ws["K2"] = f"=SUM(J2:J{last_row})"
    ws["K2"].font = Font(name="Arial", size=14, bold=True, color="FF0000")

    # 4. Kargoni sotib olish (3-qator)
    ws["K3"] = "Kargoni sotib olish"

    # 5. "Foyda" yozuvi
    ws["K5"] = "Foyda"

    # 6. Formula (K2 - K4), gold rang
    ws["K6"] = "=K2-K4"
    ws["K6"].font = Font(name="Arial", size=14, bold=True, color="000000")
    ws["K6"].fill = PatternFill("solid", fgColor="FFD700")
    ws["K6"].alignment = center

    # Jadval dizayn (stil tablitsa 4)
    table_ref = f"A1:L{last_row}"
    tab = Table(displayName="Table1", ref=table_ref)
    style = TableStyleInfo(name="TableStyleMedium4", showRowStripes=True)
    tab.tableStyleInfo = style
    ws.add_table(tab)

    # Ustun kengliklari
    col_widths = {
        "A": 32,  # ismi
        "B": 21,  # GROUP ID
        "C": 21,  # ORDER ID
        "D": 21,  # SUMMA
        "E": 32,  # SANA
        "F": 32,  # MOBILE
        "G": 32,  # IZOX
        "K": 32,  # KARGO sotilishi
    }
    for col in ws.columns:
        col_letter = col[0].column_letter
        ws.column_dimensions[col_letter].width = col_widths.get(col_letter, 16)

    wb.save(filename)


# /start komandasi
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Assalomu alaykum! 🛠\n"
        "1️⃣ Word (.docx) faylingizni yuboring.\n"
        "2️⃣ ORDER ID lar ro'yxatini yuboring.\n"
        "Bot Excel faylni formulalar bilan qaytaradi.\n\n"
        "🔄 Yangi fayl yuborish uchun /startover buyrug'idan foydalaning."
    )


# /startover komandasi
async def start_over(update: Update, context: ContextTypes.DEFAULT_TYPE):
    data_file = get_data_file(update.message.chat_id)
    if os.path.exists(data_file):
        os.remove(data_file)
        await update.message.reply_text("✅ Oldingi fayl o‘chirildi! Yangi Word fayl yuboring.")
    else:
        await update.message.reply_text("Hozircha fayl mavjud emas. Yangi fayl yuboring.")


# Word fayl qabul qilish
async def handle_doc(update: Update, context: ContextTypes.DEFAULT_TYPE):
    doc = update.message.document
    if not doc.file_name.lower().endswith(".docx"):
        await update.message.reply_text("❌ Faqat .docx format yuboring.")
        return

    data_file = get_data_file(update.message.chat_id)
    file = await doc.get_file()
    await file.download_to_drive(custom_path=data_file)

    await update.message.reply_text("✅ Fayl qabul qilindi! Endi ORDER ID larni yuboring.")


# ORDER ID larni qabul qilish
async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    data_file = get_data_file(update.message.chat_id)
    if not os.path.exists(data_file):
        await update.message.reply_text("❌ Avval .docx fayl yuboring.")
        return

    text = update.message.text.strip()
    ids = re.split(r"[,\s]+", text)
    ids = [i.strip().upper() for i in ids if i.strip()]

    if not ids:
        await update.message.reply_text("❌ ORDER ID larni vergul yoki yangi qatorda yozing.")
        return

    doc = Document(data_file)
    records = []

    for table in doc.tables:
        for row_idx, row in enumerate(table.rows):
            cells = [cell.text.strip() for cell in row.cells]
            if len(cells) >= 8 and row_idx > 0:
                records.append({
                    "ismi": cells[1],
                    "GROUP ID": cells[2],
                    "ORDER ID": cells[3].upper(),
                    "SUMMA": cells[4],
                    "SANA": cells[5],
                    "MOBILE": cells[7],
                    "IZOX": "",
                    "KG": cells[6],
                    "KARGO": ""
                })

    found = [rec for rec in records if rec["ORDER ID"] in ids]
    found_ids = {rec["ORDER ID"] for rec in found}
    missing = [item for item in ids if item not in found_ids]

    df = pd.DataFrame(found)
    df = df.fillna("")  # bo‘sh kataklar uchun
    cols = ["ismi","GROUP ID","ORDER ID","SUMMA","SANA","MOBILE","IZOX","KG","1,1 KG","KARGO","KARGO sotilishi","1$ kurs"]
    for col in cols:
        if col not in df.columns:
            df[col] = ""
    df = df[cols]

    output_file = f"orders_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
    df.to_excel(output_file, index=False)

    # Formulalar va format qo‘shish
    add_formulas_to_excel(output_file)

    if missing:
        await update.message.reply_text(f"⚠️ Topilmadi: {', '.join(missing)}")

    # Excel yuborish
    with open(output_file, "rb") as f:
        await update.message.reply_document(f, filename=output_file)

    os.remove(output_file)


# Botni ishga tushirish
def main():
    app = Application.builder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("startover", start_over))
    app.add_handler(MessageHandler(filters.Document.ALL, handle_doc))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    print("🤖 Bot ishga tushdi...")
    app.run_polling()


if __name__ == "__main__":
    main()
