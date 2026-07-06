import sqlite3
from datetime import date, timedelta

from openpyxl import Workbook
from openpyxl.styles import Font, Alignment

from telegram import Update
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, filters, ContextTypes

# =========================
# CONFIG
# =========================
import os
BOT_TOKEN = os.getenv("BOT_TOKEN")

WAREHOUSES = ["Alpha", "Beta", "Gamma", "Lambda", "IFE 1", "IFE 2"]

# =========================
# DATABASE
# =========================
conn = sqlite3.connect("esl_logs.db", check_same_thread=False)
cursor = conn.cursor()

cursor.execute("""
CREATE TABLE IF NOT EXISTS logs (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    log_date TEXT,
    warehouse TEXT,
    temperature REAL,
    humidity REAL
)
""")
conn.commit()

# =========================
# SESSION MEMORY
# =========================
user_state = {}

# =========================
# HELPERS
# =========================
def get_week(day):
    return ((day - 1) // 7) + 1


def get_month_days(year, month):
    start = date(year, month, 1)
    if month == 12:
        end = date(year + 1, 1, 1)
    else:
        end = date(year, month + 1, 1)

    days = []
    while start < end:
        if start.weekday() < 5:  # Mon–Fri only
            days.append(start)
        start += timedelta(days=1)
    return days


# =========================
# COMMAND: START
# =========================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "ESL Warehouse Bot Ready ✅\n\nUse /log Alpha to begin logging."
    )


# =========================
# COMMAND: LOG
# =========================
async def log_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id

    if not context.args:
        await update.message.reply_text("Usage: /log Alpha")
        return

    warehouse = " ".join(context.args)

    if warehouse not in WAREHOUSES:
        await update.message.reply_text("Invalid warehouse name.")
        return

    user_state[user_id] = {"step": "temp", "warehouse": warehouse}

    await update.message.reply_text(f"{warehouse} selected.\nEnter temperature (°C):")


# =========================
# MESSAGE HANDLER
# =========================
async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    text = update.message.text

    if user_id not in user_state:
        return

    state = user_state[user_id]

    # temperature
    if state["step"] == "temp":
        try:
            state["temp"] = float(text)
        except:
            await update.message.reply_text("Enter valid temperature number.")
            return

        state["step"] = "hum"
        await update.message.reply_text("Enter humidity (%):")
        return

    # humidity
    if state["step"] == "hum":
        try:
            hum = float(text)
        except:
            await update.message.reply_text("Enter valid humidity number.")
            return

        today = date.today().isoformat()

        cursor.execute(
            "INSERT INTO logs (log_date, warehouse, temperature, humidity) VALUES (?, ?, ?, ?)",
            (today, state["warehouse"], state["temp"], hum)
        )
        conn.commit()

        await update.message.reply_text(
            f"Saved ✔️ {state['warehouse']} - {state['temp']}°C | {hum}%"
        )

        user_state.pop(user_id)


# =========================
# COMMAND: CANCEL
# =========================
async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.effective_user.id
    user_state.pop(user_id, None)
    await update.message.reply_text("Cancelled ✔️")


# =========================
# COMMAND: REPORT (EXCEL)
# =========================
async def report(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.args:
        await update.message.reply_text("Usage: /report 2026-06")
        return

    month_str = context.args[0]
    year, month = map(int, month_str.split("-"))

    cursor.execute("SELECT log_date, warehouse, temperature, humidity FROM logs")
    rows = cursor.fetchall()

    data_map = {}
    for d, w, t, h in rows:
        if d.startswith(month_str):
            data_map[(d, w)] = (t, h)

    wb = Workbook()
    ws = wb.active
    ws.title = month_str

    bold = Font(bold=True)

    ws.cell(row=1, column=1, value=f"ESL WAREHOUSE REPORT - {month_str}").font = Font(bold=True, size=14)

    row = 3

    days = get_month_days(year, month)

    for week in range(1, 6):

        ws.cell(row=row, column=1, value=f"WEEK {week}").font = Font(bold=True)
        row += 1

        headers = ["Date", "Warehouse", "Temperature", "Humidity"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=row, column=col, value=h)
            cell.font = bold
        row += 1

        for d in days:
            if get_week(d.day) != week:
                continue

            for w in WAREHOUSES:
                if (d.isoformat(), w) in data_map:
                    t, h = data_map[(d.isoformat(), w)]
                else:
                    t, h = None, None

                ws.cell(row=row, column=1, value=d.isoformat())
                ws.cell(row=row, column=2, value=w)
                ws.cell(row=row, column=3, value=t)
                ws.cell(row=row, column=4, value=h)
                row += 1

        row += 2

    filename = f"ESL_Report_{month_str}.xlsx"
    wb.save(filename)

    await update.message.reply_document(document=open(filename, "rb"))


# =========================
# MAIN
# =========================
app = ApplicationBuilder().token(BOT_TOKEN).build()

app.add_handler(CommandHandler("start", start))
app.add_handler(CommandHandler("log", log_command))
app.add_handler(CommandHandler("report", report))
app.add_handler(CommandHandler("cancel", cancel))

app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))

print("Bot running...")
app.run_polling()
