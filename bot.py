from datetime import datetime
from http.server import BaseHTTPRequestHandler, HTTPServer
import html
import json
import os
import threading
import traceback
from dotenv import load_dotenv
import gspread
from gspread.utils import rowcol_to_a1
from google.oauth2.service_account import Credentials
import telebot

load_dotenv()

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()
SPREADSHEET_ID = os.getenv("SPREADSHEET_ID", "").strip()
WORKSHEET_NAME = os.getenv("WORKSHEET_NAME", "Sheet1").strip()
GOOGLE_CREDENTIALS_JSON = os.getenv("GOOGLE_CREDENTIALS_JSON", "").strip()
SERVICE_ACCOUNT_FILE = "service_account.json"

raw_ids = os.getenv("ALLOWED_USER_IDS", "")
ALLOWED_USER_IDS = [int(x.strip()) for x in raw_ids.split(",") if x.strip().isdigit()]

if not BOT_TOKEN or not SPREADSHEET_ID:
    raise RuntimeError("BOT_TOKEN এবং SPREADSHEET_ID অবশ্যই .env বা Render Environment-এ সেট করতে হবে!")

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

# Col F (6) = Jan ... Col Q (17) = Dec
MONTH_COLUMNS = {
    "jan": 6, "1": 6, "01": 6,
    "feb": 7, "2": 7, "02": 7,
    "mar": 8, "3": 8, "03": 8,
    "apr": 9, "app": 9, "4": 9, "04": 9,
    "may": 10, "5": 10, "05": 10,
    "jun": 11, "iun": 11, "6": 11, "06": 11,
    "jul": 12, "7": 12, "07": 12,
    "aug": 13, "8": 13, "08": 13,
    "sep": 14, "sap": 14, "9": 14, "09": 14,
    "oct": 15, "10": 15,
    "nov": 16, "11": 16,
    "dec": 17, "12": 17,
}

MONTH_NAMES = {
    6: "জানুয়ারি (Jan)",
    7: "ফেব্রুয়ারি (Feb)",
    8: "মার্চ (Mar)",
    9: "এপ্রিল (Apr)",
    10: "মে (May)",
    11: "জুন (Jun)",
    12: "জুলাই (Jul)",
    13: "আগস্ট (Aug)",
    14: "সেপ্টেম্বর (Sep)",
    15: "অক্টোবর (Oct)",
    16: "নভেম্বর (Nov)",
    17: "ডিসেম্বর (Dec)",
}

bot = telebot.TeleBot(BOT_TOKEN)
user_month_col = {}
pending_customer = {}


def log_error(tag, exc):
    print(f"[{tag}] {repr(exc)}", flush=True)
    traceback.print_exc()


def get_sheet():
    if GOOGLE_CREDENTIALS_JSON:
        raw_json = GOOGLE_CREDENTIALS_JSON.strip().strip("'")
        creds_info = json.loads(raw_json, strict=False)
        creds = Credentials.from_service_account_info(creds_info, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file(SERVICE_ACCOUNT_FILE, scopes=SCOPES)
    client = gspread.authorize(creds)
    return client.open_by_key(SPREADSHEET_ID).worksheet(WORKSHEET_NAME)


def get_active_month_col(chat_id):
    return user_month_col.get(chat_id, 5 + datetime.now().month)


def is_authorized(message):
    return (not ALLOWED_USER_IDS) or (message.from_user.id in ALLOWED_USER_IDS)


def parse_cell_value(text):
    t = text.strip()
    if t.isdigit():
        return int(t)
    try:
        return float(t)
    except ValueError:
        return t


def build_id_row_map(ws):
    col_a = ws.col_values(1)
    mapping = {}
    for idx, val in enumerate(col_a):
        key = str(val).strip()
        if key and key not in mapping:
            mapping[key] = idx + 1
    return mapping


def process_batch_entries(ws, items):
    all_rows = ws.get_all_values()
    id_to_row = {}
    for idx, row in enumerate(all_rows):
        if row:
            key = str(row[0]).strip()
            if key and key not in id_to_row:
                id_to_row[key] = idx + 1

    batch_requests = []
    success_lines = []
    error_lines = []

    for cust_id, amount_text, col_idx in items:
        cid = cust_id.strip()
        row_num = id_to_row.get(cid)
        if not row_num:
            error_lines.append(f"❌ {html.escape(cid)} → শিটে পাওয়া যায়নি")
            continue

        row_vals = all_rows[row_num - 1]
        name = html.escape(row_vals[2]) if len(row_vals) > 2 else "নাম নেই"
        old_val = row_vals[col_idx - 1] if len(row_vals) >= col_idx else ""
        parsed_val = parse_cell_value(amount_text)

        batch_requests.append({
            "range": rowcol_to_a1(row_num, col_idx),
            "values": [[parsed_val]],
        })
        m_label = MONTH_NAMES.get(col_idx, f"কলাম {col_idx}")
        old_txt = f" (আগে ছিল: {html.escape(str(old_val))})" if old_val else ""
        success_lines.append(
            f"✅ <b>{html.escape(cid)}</b> ({name}) → {m_label}: <b>{html.escape(str(parsed_val))}</b>{old_txt}"
        )

    if batch_requests:
        ws.batch_update(batch_requests, value_input_option="USER_ENTERED")

    summary = []
    if success_lines:
        summary.append(f"<b>মোট এন্ট্রি সফল: {len(success_lines)} টি</b>\n" + "\n".join(success_lines))
    if error_lines:
        summary.append("<b>ব্যর্থ হয়েছে:</b>\n" + "\n".join(error_lines))
    return "\n\n".join(summary) if summary else "⚠️ কোনো সঠিক এন্ট্রি পাওয়া যায়নি।"


@bot.message_handler(commands=["start", "help"])
def send_help(message):
    print(f"[CMD /start] from user={message.from_user.id}", flush=True)
    if not is_authorized(message):
        bot.reply_to(message, "⛔ আপনার এই বট ব্যবহার করার অনুমতি নেই।")
        return
    m_col = get_active_month_col(message.chat.id)
    bot.reply_to(
        message,
        f"📋 <b>বর্তমান চালু মাস:</b> {MONTH_NAMES[m_col]}\n\n"
        f"🔹 <b>সিঙ্গেল এন্ট্রি (২ ধাপে):</b>\n"
        f"   ১) শুধু আইডি/আইপি পাঠান: <code>28401</code>\n"
        f"   ২) তারপর শুধু টাকা লিখুন: <code>500</code>\n\n"
        f"🔹 <b>সিঙ্গেল এন্ট্রি (১ লাইনে):</b>\n"
        f"   <code>28401 500</code> অথবা মাসসহ <code>28401 500 dec</code>\n\n"
        f"🔹 <b>মাল্টি এন্ট্রি (আলাদা আলাদা লাইনে):</b>\n"
        f"   <code>28401 500</code>\n"
        f"   <code>28402 600</code>\n"
        f"   <code>28403 free</code>\n\n"
        f"🔹 <b>মাল্টি এন্ট্রি (একই টাকা সবার জন্য):</b>\n"
        f"   <code>28401,28402,28403 500</code>\n"
        f"   অথবা <code>/multi 500 28401 28402 28403</code>\n\n"
        f"⚙️ <b>অন্যান্য কমান্ড:</b>\n"
        f"• মাস পরিবর্তন: <code>/month dec</code>\n"
        f"• নাম বা ফোন দিয়ে খুঁজতে: <code>/find arafat</code>\n"
        f"• চলমান এন্ট্রি বাতিল করতে: <code>/cancel</code>\n"
        f"• আপনার টেলিগ্রাম আইডি জানতে: <code>/myid</code>",
        parse_mode="HTML",
    )


@bot.message_handler(commands=["myid"])
def send_my_id(message):
    print(f"[CMD /myid] from user={message.from_user.id}", flush=True)
    bot.reply_to(
        message,
        f"আপনার টেলিগ্রাম ইউজার আইডি: <code>{message.from_user.id}</code>",
        parse_mode="HTML",
    )


@bot.message_handler(commands=["cancel"])
def cancel_pending(message):
    if not is_authorized(message):
        return
    pending_customer.pop(message.chat.id, None)
    bot.reply_to(message, "🚫 বাতিল করা হয়েছে। এখন নতুন আইডি/আইপি অথবা কমান্ড দিন।")


@bot.message_handler(commands=["month"])
def set_month(message):
    if not is_authorized(message):
        bot.reply_to(message, "⛔ আপনার অনুমতি নেই।")
        return
    parts = message.text.strip().split()
    if len(parts) < 2:
        m_col = get_active_month_col(message.chat.id)
        bot.reply_to(
            message,
            f"📅 এখন চালু আছে: <b>{MONTH_NAMES[m_col]}</b>\nপরিবর্তন করতে লিখুন: <code>/month dec</code>",
            parse_mode="HTML",
        )
        return

    key = parts[1].lower()
    if key not in MONTH_COLUMNS:
        bot.reply_to(
            message,
            "❌ ভুল মাস দিয়েছেন! সঠিকভাবে লিখুন: jan, feb, mar, apr, may, jun, jul, aug, sep, oct, nov, dec",
        )
        return

    user_month_col[message.chat.id] = MONTH_COLUMNS[key]
    bot.reply_to(
        message,
        f"✅ চালু মাস পরিবর্তন হয়েছে: <b>{MONTH_NAMES[MONTH_COLUMNS[key]]}</b>",
        parse_mode="HTML",
    )


@bot.message_handler(commands=["find"])
def find_customer(message):
    print(f"[CMD /find] text={message.text!r}", flush=True)
    if not is_authorized(message):
        bot.reply_to(message, "⛔ আপনার অনুমতি নেই।")
        return
    query = message.text.replace("/find", "", 1).strip().lower()
    if not query:
        bot.reply_to(message, "🔎 নাম অথবা মোবাইল নম্বর দিন। যেমন: <code>/find arafat</code>", parse_mode="HTML")
        return

    try:
        ws = get_sheet()
        all_rows = ws.get_all_values()
        matches = []
        for r in all_rows[1:]:
            cid = r[0] if len(r) > 0 else ""
            name = r[2] if len(r) > 2 else ""
            mob = r[3] if len(r) > 3 else ""
            addr = r[4] if len(r) > 4 else ""
            if query in cid.lower() or query in name.lower() or query in mob.lower():
                matches.append(
                    f"• <b>{html.escape(cid)}</b> | {html.escape(name)} | {html.escape(mob)} | {html.escape(addr)}"
                )
            if len(matches) >= 10:
                break

        if matches:
            bot.reply_to(message, "🔎 <b>খুঁজে পাওয়া গেছে:</b>\n" + "\n".join(matches), parse_mode="HTML")
        else:
            bot.reply_to(message, "❌ এই নামে বা নম্বরে কোনো কাস্টমার শিটে পাওয়া যায়নি।")
    except Exception as e:
        log_error("FIND_ERROR", e)
        bot.reply_to(message, f"⚠️ সমস্যা হয়েছে: {repr(e)}", parse_mode=None)


@bot.message_handler(commands=["multi"])
def multi_command(message):
    print(f"[CMD /multi] text={message.text!r}", flush=True)
    if not is_authorized(message):
        bot.reply_to(message, "⛔ আপনার অনুমতি নেই।")
        return
    parts = message.text.strip().split()
    if len(parts) < 3:
        bot.reply_to(
            message,
            "⚠️ সঠিক নিয়মে লিখুন:\n<code>/multi 500 28401 28402 28403</code>",
            parse_mode="HTML",
        )
        return

    amount = parts[1]
    col_idx = get_active_month_col(message.chat.id)
    ids = [x.strip() for item in parts[2:] for x in item.split(",") if x.strip()]
    items = [(cid, amount, col_idx) for cid in ids]

    try:
        ws = get_sheet()
        pending_customer.pop(message.chat.id, None)
        reply = process_batch_entries(ws, items)
        bot.reply_to(message, reply, parse_mode="HTML")
    except Exception as e:
        log_error("MULTI_ERROR", e)
        bot.reply_to(message, f"⚠️ শিটে আপডেট করতে সমস্যা হয়েছে: {repr(e)}", parse_mode=None)


@bot.message_handler(func=lambda m: True)
def handle_entry_text(message):
    print(f"[ENTRY_TEXT] text={message.text!r}", flush=True)
    if not is_authorized(message):
        bot.reply_to(message, "⛔ আপনার এই বট ব্যবহার করার অনুমতি নেই।")
        return

    text = (message.text or "").strip()
    if not text:
        return

    chat_id = message.chat.id
    default_col = get_active_month_col(chat_id)
    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]

    try:
        ws = get_sheet()

        if len(lines) > 1 or len(lines[0].split()) >= 2 or "," in lines[0]:
            items = []
            bad_lines = []

            for ln in lines:
                parts = ln.split()
                if len(parts) < 2:
                    bad_lines.append(html.escape(ln))
                    continue

                raw_ids = parts[0]
                amount = parts[1]
                col_idx = default_col
                if len(parts) >= 3 and parts[2].lower() in MONTH_COLUMNS:
                    col_idx = MONTH_COLUMNS[parts[2].lower()]

                for cid in raw_ids.split(","):
                    if cid.strip():
                        items.append((cid.strip(), amount, col_idx))

            if not items:
                bot.reply_to(
                    message,
                    "❌ ফরম্যাট সঠিক নয়!\nসঠিক নিয়ম: <code>28401 500</code> অথবা প্রতি লাইনে একটি করে লিখুন।",
                    parse_mode="HTML",
                )
                return

            pending_customer.pop(chat_id, None)
            reply = process_batch_entries(ws, items)
            if bad_lines:
                reply += "\n\n⚠️ ভুল ফরম্যাটের কারণে বাদ পড়েছে:\n" + "\n".join(bad_lines)
            bot.reply_to(message, reply, parse_mode="HTML")
            return

        single_token = lines[0]
        if chat_id in pending_customer:
            info = pending_customer.pop(chat_id)
            reply = process_batch_entries(ws, [(info["id"], single_token, default_col)])
            bot.reply_to(message, reply, parse_mode="HTML")
            return

        id_map = build_id_row_map(ws)
        row_num = id_map.get(single_token)
        if not row_num:
            bot.reply_to(
                message,
                f"❌ আইডি/আইপি '<b>{html.escape(single_token)}</b>' শিটে পাওয়া যায়নি।\n"
                f"নাম বা মোবাইল দিয়ে খুঁজতে লিখুন: <code>/find নাম</code>",
                parse_mode="HTML",
            )
            return

        row_vals = ws.row_values(row_num)
        name = html.escape(row_vals[2]) if len(row_vals) > 2 else "নাম নেই"
        mob = html.escape(row_vals[3]) if len(row_vals) > 3 else "নম্বর নেই"
        addr = html.escape(row_vals[4]) if len(row_vals) > 4 else "ঠিকানা নেই"
        curr = (
            html.escape(row_vals[default_col - 1])
            if len(row_vals) >= default_col and row_vals[default_col - 1]
            else "ফাঁকা"
        )

        pending_customer[chat_id] = {"row": row_num, "id": single_token}
        bot.reply_to(
            message,
            f"👤 <b>নাম:</b> {name}\n"
            f"🆔 <b>আইডি/আইপি:</b> {html.escape(single_token)}\n"
            f"📞 <b>মোবাইল:</b> {mob}\n"
            f"📍 <b>ঠিকানা:</b> {addr}\n"
            f"📅 <b>{MONTH_NAMES[default_col]} বিল:</b> {curr}\n\n"
            f"👉 এখন শুধু বিলের টাকা লিখুন (যেমন: <code>500</code>) অথবা বাতিল করতে <code>/cancel</code> লিখুন:",
            parse_mode="HTML",
        )
    except Exception as e:
        log_error("ENTRY_ERROR", e)
        bot.reply_to(message, f"⚠️ সমস্যা হয়েছে: {repr(e)}", parse_mode=None)


class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"Telegram Bill Bot is running!")

    def log_message(self, format, *args):
        return


def start_health_server():
    port = int(os.getenv("PORT", "10000"))
    server = HTTPServer(("0.0.0.0", port), HealthHandler)
    server.serve_forever()


if __name__ == "__main__":
    threading.Thread(target=start_health_server, daemon=True).start()
    print("বাংলা টেলিগ্রাম বিল এন্ট্রি বট চালু হয়েছে...", flush=True)
    bot.infinity_polling(skip_pending=True, timeout=30, long_polling_timeout=30)
