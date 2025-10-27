import logging
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup, ReplyKeyboardMarkup
from telegram.ext import (
    ApplicationBuilder, CommandHandler, MessageHandler,
    CallbackQueryHandler, filters, ContextTypes
)
import pandas as pd
import os
from datetime import datetime
from keep_alive import keep_alive
keep_alive()

# ---------------- logging ----------------
logging.basicConfig(
    format="%(asctime)s - %(name)s - %(levelname)s - %(message)s",
    level=logging.INFO
)

# ---------------- إعداد المسارات وقراءة الملفات ----------------
DATA_FOLDER = "data"  # تأكد أن المجلد اسمه data وموجود داخل نفس المجلد
DELIVERY_FILES = [
    "Villette Delivery Updates.xlsx",
    "SKY CONDOS Delivery Updates.xlsx",
    "V Residences Delivery Updates.xlsx"
]
STATUS_FILE = "Moved IN - 25 Villette.xlsx"
VIOLATION_FILE = "Violation Community Across 2025.xlsx"  # لم نستخدمه هنا في الرسائل لكن سيُقرأ لو حبيت تستخدمه لاحقًا

def safe_read_all_sheets(path):
    """Read all sheets from an excel and return list of dataframes (safely)."""
    x = pd.read_excel(path, sheet_name=None)
    return [df for df in x.values()]

# جمع ملفات التسليم
delivery_dfs = []
for f in DELIVERY_FILES:
    p = os.path.join(DATA_FOLDER, f)
    if os.path.exists(p):
        try:
            dfs = safe_read_all_sheets(p)
            delivery_dfs.extend(dfs)
            logging.info(f"✅ تم تحميل الملف: {f}")
        except Exception as e:
            logging.warning(f"⚠️ خطأ قراءة {f}: {e}")
    else:
        logging.warning(f"⚠️ الملف غير موجود: {p}")

if delivery_dfs:
    df_units = pd.concat(delivery_dfs, ignore_index=True)
else:
    df_units = pd.DataFrame()
    logging.error("❌ لا توجد بيانات تسليم.")

# حالة الوحدات (Moved IN file) — نقرأ كل الشيتات ونجمعها
status_path = os.path.join(DATA_FOLDER, STATUS_FILE)
if os.path.exists(status_path):
    try:
        status_dfs = safe_read_all_sheets(status_path)
        df_status = pd.concat(status_dfs, ignore_index=True)
        logging.info(f"✅ تم تحميل ملف حالة الوحدة: {STATUS_FILE}")
    except Exception as e:
        df_status = pd.DataFrame()
        logging.warning(f"⚠️ خطأ قراءة حالة الوحدة: {e}")
else:
    df_status = pd.DataFrame()
    logging.warning(f"⚠️ الملف غير موجود: {status_path}")

# تنظيف مسميات الأعمدة من الفراغات الأمامية والخلفية
df_units.rename(columns=lambda x: x.strip() if isinstance(x, str) else x, inplace=True)
df_status.rename(columns=lambda x: x.strip() if isinstance(x, str) else x, inplace=True)
logging.info(f"✅ أعمدة ملف حالة الوحدة: {list(df_status.columns)}")

# ---------------- دمج البيانات (محاولة إضافة Project من اسم الملف إن لزم) ----------------
# بعض ملفات التسليم تحتوي على عمود 'Project' وليس دائماً — إذا مافيش، نتحاشى الاندماج القسري.
merge_cols = []
if 'Project' in df_units.columns and 'Unit Code' in df_units.columns:
    merge_cols = ['Project', 'Unit Code']
elif 'Unit Code' in df_units.columns:
    merge_cols = ['Unit Code']

if not df_status.empty and 'Unit Code' in df_status.columns:
    # نأخذ الأعمدة الأساسية الموجودة في ملف الحالة
    possible_status_cols = [c for c in ['Project', 'Unit Code', 'Status', 'Date'] if c in df_status.columns]
    try:
        if 'Project' in possible_status_cols and 'Unit Code' in possible_status_cols and 'Project' in df_units.columns:
            merged = pd.merge(df_units, df_status[possible_status_cols], on=['Project', 'Unit Code'], how='left')
        elif 'Unit Code' in possible_status_cols and 'Unit Code' in df_units.columns:
            merged = pd.merge(df_units, df_status[possible_status_cols], on=['Unit Code'], how='left')
        else:
            # لو ماينفعش ندمج على Unit Code مباشرة، نضيف الحالة كـ empty
            merged = df_units.copy()
    except Exception as e:
        logging.warning(f"⚠️ خطأ أثناء الدمج: {e}")
        merged = df_units.copy()
else:
    merged = df_units.copy()

# ---------------- مساعدات لاستخراج القيم من صف مع احتمالية أعمدة مكررة ----------------
def first_valid_from_row(row, candidates):
    """بحث في Row عن أول قيمة موجبة من قائمة أسماء أعمدة محتملة."""
    for c in candidates:
        if c in row.index:
            val = row[c]
            # لو كان Series بسبب تكرار الأسماء خده أول قيمة غير NaN
            if isinstance(val, pd.Series):
                s = val.dropna()
                if not s.empty:
                    return s.values[0]
                else:
                    continue
            # لو scalar
            if pd.isna(val):
                continue
            return val
    return None

def any_text_in_row(row, query):
    """تتحقق إذا query داخل أي قيمة من قيم الصف (كـ نص)."""
    # نسرّع بضم كل القيم كسلسلة
    try:
        joined = " ".join([str(x) for x in row.values if not pd.isna(x)])
    except Exception:
        joined = " ".join([str(x) for x in row.astype(str).values])
    return query in joined.lower()

# ---------------- تخزين حالة البحث مؤقتًا (في الذاكرة) ----------------
# هيكل: searches[chat_id] = {'query': str, 'timestamp': datetime}
searches = {}

# ---------------- تنسيق رسالة الوحدة ----------------
def format_unit_message(row):
    # حالة الوحدة — نبحث في عدة أسماء أعمدة محتملة
    status_candidates = ['Status', 'status', 'Statue', 'Moved in', 'Moved In']
    status = first_valid_from_row(row, status_candidates)

    if pd.isna(status) or status is None or str(status).strip() == '':
        status_text = "الوحدة غير مقيمة"
    else:
        # نحول الحالات الإنجليزية المطلوبة إلى عربية كما طلبت
        st = str(status).strip()
        if st.lower() == 'under finishing':
            status_text = "تحت التشطيب"
        elif st.lower() == 'moved in' or st.lower() == 'moved in ':
            status_text = "مقيمة"
        elif st.lower() == 'renter':
            status_text = "مستأجرة"
        else:
            status_text = st

    # تاريخ الإقامة (Date) — قد يكون اسم العمود 'Date' أو 'date'
    date_candidates = ['Date', 'date']
    move_in = first_valid_from_row(row, date_candidates)
    # لو الوحدة تحت التشطيب أو غير مقيمة → نعرض "الوحدة غير مقيمة" (كما طلبت)
    if status_text == "تحت التشطيب" or status_text == "الوحدة غير مقيمة":
        move_in_text = "لم يقم بها السكان بعد"
    else:
        if pd.isna(move_in) or move_in is None or str(move_in).strip() == '':
            move_in_text = "غير معروف"
        else:
            # لو قيمة تاريخية، نعرض التاريخ بصيغة قصيرة (YYYY-MM-DD) لو أمكن
            try:
                d = pd.to_datetime(move_in)
                move_in_text = d.date().isoformat()
            except Exception:
                move_in_text = str(move_in)

    # اسم العميل
    client_candidates = ['Client Name', 'ClientName', 'Customer Name', 'Client', 'Client_Name']
    client = first_valid_from_row(row, client_candidates)
    if client is None or pd.isna(client) or str(client).strip() == '':
        client_text = "غير موجود (يرجى تحديث البيانات)"
    else:
        client_text = str(client)

    # بيانات أساسية من أعمدة مختلفة — نبحث بعدة أسماء محتملة
    proj = first_valid_from_row(row, ['Project', 'Project Name'])
    unit_code = first_valid_from_row(row, ['Unit Code', 'Unit', '#', 'UnitNumber', 'Unit No', 'Unit #'])
    delivery_date = first_valid_from_row(row, ['Delivery Date', 'DeliveryDate', 'Delivery_Date'])
    delivery_type = first_valid_from_row(row, ['Delivery Type', 'Type', 'DeliveryType'])
    cs = first_valid_from_row(row, ['CS', 'cs'])
    tech = first_valid_from_row(row, ['Technical', 'Technical ' , 'Tech', 'technical'])
    snags = first_valid_from_row(row, ['Snags', 'snags'])
    notes = first_valid_from_row(row, ['Notes', 'notes'])

    # تنسيق تاريخ التسليم إن كان تاريخاً
    if delivery_date is not None and not pd.isna(delivery_date):
        try:
            dd = pd.to_datetime(delivery_date)
            delivery_date_text = dd.date().isoformat()
        except Exception:
            delivery_date_text = str(delivery_date)
    else:
        delivery_date_text = "غير معروف"

    msg = (
        f"🏗 المشروع: {proj or 'N/A'}\n"
        f"🏠 الوحدة: {unit_code or 'N/A'}\n"
        f"👤 العميل: {client_text}\n"
        f"📆 تاريخ التسليم: {delivery_date_text}\n"
        f"⚙️ نوع التسليم: {delivery_type or 'N/A'}\n"
        f"🧑‍💼 CS: {cs or 'N/A'}\n"
        f"🔧 Technical: {tech or 'N/A'}\n"
        f"🚧 Snags: {snags or 'N/A'}\n"
        f"📝 Notes: {notes or 'N/A'}\n"
        f"🏡 حالة الوحدة: {status_text}\n"
        f"📅 تاريخ الإقامة: {move_in_text}\n"
        f"{'-'*40}"
    )
    return msg

# ---------------- دالة إرسال دفعة نتائج (تعمل عبر chat_id) ----------------
async def send_search_batch_by_chat(chat_id: int, query_text: str, context: ContextTypes.DEFAULT_TYPE, start_idx: int = 0):
    q = str(query_text).strip().lower()
    # اعادة حساب النتائج (نستخدم merged DataFrame)
    results = merged[merged.apply(lambda r: any_text_in_row(r, q), axis=1)]
    total = len(results)
    if total == 0:
        await context.bot.send_message(chat_id=chat_id, text="❌ لم يتم العثور على أي نتائج.")
        return

    batch_size = 10
    batch = results.iloc[start_idx:start_idx + batch_size]

    # نرسل كل نتيجة في رسالة منفصلة
    for _, row in batch.iterrows():
        await context.bot.send_message(chat_id=chat_id, text=format_unit_message(row))

    # أزرار إنلاين
    keyboard = []
    next_start = start_idx + batch_size
    if next_start < total:
        keyboard.append(InlineKeyboardButton("المزيد ▶️", callback_data=f"next|{next_start}"))
    if total > batch_size:
        keyboard.append(InlineKeyboardButton("الكل 📋", callback_data="show_all"))

    if keyboard:
        markup = InlineKeyboardMarkup([keyboard])  # صف واحد للأزرار
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"📄 عرض {min(next_start, total)} من أصل {total} نتيجة.",
            reply_markup=markup
        )
    else:
        # لو ما فيش أزرار (يعني أقل أو يساوي batch_size)
        await context.bot.send_message(
            chat_id=chat_id,
            text=f"📄 عرض {min(start_idx + len(batch), total)} من أصل {total} نتيجة."
        )

# ---------------- Handlers ----------------
async def start_command(update: Update, context: ContextTypes.DEFAULT_TYPE):
    # زر ثابت "ابدأ"
    keyboard = [["ابدأ"]]
    reply = ReplyKeyboardMarkup(keyboard, resize_keyboard=True, one_time_keyboard=False)
    await update.message.reply_text(
        "👋 أهلاً بك في نظام MR-Fares Emad\n"
        "يمكنك البحث عن الوحدات برقم الوحدة أو اسم العميل أو أي بيانات.\n\n"
        "اضغط 'ابدأ' للبدء أو اكتب مباشرة نص البحث.",
        reply_markup=reply
    )

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()
    chat_id = update.message.chat_id
    user_name = update.message.from_user.username or update.message.from_user.full_name

    # لو ضغط على زر "ابدأ" نرسل شرح بسيط
    if text == "ابدأ":
        await update.message.reply_text("✍️ اكتب رقم الوحدة أو اسم العميل أو أي كلمة وسيعرض لك البوت النتائج.")
        return

    # سجّل البحث في الذاكرة
    searches[chat_id] = {'query': text, 'time': datetime.utcnow()}

    # طباعة في الكونسول للمتابعة
    # نحسب النتائج بشكل سريع لعرض العدد في اللوج
    q = text.lower()
    results = merged[merged.apply(lambda r: any_text_in_row(r, q), axis=1)]
    logging.info(f"🔍 المستخدم: {user_name}, البحث: {text}, نتائج: {len(results)}")

    # ارسال أول دفعة
    await send_search_batch_by_chat(chat_id, text, context, start_idx=0)

async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()  # نغلق الدوائرية للضغط

    chat_id = query.message.chat.id

    # استرجاع آخر بحث لهذا الـ chat
    last = searches.get(chat_id)
    if not last:
        # ما فيش بحث مسجل — رد ناعم
        await query.message.reply_text("لا يوجد بحث سابق. اكتب نص البحث أولاً ثم اضغط 'المزيد'.")
        return

    q = last['query']

    if query.data.startswith("next|"):
        try:
            start_idx = int(query.data.split("|", 1)[1])
        except Exception:
            start_idx = 0
        await send_search_batch_by_chat(chat_id, q, context, start_idx=start_idx)
    elif query.data == "show_all":
        # إعادة حساب النتائج وإرسال كل النتائج (احذر الطفيض إن كانت كبيرة)
        results = merged[merged.apply(lambda r: any_text_in_row(r, q), axis=1)]
        if results.empty:
            await query.message.reply_text("❌ لم يتم العثور على أي نتائج.")
            return
        for _, row in results.iterrows():
            await query.message.reply_text(format_unit_message(row))

# ---------------- تشغيل البوت ----------------
BOT_TOKEN = "8350583459:AAEKY8a0XHj7etX4xbW6njS7dtD22Nap8DM"

app = ApplicationBuilder().token(BOT_TOKEN).build()
app.add_handler(CommandHandler("start", start_command))
app.add_handler(MessageHandler(filters.TEXT & (~filters.COMMAND), handle_message))
app.add_handler(CallbackQueryHandler(handle_callback))

# نجعل merged مرئيًا لو احتجنا
merged = merged  # already defined above

if __name__ == "__main__":
    logging.info("✅ تشغيل البوت...")
    app.run_polling()
