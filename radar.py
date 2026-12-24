import os
import json
from datetime import datetime, timedelta
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    ContextTypes,
    ConversationHandler,
    CallbackQueryHandler,
    MessageHandler,
    CommandHandler,
    filters,
)

RADAR_FILE = "demurrage.json"
R_NAME, R_DATE, R_FREE, R_RATE = range(4)


def _load_data():
    if not os.path.exists(RADAR_FILE):
        return []
    try:
        with open(RADAR_FILE, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return []


def _save_data(data):
    with open(RADAR_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def _parse_date(text: str):
    text = text.strip().replace("/", "-").replace(".", "-")
    for fmt in ("%Y-%m-%d", "%d-%m-%Y", "%d-%m-%y"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    return None


def _radar_keyboard():
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("➕ إضافة حاوية / شحنة للمراقبة", callback_data="radar_add")],
        [InlineKeyboardButton("📋 شحناتي المراقبة وحساب الغرامة", callback_data="radar_list")],
        [InlineKeyboardButton("🔄 فحص التنبيهات الآن", callback_data="radar_check_now")],
    ])


async def radar_menu(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if query:
        await query.answer()
    user_id = update.effective_user.id
    items = [x for x in _load_data() if x.get("user_id") == user_id]
    msg = (
        "⏰ *رادار غرامات التأخير والأرضيات (Demurrage & Detention)*\n\n"
        "راقب فترة السماح (Free Time) لحاوياتك في الموانئ المصرية، وسيقوم البوت بتنبيهك تلقائياً قبل انتهاء السماح بـ *48 ساعة* لتفادي غرامات التوكيلات الملاحية.\n\n"
        f"📦 عدد الشحنات المراقبة حالياً لديك: *{len(items)}*"
    )
    if query:
        await query.message.reply_text(msg, parse_mode="Markdown", reply_markup=_radar_keyboard())
    else:
        await update.message.reply_text(msg, parse_mode="Markdown", reply_markup=_radar_keyboard())


async def radar_add_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    await query.message.reply_text(
        "1️⃣ *أدخل اسم الشحنة أو رقم البوليصة / الحاوية:*\n"
        "_(مثال: بوليصة MSCU1234567 - قطع غيار)_\n\n"
        "أو أرسل /cancel للإلغاء.",
        parse_mode="Markdown",
    )
    return R_NAME


async def radar_get_name(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["radar_name"] = update.message.text.strip()[:80]
    await update.message.reply_text(
        "2️⃣ *أدخل تاريخ وصول السفينة أو تفريغ الحاوية:*\n"
        "_(مثال: 2026-12-25 أو 25-12-2026)_",
        parse_mode="Markdown",
    )
    return R_DATE


async def radar_get_date(update: Update, context: ContextTypes.DEFAULT_TYPE):
    dt = _parse_date(update.message.text)
    if not dt:
        await update.message.reply_text(
            "⚠️ صيغة التاريخ غير صحيحة. يرجى إدخال التاريخ هكذا:\n`2026-12-25` أو `25-12-2026`",
            parse_mode="Markdown",
        )
        return R_DATE
    context.user_data["radar_date"] = dt.isoformat()
    await update.message.reply_text(
        "3️⃣ *أدخل عدد أيام السماح (Free Time) الممنوحة من التوكيل:*\n"
        "_(اكتب رقماً فقط، مثال: 7 أو 14)_",
        parse_mode="Markdown",
    )
    return R_FREE


async def radar_get_free(update: Update, context: ContextTypes.DEFAULT_TYPE):
    txt = update.message.text.strip()
    if not txt.isdigit() or int(txt) <= 0 or int(txt) > 180:
        await update.message.reply_text("⚠️ يرجى إدخال عدد أيام صحيح (مثال: 7 أو 14):")
        return R_FREE
    context.user_data["radar_free"] = int(txt)
    await update.message.reply_text(
        "4️⃣ *أدخل متوسط الغرامة اليومية بالدولار ($) بعد انتهاء السماح:*\n"
        "_(اكتب رقماً مثل 85، أو اكتب 0 للتخطي)_",
        parse_mode="Markdown",
    )
    return R_RATE


async def radar_get_rate(update: Update, context: ContextTypes.DEFAULT_TYPE):
    txt = update.message.text.strip().replace("$", "")
    try:
        rate = float(txt)
        if rate < 0:
            raise ValueError
    except ValueError:
        await update.message.reply_text("⚠️ يرجى إدخال رقم صحيح للغرامة اليومية (مثال: 85 أو 0):")
        return R_RATE

    user = update.effective_user
    arr_date = datetime.fromisoformat(context.user_data["radar_date"]).date()
    free_days = context.user_data["radar_free"]
    end_date = arr_date + timedelta(days=free_days)
    today = datetime.now().date()
    days_left = (end_date - today).days

    record = {
        "id": f"{user.id}_{int(datetime.now().timestamp())}",
        "user_id": user.id,
        "name": context.user_data["radar_name"],
        "arrival_date": arr_date.isoformat(),
        "free_days": free_days,
        "end_date": end_date.isoformat(),
        "daily_rate": rate,
        "alert_48_sent": False,
        "alert_expired_sent": False,
    }

    data = _load_data()
    data.append(record)
    _save_data(data)

    status_line = (
        f"⏳ متبقي على انتهاء السماح: *{days_left} يوم*"
        if days_left >= 0
        else f"🚨 فترة السماح منتهية منذ *{abs(days_left)} يوم*!"
    )

    await update.message.reply_text(
        "✅ *تم تفعيل رادار المراقبة بنجاح!*\n\n"
        f"📦 *الشحنة:* {record['name']}\n"
        f"📅 *تاريخ الوصول:* {record['arrival_date']}\n"
        f"🆓 *أيام السماح:* {free_days} يوم\n"
        f"🛑 *آخر يوم سماح (بدون غرامة):* *{end_date.isoformat()}*\n"
        f"{status_line}\n\n"
        "🔔 سيصلك تنبيه تلقائي قبل انتهاء السماح بـ 48 ساعة.",
        parse_mode="Markdown",
        reply_markup=_radar_keyboard(),
    )
    return ConversationHandler.END


async def radar_cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("❌ تم إلغاء إضافة الشحنة.", reply_markup=_radar_keyboard())
    return ConversationHandler.END


async def radar_list(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    user_id = update.effective_user.id
    items = [x for x in _load_data() if x.get("user_id") == user_id]

    if not items:
        await query.message.reply_text(
            "📭 لا توجد شحنات مسجلة في الرادار حالياً.\nاضغط على *إضافة حاوية / شحنة* للبدء.",
            parse_mode="Markdown",
            reply_markup=_radar_keyboard(),
        )
        return

    today = datetime.now().date()
    lines = ["📋 *قائمة شحناتك المراقبة حالياً:*\n"]
    buttons = []

    for idx, item in enumerate(items, 1):
        end_dt = datetime.fromisoformat(item["end_date"]).date()
        days_left = (end_dt - today).days
        rate = float(item.get("daily_rate", 0))

        if days_left > 2:
            state = f"🟢 متبقي *{days_left}* يوم (ينتهي {item['end_date']})"
        elif 0 <= days_left <= 2:
            state = f"🟡 *تحذير:* متبقي *{days_left}* يوم فقط! (ينتهي {item['end_date']})"
        else:
            overdue = abs(days_left)
            fine_txt = f" — غرامة متوقعة: *${overdue * rate:,.0f}*" if rate > 0 else ""
            state = f"🔴 *متأخر {overdue} يوم*{fine_txt}"

        lines.append(f"{idx}. *{item['name']}*\n   {state}")
        buttons.append([InlineKeyboardButton(f"🗑️ حذف: {item['name'][:25]}", callback_data=f"radar_del_{item['id']}")])

    buttons.append([InlineKeyboardButton("➕ إضافة شحنة جديدة", callback_data="radar_add")])
    await query.message.reply_text(
        "\n".join(lines),
        parse_mode="Markdown",
        reply_markup=InlineKeyboardMarkup(buttons),
    )


async def radar_delete(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    rec_id = query.data.replace("radar_del_", "", 1)
    data = _load_data()
    new_data = [x for x in data if x.get("id") != rec_id]
    _save_data(new_data)
    await query.message.reply_text("🗑️ تم حذف الشحنة من الرادار.", reply_markup=_radar_keyboard())


async def _run_alerts_scan(bot, manual_user_id=None):
    data = _load_data()
    if not data:
        return 0
    today = datetime.now().date()
    changed = False
    sent_count = 0

    for item in data:
        if manual_user_id and item.get("user_id") != manual_user_id:
            continue
        end_dt = datetime.fromisoformat(item["end_date"]).date()
        days_left = (end_dt - today).days
        rate = float(item.get("daily_rate", 0))
        uid = item["user_id"]

        if 0 <= days_left <= 2 and (manual_user_id or not item.get("alert_48_sent")):
            fine_note = f"\n💵 الغرامة اليومية بعد انتهاء السماح: *${rate:,.0f}/يوم*" if rate > 0 else ""
            text = (
                "🚨 *تنبيه عاجل من رادار الأرضيات (Captain Emad Customs)*\n\n"
                f"📦 الشحنة: *{item['name']}*\n"
                f"⏳ متبقي على انتهاء فترة السماح: *{days_left} يوم* فقط (تنتهي في *{item['end_date']}*).{fine_note}\n\n"
                "⚡ لتسريع إجراءات الإفراج الجمركي وتفادي غرامات التوكيل والميناء، تواصل الآن مع *كابتن عماد سعد*."
            )
            try:
                await bot.send_message(chat_id=uid, text=text, parse_mode="Markdown")
                item["alert_48_sent"] = True
                changed = True
                sent_count += 1
            except Exception:
                pass

        elif days_left < 0 and (manual_user_id or not item.get("alert_expired_sent")):
            overdue = abs(days_left)
            fine_note = f"\n💸 إجمالي الغرامات التقديرية المتراكمة: *${overdue * rate:,.0f}*" if rate > 0 else ""
            text = (
                "🔴 *تحذير تجاوز فترة السماح (Demurrage Alert)*\n\n"
                f"📦 الشحنة: *{item['name']}*\n"
                f"⚠️ انتهت فترة السماح منذ *{overdue} يوم* (بتاريخ *{item['end_date']}*).{fine_note}\n\n"
                "📞 تواصل فوراً مع *كابتن عماد سعد* لإنهاء الإفراج ووقف نزيف الأرضيات."
              )
            try:
                await bot.send_message(chat_id=uid, text=text, parse_mode="Markdown")
                item["alert_expired_sent"] = True
                changed = True
                sent_count += 1
            except Exception:
                pass

    if changed:
        _save_data(data)
    return sent_count

async def radar_check_now(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()
    count = await _run_alerts_scan(context.bot, manual_user_id=update.effective_user.id)
    if count == 0:
        await query.message.reply_text(
            "✅ جميع شحناتك الحالية داخل فترة السماح الآمنة (أكثر من 48 ساعة متبقية).",
            reply_markup=_radar_keyboard(),
        )

async def periodic_radar_job(context: ContextTypes.DEFAULT_TYPE):
    await _run_alerts_scan(context.bot)

def register(app):
    conv = ConversationHandler(
        entry_points=[CallbackQueryHandler(radar_add_start, pattern="^radar_add$")],
        states={
            R_NAME: [MessageHandler(filters.TEXT & ~filters.COMMAND, radar_get_name)],
            R_DATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, radar_get_date)],
            R_FREE: [MessageHandler(filters.TEXT & ~filters.COMMAND, radar_get_free)],
            R_RATE: [MessageHandler(filters.TEXT & ~filters.COMMAND, radar_get_rate)],
        },
        fallbacks=[CommandHandler("cancel", radar_cancel)],
        per_message=False,
    )
    app.add_handler(conv)
    app.add_handler(CallbackQueryHandler(radar_menu, pattern="^radar_menu$"))
    app.add_handler(CallbackQueryHandler(radar_list, pattern="^radar_list$"))
    app.add_handler(CallbackQueryHandler(radar_delete, pattern="^radar_del_"))
    app.add_handler(CallbackQueryHandler(radar_check_now, pattern="^radar_check_now$"))

    if getattr(app, "job_queue", None):
        app.job_queue.run_repeating(periodic_radar_job, interval=21600, first=30)
