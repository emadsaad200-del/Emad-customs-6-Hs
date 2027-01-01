import os, asyncio, requests
from datetime import datetime, timedelta
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import CommandHandler, CallbackQueryHandler, ContextTypes

DB_HOST = "customs-gate-default-rtdb" + ".firebaseio.com"
DB_URL = f"https://{DB_HOST}"
ADMIN_ID = int(os.getenv("ADMIN_ID", "0"))

VF_CASH = "01094038730"
INSTAPAY = "01225670894"
SUB_PRICE = "250 ج.م"

def get_users():
    try:
        r = requests.get(f"{DB_URL}/users.json", timeout=10)
        return r.json() or {}
    except Exception:
        return {}

def update_user(uid, data):
    try:
        requests.patch(f"{DB_URL}/users/{uid}.json", json=data, timeout=10)
    except Exception:
        pass

def build_admin_keyboard(uid):
    return InlineKeyboardMarkup([
        [InlineKeyboardButton("✅ تفعيل 30 يوم", callback_data=f"cg_approve_{uid}")],
        [InlineKeyboardButton(f"💳 طلب اشتراك ({SUB_PRICE})", callback_data=f"cg_sub_{uid}")],
        [InlineKeyboardButton("❌ رفض / إيقاف", callback_data=f"cg_reject_{uid}")]
    ])

async def watch_new_users(app):
    while True:
        try:
            users = await asyncio.to_thread(get_users)
            for uid, u in users.items():
                if not isinstance(u, dict):
                    continue
                if u.get("status") == "pending" and not u.get("notified"):
                    name = u.get("name", "مستخدم")
                    phone = u.get("phone", "غير مسجل")
                    username = f"@{u.get('username')}" if u.get("username") else "متصفح ويب"
                    code = u.get("code", "CG-0000")
                    msg = (
                        f"🔔 <b>طلب دخول جديد لتطبيق دليل الجمارك!</b>\n\n"
                        f"👤 <b>الاسم:</b> {name}\n"
                        f"📱 <b>الموبايل/واتساب:</b> <code>{phone}</code>\n"
                        f"🌐 <b>المصدر:</b> {username} (<code>{uid}</code>)\n"
                        f"🔑 <b>الكود المميز:</b> <code>{code}</code>\n\n"
                        f"اختر الإجراء المناسب:"
                    )
                    if ADMIN_ID:
                        await app.bot.send_message(
                            chat_id=ADMIN_ID,
                            text=msg,
                            parse_mode="HTML",
                            reply_markup=build_admin_keyboard(uid)
                        )
                    await asyncio.to_thread(update_user, uid, {"notified": True})
        except Exception:
            pass
        await asyncio.sleep(5)
async def handle_cg_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if query.from_user.id != ADMIN_ID:
        await query.answer("غير مصرح لك", show_alert=True)
        return

    data = query.data
    if not data.startswith("cg_"):
        return

    await query.answer()
    parts = data.split("_", 2)
    action, uid = parts[1], parts[2]
    users = await asyncio.to_thread(get_users)
    u = users.get(uid, {})
    name = u.get("name", "مستخدم")
    phone = u.get("phone", "غير مسجل")
    code = u.get("code", "CG-0000")

    if action == "approve":
        exp = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d")
        await asyncio.to_thread(update_user, uid, {"status": "approved", "expires_at": exp})
        await query.edit_message_text(
            f"✅ <b>تم تفعيل الحساب بنجاح!</b>\n👤 {name} | 📱 <code>{phone}</code>\n🔑 الكود: <code>{code}</code>\n📅 صالح حتى: <b>{exp}</b>",
            parse_mode="HTML",
            reply_markup=build_admin_keyboard(uid)
        )
        if uid.isdigit():
            try:
                await context.bot.send_message(
                    chat_id=int(uid),
                    text=f"🎉 <b>تم تفعيل اشتراكك في دليل التخليص الجمركي العالمي!</b>\n\n🔑 كودك: <code>{code}</code>\n📅 صالح لمدة 30 يوماً حتى: <b>{exp}</b>\n\nيمكنك الآن فتح التطبيق والاستفادة من كافة البيانات.",
                    parse_mode="HTML"
                )
            except Exception:
                pass

    elif action == "sub":
        await asyncio.to_thread(update_user, uid, {"status": "payment_required"})
        await query.edit_message_text(
            f"💳 <b>تم تحويل الحساب لوضع انتظار الاشتراك ({SUB_PRICE}):</b>\n👤 {name} | 📱 <code>{phone}</code>\n🔑 الكود: <code>{code}</code>\n<i>(ستظهر بيانات الدفع للعميل في التطبيق فوراً)</i>",
            parse_mode="HTML",
            reply_markup=build_admin_keyboard(uid)
        )
        if uid.isdigit():
            try:
                await context.bot.send_message(
                    chat_id=int(uid),
                    text=(
                        f"💳 <b>تفعيل الاشتراك في دليل التخليص الجمركي العالمي</b>\n\n"
                        f"أهلاً بك يا <b>{name}</b>،\n"
                        f"قيمة الاشتراك الشهري: <b>{SUB_PRICE}</b>\n\n"
                        f"📲 <b>فودافون كاش:</b> <code>{VF_CASH}</code>\n"
                        f"🏦 <b>إنستاباي (InstaPay):</b> <code>{INSTAPAY}</code>\n\n"
                        f"🔑 <b>كود التفعيل الخاص بك:</b> <code>{code}</code>\n"
                        f"⚠️ <i>يرجى إرسال صورة التحويل هنا مرفقة بهذا الكود لتفعيل حسابك فوراً.</i>"
                    ),
                    parse_mode="HTML"
                )
            except Exception:
                pass

    elif action == "reject":
        await asyncio.to_thread(update_user, uid, {"status": "rejected"})
        await query.edit_message_text(
            f"❌ <b>تم رفض / إيقاف الحساب:</b>\n👤 {name} | 📱 <code>{phone}</code>\n🔑 الكود: <code>{code}</code>",
            parse_mode="HTML",
            reply_markup=build_admin_keyboard(uid)
        )

async def cmd_cg_users(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id != ADMIN_ID:
        return
    users = await asyncio.to_thread(get_users)
    if not users:
        await update.message.reply_text("📭 لا يوجد مستخدمون مسجلون في التطبيق حتى الآن.")
        return

    status_map = {
        "approved": "✅ مفعل",
        "payment_required": "💳 بانتظار الدفع",
        "rejected": "❌ مرفوض",
        "pending": "⏳ قيد المراجعة"
    }
    await update.message.reply_text(f"📋 <b>قائمة مستخدمي دليل الجمارك ({len(users)}):</b>", parse_mode="HTML")
    for uid, u in users.items():
        if not isinstance(u, dict):
            continue
        st = status_map.get(u.get("status", "pending"), "⏳")
        exp = f"\n📅 ينتهي: {u.get('expires_at')}" if u.get("expires_at") else ""
        text = f"👤 <b>{u.get('name')}</b> | 📱 <code>{u.get('phone', 'غير مسجل')}</code>\n🔑 الكود: <code>{u.get('code')}</code> | الحالة: {st}{exp}"
        await update.message.reply_text(text, parse_mode="HTML", reply_markup=build_admin_keyboard(uid))

async def cmd_ok_code(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if update.effective_user.id != ADMIN_ID:
        return
    if not context.args:
        await update.message.reply_text("⚠️ اكتب الكود بعد الأمر، مثال:\n<code>/ok CG-1234</code>", parse_mode="HTML")
        return

    target_code = context.args[0].strip().upper()
    users = await asyncio.to_thread(get_users)
    for uid, u in users.items():
        if isinstance(u, dict) and u.get("code", "").upper() == target_code:
            exp = (datetime.now() + timedelta(days=30)).strftime("%Y-%m-%d")
            await asyncio.to_thread(update_user, uid, {"status": "approved", "expires_at": exp})
            await update.message.reply_text(f"✅ تم تفعيل الكود <code>{target_code}</code> للعميل <b>{u.get('name')}</b> حتى {exp}", parse_mode="HTML")
            if uid.isdigit():
                try:
                    await context.bot.send_message(
                        chat_id=int(uid),
                        text=f"🎉 <b>تم تفعيل اشتراكك بنجاح!</b>\n🔑 كودك: <code>{target_code}</code>\n📅 صالح حتى: <b>{exp}</b>",
                        parse_mode="HTML"
                    )
                except Exception:
                    pass
            return
    await update.message.reply_text(f"❌ لم يتم العثور على مستخدم بالكود <code>{target_code}</code>", parse_mode="HTML")

def setup_customs_gate(app):
    app.add_handler(CommandHandler("cg_users", cmd_cg_users))
    app.add_handler(CommandHandler("ok", cmd_ok_code))
    app.add_handler(CallbackQueryHandler(handle_cg_callback, pattern="^cg_"))
    asyncio.get_event_loop().create_task(watch_new_users(app))
