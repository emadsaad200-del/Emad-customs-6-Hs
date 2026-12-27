import json
import os
import re
import base64
import urllib.request
import requests
try:
    from stdnum import get_cc_module
    HAS_STDNUM = True
except ImportError:
    HAS_STDNUM = False

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import CommandHandler, MessageHandler, CallbackQueryHandler, ContextTypes, filters, ApplicationHandlerStop


class ForeignSupplierVerifier:
    def __init__(self, json_path="decree_43_data.json"):
        self.json_path = json_path
        self.gemini_key = (
            os.environ.get("GEMINI_KEY")
            or os.environ.get("GEMINI_API_KEY")
            or os.environ.get("GOOGLE_API_KEY")
            or ""
        ).strip()
        self.data = self._load_data()


    def _load_data(self):
        if not os.path.exists(self.json_path):
            return {"categories": [], "cargox_aci_guidelines": {}}
        with open(self.json_path, "r", encoding="utf-8") as f:
            return json.load(f)

       def _call_gemini(self, prompt: str, file_bytes: bytes = None, mime_type: str = None) -> str:
        key = os.getenv("GEMINI_API_KEY") or self.gemini_key
        if not key:
            return ""
        parts = [{"text": prompt}]
        if file_bytes and mime_type:
            parts.append({
                "inline_data": {
                    "mime_type": mime_type,
                    "data": base64.b64encode(file_bytes).decode("utf-8")
                }
            })
        payload = {
            "contents": [{"parts": parts}],
            "generationConfig": {
                "temperature": 0.1,
                "responseMimeType": "application/json"
            }
        }
        models = ["gemini-3.5-flash-lite", "gemini-3.5-flash", "gemini-2.5-flash-lite"]
        base = "https://generativelanguage." + "googleapis.com"
        for model_name in models:
            url = f"{base}/v1beta/models/{model_name}:generateContent?key={key}"
            try:
                resp = requests.post(url, json=payload, timeout=120)
                if resp.status_code == 200:
                    data = resp.json()
                    cands = data.get("candidates", [])
                    if cands:
                        out_parts = cands[0].get("content", {}).get("parts", [])
                        return "".join([x.get("text", "") for x in out_parts]).strip()
            except Exception:
                continue
        return ""

    def extract_and_analyze_with_ai(self, user_text: str = "", file_bytes: bytes = None, mime_type: str = None) -> dict:
        prompt = (
            "أنت خبير فحص وتوثيق موردين أجانب وتجارة دولية وجمارك مصرية (ACI / CargoX / GOEIC).\n"
            "استخرج البيانات التالية من النص أو المستند المرفق وأرجع النتيجة بصيغة JSON فقط:\n"
            '{"supplier_name": "...", "country": "...", "tax_id": "...", "email": "...", "item_or_hs": "...", "risk_assessment": "تقييم مختصر في 3 نقاط"}\n\n'
            f"النص: {user_text}"
        )
        raw = self._call_gemini(prompt, file_bytes=file_bytes, mime_type=mime_type)
        if raw:
            try:
                clean_json = re.sub(r"^```json\s*|\s*```$", "", raw.strip(), flags=re.MULTILINE)
                return json.loads(clean_json)
            except Exception:
                pass
        parts = [p.strip() for p in re.split(r"[|\n،,]", user_text) if p.strip()]
        return {
            "supplier_name": parts[0] if len(parts) >= 1 else "غير محدد",
            "country": parts[1] if len(parts) >= 2 else "غير محددة",
            "tax_id": parts[2] if len(parts) >= 3 else "-",
            "email": "-",
            "item_or_hs": parts[3] if len(parts) >= 4 else (parts[1] if len(parts) == 2 else user_text),
            "risk_assessment": ""
        }

    def check_decree_43(self, item_or_hs: str) -> dict:
        query = item_or_hs.strip().lower()
        clean_digits = re.sub(r"\D", "", query)
        matches = []
        for cat in self.data.get("categories", []):
            matched = False
            if clean_digits:
                for prefix in cat.get("hs_prefixes", []):
                    if clean_digits.startswith(prefix):
                        matched = True
                        break
            if not matched:
                for kw in cat.get("keywords", []):
                    if kw.lower() in query:
                        matched = True
                        break
            if matched:
                matches.append(cat)
        return {"is_regulated": len(matches) > 0, "matches": matches}
    def verify_eu_vies(self, vat_number: str) -> dict:
        clean_vat = re.sub(r"[^A-Za-z0-9]", "", vat_number).upper()
        if len(clean_vat) < 4:
            return {"checked": False}
        country_code = clean_vat[:2]
        number = clean_vat[2:]
        eu_countries = {
            "AT", "BE", "BG", "CY", "CZ", "DE", "DK", "EE", "EL", "ES",
            "FI", "FR", "HR", "HU", "IE", "IT", "LT", "LU", "LV", "MT",
            "NL", "PL", "PT", "RO", "SE", "SI", "SK", "XI"
        }
        if country_code not in eu_countries:
            return {"checked": False}
        base_v = "https://ec." + "europa.eu"
        url = base_v + "/taxation_customs/vies/rest-api/check-vat-number"
        payload = json.dumps({"countryCode": country_code, "vatNumber": number}).encode("utf-8")
        req = urllib.request.Request(
            url,
            data=payload,
            headers={"Content-Type": "application/json", "Accept": "application/json"},
            method="POST"
        )
        try:
            with urllib.request.urlopen(req, timeout=8) as resp:
                result = json.loads(resp.read().decode("utf-8"))
                return {
                    "checked": True,
                    "valid": result.get("valid", False),
                    "name": result.get("name", "غير متوفر"),
                    "address": result.get("address", "غير متوفر").replace("\n", " - ")
                }
        except Exception:
            return {"checked": False}

    def validate_tax_id(self, tax_id: str) -> str:
        if not tax_id or tax_id.strip() in ["-", "لا يوجد", "none", "غير محدد", ""]:
            return "⚠️ لم يُذكر رقم ضريبي (يُنصح بطلب السجل التجاري/الضريبي ومطابقته بالفاتورة)."
        clean_id = re.sub(r"[^A-Za-z0-9]", "", tax_id).upper()
        vies_res = self.verify_eu_vies(clean_id)
        if vies_res.get("checked"):
            if vies_res.get("valid"):
                return (
                    f"✅ **رقم ضريبي أوروبي نشط وموثق (VIES):**\n"
                    f"   • **الاسم المسجل رسمياً:** {vies_res['name']}\n"
                    f"   • **العنوان المسجل:** {vies_res['address']}"
                )
            return "❌ **تحذير خطير:** الرقم الضريبي الأوروبي غير نشط أو غير صحيح في قاعدة بيانات VIES!"
        if HAS_STDNUM and len(clean_id) >= 5:
            cc = clean_id[:2].lower()
            try:
                mod = get_cc_module(cc, "vat") or get_cc_module(cc, "tin")
                if mod:
                    if mod.is_valid(clean_id):
                        return f"✅ صيغة الرقم الضريبي صحيحة هيكلياً ({clean_id})."
                    return f"⚠️ صيغة الرقم الضريبي ({clean_id}) قد تكون غير مكتملة لدولة ({cc.upper()})."
            except Exception:
                pass
        return f"ℹ️ الرقم الضريبي المستخرج: `{tax_id}` — تأكد من مطابقته حرفياً في الفاتورة وشهادة المنشأ."

    def check_email_safety(self, email: str) -> str:
        if not email or "@" not in email:
            return ""
        domain = email.split("@")[-1].lower().strip()
        free_domains = {"gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com", "mail.ru", "yandex.com", "163.com", "126.com", "qq.com"}
        if domain in free_domains:
            return f"⚠️ **تنبيه أمان الإيميل:** المورد يستخدم بريد مجاني (`{email}`) وليس بريد شركة رسمي؛ تأكد من هويته وتجنب التحويل لحساب شخصي."
        return f"✅ **بريد إلكتروني رسمي للشركة:** `{email}`"
    def generate_report(self, info: dict):
        supplier_name = info.get("supplier_name", "غير محدد")
        country = info.get("country", "غير محددة")
        tax_id = info.get("tax_id", "-")
        email = info.get("email", "-")
        item_or_hs = info.get("item_or_hs", "غير محدد")
        risk_ai = info.get("risk_assessment", "").strip()
        decree_res = self.check_decree_43(item_or_hs)
        tax_status = self.validate_tax_id(tax_id)
        email_status = self.check_email_safety(email)
        guidelines = self.data.get("cargox_aci_guidelines", {})
        if decree_res["is_regulated"]:
            cat_lines = [f"   • **الفئة:** {m['category_ar']}\n   • **ملاحظة:** {m['note']}" for m in decree_res["matches"]]
            decree_section = (
                "🚨 **تنبيه قرار 43 لسنة 2016 (GOEIC):**\n"
                "الصنف **خاضع** لتسجيل المصانع/الشركات مالكة العلامات التجارية المؤهلة للتصدير لمصر:\n"
                + "\n".join(cat_lines) +
                "\n⚠️ **إجراء إلزامي:** تأكد من وجود المصنع أو العلامة التجارية في القائمة البيضاء بـ GOEIC قبل التحويل."
            )
        else:
            decree_section = (
                "✅ **موقف قرار 43 (GOEIC):**\n"
                "الصنف غير مدرج بقوائم قرار 43 (مع مراجعة البند الجمركي النهائي لجهات العرض الأخرى)."
            )
        ai_section = f"\n🧠 **التحليل الذكي للمورد والمخاطر:**\n{risk_ai}\n" if risk_ai else ""
        email_line = f"\n{email_status}" if email_status else ""
        email_template = guidelines.get("supplier_email_template_en", "").replace("[Supplier Name]", supplier_name)
        report = (
            f"🛡️ **تقرير فحص وتوثيق المورد الأجنبي (@tarrifabot)**\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"🏢 **المورد:** {supplier_name}\n"
            f"🌍 **الدولة:** {country} | 📦 **الصنف:** {item_or_hs}\n\n"
            f"🧾 **الرقم الضريبي / التسجيل:**\n{tax_status}{email_line}\n"
            f"{ai_section}\n"
            f"{decree_section}\n\n"
            f"{guidelines.get('status_message_ar', '')}"
        )
        return report, email_template


verifier_instance = ForeignSupplierVerifier()


async def cmd_verify_supplier(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["awaiting_supplier"] = True
    msg = (
        "🔍 **فاحص وموثق المورد الأجنبي الذكي (ACI & GOEIC)**\n"
        "━━━━━━━━━━━━━━━━━━━━\n"
        "يمكنك الآن الفحص بأي طريقة تفضلها:\n\n"
        "📎 **1. أرسل صورة أو ملف PDF** للفاتورة المبدئية (Proforma Invoice) أو بطاقة المورد.\n"
        "✍️ **2. أو اكتب البيانات مباشرة** (اسم الشركة، الدولة، الرقم الضريبي، والصنف).\n\n"
        "💡 *سيقوم البوت باستخراج البيانات، فحص الرقم الضريبي، كشف خضوع الصنف لقرار 43، وتجهيز إيميل CargoX فوراً.*"
    )
    kb = InlineKeyboardMarkup([[InlineKeyboardButton("❌ إلغاء الفحص", callback_data="sup_cancel")]])
    if update.message:
        await update.message.reply_text(msg, parse_mode="Markdown", reply_markup=kb)
    elif update.callback_query:
        await update.callback_query.answer()
        await update.callback_query.message.reply_text(msg, parse_mode="Markdown", reply_markup=kb)


async def handle_supplier_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    if query.data == "sup_start":
        await cmd_verify_supplier(update, context)
    elif query.data == "sup_cancel":
        context.user_data["awaiting_supplier"] = False
        await query.answer("تم الإلغاء")
        await query.message.edit_text("✅ تم إلغاء عملية فحص المورد.")
    elif query.data == "sup_get_email":
        await query.answer("جاري تجهيز الإيميل...")
        saved_email = context.user_data.get("last_supplier_email", "")
        if saved_email:
            await query.message.reply_text(
                f"📩 **انسخ الرسالة التالية وأرسلها للمورد الأجنبي:**\n\n`{saved_email}`",
                parse_mode="Markdown"
            )
        else:
            await query.message.reply_text("⚠️ لا يوجد إيميل محفوظ حالياً؛ ابدأ فحص مورد جديد.")


async def handle_supplier_input(update: Update, context: ContextTypes.DEFAULT_TYPE):
    if not context.user_data.get("awaiting_supplier"):
        return
    context.user_data["awaiting_supplier"] = False
    msg = update.message
    wait_msg = await msg.reply_text("⏳ جاري قراءة البيانات وفحص الرقم الضريبي ومطابقة قرار 43 وتقييم المورد...")
    user_text = msg.text or msg.caption or ""
    file_bytes = None
    mime_type = None
    try:
        if msg.photo:
            photo_file = await msg.photo[-1].get_file()
            file_bytes = bytes(await photo_file.download_as_bytearray())
            mime_type = "image/jpeg"
        elif msg.document:
            doc_mime = msg.document.mime_type or ""
            if doc_mime in ["application/pdf", "image/jpeg", "image/png", "image/webp"]:
                doc_file = await msg.document.get_file()
                file_bytes = bytes(await doc_file.download_as_bytearray())
                mime_type = doc_mime
            else:
                await wait_msg.edit_text("⚠️ صيغة الملف غير مدعومة؛ يُرجى إرسال صورة أو ملف PDF أو كتابة البيانات نصياً.")
                return
    except Exception:
        await wait_msg.edit_text("⚠️ تعذر تحميل الملف المرفق؛ حاول إرساله مرة أخرى أو اكتب البيانات نصياً.")
        return

    info = verifier_instance.extract_and_analyze_with_ai(
        user_text=user_text,
        file_bytes=file_bytes,
        mime_type=mime_type
    )
    report, email_template = verifier_instance.generate_report(info)
    context.user_data["last_supplier_email"] = email_template
    kb = InlineKeyboardMarkup([
        [InlineKeyboardButton("📩 نسخ إيميل طلب CargoX للمورد", callback_data="sup_get_email")],
        [InlineKeyboardButton("🔄 فحص مورد آخر", callback_data="sup_start")]
    ])
    try:
        await wait_msg.edit_text(report, parse_mode="Markdown", reply_markup=kb)
    except Exception:
        clean_report = report.replace("*", "").replace("`", "")
        await wait_msg.edit_text(clean_report, reply_markup=kb)
    raise ApplicationHandlerStop

def register(app):
    app.add_handler(CommandHandler(["verify", "supplier"], cmd_verify_supplier), group=-1)
    app.add_handler(CallbackQueryHandler(handle_supplier_callback, pattern="^sup_"), group=-1)
    app.add_handler(
        MessageHandler(
            (filters.TEXT | filters.PHOTO | filters.Document.ALL) & ~filters.COMMAND,
            handle_supplier_input
        ),
        group=-1
    )
