import json
import os
import re
import base64
import urllib.request
import urllib.error

try:
    from stdnum import get_cc_module
    HAS_STDNUM = True
except ImportError:
    HAS_STDNUM = False

from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import CommandHandler, MessageHandler, CallbackQueryHandler, ContextTypes, filters


class ForeignSupplierVerifier:
    def __init__(self, json_path="decree_43_data.json"):
        self.json_path = json_path
        self.data = self._load_data()
        self.gemini_key = os.environ.get("GEMINI_API_KEY", "").strip()

    def _load_data(self):
        if not os.path.exists(self.json_path):
            return {"categories": [], "cargox_aci_guidelines": {}}
        with open(self.json_path, "r", encoding="utf-8") as f:
            return json.load(f)

    def _call_gemini(self, prompt: str, file_bytes: bytes = None, mime_type: str = None) -> str:
        """استدعاء Gemini API لاستخراج البيانات وتحليل الموثوقية"""
        if not self.gemini_key:
            return ""

        base_g = "https://generativelanguage." + "googleapis.com"
        url = base_g + "/v1beta/models/gemini-2.5-flash:generateContent?key=" + self.gemini_key

        parts = [{"text": prompt}]
        if file_bytes and mime_type:
            parts.append({
                "inline_data": {
                    "mime_type": mime_type,
                    "data": base64.b64encode(file_bytes).decode("utf-8")
                }
            })

        payload = json.dumps({
            "contents": [{"parts": parts}],
            "generationConfig": {"temperature": 0.2}
        }).encode("utf-8")

        req = urllib.request.Request(
            url,
            data=payload,
            headers={"Content-Type": "application/json"},
            method="POST"
        )
        try:
            with urllib.request.urlopen(req, timeout=20) as resp:
                res = json.loads(resp.read().decode("utf-8"))
                return res["candidates"][0]["content"]["parts"][0]["text"]
        except Exception:
            return ""

    def extract_and_analyze_with_ai(self, user_text: str = "", file_bytes: bytes = None, mime_type: str = None) -> dict:
        """استخراج بيانات المورد والصنف وتقييم المخاطر بالذكاء الاصطناعي"""
        prompt = (
            "أنت خبير فحص وتوثيق موردين أجانب وتجارة دولية وجمارك مصرية (ACI / CargoX / GOEIC).\n"
            "استخرج البيانات التالية من النص أو المستند المرفق (Proforma Invoice / بطاقة مورد) وأرجع النتيجة بصيغة JSON فقط بدون أي نص إضافي:\n"
            "{\n"
            '  "supplier_name": "اسم الشركة الأجنبية بالإنجليزية أو غير محدد",\n'
            '  "country": "بلد المورد أو غير محددة",\n'
            '  "tax_id": "الرقم الضريبي أو السجل التجاري أو EORI أو -",\n'
            '  "email": "البريد الإلكتروني للمورد إن وجد أو -",\n'
            '  "website": "الموقع الإلكتروني إن وجد أو -",\n'
            '  "item_or_hs": "وصف الصنف المستورد والبند الجمركي إن وجد",\n'
            '  "risk_assessment": "تقييم جمركي وتجاري مختصر في 3 نقاط: مدى منطقية بيانات المورد، تطابق تخصصه مع الصنف، وأي مؤشرات خطر (مثل استخدام إيميل مجاني أو نقص بيانات)"\n'
            "}\n\n"
            f"النص المدخل من المستخدم: {user_text}"
        )

        raw = self._call_gemini(prompt, file_bytes=file_bytes, mime_type=mime_type)
        if raw:
            try:
                clean_json = re.sub(r"^```json\s*|\s*```$", "", raw.strip(), flags=re.MULTILINE)
                return json.loads(clean_json)
            except Exception:
                pass

        # في حال عدم توفر الذكاء الاصطناعي أو تعذره، نستخدم التقسيم اليدوي الذكي
        parts = [p.strip() for p in re.split(r"[|\n،,]", user_text) if p.strip()]
        return {
            "supplier_name": parts[0] if len(parts) >= 1 else "غير محدد",
            "country": parts[1] if len(parts) >= 2 else "غير محددة",
            "tax_id": parts[2] if len(parts) >= 3 else "-",
            "email": "-",
            "website": "-",
            "item_or_hs": parts[3] if len(parts) >= 4 else (parts[1] if len(parts) == 2 else user_text),
            "risk_assessment": ""
        }

    def check_decree_43(self, item_or_hs: str) -> dict:
        """فحص ما إذا كان الصنف أو البند الجمركي خاضعاً لقرار 43 لسنة 2016"""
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
        """التحقق الفوري من الرقم الضريبي الأوروبي عبر VIES API الرسمي"""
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


        payload = json.dumps({
            "countryCode": country_code,
            "vatNumber": number
        }).encode("utf-8")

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
        """التحقق الشامل من الرقم الضريبي"""
        if not tax_id or tax_id.strip() in ["-", "لا يوجد", "none", "غير محدد", ""]:
            return "⚠️ لم يُذكر رقم ضريبي (يُنصح بطلب السجل التجاري/الضريبي ومطابقته بالفاتورة قبل التعاقد)."

        clean_id = re.sub(r"[^A-Za-z0-9]", "", tax_id).upper()

        vies_res = self.verify_eu_vies(clean_id)
        if vies_res.get("checked"):
            if vies_res.get("valid"):
                return (
                    f"✅ **رقم ضريبي أوروبي نشط وموثق (VIES):**\n"
                    f"   • **الاسم المسجل رسمياً:** {vies_res['name']}\n"
                    f"   • **العنوان المسجل:** {vies_res['address']}"
                )
            else:
                return "❌ **تحذير خطير:** الرقم الضريبي الأوروبي غير نشط أو غير صحيح في قاعدة بيانات VIES!"

        if HAS_STDNUM and len(clean_id) >= 5:
            cc = clean_id[:2].lower()
            try:
                mod = get_cc_module(cc, "vat") or get_cc_module(cc, "tin")
                if mod:
                    if mod.is_valid(clean_id):
                        return f"✅ صيغة الرقم الضريبي صحيحة هيكلياً ({clean_id})."
                    else:
                        return f"⚠️ صيغة الرقم الضريبي ({clean_id}) قد تكون غير مكتملة لدولة ({cc.upper()})."
            except Exception:
                pass

        return f"ℹ️ الرقم الضريبي المستخرج: `{tax_id}` — تأكد من مطابقته حرفياً في الفاتورة وشهادة المنشأ."

    def check_email_safety(self, email: str) -> str:
        """فحص أمان البريد الإلكتروني للمورد"""
        if not email or "@" not in email:
            return ""
        domain = email.split("@")[-1].lower().strip()
        free_domains = {"gmail.com", "yahoo.com", "hotmail.com", "outlook.com", "aol.com", "mail.ru", "yandex.com", "163.com", "126.com", "qq.com"}
        if domain in free_domains:
            return f"⚠️ **تنبيه أمان الإيميل:** المورد يستخدم بريد مجاني (`{email}`) وليس بريد شركة رسمي؛ تأكد من هويته وتجنب تحويل أي مبالغ إلا لحساب بنكي باسم الشركة الرسمي."
        return f"✅ **بريد إلكتروني رسمي للشركة:** `{email}`"

        def generate_report(self, info: dict) -> tuple:
            """توليد التقرير الجمركي الشامل + نص الإيميل الجاهز"""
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
    ai_section = f"\n🧠 التحليل الذكي للمورد والمخاطر:\n{risk_ai}\n" if risk_ai else ""
    email_line = f"\n{email_status}" if email_status else ""
    email_template = guidelines.get("supplier_email_template_en", "").replace("[Supplier Name]", supplier_name)
    report = (
    f"🛡️ تقرير فحص وتوثيق المورد الأجنبي (@tarrifabot)\n"
    f"━━━━━━━━━━━━━━━━━━━━\n"
    f"🏢 المورد: {supplier_name}\n"
    f"🌍 الدولة: {country} | 📦 الصنف: {item_or_hs}\n\n"
    f"🧾 الرقم الضريبي / التسجيل:\n{tax_status}{email_line}\n"
    f"{ai_section}\n"
    f"{decree_section}\n\n"
    f"{guidelines.get('status_message_ar', '')}"
    )
    return report, email_template

# --- إعدادات التفاعل مع البوت ---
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
