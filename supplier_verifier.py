import json
import os
import re
import urllib.request
import urllib.error

try:
    from stdnum import get_cc_module
    import stdnum.eu.vat as eu_vat
    HAS_STDNUM = True
except ImportError:
    HAS_STDNUM = False


class ForeignSupplierVerifier:
    def __init__(self, json_path="decree_43_data.json"):
        self.json_path = json_path
        self.data = self._load_data()

    def _load_data(self):
        if not os.path.exists(self.json_path):
            return {"categories": [], "cargox_aci_guidelines": {}}
        with open(self.json_path, "r", encoding="utf-8") as f:
            return json.load(f)

    def check_decree_43(self, item_or_hs: str) -> dict:
        """فحص ما إذا كان الصنف أو البند الجمركي خاضعاً لقرار 43 لسنة 2016"""
        query = item_or_hs.strip().lower()
        clean_digits = re.sub(r"\D", "", query)
        matches = []

        for cat in self.data.get("categories", []):
            matched = False
            # 1. الفحص بالبند الجمركي (HS Prefix)
            if clean_digits:
                for prefix in cat.get("hs_prefixes", []):
                    if clean_digits.startswith(prefix):
                        matched = True
                        break

            # 2. الفحص بالكلمات المفتاحية (عربي / إنجليزي)
            if not matched:
                for kw in cat.get("keywords", []):
                    if kw.lower() in query:
                        matched = True
                        break

            if matched:
                matches.append(cat)

        if matches:
            return {
                "is_regulated": True,
                "matches": matches
            }
        return {"is_regulated": False, "matches": []}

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

        url = "https://europa.eu"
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
            return {"checked": False, "error": "تعذر الاتصال بخادم VIES الأوروبي حالياً"}

    def validate_tax_id(self, tax_id: str) -> str:
        """التحقق الشامل من الرقم الضريبي"""
        if not tax_id or tax_id.strip() in ["-", "لا يوجد", "none", ""]:
            return "⚠️ لم يتم إدخال رقم ضريبي للمورد (يُنصح بطلبه ومطابقته بالفاتورة)."

        clean_id = re.sub(r"[^A-Za-z0-9]", "", tax_id).upper()

        # محاولة الفحص الأوروبي المباشر VIES
        vies_res = self.verify_eu_vies(clean_id)
        if vies_res.get("checked"):
            if vies_res.get("valid"):
                return (
                    f"✅ **رقم ضريبي أوروبي نشط وموثق (VIES):**\n"
                    f"   • **الاسم المسجل رسمياً:** {vies_res['name']}\n"
                    f"   • **العنوان المسجل:** {vies_res['address']}"
                )
            else:
                return "❌ **تحذير:** الرقم الضريبي الأوروبي غير نشط أو غير صحيح في قاعدة بيانات VIES!"

        # الفحص الهيكلي عبر stdnum لباقي الدول
        if HAS_STDNUM and len(clean_id) >= 5:
            cc = clean_id[:2].lower()
            try:
                mod = get_cc_module(cc, "vat") or get_cc_module(cc, "tin")
                if mod:
                    if mod.is_valid(clean_id):
                        return f"✅ صيغة الرقم الضريبي صحيحة هيكلياً ({clean_id})."
                    else:
                        return f"⚠️ صيغة الرقم الضريبي ({clean_id}) قد تكون غير مكتملة أو غير مطابقة لدولة ({cc.upper()})."
            except Exception:
                pass

        return f"ℹ️ تم استلام الرقم الضريبي (`{tax_id}`) — يُرجى التأكد من مطابقته حرفياً في الفاتورة وشهادة المنشأ."

    def generate_report(self, supplier_name: str, country: str, tax_id: str, item_or_hs: str) -> str:
        """توليد التقرير الجمركي الشامل للمستورد"""
        decree_res = self.check_decree_43(item_or_hs)
        tax_status = self.validate_tax_id(tax_id)
        guidelines = self.data.get("cargox_aci_guidelines", {})

        # قسم قرار 43
        if decree_res["is_regulated"]:
            cat_lines = []
            for m in decree_res["matches"]:
                cat_lines.append(f"   • **الفئة:** {m['category_ar']}\n   • **ملاحظة:** {m['note']}")
            decree_section = (
                "🚨 **تنبيه هام (قرار 43 لسنة 2016 - GOEIC):**\n"
                "الصنف المذكور **خاضع** لقرار تسجيل المصانع والشركات مالكة العلامات التجارية المؤهلة للتصدير لمصر:\n"
                + "\n".join(cat_lines) +
                "\n⚠️ **إجراء إلزامي:** تأكد قبل تحويل أي مبالغ من إدراج المصنع أو العلامة التجارية في القائمة المعتمدة بهيئة الرقابة على الصادرات والواردات."
            )
        else:
            decree_section = (
                "✅ **موقف قرار 43 (GOEIC):**\n"
                "وفقاً للبيانات المدخلة، الصنف غير مدرج ضمن قوائم قرار 43 (مع مراجعة البند الجمركي النهائي للتأكد من عدم وجود جهات عرض رقابية أخرى)."
            )

        # تجهيز الإيميل الإنجليزي باسم المورد
        email_template = guidelines.get("supplier_email_template_en", "").replace("[Supplier Name]", supplier_name)

        report = (
            f"🛡️ **تقرير فحص وتوثيق المورد الأجنبي (@tarrifabot)**\n"
            f"━━━━━━━━━━━━━━━━━━━━\n"
            f"🏢 **المورد:** {supplier_name} | 🌍 **الدولة:** {country}\n"
            f"📦 **الصنف / البند:** {item_or_hs}\n\n"
            f"🧾 **حالة الرقم الضريبي / التسجيل:**\n{tax_status}\n\n"
            f"{decree_section}\n\n"
            f"{guidelines.get('status_message_ar', '')}\n\n"
            f"📩 **رسالة جاهزة لإرسالها للمورد (انسخها وأرسلها):**\n"
            f"```text\n{email_template}\n```"
        )
        return report
