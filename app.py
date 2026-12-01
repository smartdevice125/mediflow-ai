from datetime import datetime
import io
import qrcode
import os
import re
import socket
import time
from datetime import datetime
import streamlit as st

try:
    from google import genai
    GENAI_AVAILABLE = True
except ImportError:
    GENAI_AVAILABLE = False

try:
    from openpyxl import Workbook, load_workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

try:
    from docx import Document
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False

st.set_page_config(
    page_title="MediFlow AI — Clinical & AI Suite",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="expanded",
)

ACCESS_PIN = "2004"
EXCEL_FILE = "mediflow_data.xlsx"
WORD_FILE = "mediflow_report.docx"

if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "doctor_name" not in st.session_state:
    st.session_state.doctor_name = "د. اوس"
if "gemini_api_key" not in st.session_state:
    st.session_state.gemini_api_key = os.getenv("GEMINI_API_KEY", "")
if "records" not in st.session_state:
    st.session_state.records = []
if "last_dose_result" not in st.session_state:
    st.session_state.last_dose_result = None
if "messages" not in st.session_state:
    st.session_state.messages = []


def get_local_ip() -> str:
   return "" 


def inject_modern_theme():
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');

        html, body, [class*="css"] {
            font-family: 'Cairo', sans-serif;
            direction: RTL;
        }

        .stApp {
            background: radial-gradient(circle at top right, #132238 0%, #0b1120 48%, #070b14 100%);
            color: #f1f5f9;
        }

        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #090e1a 100%);
            border-left: 1px solid rgba(148, 163, 184, 0.16);
        }

        .hero-card {
            background: linear-gradient(135deg, rgba(14, 165, 233, 0.16), rgba(99, 102, 241, 0.14));
            border: 1px solid rgba(125, 211, 252, 0.25);
            border-radius: 20px;
            padding: 22px 26px;
            margin-bottom: 18px;
            box-shadow: 0 18px 40px rgba(0, 0, 0, 0.35);
        }

        .hero-title {
            font-size: 1.75rem;
            font-weight: 800;
            margin: 0 0 6px 0;
            color: #ffffff;
        }

        .hero-sub {
            color: #cbd5e1;
            font-size: 0.98rem;
            margin: 0;
        }

        .glass-panel {
            background: rgba(15, 23, 42, 0.78);
            border: 1px solid rgba(148, 163, 184, 0.18);
            border-radius: 18px;
            padding: 20px;
            margin-bottom: 16px;
            box-shadow: 0 12px 28px rgba(0, 0, 0, 0.28);
        }

        .metric-pill {
            background: rgba(30, 41, 59, 0.85);
            border: 1px solid rgba(148, 163, 184, 0.2);
            border-radius: 14px;
            padding: 12px 14px;
            text-align: center;
        }

        .metric-label {
            font-size: 0.82rem;
            color: #94a3b8;
            margin-bottom: 4px;
        }

        .metric-val {
            font-size: 1.15rem;
            font-weight: 700;
            color: #38bdf8;
        }

        .dose-box-amount {
            background: rgba(16, 185, 129, 0.16);
            border-right: 4px solid #34d399;
            border-radius: 12px;
            padding: 16px 18px;
            margin-bottom: 10px;
            color: #d1fae5;
            font-size: 1.08rem;
        }

        .dose-box-note {
            background: rgba(14, 165, 233, 0.12);
            border-right: 4px solid #38bdf8;
            border-radius: 12px;
            padding: 12px 16px;
            color: #e0f2fe;
        }

        .stButton > button {
            border-radius: 12px !important;
            font-weight: 700 !important;
            padding: 0.58rem 1rem !important;
            transition: all 0.2s ease !important;
        }

        .stButton > button:hover {
            transform: translateY(-1px);
        }

        div[data-testid="stChatMessage"] {
            border-radius: 16px;
            padding: 10px 14px;
            margin-bottom: 8px;
            border: 1px solid rgba(148, 163, 184, 0.14);
            background: rgba(15, 23, 42, 0.72);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


inject_modern_theme()


def determine_dose_quantity_only(age: int, weight: float, temp: float, note: str = "") -> dict:
    # حساب الكمية فقط حسب الوزن والعمر والحرارة
    if temp < 36.0:
        dose_amount = "0 mg"
        basis = f"الحرارة منخفضة ({temp}°C) — لا تُعطى جرعة خافض حرارة"
    elif temp < 38.0:
        dose_amount = "0 mg"
        basis = f"الحرارة ضمن الحدود الطبيعية ({temp}°C) — لا حاجة لجرعة خافض حرارة"
    else:
        raw_mg = round(weight * 12.0, 1)
        max_single_dose = 1000.0 if age >= 12 else 500.0
        final_mg = min(raw_mg, max_single_dose)
        age_cap_label = "حد أقصى للجرعة الواحدة 1000 mg (عمر 12+)" if age >= 12 else "حد أقصى للجرعة الواحدة 500 mg (عمر أقل من 12)"
        dose_amount = f"{final_mg} mg"
        basis = f"حرارة مرتفعة ({temp}°C) | وزن {weight} كغم | عمر {age} سنة ({age_cap_label})"

    summary = f"العمر: {age} سنة | الوزن: {weight} كغم | الحرارة: {temp}°C | كمية الجرعة: {dose_amount} | {basis}"
    if note.strip():
        summary += f" | ملاحظة: {note.strip()}"

    return {
        "dose_amount": dose_amount,
        "basis": basis,
        "summary": summary,
    }


def ask_gemini_clean(
    prompt: str,
    api_key: str,
    history: list[dict],
    name: str,
    age: int,
    weight: float,
    temp: float,
    last_dose: dict | None,
) -> str:
    key = api_key.strip()
    if key and GENAI_AVAILABLE:
        try:
            client = genai.Client(api_key=key)

            context_lines = [
                f"أنت مساعد ذكي ضمن تطبيق MediFlow AI. الطبيب/المستخدم الحالي: {name}.",
                f"البيانات الحالية في الواجهة العلوية: العمر={age} سنة، الوزن={weight} كغم، الحرارة={temp}°C.",
            ]
            if last_dose:
                context_lines.append(
                    f"آخر كمية جرعة محددة: {last_dose['dose_amount']} ({last_dose['basis']})."
                )

            recent_history = history[-6:]
            conversation_text = "\n".join(context_lines) + "\n\nسجل المحادثة:\n"
            for m in recent_history:
                role_label = "المستخدم" if m["role"] == "user" else "المساعد"
                conversation_text += f"{role_label}: {m['content']}\n"
            conversation_text += f"المستخدم: {prompt}\nالمساعد:"

            discovered_models = []
            try:
                for m in client.models.list():
                    m_name = getattr(m, "name", "")
                    if m_name:
                        clean = m_name.replace("models/", "")
                        low_c = clean.lower()
                        if "gemini" in low_c and not any(x in low_c for x in ["embedding", "imagen", "veo", "aqa"]):
                            discovered_models.append(clean)
            except Exception as list_err:
                return f"خطأ أثناء جلب النماذج: {str(list_err)[:220]}"

            candidates = []
            for preferred in ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-1.5-flash"]:
                if preferred in discovered_models and preferred not in candidates:
                    candidates.append(preferred)
            for item in discovered_models:
                if item not in candidates:
                    candidates.append(item)
            if not candidates:
                candidates = ["gemini-2.5-flash", "gemini-2.0-flash"]

            last_err_text = ""
            for model_name in candidates[:5]:
                for _ in range(2):
                    try:
                        response = client.models.generate_content(
                            model=model_name,
                            contents=conversation_text,
                        )
                        if response and getattr(response, "text", None):
                            return response.text.strip()
                    except Exception as e:
                        last_err_text = f"[{model_name}] {str(e)}"
                        if "503" in last_err_text or "UNAVAILABLE" in last_err_text:
                            time.sleep(1.0)
                            continue
                        break

            return f"فشل الاتصال بالنماذج. آخر تفصيل: {last_err_text[:220]}"

        except Exception as outer_err:
            return f"خطأ غير متوقع في Gemini: {str(outer_err)[:220]}"

    math_match = re.fullmatch(
        r"\s*([0-9]+(?:\.[0-9]+)?)\s*([\+\-\*\/])\s*([0-9]+(?:\.[0-9]+)?)\s*",
        prompt.strip().lower(),
    )
    if math_match:
        a, op, b = float(math_match.group(1)), math_match.group(2), float(math_match.group(3))
        if op == "+":
            return f"الناتج: **{a + b}**"
        if op == "-":
            return f"الناتج: **{a - b}**"
        if op == "*":
            return f"الناتج: **{a * b}**"
        return f"الناتج: **{'غير معرف' if b == 0 else round(a / b, 4)}**"

    return "أدخل مفتاح Gemini API من الشريط الجانبي لتفعيل محادثة Gemini."


def save_to_excel(row: dict) -> str:
    headers = ["اسم الدكتور", "الوقت", "العمر", "الوزن (كغم)", "الحرارة (°C)", "كمية الجرعة", "الأساس الحسابي", "الملخص"]
    values = [
        row["name"],
        row["time"],
        row["age"],
        row["weight"],
        row["temp"],
        row["dose_amount"],
        row["basis"],
        row["summary"],
    ]

    if not OPENPYXL_AVAILABLE:
        return ""

    if os.path.exists(EXCEL_FILE):
        wb = load_workbook(EXCEL_FILE)
        ws = wb.active
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = "MediFlow Records"
        ws.append(headers)

    ws.append(values)
    wb.save(EXCEL_FILE)
    return os.path.abspath(EXCEL_FILE)


def save_to_word(records: list) -> str:
    if not DOCX_AVAILABLE:
        return ""

    doc = Document()
    doc.add_heading("تقرير MediFlow AI", level=1)

    headers = ["اسم الدكتور", "الوقت", "العمر", "الوزن", "الحرارة", "كمية الجرعة", "الأساس الحسابي"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"

    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h

    for r in records:
        cells = table.add_row().cells
        cells[0].text = str(r["name"])
        cells[1].text = str(r["time"])
        cells[2].text = str(r["age"])
        cells[3].text = str(r["weight"])
        cells[4].text = str(r["temp"])
        cells[5].text = str(r["dose_amount"])
        cells[6].text = str(r["basis"])

    doc.save(WORD_FILE)
    return os.path.abspath(WORD_FILE)


# ===================== شاشة تسجيل الدخول بالرمز السري 2004 واسم الدكتور =====================
if not st.session_state.authenticated:
    st.markdown(
        """
        <div class="hero-card" style="text-align:center; max-width:680px; margin: 28px auto 18px auto;">
            <p class="hero-title">🩺 MediFlow AI</p>
            <p class="hero-sub">بوابة الدخول الطبي — أدخل اسم الدكتور والرمز السري للمتابعة</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    _, center_col, _ = st.columns([1, 1.35, 1])
    with center_col:
        st.markdown('<div class="glass-panel">', unsafe_allow_html=True)
        st.markdown("### 🔐 تسجيل دخول الطبيب")

        doc_input = st.text_input(
            "اسم الدكتور",
            value=st.session_state.doctor_name,
            placeholder="مثال: د. علي حسن",
        )
        pin_input = st.text_input(
            "الرمز السري للدخول",
            value="",
            type="password",
            placeholder="أدخل الرمز السري",
            max_chars=10,
        )
        key_input_login = st.text_input(
            "مفتاح Gemini API (اختياري هنا ويمكن إضافته أو تعديله لاحقاً)",
            value=st.session_state.gemini_api_key,
            type="password",
        )

        if st.button("دخول إلى النظام", type="primary", use_container_width=True):
            if pin_input.strip() == ACCESS_PIN:
                clean_doc = doc_input.strip()
                if not clean_doc:
                    clean_doc = "دكتور"
                elif not clean_doc.startswith(("د.", "د ", "دكتور")):
                    clean_doc = f"د. {clean_doc}"
                st.session_state.doctor_name = clean_doc
                st.session_state.gemini_api_key = key_input_login.strip()
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("الرمز السري غير صحيح؛ يرجى إدخال الرمز المعتمد لفتح الموقع.")

        st.markdown("</div>", unsafe_allow_html=True)

else:
    local_ip = get_local_ip()

    # ===================== ترويسة علوية متطورة =====================
    st.markdown(
        f"""
        <div class="hero-card">
            <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
                <div>
                    <p class="hero-title">🩺 MediFlow AI — {st.session_state.doctor_name}</p>
                    <p class="hero-sub">نظام تحديد كمية الجرعة وتقارير Excel / Word ومساعد Gemini التفاعلي</p>
                </div>
            </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    m1, m2, m3, m4 = st.columns(4)
    with m1:
        st.markdown(
            f'<div class="metric-pill"><div class="metric-label">الطبيب المناوب</div><div class="metric-val">{st.session_state.doctor_name}</div></div>',
            unsafe_allow_html=True,
        )
    with m2:
        st.markdown(
            f'<div class="metric-pill"><div class="metric-label">السجلات المحفوظة</div><div class="metric-val">{len(st.session_state.records)}</div></div>',
            unsafe_allow_html=True,
        )
    with m3:
        ai_status = "متصل وجاهز" if st.session_state.gemini_api_key.strip() else "بانتظار المفتاح"
        st.markdown(
            f'<div class="metric-pill"><div class="metric-label">حالة Gemini</div><div class="metric-val">{ai_status}</div></div>',
            unsafe_allow_html=True,
        )
    with m4:
        st.markdown(
            f'<div class="metric-pill"><div class="metric-label">منفذ الشبكة</div><div class="metric-val">متصل</div></div>',
            unsafe_allow_html=True,
        )

    st.write("")

    with st.sidebar:
        st.markdown("### ⚙️ لوحة التحكم والإعدادات")
        updated_doc_name = st.text_input("اسم الدكتور", value=st.session_state.doctor_name)
        if updated_doc_name.strip():
            st.session_state.doctor_name = updated_doc_name.strip()

        new_key = st.text_input(
            "مفتاح Gemini API",
            value=st.session_state.gemini_api_key,
            type="password",
        )
        st.session_state.gemini_api_key = new_key

        st.markdown("---")
        if st.button("🧹 مسح سجل الدردشة", use_container_width=True):
            st.session_state.messages = []
            st.rerun()

        if st.button("🔒 قفل النظام / تسجيل خروج", use_container_width=True):
            st.session_state.authenticated = False
            st.rerun()
# --- باركود تحت زر قفل النظام داخل الشريط الجانبي ---
 # --- باركود تحت زر قفل النظام داخل الشريط الجانبي ---
    _qr_doctor = (
        st.session_state.get("doctor_name")
        or st.session_state.get("dr_name")
        or st.session_state.get("nurse_name")
        or locals().get("doctor_name")
        or locals().get("dr_name")
        or locals().get("nurse_name")
        or "-"
    )

    _qr_time = (
        st.session_state.get("time")
        or st.session_state.get("duration")
        or st.session_state.get("duration_min")
        or st.session_state.get("duration_hours")
        or st.session_state.get("time_min")
        or st.session_state.get("hours")
        or st.session_state.get("minutes")
        or st.session_state.get("infusion_time")
        or st.session_state.get("period")
        or locals().get("time")
        or locals().get("duration")
        or locals().get("duration_min")
        or locals().get("duration_hours")
        or locals().get("time_min")
        or locals().get("hours")
        or locals().get("minutes")
        or locals().get("infusion_time")
        or locals().get("period")
        or ""
    )
    if str(_qr_time).strip() == "":
        _qr_time = datetime.now().strftime("%I:%M %p")

    _qr_dose = (
        st.session_state.get("dose")
        or st.session_state.get("dose_rate")
        or st.session_state.get("flow_rate")
        or st.session_state.get("drops_per_min")
        or st.session_state.get("volume_ml")
        or locals().get("dose")
        or locals().get("dose_rate")
        or locals().get("flow_rate")
        or locals().get("drops_per_min")
        or locals().get("volume_ml")
        or "-"
    )

    _raw_temp = (
        st.session_state.get("temperature")
        or st.session_state.get("temp")
        or locals().get("temperature")
        or locals().get("temp")
    )

    _qr_notes = (
        st.session_state.get("notes")
        or st.session_state.get("note")
        or locals().get("notes")
        or locals().get("note")
        or ""
    )

    try:
        if _raw_temp is not None and str(_raw_temp).strip() != "":
            _t_val = float(str(_raw_temp).replace("°C", "").strip())
            _temp_status = (
                f"حرارة مرتفعة ({_t_val}°C)"
                if _t_val >= 37.5
                else f"حرارة طبيعية ({_t_val}°C)"
            )
            _qr_notes = f"{_qr_notes} | {_temp_status}".strip(" |")
    except Exception:
        pass

    if not _qr_notes:
        _qr_notes = "-"

    _qr_summary = (
        f"MediFlow AI\n"
        f"Doctor: {_qr_doctor}\n"
        f"Time: {_qr_time}\n"
        f"Dose: {_qr_dose}\n"
        f"Notes: {_qr_notes}"
    )

    try:
        _qr_img = qrcode.make(_qr_summary)
        _qr_buf = io.BytesIO()
        _qr_img.save(_qr_buf, format="PNG")
        _qr_buf.seek(0)
        st.image(_qr_buf, caption="امسح الباركود لعرض بيانات الجرعة", width=165)
    except Exception as _qr_err:
        st.caption(f"تعذر توليد رمز QR: {_qr_err}")
    # ===================== القسم العلوي: تحديد كمية الجرعة + حفظ المعلومات منفصل =====================
    st.markdown('<div class="glass-panel">', unsafe_allow_html=True)
    st.markdown("### 💊 القسم الأول: تحديد كمية الجرعة وحفظ المعلومات")
    c_in, c_out = st.columns([1, 1.25], gap="large")

    with c_in:
        age = st.number_input("العمر (سنة)", min_value=1, max_value=120, value=22)
        weight = st.number_input("الوزن (كغم)", min_value=1.0, max_value=300.0, value=70.0, step=0.5)
        temp = st.number_input("درجة الحرارة (°C)", min_value=30.0, max_value=45.0, value=38.2, step=0.1)
        note = st.text_input("ملاحظة إضافية (اختياري)", placeholder="ملاحظات إضافية...")

        # الزر الأول: تحديد كمية الجرعة فقط
        if st.button("تحديد كمية الجرعة", type="primary", use_container_width=True):
            st.session_state.last_dose_result = determine_dose_quantity_only(age, weight, temp, note)
            st.success("تم تحديد كمية الجرعة حسب الوزن والعمر والحرارة.")

        # الزر الثاني: حفظ المعلومات منفصل عنه تماماً
        if st.button("حفظ المعلومات", use_container_width=True):
            current_dose = st.session_state.last_dose_result or determine_dose_quantity_only(age, weight, temp, note)
            st.session_state.last_dose_result = current_dose

            row = {
                "name": st.session_state.doctor_name,
                "time": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                "age": age,
                "weight": weight,
                "temp": temp,
                "dose_amount": current_dose["dose_amount"],
                "basis": current_dose["basis"],
                "summary": current_dose["summary"],
            }
            st.session_state.records.append(row)
            excel_path = save_to_excel(row)

            st.success("تم حفظ المعلومات بنجاح.")
            if excel_path:
                st.caption(f"ملف Excel: {excel_path}")

    with c_out:
        st.markdown("#### 📋 كمية الجرعة المحددة")
        if st.session_state.last_dose_result:
            d = st.session_state.last_dose_result
            st.markdown(
                f'<div class="dose-box-amount"><b>كمية الجرعة:</b> {d["dose_amount"]}</div>',
                unsafe_allow_html=True,
            )
            st.markdown(
                f'<div class="dose-box-note"><b>الاعتماد الحسابي:</b><br>{d["basis"]}</div>',
                unsafe_allow_html=True,
            )
            st.caption(d["summary"])
        else:
            st.info("أدخل الوزن والعمر ودرجة الحرارة واضغط **تحديد كمية الجرعة** لعرض الكمية فقط.")

    if st.session_state.records:
        st.markdown("#### 📊 سجل المعلومات المحفوظة")
        st.dataframe(st.session_state.records, use_container_width=True)

        b1, b2 = st.columns(2)
        with b1:
            if os.path.exists(EXCEL_FILE):
                with open(EXCEL_FILE, "rb") as f:
                    st.download_button(
                        "📥 تحميل ملف Excel (.xlsx)",
                        data=f.read(),
                        file_name=EXCEL_FILE,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True,
                    )
        with b2:
            if st.button("📄 تصدير جدول Word (.docx)", use_container_width=True):
                word_path = save_to_word(st.session_state.records)
                if word_path:
                    st.success(f"تم إنشاء ملف Word: {word_path}")
                    with open(word_path, "rb") as wf:
                        st.download_button(
                            "📥 تحميل ملف Word (.docx)",
                            data=wf.read(),
                            file_name=WORD_FILE,
                            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                            use_container_width=True,
                        )

    st.markdown("</div>", unsafe_allow_html=True)

    # ===================== القسم السفلي: شات محادثة Gemini =====================
    st.markdown('<div class="glass-panel">', unsafe_allow_html=True)
    st.markdown("### 🤖 القسم الثاني: شات محادثة Gemini")

    if not st.session_state.gemini_api_key.strip():
        st.warning("أدخل مفتاح Gemini API في الشريط الجانبي لتفعيل محادثة Gemini.")

    for m in st.session_state.messages:
        with st.chat_message(m["role"]):
            st.markdown(m["content"])

    chat_prompt = st.chat_input("اكتب رسالتك هنا...")
    if chat_prompt:
        st.session_state.messages.append({"role": "user", "content": chat_prompt})
        reply = ask_gemini_clean(
            prompt=chat_prompt,
            api_key=st.session_state.gemini_api_key,
            history=st.session_state.messages,
            name=st.session_state.doctor_name,
            age=age,
            weight=weight,
            temp=temp,
            last_dose=st.session_state.last_dose_result,
        )
        st.session_state.messages.append({"role": "assistant", "content": reply})
        st.rerun()

    st.markdown("</div>", unsafe_allow_html=True)
import io, qrcode  # أضفه مع بقية الاستيرادات في الأعلى

# --- إضافة رمز QR فقط ---
# --- باركود مرتبط بتحديد الجرعة ---
_qr_doctor = (
    st.session_state.get("doctor_name")
    or st.session_state.get("dr_name")
    or st.session_state.get("nurse_name")
    or locals().get("doctor_name")
    or locals().get("dr_name")
    or locals().get("nurse_name")
    or "-"
)

_qr_time = (
    st.session_state.get("duration")
    or st.session_state.get("duration_min")
    or st.session_state.get("time_min")
    or st.session_state.get("infusion_time")
    or locals().get("duration")
    or locals().get("duration_min")
    or locals().get("time_min")
    or locals().get("infusion_time")
    or "-"
)

_qr_dose = (
    st.session_state.get("dose")
    or st.session_state.get("dose_rate")
    or st.session_state.get("flow_rate")
    or st.session_state.get("drops_per_min")
    or st.session_state.get("volume_ml")
    or locals().get("dose")
    or locals().get("dose_rate")
    or locals().get("flow_rate")
    or locals().get("drops_per_min")
    or locals().get("volume_ml")
    or "-"
)

_raw_temp = (
    st.session_state.get("temperature")
    or st.session_state.get("temp")
    or locals().get("temperature")
    or locals().get("temp")
)

_qr_notes = (
    st.session_state.get("notes")
    or st.session_state.get("note")
    or locals().get("notes")
    or locals().get("note")
    or ""
)

try:
    if _raw_temp is not None and str(_raw_temp).strip() != "":
        _t_val = float(str(_raw_temp).replace("°C", "").strip())
        _temp_status = f"حرارة مرتفعة ({_t_val}°C)" if _t_val >= 37.5 else f"حرارة طبيعية ({_t_val}°C)"
        _qr_notes = f"{_qr_notes} | {_temp_status}".strip(" |")
except Exception:
    pass

if not _qr_notes:
    _qr_notes = "-"

_qr_summary = (
    f"MediFlow AI\n"
    f"Doctor: {_qr_doctor}\n"
    f"Time: {_qr_time}\n"
    f"Dose: {_qr_dose}\n"
    f"Notes: {_qr_notes}"
)

_qr_image = qrcode.make(_qr_summary)
_qr_buffer = io.BytesIO()
_qr_image.save(_qr_buffer, format="PNG")
_qr_buffer.seek(0)
st.image(_qr_buffer, caption="امسح الباركود لعرض بيانات الجرعة", width=180)
