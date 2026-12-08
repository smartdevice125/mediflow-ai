import os
import re
import socket
import time
from datetime import datetime
import streamlit as st
import streamlit.components.v1 as components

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
    initial_sidebar_state="collapsed",
)

ACCESS_PIN = "2004"
EXCEL_FILE = "mediflow_data_v2.xlsx"
WORD_FILE = "mediflow_report.docx"
GEMINI_HARDCODED_KEY = ""


def resolve_gemini_key(explicit_key: str = "") -> str:
    secret_key = ""
    try:
        if "GEMINI_API_KEY" in st.secrets:
            secret_key = str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        secret_key = ""

    env_key = os.getenv("GEMINI_API_KEY", "").strip()
    hardcoded = GEMINI_HARDCODED_KEY.strip()
    if hardcoded == "ضع_مفتاح_GEMINI_هنا":
        hardcoded = ""

    for candidate in [secret_key, env_key, (explicit_key or "").strip(), hardcoded]:
        if candidate:
            return candidate
    return ""


if "authenticated" not in st.session_state:
    st.session_state.authenticated = False
if "doctor_name" not in st.session_state:
    st.session_state.doctor_name = "د. اوس"
if "gemini_api_key" not in st.session_state:
    st.session_state.gemini_api_key = resolve_gemini_key()
if "records" not in st.session_state:
    st.session_state.records = []
if "last_dose_result" not in st.session_state:
    st.session_state.last_dose_result = None
if "messages" not in st.session_state:
    st.session_state.messages = []
if "nurse_shift_start" not in st.session_state:
    st.session_state.nurse_shift_start = time.time()
if "nurse_shift_owner" not in st.session_state:
    st.session_state.nurse_shift_owner = ""
if "nurse_shift_paused" not in st.session_state:
    st.session_state.nurse_shift_paused = False
if "nurse_shift_paused_sec" not in st.session_state:
    st.session_state.nurse_shift_paused_sec = 0


def get_shift_elapsed_seconds() -> int:
    active_doctor = st.session_state.doctor_name.strip()
    if active_doctor and active_doctor != st.session_state.nurse_shift_owner:
        st.session_state.nurse_shift_owner = active_doctor
        st.session_state.nurse_shift_start = time.time()
        st.session_state.nurse_shift_paused = False
        st.session_state.nurse_shift_paused_sec = 0

    if st.session_state.nurse_shift_paused:
        return max(0, int(st.session_state.nurse_shift_paused_sec))
    return max(0, int(time.time() - st.session_state.nurse_shift_start))


def format_shift_duration(seconds: int) -> str:
    sec = max(0, int(seconds))
    mins, secs = divmod(sec, 60)
    hrs, mins = divmod(mins, 60)
    return f"{hrs:02d}:{mins:02d}:{secs:02d}"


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

        section[data-testid="stSidebar"] * {
            word-break: normal !important;
            overflow-wrap: break-word !important;
            white-space: normal !important;
        }

        @media (max-width: 768px) {
            section[data-testid="stSidebar"][aria-expanded="false"] {
                display: none !important;
                width: 0px !important;
                min-width: 0px !important;
            }

            section[data-testid="stSidebar"][aria-expanded="true"] {
                display: block !important;
                width: 260px !important;
                min-width: 260px !important;
                max-width: 82vw !important;
            }

            .hero-card {
                padding: 16px 18px !important;
            }

            .hero-title {
                font-size: 1.35rem !important;
            }

            .glass-panel {
                padding: 14px !important;
            }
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
    key = resolve_gemini_key(api_key)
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
                for attempt in range(3):
                    try:
                        response = client.models.generate_content(
                            model=model_name,
                            contents=conversation_text,
                        )
                        if response and getattr(response, "text", None):
                            return response.text.strip()
                    except Exception as e:
                        last_err_text = f"[{model_name}] {str(e)}"
                        if any(code in last_err_text for code in ["503", "429", "UNAVAILABLE", "RESOURCE_EXHAUSTED"]):
                            time.sleep(1.2 * (attempt + 1))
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

    return "يرجى إضافة مفتاح Gemini API في Secrets لتفعيل محادثة Gemini."


def save_to_excel(row: dict) -> str:
    headers = [
        "اسم الدكتور",
        "تاريخ ووقت الحفظ",
        "وقت المناوبة",
        "العمر",
        "الوزن (كغم)",
        "الحرارة (°C)",
        "كمية الجرعة",
        "الأساس الحسابي",
        "الملخص",
    ]
    values = [
        row["اسم الدكتور"],
        row["تاريخ ووقت الحفظ"],
        row["وقت المناوبة"],
        row["العمر"],
        row["الوزن (كغم)"],
        row["الحرارة (°C)"],
        row["كمية الجرعة"],
        row["الأساس الحسابي"],
        row["الملخص"],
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

    headers = ["اسم الدكتور", "تاريخ ووقت الحفظ", "وقت المناوبة", "العمر", "الوزن", "الحرارة", "كمية الجرعة", "الأساس الحسابي"]
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"

    for i, h in enumerate(headers):
        table.rows[0].cells[i].text = h

    for r in records:
        cells = table.add_row().cells
        cells[0].text = str(r["اسم الدكتور"])
        cells[1].text = str(r["تاريخ ووقت الحفظ"])
        cells[2].text = str(r["وقت المناوبة"])
        cells[3].text = str(r["العمر"])
        cells[4].text = str(r["الوزن (كغم)"])
        cells[5].text = str(r["الحرارة (°C)"])
        cells[6].text = str(r["كمية الجرعة"])
        cells[7].text = str(r["الأساس الحسابي"])

    doc.save(WORD_FILE)
    return os.path.abspath(WORD_FILE)


@st.fragment(run_every=1)
def render_nurse_shift_card():
    nurse_shift_str = format_shift_duration(get_shift_elapsed_seconds())
    st.markdown(
        f'<div class="metric-pill"><div class="metric-label">مناوبة الممرض</div><div class="metric-val">{nurse_shift_str}</div></div>',
        unsafe_allow_html=True,
    )


def render_voice_chat_controls(last_assistant_reply: str = ""):
    cleaned_reply = re.sub(r"[*_`#>-]", "", last_assistant_reply or "").strip()
    cleaned_reply = cleaned_reply.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ")

    components.html(
        f"""
        <div dir="rtl" style="display:flex; flex-wrap:wrap; align-items:center; gap:8px; background:rgba(30,41,59,0.72); border:1px solid rgba(148,163,184,0.22); border-radius:14px; padding:10px 12px; font-family:'Cairo',sans-serif;">
            <button id="micBtn" type="button" onclick="toggleSpeechMic()" style="background:#0ea5e9; color:#ffffff; border:none; border-radius:10px; padding:8px 14px; font-weight:700; cursor:pointer; white-space:nowrap;">
                🎤 تحدث الآن
            </button>
            <input id="speechBox" type="text" placeholder="سؤالك بالصوت ينزل هنا كتابة..." style="flex:1; min-width:160px; background:rgba(15,23,42,0.9); color:#f1f5f9; border:1px solid rgba(148,163,184,0.28); border-radius:10px; padding:8px 12px; font-size:0.95rem; outline:none;" />
            <button type="button" onclick="copyToStreamlitChat()" style="background:#10b981; color:#ffffff; border:none; border-radius:10px; padding:8px 12px; font-weight:700; cursor:pointer; white-space:nowrap;">
                نقل للإرسال
            </button>
            <button type="button" onclick="speakLastReply()" style="background:#6366f1; color:#ffffff; border:none; border-radius:10px; padding:8px 12px; font-weight:700; cursor:pointer; white-space:nowrap;">
                🔊 نطق الرد
            </button>
            <button type="button" onclick="stopSpeaking()" style="background:#475569; color:#ffffff; border:none; border-radius:10px; padding:8px 10px; font-weight:700; cursor:pointer; white-space:nowrap;">
                🔇 إيقاف
            </button>
        </div>
        <div id="micStatus" dir="rtl" style="color:#94a3b8; font-size:0.8rem; margin-top:4px; font-family:'Cairo',sans-serif;">
            اضغط "تحدث الآن" للسؤال بالصوت، ثم "نقل للإرسال" لوضع النص في خانة الإرسال أدناه.
        </div>
        <script>
        const SpeechRecognition = window.SpeechRecognition || window.webkitSpeechRecognition;
        let recognition = null;
        let isRecording = false;
        const latestReplyText = "{cleaned_reply}";

        function toggleSpeechMic() {{
            const btn = document.getElementById("micBtn");
            const status = document.getElementById("micStatus");
            const box = document.getElementById("speechBox");

            if (!SpeechRecognition) {{
                status.textContent = "المتصفح لا يدعم المايك المباشر هنا؛ استخدم مايك الكيبورد أو اكتب النص ثم اضغط نقل للإرسال.";
                box.focus();
                return;
            }}

            if (!isRecording) {{
                recognition = new SpeechRecognition();
                recognition.lang = "ar-IQ";
                recognition.interimResults = true;
                recognition.continuous = false;

                recognition.onstart = () => {{
                    isRecording = true;
                    btn.textContent = "⏹️ إيقاف المايك";
                    btn.style.background = "#ef4444";
                    status.textContent = "جاري الاستماع لصوتك...";
                }};

                recognition.onresult = (event) => {{
                    let transcript = "";
                    for (let i = 0; i < event.results.length; i++) {{
                        transcript += event.results[i][0].transcript;
                    }}
                    box.value = transcript.trim();
                }};

                recognition.onerror = (event) => {{
                    status.textContent = "تنبيه المايك: " + (event.error || "تأكد من صلاحية المايك");
                }};

                recognition.onend = () => {{
                    isRecording = false;
                    btn.textContent = "🎤 تحدث الآن";
                    btn.style.background = "#0ea5e9";
                    status.textContent = box.value.trim() ? "تم تحويل الصوت إلى نص — اضغط نقل للإرسال." : "انتهى الاستماع.";
                }};

                recognition.start();
            }} else if (recognition) {{
                recognition.stop();
            }}
        }}

        function copyToStreamlitChat() {{
            const box = document.getElementById("speechBox");
            const status = document.getElementById("micStatus");
            const text = box.value.trim();
            if (!text) {{
                status.textContent = "لا يوجد نص لنقله بعد.";
                return;
            }}
            const parentDoc = window.parent.document;
            const inputs = parentDoc.querySelectorAll('textarea[data-testid="stChatInputTextArea"], input[data-testid="stChatInputTextArea"]');
            if (inputs && inputs.length > 0) {{
                const target = inputs[inputs.length - 1];
                const nativeSetter = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, "value")?.set
                    || Object.getOwnPropertyDescriptor(window.HTMLInputElement.prototype, "value")?.set;
                if (nativeSetter) {{
                    nativeSetter.call(target, text);
                }} else {{
                    target.value = text;
                }}
                target.dispatchEvent(new Event("input", {{ bubbles: true }}));
                target.focus();
                status.textContent = "تم نقل النص إلى خانة الإرسال — اضغط زر الإرسال (↑).";
            }} else {{
                navigator.clipboard?.writeText(text);
                status.textContent = "تم نسخ النص؛ الصقه في خانة الإرسال بالأسفل.";
            }}
        }}

        function speakLastReply() {{
            const status = document.getElementById("micStatus");
            if (!latestReplyText) {{
                status.textContent = "لا يوجد رد أخير لنطقه بعد.";
                return;
            }}
            if (!("speechSynthesis" in window)) {{
                status.textContent = "المتصفح لا يدعم نطق الصوت.";
                return;
            }}
            window.speechSynthesis.cancel();
            const utter = new SpeechSynthesisUtterance(latestReplyText);
            utter.lang = "ar-SA";
            utter.rate = 1.0;
            status.textContent = "جاري نطق رد الذكاء الاصطناعي...";
            utter.onend = () => {{
                status.textContent = "انتهى نطق الرد.";
            }};
            window.speechSynthesis.speak(utter);
        }}

        function stopSpeaking() {{
            if ("speechSynthesis" in window) {{
                window.speechSynthesis.cancel();
            }}
            document.getElementById("micStatus").textContent = "تم إيقاف النطق الصوتي.";
        }}
        </script>
        """,
        height=112,
    )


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

        if st.button("دخول إلى النظام", type="primary", use_container_width=True):
            if pin_input.strip() == ACCESS_PIN:
                clean_doc = doc_input.strip()
                if not clean_doc:
                    clean_doc = "دكتور"
                elif not clean_doc.startswith(("د.", "د ", "دكتور")):
                    clean_doc = f"د. {clean_doc}"
                st.session_state.doctor_name = clean_doc
                st.session_state.gemini_api_key = resolve_gemini_key()
                st.session_state.authenticated = True
                if st.session_state.nurse_shift_owner != clean_doc:
                    st.session_state.nurse_shift_owner = clean_doc
                    st.session_state.nurse_shift_start = time.time()
                    st.session_state.nurse_shift_paused = False
                    st.session_state.nurse_shift_paused_sec = 0
                st.rerun()
            else:
                st.error("الرمز السري غير صحيح؛ يرجى إدخال الرمز المعتمد لفتح الموقع.")

        st.markdown("</div>", unsafe_allow_html=True)
    st.stop()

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

active_key = resolve_gemini_key(st.session_state.gemini_api_key)
st.session_state.gemini_api_key = active_key

m1, m2, m3, m4, m5 = st.columns(5)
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
    ai_status = "متصل وجاهز" if active_key else "بانتظار المفتاح"
    st.markdown(
        f'<div class="metric-pill"><div class="metric-label">حالة Gemini</div><div class="metric-val">{ai_status}</div></div>',
        unsafe_allow_html=True,
    )
with m4:
    st.markdown(
        f'<div class="metric-pill"><div class="metric-label">منفذ الشبكة</div><div class="metric-val">متصل</div></div>',
        unsafe_allow_html=True,
    )
with m5:
    render_nurse_shift_card()

st.write("")

with st.sidebar:
    st.markdown("### ⚙️ لوحة التحكم والإعدادات")
    updated_doc_name = st.text_input("اسم الدكتور", value=st.session_state.doctor_name)
    if updated_doc_name.strip():
        st.session_state.doctor_name = updated_doc_name.strip()

    shift_toggle_label = "▶️ استئناف المناوبة" if st.session_state.nurse_shift_paused else "⏸️ إيقاف المناوبة"
    if st.button(shift_toggle_label, use_container_width=True):
        if not st.session_state.nurse_shift_paused:
            st.session_state.nurse_shift_paused_sec = get_shift_elapsed_seconds()
            st.session_state.nurse_shift_paused = True
        else:
            st.session_state.nurse_shift_start = time.time() - st.session_state.nurse_shift_paused_sec
            st.session_state.nurse_shift_paused = False
        st.rerun()

    st.markdown("---")
    if st.button("🧹 مسح سجل الدردشة", use_container_width=True):
        st.session_state.messages = []
        st.rerun()

    if st.button("🔒 قفل النظام / تسجيل خروج", use_container_width=True):
        st.session_state.nurse_shift_start = time.time()
        st.session_state.nurse_shift_owner = ""
        st.session_state.nurse_shift_paused = False
        st.session_state.nurse_shift_paused_sec = 0
        st.session_state.authenticated = False
        st.rerun()

# ===================== القسم العلوي: تحديد كمية الجرعة + حفظ المعلومات منفصل =====================
st.markdown('<div class="glass-panel">', unsafe_allow_html=True)
st.markdown("### 💊 القسم الأول: تحديد كمية الجرعة وحفظ المعلومات")
c_in, c_out = st.columns([1, 1.25], gap="large")

with c_in:
    age = st.number_input("العمر (سنة)", min_value=1, max_value=120, value=22)
    weight = st.number_input("الوزن (كغم)", min_value=1.0, max_value=300.0, value=70.0, step=0.5)
    temp = st.number_input("درجة الحرارة (°C)", min_value=30.0, max_value=45.0, value=38.2, step=0.1)
    note = st.text_input("ملاحظة إضافية (اختياري)", placeholder="ملاحظات إضافية...")

    if st.button("تحديد كمية الجرعة", type="primary", use_container_width=True):
        st.session_state.last_dose_result = determine_dose_quantity_only(age, weight, temp, note)
        st.success("تم تحديد كمية الجرعة حسب الوزن والعمر والحرارة.")

    if st.button("حفظ المعلومات", use_container_width=True):
        current_dose = st.session_state.last_dose_result or determine_dose_quantity_only(age, weight, temp, note)
        st.session_state.last_dose_result = current_dose
        current_shift_str = format_shift_duration(get_shift_elapsed_seconds())

        row = {
            "اسم الدكتور": st.session_state.doctor_name,
            "تاريخ ووقت الحفظ": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "وقت المناوبة": current_shift_str,
            "العمر": age,
            "الوزن (كغم)": weight,
            "الحرارة (°C)": temp,
            "كمية الجرعة": current_dose["dose_amount"],
            "الأساس الحسابي": current_dose["basis"],
            "الملخص": current_dose["summary"],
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

last_ai_msg = ""
for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        st.markdown(m["content"])
    if m["role"] == "assistant":
        last_ai_msg = m["content"]

render_voice_chat_controls(last_ai_msg)

chat_prompt = st.chat_input("اكتب رسالتك هنا...")
if chat_prompt:
    st.session_state.messages.append({"role": "user", "content": chat_prompt})
    reply = ask_gemini_clean(
        prompt=chat_prompt,
        api_key=active_key,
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
