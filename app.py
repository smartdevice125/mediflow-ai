import os
import re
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
    page_title="MediFlow AI",
    page_icon="🩺",
    layout="wide",
    initial_sidebar_state="collapsed",
)

ACCESS_PIN = "2004"
EXCEL_FILE = "mediflow_data_v2.xlsx"
WORD_FILE = "mediflow_report.docx"
GEMINI_HARDCODED_KEY = ""


def get_api_key() -> str:
    try:
        if "GEMINI_API_KEY" in st.secrets and str(st.secrets["GEMINI_API_KEY"]).strip():
            return str(st.secrets["GEMINI_API_KEY"]).strip()
    except Exception:
        pass
    env_k = os.getenv("GEMINI_API_KEY", "").strip()
    if env_k:
        return env_k
    hc = GEMINI_HARDCODED_KEY.strip()
    if hc and hc != "ضع_مفتاح_GEMINI_هنا":
        return hc
    return ""


for key, val in {
    "authenticated": False,
    "doctor_name": "د. اوس",
    "records": [],
    "last_dose_result": None,
    "messages": [],
    "nurse_shift_start": time.time(),
    "nurse_shift_owner": "",
    "nurse_shift_paused": False,
    "nurse_shift_paused_sec": 0,
}.items():
    if key not in st.session_state:
        st.session_state[key] = val


def get_shift_seconds() -> int:
    doc = st.session_state.doctor_name.strip()
    if doc and doc != st.session_state.nurse_shift_owner:
        st.session_state.nurse_shift_owner = doc
        st.session_state.nurse_shift_start = time.time()
        st.session_state.nurse_shift_paused = False
        st.session_state.nurse_shift_paused_sec = 0
    if st.session_state.nurse_shift_paused:
        return max(0, int(st.session_state.nurse_shift_paused_sec))
    return max(0, int(time.time() - st.session_state.nurse_shift_start))


def fmt_duration(sec: int) -> str:
    s = max(0, int(sec))
    m, s = divmod(s, 60)
    h, m = divmod(m, 60)
    return f"{h:02d}:{m:02d}:{s:02d}"


st.markdown(
    """
    <style>
    @import url('https://fonts.googleapis.com/css2?family=Cairo:wght@400;600;700;800&display=swap');
    html, body, [class*="css"] {
        font-family: 'Cairo', sans-serif;
        direction: RTL;
    }
    .stApp {
        background: linear-gradient(160deg, #102038 0%, #090f1c 60%, #060911 100%);
        color: #f1f5f9;
    }
    section[data-testid="stSidebar"] * {
        word-break: normal !important;
        overflow-wrap: break-word !important;
        white-space: normal !important;
    }
    @media (max-width: 900px) {
        section[data-testid="stSidebar"] {
            width: 260px !important;
            min-width: 260px !important;
            max-width: 80vw !important;
        }
    }
    .box-card {
        background: rgba(15, 23, 42, 0.82);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 16px;
        padding: 18px;
        margin-bottom: 14px;
    }
    .stat-box {
        background: rgba(30, 41, 59, 0.88);
        border: 1px solid rgba(148, 163, 184, 0.2);
        border-radius: 12px;
        padding: 10px;
        text-align: center;
    }
    .stat-title { font-size: 0.8rem; color: #94a3b8; }
    .stat-val { font-size: 1.05rem; font-weight: 700; color: #38bdf8; }
    </style>
    """,
    unsafe_allow_html=True,
)


def calc_dose(age: int, weight: float, temp: float, note: str = "") -> dict:
    if temp < 36.0:
        amt = "0 mg"
        basis = f"الحرارة منخفضة ({temp}°C) — لا تُعطى جرعة خافض حرارة"
    elif temp < 38.0:
        amt = "0 mg"
        basis = f"الحرارة طبيعية ({temp}°C) — لا حاجة لجرعة خافض حرارة"
    else:
        raw_mg = round(weight * 12.0, 1)
        cap = 1000.0 if age >= 12 else 500.0
        final_mg = min(raw_mg, cap)
        cap_txt = "حد أقصى 1000 mg (12+ سنة)" if age >= 12 else "حد أقصى 500 mg (أقل من 12 سنة)"
        amt = f"{final_mg} mg"
        basis = f"حرارة مرتفعة ({temp}°C) | وزن {weight} كغم | عمر {age} سنة ({cap_txt})"
    summary = f"العمر: {age} | الوزن: {weight} كغم | الحرارة: {temp}°C | الجرعة: {amt} | {basis}"
    if note.strip():
        summary += f" | ملاحظة: {note.strip()}"
    return {"dose_amount": amt, "basis": basis, "summary": summary}


def ask_gemini(prompt: str, history: list[dict], doc_name: str, age: int, weight: float, temp: float, last_dose: dict | None) -> str:
    api_key = get_api_key()
    if not api_key:
        return "أضف GEMINI_API_KEY في Streamlit Secrets لتفعيل الذكاء الاصطناعي."
    if not GENAI_AVAILABLE:
        return "مكتبة google-genai غير مثبتة."

    ctx = f"أنت مساعد طبي ذكي في MediFlow AI. الطبيب: {doc_name}. بيانات المريض: عمر={age}، وزن={weight} كغم، حرارة={temp}°C."
    if last_dose:
        ctx += f" آخر جرعة محددة: {last_dose['dose_amount']}."

    convo = ctx + "\n\nالمحادثة:\n"
    for m in history[-6:]:
        role = "المستخدم" if m["role"] == "user" else "المساعد"
        convo += f"{role}: {m['content']}\n"
    convo += f"المستخدم: {prompt}\nالمساعد:"

    client = genai.Client(api_key=api_key)
    last_err = ""
    for model_name in ["gemini-2.5-flash", "gemini-2.0-flash"]:
        for _ in range(2):
            try:
                res = client.models.generate_content(model=model_name, contents=convo)
                if res and getattr(res, "text", None):
                    return res.text.strip()
            except Exception as e:
                last_err = f"[{model_name}] {str(e)}"
                if "503" in last_err or "UNAVAILABLE" in last_err or "429" in last_err:
                    time.sleep(0.5)
                    continue
                break
    return f"تعذر الاتصال حالياً: {last_err[:200]}"


def save_excel(row: dict) -> str:
    if not OPENPYXL_AVAILABLE:
        return ""
    headers = ["اسم الدكتور", "تاريخ ووقت الحفظ", "وقت المناوبة", "العمر", "الوزن (كغم)", "الحرارة (°C)", "كمية الجرعة", "الأساس الحسابي", "الملخص"]
    values = [row[h] for h in headers]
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
    return EXCEL_FILE


def save_word(records: list[dict]) -> str:
    if not DOCX_AVAILABLE:
        return ""
    doc = Document()
    doc.add_heading("تقرير MediFlow AI", level=1)
    headers = ["اسم الدكتور", "تاريخ ووقت الحفظ", "وقت المناوبة", "العمر", "الوزن (كغم)", "الحرارة (°C)", "كمية الجرعة", "الأساس الحسابي"]
    tbl = doc.add_table(rows=1, cols=len(headers))
    tbl.style = "Table Grid"
    for i, h in enumerate(headers):
        tbl.rows[0].cells[i].text = h
    for r in records:
        cells = tbl.add_row().cells
        for i, h in enumerate(headers):
            cells[i].text = str(r.get(h, ""))
    doc.save(WORD_FILE)
    return WORD_FILE


@st.fragment(run_every=1)
def nurse_timer_card():
    st.markdown(
        f'<div class="stat-box"><div class="stat-title">مناوبة الممرض</div><div class="stat-val">{fmt_duration(get_shift_seconds())}</div></div>',
        unsafe_allow_html=True,
    )


def voice_bar(last_reply: str = ""):
    clean = re.sub(r"[*_`#>-]", "", last_reply or "").strip()
    clean = clean.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ")
    components.html(
        f"""
        <div dir="rtl" style="display:flex; flex-wrap:wrap; gap:8px; align-items:center; background:rgba(30,41,59,0.75); border:1px solid rgba(148,163,184,0.2); border-radius:12px; padding:10px; font-family:'Cairo',sans-serif;">
            <button id="micBtn" type="button" onclick="startMic()" style="background:#0ea5e9; color:#fff; border:none; border-radius:9px; padding:7px 12px; font-weight:700; cursor:pointer;">🎤 تحدث الآن</button>
            <input id="voiceTxt" type="text" placeholder="الكلام الصوتي يظهر هنا..." style="flex:1; min-width:150px; background:#0f172a; color:#f8fafc; border:1px solid #334155; border-radius:9px; padding:7px 10px;" />
            <button type="button" onclick="moveToChat()" style="background:#10b981; color:#fff; border:none; border-radius:9px; padding:7px 12px; font-weight:700; cursor:pointer;">نقل للإرسال</button>
            <button type="button" onclick="readReply()" style="background:#6366f1; color:#fff; border:none; border-radius:9px; padding:7px 12px; font-weight:700; cursor:pointer;">🔊 نطق الرد</button>
            <button type="button" onclick="stopReply()" style="background:#475569; color:#fff; border:none; border-radius:9px; padding:7px 10px; font-weight:700; cursor:pointer;">🔇 إيقاف</button>
        </div>
        <div id="vStatus" dir="rtl" style="color:#94a3b8; font-size:0.78rem; margin-top:4px; font-family:'Cairo',sans-serif;">جاهز للتحدث الصوتي ونطق الردود.</div>
        <script>
        const SR = window.SpeechRecognition || window.webkitSpeechRecognition;
        let rec = null, listening = false;
        const replyText = "{clean}";

        function startMic() {{
            const btn = document.getElementById("micBtn");
            const stBox = document.getElementById("vStatus");
            const inp = document.getElementById("voiceTxt");
            if (!SR) {{ stBox.textContent = "المتصفح لا يدعم المايك المباشر؛ اكتب هنا ثم اضغط نقل للإرسال."; return; }}
            if (!listening) {{
                rec = new SR();
                rec.lang = "ar-IQ";
                rec.interimResults = true;
                rec.onstart = () => {{ listening = true; btn.textContent = "⏹️ إيقاف"; btn.style.background = "#ef4444"; stBox.textContent = "جاري الاستماع..."; }};
                rec.onresult = (e) => {{
                    let t = "";
                    for (let i = 0; i < e.results.length; i++) t += e.results[i][0].transcript;
                    inp.value = t.trim();
                }};
                rec.onerror = (e) => {{ stBox.textContent = "تنبيه: " + (e.error || "المايك"); }};
                rec.onend = () => {{ listening = false; btn.textContent = "🎤 تحدث الآن"; btn.style.background = "#0ea5e9"; stBox.textContent = "انتهى الاستماع."; }};
                rec.start();
            }} else if (rec) {{ rec.stop(); }}
        }}

        function moveToChat() {{
            const txt = document.getElementById("voiceTxt").value.trim();
            const stBox = document.getElementById("vStatus");
            if (!txt) {{ stBox.textContent = "لا يوجد نص لنقله."; return; }}
            const ta = window.parent.document.querySelector('textarea[data-testid="stChatInputTextArea"]');
            if (ta) {{
                const setter = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, "value").set;
                setter.call(ta, txt);
                ta.dispatchEvent(new Event("input", {{ bubbles: true }}));
                ta.focus();
                stBox.textContent = "تم النقل لخانة الإرسال — اضغط إرسال (↑).";
            }}
        }}

        function readReply() {{
            const stBox = document.getElementById("vStatus");
            if (!replyText) {{ stBox.textContent = "لا يوجد رد لنطقه."; return; }}
            if (!("speechSynthesis" in window)) {{ stBox.textContent = "المتصفح لا يدعم النطق."; return; }}
            window.speechSynthesis.cancel();
            const u = new SpeechSynthesisUtterance(replyText);
            u.lang = "ar-SA";
            stBox.textContent = "جاري نطق الرد...";
            u.onend = () => {{ stBox.textContent = "انتهى النطق."; }};
            window.speechSynthesis.speak(u);
        }}

        function stopReply() {{
            if ("speechSynthesis" in window) window.speechSynthesis.cancel();
            document.getElementById("vStatus").textContent = "تم إيقاف الصوت.";
        }}
        </script>
        """,
        height=105,
    )


if not st.session_state.authenticated:
    st.markdown('<div class="box-card" style="max-width:520px;margin:30px auto;text-align:center;"><h2>🩺 MediFlow AI</h2><p>تسجيل الدخول</p></div>', unsafe_allow_html=True)
    _, mid, _ = st.columns([1, 1.4, 1])
    with mid:
        st.markdown('<div class="box-card">', unsafe_allow_html=True)
        d_in = st.text_input("اسم الدكتور", value=st.session_state.doctor_name)
        p_in = st.text_input("الرمز السري", type="password", max_chars=10)
        if st.button("دخول", type="primary", use_container_width=True):
            if p_in.strip() == ACCESS_PIN:
                name = d_in.strip() or "دكتور"
                if not name.startswith(("د.", "د ", "دكتور")):
                    name = f"د. {name}"
                st.session_state.doctor_name = name
                st.session_state.authenticated = True
                st.rerun()
            else:
                st.error("الرمز السري غير صحيح.")
        st.markdown("</div>", unsafe_allow_html=True)
    st.stop()

has_key = bool(get_api_key())
st.markdown(f'<div class="box-card"><h2>🩺 MediFlow AI — {st.session_state.doctor_name}</h2></div>', unsafe_allow_html=True)

s1, s2, s3, s4 = st.columns(4)
with s1:
    st.markdown(f'<div class="stat-box"><div class="stat-title">الطبيب</div><div class="stat-val">{st.session_state.doctor_name}</div></div>', unsafe_allow_html=True)
with s2:
    st.markdown(f'<div class="stat-box"><div class="stat-title">السجلات</div><div class="stat-val">{len(st.session_state.records)}</div></div>', unsafe_allow_html=True)
with s3:
    st.markdown(f'<div class="stat-box"><div class="stat-title">حالة Gemini</div><div class="stat-val">{"متصل" if has_key else "غير مضاف"}</div></div>', unsafe_allow_html=True)
with s4:
    nurse_timer_card()

st.write("")

with st.sidebar:
    st.markdown("### ⚙️ الإعدادات")
    new_doc = st.text_input("اسم الدكتور", value=st.session_state.doctor_name)
    if new_doc.strip():
        st.session_state.doctor_name = new_doc.strip()
    lbl = "▶️ استئناف المناوبة" if st.session_state.nurse_shift_paused else "⏸️ إيقاف المناوبة"
    if st.button(lbl, use_container_width=True):
        if not st.session_state.nurse_shift_paused:
            st.session_state.nurse_shift_paused_sec = get_shift_seconds()
            st.session_state.nurse_shift_paused = True
        else:
            st.session_state.nurse_shift_start = time.time() - st.session_state.nurse_shift_paused_sec
            st.session_state.nurse_shift_paused = False
        st.rerun()
    if st.button("🧹 مسح الدردشة", use_container_width=True):
        st.session_state.messages = []
        st.rerun()
    if st.button("🔒 تسجيل خروج", use_container_width=True):
        st.session_state.authenticated = False
        st.rerun()

st.markdown('<div class="box-card">', unsafe_allow_html=True)
st.markdown("### 💊 تحديد كمية الجرعة وحفظ المعلومات")
c1, c2 = st.columns([1, 1.2], gap="large")
with c1:
    age = st.number_input("العمر (سنة)", min_value=1, max_value=120, value=22)
    weight = st.number_input("الوزن (كغم)", min_value=1.0, max_value=300.0, value=70.0, step=0.5)
    temp = st.number_input("الحرارة (°C)", min_value=30.0, max_value=45.0, value=38.2, step=0.1)
    note = st.text_input("ملاحظة (اختياري)")
    if st.button("تحديد كمية الجرعة", type="primary", use_container_width=True):
        st.session_state.last_dose_result = calc_dose(age, weight, temp, note)
        st.success("تم تحديد الجرعة.")
    if st.button("حفظ المعلومات", use_container_width=True):
        dose = st.session_state.last_dose_result or calc_dose(age, weight, temp, note)
        st.session_state.last_dose_result = dose
        row = {
            "اسم الدكتور": st.session_state.doctor_name,
            "تاريخ ووقت الحفظ": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "وقت المناوبة": fmt_duration(get_shift_seconds()),
            "العمر": age,
            "الوزن (كغم)": weight,
            "الحرارة (°C)": temp,
            "كمية الجرعة": dose["dose_amount"],
            "الأساس الحسابي": dose["basis"],
            "الملخص": dose["summary"],
        }
        st.session_state.records.append(row)
        save_excel(row)
        st.success("تم حفظ السجل.")

with c2:
    if st.session_state.last_dose_result:
        d = st.session_state.last_dose_result
        st.markdown(f"**كمية الجرعة:** {d['dose_amount']}")
        st.markdown(f"**الأساس الحسابي:** {d['basis']}")
        st.caption(d["summary"])
    else:
        st.info("اضغط **تحديد كمية الجرعة** لعرض النتيجة.")

if st.session_state.records:
    st.dataframe(st.session_state.records, use_container_width=True)
    b1, b2 = st.columns(2)
    with b1:
        if os.path.exists(EXCEL_FILE):
            with open(EXCEL_FILE, "rb") as f:
                st.download_button("📥 تحميل Excel", f.read(), file_name=EXCEL_FILE, use_container_width=True)
    with b2:
        if st.button("📄 تصدير Word", use_container_width=True):
            w_path = save_word(st.session_state.records)
            if w_path and os.path.exists(w_path):
                with open(w_path, "rb") as wf:
                    st.download_button("📥 تحميل Word", wf.read(), file_name=WORD_FILE, use_container_width=True)
st.markdown("</div>", unsafe_allow_html=True)

st.markdown('<div class="box-card">', unsafe_allow_html=True)
st.markdown("### 🤖 شات Gemini")
last_ai = ""
for m in st.session_state.messages:
    with st.chat_message(m["role"]):
        st.markdown(m["content"])
    if m["role"] == "assistant":
        last_ai = m["content"]

voice_bar(last_ai)
prompt = st.chat_input("اكتب رسالتك هنا...")
if prompt:
    st.session_state.messages.append({"role": "user", "content": prompt})
    ans = ask_gemini(prompt, st.session_state.messages, st.session_state.doctor_name, age, weight, temp, st.session_state.last_dose_result)
    st.session_state.messages.append({"role": "assistant", "content": ans})
    st.rerun()
st.markdown("</div>", unsafe_allow_html=True)
