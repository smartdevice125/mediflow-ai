import io
import qrcode
import streamlit as st
from google import genai

st.set_page_config(page_title="MediFlow AI", page_icon="💧", layout="wide")


def get_local_ip() -> str:
    return ""


# تهيئة الجلسة
if "doctor_name" not in st.session_state:
    st.session_state.doctor_name = "د. / فريق MediFlow"
if "gemini_api_key" not in st.session_state:
    st.session_state.gemini_api_key = ""
if "messages" not in st.session_state:
    st.session_state.messages = []

# قراءة المفتاح من Secrets تلقائياً إذا كان موجوداً
secret_key = ""
try:
    if "GEMINI_API_KEY" in st.secrets:
        secret_key = str(st.secrets["GEMINI_API_KEY"]).strip()
except Exception:
    secret_key = ""

active_api_key = st.session_state.gemini_api_key.strip() or secret_key
local_ip = get_local_ip()

# تنسيق البطاقات
st.markdown(
    """
    <style>
    .hero-card {
        background: rgba(15, 23, 42, 0.75);
        border: 1px solid rgba(56, 189, 248, 0.35);
        border-radius: 16px;
        padding: 18px 20px;
        margin-bottom: 14px;
    }
    .hero-title {
        font-size: 1.5rem;
        font-weight: 700;
        margin: 0 0 4px 0;
    }
    .hero-sub {
        font-size: 0.92rem;
        opacity: 0.85;
        margin: 0;
    }
    .metric-pill {
        background: rgba(30, 41, 59, 0.85);
        border: 1px solid rgba(148, 163, 184, 0.25);
        border-radius: 12px;
        padding: 12px 14px;
        text-align: center;
    }
    .metric-label {
        font-size: 0.85rem;
        opacity: 0.8;
    }
    .metric-val {
        font-size: 1.25rem;
        font-weight: 700;
        margin-top: 4px;
    }
    .metric-sub {
        font-size: 0.78rem;
        opacity: 0.85;
        margin-top: 2px;
    }
    </style>
    """,
    unsafe_allow_html=True,
)

# الواجهة العلوية (بدون صندوق الرابط المحلي)
st.markdown(
    f"""
    <div class="hero-card">
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:12px;">
            <div>
                <p class="hero-title">💧 MediFlow AI - {st.session_state.doctor_name}</p>
                <p class="hero-sub">نظام تحديد كمية الجرعة وتقارير ومتابعة ومساعد Gemini</p>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)

# الصف العلوي للمؤشرات
m1, m2, m3, m4 = st.columns(4)

with m1:
    st.markdown(
        '<div class="metric-pill"><div class="metric-label">الوضع التشغيلي</div><div class="metric-val">مستقل</div><div class="metric-sub">بدون ربط مباشر</div></div>',
        unsafe_allow_html=True,
    )

with m2:
    st.markdown(
        '<div class="metric-pill"><div class="metric-label">النظام</div><div class="metric-val">نشط</div><div class="metric-sub">MediFlow AI</div></div>',
        unsafe_allow_html=True,
    )

with m3:
    ai_status = "متصل وجاهز" if active_api_key else "بانتظار المفتاح"
    st.markdown(
        f'<div class="metric-pill"><div class="metric-label">حالة Gemini</div><div class="metric-val">{ai_status}</div></div>',
        unsafe_allow_html=True,
    )

with m4:
    st.markdown(
        '<div class="metric-pill"><div class="metric-label">منفذ الشبكة</div><div class="metric-val">8501</div><div class="metric-sub">متصل</div></div>',
        unsafe_allow_html=True,
    )

st.write("")

# القائمة الجانبية
with st.sidebar:
    st.markdown("### ⚙️ لوحة التحكم والإعدادات")
    st.session_state.doctor_name = st.text_input(
        "الاسم الظاهر في الواجهة",
        value=st.session_state.doctor_name,
    )
    entered_key = st.text_input(
        "مفتاح Gemini API (اختياري إذا كان محفوظاً في Secrets)",
        value=st.session_state.gemini_api_key,
        type="password",
    )
    st.session_state.gemini_api_key = entered_key

    if st.button("مسح سجل المحادثة", use_container_width=True):
        st.session_state.messages = []
        st.rerun()

# قسم حساب الجرعة ورمز QR
st.markdown("---")
col_dose, col_qr = st.columns([1.4, 1])

with col_dose:
    st.subheader("🧮 حساب الجرعة ومعدل التقطير")
    patient_name = st.text_input("اسم المريض أو رقم السرير", value="مريض 01")
    volume_ml = st.number_input("حجم المحلول (mL)", min_value=1.0, value=500.0, step=10.0)
    duration_min = st.number_input("المدة الكلية (دقيقة)", min_value=1.0, value=120.0, step=5.0)
    drop_factor = st.selectbox("معامل التقطير (قطرة / mL)", [20, 15, 10, 60], index=0)

    flow_rate_ml_hr = round((volume_ml / duration_min) * 60.0, 2)
    drops_per_min = round((volume_ml * drop_factor) / duration_min, 1)

    c_res1, c_res2 = st.columns(2)
    c_res1.metric("معدل التدفق (mL/hr)", f"{flow_rate_ml_hr}")
    c_res2.metric("معدل التقطير (قطرة/دقيقة)", f"{drops_per_min}")

with col_qr:
    st.subheader("📱 رمز QR لملخص الجرعة")
    qr_payload = (
        f"MediFlow AI\n"
        f"Patient: {patient_name}\n"
        f"Volume: {volume_ml} mL\n"
        f"Duration: {duration_min} min\n"
        f"Flow: {flow_rate_ml_hr} mL/hr\n"
        f"Rate: {drops_per_min} drops/min"
    )
    qr_img = qrcode.make(qr_payload)
    qr_buf = io.BytesIO()
    qr_img.save(qr_buf, format="PNG")
    qr_buf.seek(0)
    st.image(qr_buf, caption="امسح الرمز لعرض ملخص الجرعة", width=180)

# قسم شات Gemini
st.markdown("---")
st.subheader("💬 مساعد Gemini")

for msg in st.session_state.messages:
    with st.chat_message(msg["role"]):
        st.markdown(msg["content"])

prompt = st.chat_input("اكتب سؤالك لمساعد Gemini...")
if prompt:
    st.session_state.messages.append({"role": "user", "content": prompt})
    with st.chat_message("user"):
        st.markdown(prompt)

    with st.chat_message("assistant"):
        if not active_api_key:
            err_msg = "يرجى إضافة مفتاح GEMINI_API_KEY في إعدادات Secrets أو إدخاله في القائمة الجانبية أولاً."
            st.warning(err_msg)
            st.session_state.messages.append({"role": "assistant", "content": err_msg})
        else:
            try:
                client = genai.Client(api_key=active_api_key)
                response = client.models.generate_content(
                    model="gemini-2.5-flash",
                    contents=prompt,
                )
                reply_text = response.text or "لم يتم استلام نص من النموذج."
                st.markdown(reply_text)
                st.session_state.messages.append({"role": "assistant", "content": reply_text})
            except Exception as e:
                err_display = f"تعذر إرسال الطلب إلى Gemini: {e}"
                st.error(err_display)
                st.session_state.messages.append({"role": "assistant", "content": err_display})
