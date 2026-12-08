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

    try:
        client = genai.Client(api_key=api_key)
        res = client.models.generate_content(
            model="gemini-2.5-flash",
            contents=convo,
        )
        if res and getattr(res, "text", None):
            return res.text.strip()
        return "لم يرجع الذكاء نصاً، حاول مرة ثانية."
    except Exception as e:
        return f"خطأ من Gemini: {str(e)[:220]}"
