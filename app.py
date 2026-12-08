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
                        if "gemini" in low_c and not any(x in low_c for x in ["embedding", "imagen", "veo", "aqa", "tts", "audio"]):
                            discovered_models.append(clean)
            except Exception:
                discovered_models = []

            candidates = []
            for preferred in ["gemini-2.5-flash", "gemini-2.0-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]:
                if (not discovered_models or preferred in discovered_models) and preferred not in candidates:
                    candidates.append(preferred)
            for item in discovered_models:
                if item not in candidates and "3.1-flash-lite" not in item:
                    candidates.append(item)
            if not candidates:
                candidates = ["gemini-2.5-flash", "gemini-2.0-flash"]

            last_err_text = ""
            for model_name in candidates[:5]:
                for attempt in range(2):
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
                            time.sleep(0.5 * (attempt + 1))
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
