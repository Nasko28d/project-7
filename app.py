import streamlit as st
from transformers import pipeline

st.set_page_config(page_title="Вграден AI за Учители", page_icon="🧠")
st.title("🧠 Помощник за учители с вграден AI")
st.caption("Работи без външни API ключове – моделът се зарежда директно в приложението.")

# Зареждане на малък AI модел на Alibaba (Qwen 2.5 - 0.5B) в паметта
@st.cache_resource
def load_ai_model():
    return pipeline(
        "text-generation",
        model="Qwen/Qwen2.5-0.5B-Instruct",
        device_map="cpu"
    )

with st.spinner("Зареждане на вградения AI модел (първия път отнема около 30 сек.)..."):
    generator = load_ai_model()

# Интерфейс за учителя
tool = st.sidebar.radio(
    "Изберете задача:",
    [
        "Идеи за начало на урок",
        "Въпроси за дискусия",
        "Опростяване на изречение"
    ]
)

topic = st.text_area("Въведете тема или кратък текст:", height=120)

if st.button("Генерирай ✨", type="primary"):
    if not topic.strip():
        st.warning("Моля, въведете текст.")
    else:
        with st.spinner("AI мисли..."):
            if tool == "Идеи за начало на урок":
                prompt = f"Дай 3 кратки идеи как учител да започне интересно урок на тема: {topic}"
            elif tool == "Въпроси за дискусия":
                prompt = f"Напиши 3 въпроса за дискусия с ученици по темата: {topic}"
            else:
                prompt = f"Обясни това с по-прости думи за ученици: {topic}"

            messages = [
                {"role": "system", "content": "Ти си полезен учителски асистент. Отговаряй кратко на български език."},
                {"role": "user", "content": prompt}
            ]

            output = generator(messages, max_new_tokens=250, temperature=0.7)
            answer = output[0]["generated_text"][-1]["content"]

            st.markdown("### 📝 Резултат:")
            st.write(answer)
