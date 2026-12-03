import streamlit as st
import urllib.request
import json

st.set_page_config(page_title="AI Помощник за Учители", page_icon="📚")
st.title("📚 AI Асистент за Учители")

api_key = st.secrets.get("GROQ_API_KEY")

if not api_key:
    st.error("⚠️ Липсва GROQ_API_KEY в настройките (Secrets)!")
    st.stop()

# Интерфейс
tool = st.sidebar.radio(
    "Изберете инструмент:",
    ["План на урок", "Генератор на тест", "Опростяване на текст"]
)

subject = st.text_input("Предмет:", placeholder="напр. История, Биология")
grade = st.selectbox("Клас:", [f"{i}. клас" for i in range(1, 13)])
topic = st.text_area("Тема или текст:", height=150)

# Функция за директна връзка с Groq без външни библиотеки
def ask_groq(prompt, key):
    url = "https://groq.com"
    headers = {
        "Authorization": f"Bearer {key}",
        "Content-Type": "application/json",
        "User-Agent": "Mozilla/5.0"
    }
    data = {
        "model": "llama-3.3-70b-versatile",
        "messages": [
            {"role": "system", "content": "Ти си опитен български учител. Пиши на правилен български език."},
            {"role": "user", "content": prompt}
        ],
        "temperature": 0.7
    }
    
    req = urllib.request.Request(url, data=json.dumps(data).encode("utf-8"), headers=headers)
    with urllib.request.urlopen(req) as response:
        result = json.loads(response.read().decode("utf-8"))
        return result["choices"][0]["message"]["content"]

# Генериране
if st.button("Генерирай ✨", type="primary"):
    if not topic.strip():
        st.warning("Моля, въведете тема или текст.")
    else:
        with st.spinner("AI подготвя материалите..."):
            if tool == "План на урок":
                prompt = f"Създай план на урок по {subject} за {grade} на тема: '{topic}'."
            elif tool == "Генератор на тест":
                prompt = f"Създай тест с 5 въпроса с избираем отговор по {subject} за {grade} върху: '{topic}'. Добави верните отговори накрая."
            else:
                prompt = f"Опрости следния текст по {subject} за ученици в {grade}: '{topic}'"

            try:
                answer = ask_groq(prompt, api_key)
                st.markdown("### 📝 Резултат:")
                st.markdown(answer)
            except Exception as e:
                st.error(f"Грешка при връзката: {e}")
