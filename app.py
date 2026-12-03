import streamlit as st
from groq import Groq
from docx import Document
import io

# Настройки на страницата
st.set_page_config(page_title="AI Помощник за Учители", page_icon="🎓", layout="centered")
st.title("🎓 AI Асистент за Учители")

# Проверка за API ключ
api_key = st.secrets.get("GROQ_API_KEY")
if not api_key:
    st.error("⚠️ Липсва GROQ_API_KEY! Добавете го в Settings -> Secrets на Streamlit.")
    st.stop()

@st.cache_resource
def get_groq_client(key):
    return Groq(api_key=key)

client = get_groq_client(api_key)

# Функция за превръщане на текста в Word документ (.docx)
def create_word_doc(text_content, subject, grade):
    doc = Document()
    doc.add_heading(f"Тест по {subject or 'предмета'} – {grade}", level=1)
    doc.add_paragraph("Име и фамилия: ........................................................................   Клас: ........   №: ........")
    doc.add_paragraph("-" * 75)
    
    for line in text_content.split("\n"):
        clean_line = line.replace("**", "").replace("###", "").replace("##", "").strip()
        if clean_line:
            p = doc.add_paragraph(clean_line)
            # Удебеляване на въпросите и заглавията
            if clean_line[0].isdigit() and "." in clean_line[:4] or "КЛЮЧ" in clean_line.upper():
                p.runs[0].bold = True
                
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer

# Странично меню
st.sidebar.header("🛠️ Инструменти")
tool = st.sidebar.radio(
    "Изберете задача:",
    [
        "Генератор на тест",
        "План на урок",
        "Диференцирани задачи (3 нива)",
        "Критериална матрица (Рубрика)",
        "Имейл до родител (от бележки)",
        "Ролева игра (Исторически/Литературен герой)"
    ]
)

# Общ контекст
col1, col2 = st.columns(2)
with col1:
    subject = st.text_input("Предмет:", placeholder="напр. История, БЕЛ, Математика")
with col2:
    grade = st.selectbox("Клас:", [f"{i}. клас" for i in range(1, 13)])

# СПЕЦИФИЧНИ НАСТРОЙКИ ЗА ГЕНЕРАТОРА НА ТЕСТ
if tool == "Генератор на тест":
    st.markdown("### ⚙️ Настройки на теста")
    t_col1, t_col2, t_col3 = st.columns(3)
    with t_col1:
        num_mc = st.number_input("Затворени въпроси (А-Г):", min_value=1, max_value=20, value=6)
    with t_col2:
        num_open = st.number_input("Отворени въпроси:", min_value=0, max_value=10, value=2)
    with t_col3:
        difficulty = st.selectbox("Трудност:", ["Базова", "Стандартна", "Повишена (НВО/ДЗИ)"])
        
    include_scale = st.checkbox("Включи точки за всеки въпрос и скала за оценяване (2–6)", value=True)
    two_variants = st.checkbox("Създай 2 равностойни варианта (Група А и Група Б)", value=False)

user_input = st.text_area(
    "Тема на теста или текст от учебника:",
    height=150,
    placeholder="Въведете темата (напр. Българското възраждане) или поставете директно текста на урока..."
)

if "generated_result" not in st.session_state:
    st.session_state.generated_result = ""

if st.button("Генерирай ✨", type="primary"):
    if not user_input.strip():
        st.warning("Моля, въведете тема или текст преди да натиснете бутона.")
    else:
        with st.spinner("AI съставя теста..."):
            subj_text = subject.strip() if subject.strip() else "съответния предмет"
            
            if tool == "Генератор на тест":
                variant_text = "Създай ДВА равностойни варианта (Група А и Група Б)." if two_variants else "Създай един вариант на теста."
                scale_text = "Задължително посочи максималния брой точки след всеки въпрос и добави скала за оценяване (Слаб 2, Среден 3, Добър 4, Много добър 5, Отличен 6) в края." if include_scale else ""
                
                prompt = f"""
                Създай професионален училищен тест по {subj_text} за {grade} върху следния материал/тема: '{user_input}'.
                Изисквания:
                - Трудност: {difficulty}
                - {variant_text}
                - Точно {num_mc} въпроса с избираем отговор (с 4 опции: А, Б, В, Г, от които само една е вярна).
                - Точно {num_open} отворени въпроса, изискващи кратък свободен отговор или аргументация.
                - {scale_text}
                - В самия край, след ясно разделение '--- КЛЮЧ С ВЕРНИТЕ ОТГОВОРИ ---', напиши верните отговори и примерни насоки за отворените въпроси.
                """
            else:
                # Тук остават промптовете за останалите инструменти от предишния код
                prompt = f"Създай материал за {tool} по {subj_text} за {grade} на тема: '{user_input}'."

            try:
                chat_completion = client.chat.completions.create(
                    messages=[
                        {"role": "system", "content": "Ти си опитен български учител и съставител на тестове по стандартите на МОН. Пиши на безупречен български език."},
                        {"role": "user", "content": prompt}
                    ],
                    model="llama-3.3-70b-versatile",
                    temperature=0.5, # По-ниска температура за по-точни факти при тестове
                )
                st.session_state.generated_result = chat_completion.choices[0].message.content
            except Exception as e:
                st.error(f"Грешка: {e}")

# Показване на резултата и бутони за сваляне
if st.session_state.generated_result:
    st.markdown("---")
    st.markdown(st.session_state.generated_result)
    
    st.markdown("### 📥 Изтегляне")
    d_col1, d_col2 = st.columns(2)
    with d_col1:
        word_file = create_word_doc(st.session_state.generated_result, subject, grade)
        st.download_button(
            label="📄 Свали като Word (.docx)",
            data=word_file,
            file_name=f"Test_{grade.replace('. ', '_')}.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
    with d_col2:
        st.download_button(
            label="📝 Свали като текст (.txt)",
            data=st.session_state.generated_result,
            file_name="test.txt",
            mime="text/plain"
        )
