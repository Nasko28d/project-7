import streamlit as st
import random
import re

st.set_page_config(page_title="Помощник за Учители", page_icon="🍎")
st.title("🍎 Интерактивен помощник за учители")

tool = st.sidebar.radio(
    "Изберете инструмент:",
    [
        "Тест с празни места (от текст)",
        "Генератор на групи за работа в час",
        "Калкулатор на оценки по точки"
    ]
)

# --- ИНСТРУМЕНТ 1: Тест с празни места ---
if tool == "Тест с празни места (от текст)":
    st.subheader("📝 Създаване на работен лист с липсващи думи")
    text = st.text_area("Поставете текст от урок:", height=150, placeholder="Въведете текст тук...")
    difficulty = st.slider("Колко думи да се скрият (в %)?", 10, 50, 20)

    if st.button("Създай работен лист"):
        if text.strip():
            words = text.split()
            hidden_words = []
            new_words = []
            
            for word in words:
                clean_word = re.sub(r'[^\w\s]', '', word)
                # Скриваме само по-дълги думи (над 4 букви) с определена вероятност
                if len(clean_word) > 4 and random.randint(1, 100) <= difficulty:
                    hidden_words.append(clean_word)
                    punct = word[len(clean_word):]
                    new_words.append("__________" + punct)
                else:
                    new_words.append(word)
            
            worksheet = " ".join(new_words)
            random.shuffle(hidden_words)
            
            st.markdown("### Работен лист за учениците:")
            st.info(worksheet)
            
            st.markdown("**Думи за попълване (разбъркани):**")
            st.write(", ".join(hidden_words))
        else:
            st.warning("Моля, въведете текст.")

# --- ИНСТРУМЕНТ 2: Разделяне на групи ---
elif tool == "Генератор на групи за работа в час":
    st.subheader("👥 Случайно разпределение по отбори")
    names_input = st.text_area("Въведете имената на учениците (по едно на ред):", height=150)
    num_groups = st.number_input("Брой групи:", min_value=2, max_value=10, value=3)

    if st.button("Разпредели учениците"):
        names = [n.strip() for n in names_input.split("\n") if n.strip()]
        if len(names) >= num_groups:
            random.shuffle(names)
            groups = [names[i::num_groups] for i in range(num_groups)]
            
            cols = st.columns(num_groups)
            for idx, group in enumerate(groups):
                with cols[idx]:
                    st.markdown(f"**Група {idx + 1}**")
                    for student in group:
                        st.write(f"- {student}")
        else:
            st.warning("Въведете повече ученици от броя на групите.")

# --- ИНСТРУМЕНТ 3: Калкулатор за оценки ---
elif tool == "Калкулатор на оценки по точки":
    st.subheader("📊 Изчисляване на оценка по скала")
    max_points = st.number_input("Максимален брой точки на теста:", min_value=1, value=30)
    student_points = st.number_input("Точки на ученика:", min_value=0, max_value=max_points, value=20)
    
    percentage = (student_points / max_points) * 100
    
    # Стандартна скала (може да се променя)
    if percentage < 30:
        grade = "Слаб (2)"
    elif percentage < 50:
        grade = "Среден (3)"
    elif percentage < 70:
        grade = "Добър (4)"
    elif percentage < 85:
        grade = "Много добър (5)"
    else:
        grade = "Отличен (6)"
        
    st.metric(label="Резултат", value=grade, delta=f"{percentage:.1f}% верни отговори")
