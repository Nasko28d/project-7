import streamlit as st
from docx import Document
import io
import random

# 1. Настройки на страницата
st.set_page_config(
    page_title="Учителски Помощник (Офлайн)",
    page_icon="🎓",
    layout="centered"
)

# 2. Персонализиран фон (Background) и стил
page_bg_css = """
<style>
[data-testid="stAppViewContainer"] {
    background: linear-gradient(135deg, #e0f2fe 0%, #f0fdf4 50%, #fef9c3 100%);
}
[data-testid="stSidebar"] {
    background-color: rgba(255, 255, 255, 0.9);
    border-right: 1px solid #cbd5e1;
}
[data-testid="stHeader"] {
    background-color: rgba(0, 0, 0, 0);
}
</style>
"""
st.markdown(page_bg_css, unsafe_allow_html=True)

st.title("🎓 Помощник за Учители (Без API)")

WORD_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"


# =========================================================
# ПОМОЩНИ ФУНКЦИИ (всички са дефинирани ПРЕДИ if/elif веригата)
# =========================================================
def create_word_doc(title, content_text, is_test=False):
    doc = Document()
    doc.add_heading(title, level=1)

    if is_test:
        doc.add_paragraph("Име и фамилия: ........................................................................   Клас: ........   №: ........")
        doc.add_paragraph("-" * 75)

    for line in content_text.split("\n"):
        if line.strip():
            p = doc.add_paragraph(line.strip())
            if line.strip()[0].isdigit() and "." in line[:4]:
                p.runs[0].bold = True

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def create_lesson_word(subj, grade, topic, lesson_type, duration, goals, materials, methods, steps, homework):
    doc = Document()
    doc.add_heading("ПЛАН-КОНСПЕКТ НА УРОК", level=1)

    info_p = doc.add_paragraph()
    info_p.add_run("Учебен предмет: ").bold = True
    info_p.add_run(f"{subj or 'Не е посочен'}   |   ")
    info_p.add_run("Клас: ").bold = True
    info_p.add_run(f"{grade}\n")
    info_p.add_run("Тема на урока: ").bold = True
    info_p.add_run(f"{topic or 'Не е посочена'}\n")
    info_p.add_run("Вид на урока: ").bold = True
    info_p.add_run(f"{lesson_type} ({duration} мин.)")

    doc.add_heading("1. Цели на урока", level=2)
    doc.add_paragraph(goals if goals.strip() else "Да се усвоят и приложат основните знания и умения по темата.")

    doc.add_heading("2. Необходими материали и методи", level=2)
    doc.add_paragraph(f"Материали: {', '.join(materials) if materials else 'Учебник, тетрадка, дъска'}")
    doc.add_paragraph(f"Методи и похвати: {', '.join(methods) if methods else 'Беседа, обяснение, самостоятелна работа'}")

    doc.add_heading("3. Ход на урока", level=2)
    table = doc.add_table(rows=1, cols=3)
    table.style = 'Table Grid'
    hdr_cells = table.rows[0].cells
    hdr_cells[0].text = 'Време'
    hdr_cells[1].text = 'Етап на урока'
    hdr_cells[2].text = 'Дейност на учителя и учениците'
    for cell in hdr_cells:
        cell.paragraphs[0].runs[0].bold = True

    for time_str, stage_name, activity in steps:
        row_cells = table.add_row().cells
        row_cells[0].text = time_str
        row_cells[1].text = stage_name
        row_cells[2].text = activity

    doc.add_heading("4. Домашна работа", level=2)
    doc.add_paragraph(homework if homework.strip() else "Няма зададена домашна работа.")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def generate_lesson_steps(l_type, total_mins, topic):
    t1 = max(3, round(total_mins * 0.10))
    t2 = max(5, round(total_mins * 0.15))
    t4 = max(4, round(total_mins * 0.12))
    t5 = max(2, round(total_mins * 0.08))
    t3 = total_mins - (t1 + t2 + t4 + t5)

    if l_type == "Нови знания":
        return [
            (f"{t1} мин.", "Организационен момент", "Поздрав, проверка на присъствията и готовността на класа за работа."),
            (f"{t2} мин.", "Актуализиране на знания", "Проверка на домашната работа и кратка беседа за свързване със стария материал."),
            (f"{t3} мин.", "Преподаване на новия материал", f"Обяснение на темата '{topic or 'новия урок'}'. Записване на плана на дъската и работа с примери."),
            (f"{t4} мин.", "Затвърдяване", "Кратки въпроси или задача за проверка доколко учениците са разбрали новия материал."),
            (f"{t5} мин.", "Заключение и домашна работа", "Обобщение на наученото, оценка на активността и задаване на домашна работа.")
        ]
    elif l_type == "Упражнение":
        return [
            (f"{t1} мин.", "Организационен момент", "Проверка на присъствията и подготовка на работните материали."),
            (f"{t2} мин.", "Припомняне на правилата", "Кратък преговор на основните правила и формули, необходими за упражненията."),
            (f"{t3} мин.", "Практическа работа", "Изпълнение на задачи от учебника/работния лист. Индивидуална или групова работа с насоки от учителя."),
            (f"{t4} мин.", "Проверка и анализ", "Обсъждане на решенията на дъската и коригиране на допуснатите грешки."),
            (f"{t5} мин.", "Оценяване и домашна работа", "Поощряване на най-активните ученици и поставяне на задачи за самоподготовка.")
        ]
    elif l_type == "Обобщение":
        return [
            (f"{t1} мин.", "Организационен момент", "Въвеждане в целта на обобщителния урок."),
            (f"{t2} мин.", "Систематизиране (Мозъчна атака)", "Извеждане на основните понятия и връзки от целия раздел на дъската (мисловна карта)."),
            (f"{t3} мин.", "Обобщаващи задачи / Дискусия", "Работа по казуси, сравнителни таблици или отборна викторина върху раздела."),
            (f"{t4} мин.", "Самооценка", "Учениците попълват кратък чеклист какво вече знаят и какво трябва да преговорят."),
            (f"{t5} мин.", "Заключение", "Насоки за предстоящо контролно и обобщаваща оценка на класа.")
        ]
    else:  # Контрол и оценка
        return [
            (f"{t1} мин.", "Инструктаж", "Раздаване на тестовете/вариантите и разясняване на критериите за оценяване."),
            (f"{t2 + t3 + t4} мин.", "Самостоятелна работа", "Изпълнение на контролната работа от учениците при спазване на тишина и ред."),
            (f"{t5} мин.", "Събиране на работите", "Приключване на работата, събиране на листовете и кратка обратна връзка за трудността.")
        ]


def create_rubric_word(task_name, subj, grade, levels, criteria_rows):
    doc = Document()
    doc.add_heading("КРИТЕРИАЛНА МАТРИЦА", level=1)
    p = doc.add_paragraph()
    p.add_run("Задача: ").bold = True
    p.add_run(f"{task_name or 'Не е посочена'}   |   ")
    p.add_run("Предмет: ").bold = True
    p.add_run(f"{subj or '—'}   |   ")
    p.add_run("Клас: ").bold = True
    p.add_run(grade)

    table = doc.add_table(rows=1, cols=len(levels) + 1)
    table.style = 'Table Grid'
    hdr = table.rows[0].cells
    hdr[0].text = "Критерий"
    for i, (lvl_name, pts) in enumerate(levels, 1):
        hdr[i].text = f"{lvl_name} ({pts} т.)"
    for c in hdr:
        c.paragraphs[0].runs[0].bold = True

    for crit, descs in criteria_rows:
        cells = table.add_row().cells
        cells[0].text = crit
        for i, d in enumerate(descs, 1):
            cells[i].text = d

    max_total = len(criteria_rows) * max(pts for _, pts in levels)
    doc.add_paragraph("")
    doc.add_paragraph(f"Максимален брой точки: {max_total}")
    doc.add_paragraph("Име на ученика: ................................................   Получени точки: ........   Оценка: ........")

    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def create_email_word(subject, body):
    doc = Document()
    doc.add_heading(subject, level=1)
    for line in body.split("\n"):
        doc.add_paragraph(line)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


# 3. Странично меню
st.sidebar.header("🛠️ Инструменти")
tool = st.sidebar.radio(
    "Изберете функция:",
    [
        "💬 Чат с исторически герой",
        "📝 Генератор на тест (от въведени въпроси)",
        "📋 Бърз план на урок (Шаблон)",
        "📊 Критериална матрица (Рубрика)",
        "✉️ Имейл до родител (Шаблони)"
    ]
)

# =========================================================
# ИНСТРУМЕНТ 1: ЧАТБОТ БЕЗ API
# =========================================================
if tool == "💬 Чат с исторически герой":
    st.subheader("🎭 Среща с историческа личност")

    col1, col2 = st.columns([3, 1])
    with col1:
        hero = st.selectbox("Изберете събеседник:", ["Васил Левски", "Христо Ботев", "Иван Вазов"])
    with col2:
        st.write("")
        st.write("")
        if st.button("🗑️ Изчисти"):
            st.session_state.chat_history = []
            st.session_state.active_hero = None
            st.rerun()

    heroes_db = {
        "Васил Левски": {
            "greeting": "Здравейте, млади приятели! Аз съм Васил Левски. Попитайте ме за моя роден град, за комитетите или за моя завет!",
            "topics": {
                "роден": "Роден съм на 18 юли 1837 г. в будния подбалкански град Карлово в семейството на Иван и Гина Кунчеви.",
                "карлово": "Карлово е моят роден край. Там оставих майка си, за да тръгна по пътя на народната свобода.",
                "комитет": "Създадох Вътрешната революционна организация, защото вярвах, че освобождението ни трябва да дойде от самите нас, а не от чужда помощ.",
                "девиз": "Моят завет е кратък: 'Дела трябват, а не думи!' и 'Ако печеля, печеля за цял народ – ако загубя, губя само мене си.'",
                "свобода": "Ние сме във времето и времето е в нас; то нас обръща и ние него обръщаме. Свободата иска чисти и единни сърца!"
            },
            "suggestions": ["Къде си роден?", "Какъв е твоят девиз?", "Защо създаде комитетите?"]
        },
        "Христо Ботев": {
            "greeting": "Здравейте, юнаци! Аз съм Христо Ботев – поет и революционер. Какво искате да знаете за моята поезия, вестниците или четата?",
            "topics": {
                "роден": "Роден съм на 6 януари 1848 г. в Калофер. Баща ми, даскал Ботьо Петков, ме научи да обичам книгата и родината.",
                "поезия": "Написах само 20 стихотворения, но в тях вложих цялата си душа – 'Хаджи Димитър', 'Майце си', 'Моята молитва', 'На прощаване'.",
                "козлодуй": "През май 1876 г. с моята чета превзехме кораба 'Радецки' и слязохме на българския бряг при Козлодуй, за да помогнем на Априлското въстание.",
                "свобода": "Тоз, който падне в бой за свобода, той не умира!"
            },
            "suggestions": ["Къде си роден?", "Разкажи за твоята поезия", "Какво стана при Козлодуй?"]
        },
        "Иван Вазов": {
            "greeting": "Добре дошли, драги ученици! Аз съм Иван Вазов. Питайте ме за 'Под игото', за българския език или за моите пътешествия из родината.",
            "topics": {
                "роден": "Роден съм на 9 юли 1850 г. в Сопот – красив град в полите на Стара планина.",
                "под игото": "Романът 'Под игото' написах в изгнание в Одеса. В него описах живота на българите в навечерието на Априлското въстание.",
                "език": "В стихотворението 'Българският език' защитих нашата реч от онези, които я наричаха груба. Тя е свещена и звучна!",
                "опълченците": "'Опълченците на Шипка' е част от цикъла 'Епопея на забравените', с който исках да припомня героизма на българите."
            },
            "suggestions": ["Къде си роден?", "Как написа 'Под игото'?", "Защо написа 'Българският език'?"]
        }
    }

    current_hero = heroes_db[hero]

    if "chat_history" not in st.session_state or st.session_state.get("active_hero") != hero:
        st.session_state.active_hero = hero
        st.session_state.chat_history = [{"role": "assistant", "content": current_hero["greeting"]}]

    for msg in st.session_state.chat_history:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    st.write("💡 **Бързи въпроси (натиснете бутон или напишете свой въпрос долу):**")
    b_cols = st.columns(len(current_hero["suggestions"]))
    clicked_question = None
    for idx, q_text in enumerate(current_hero["suggestions"]):
        if b_cols[idx].button(q_text, key=f"btn_{idx}"):
            clicked_question = q_text

    typed_question = st.chat_input(f"Попитайте {hero}...")
    user_query = clicked_question or typed_question

    if user_query:
        st.session_state.chat_history.append({"role": "user", "content": user_query})

        reply = None
        q_lower = user_query.lower()
        for keyword, answer in current_hero["topics"].items():
            if keyword in q_lower:
                reply = answer
                break

        if not reply:
            avail_topics = ", ".join(current_hero["topics"].keys())
            reply = f"Интересен въпрос! За съжаление в моята офлайн памет нямам записан отговор за това. Опитайте да ме попитате за: **{avail_topics}**."

        st.session_state.chat_history.append({"role": "assistant", "content": reply})
        st.rerun()

# =========================================================
# ИНСТРУМЕНТ 2: ГЕНЕРАТОР НА ТЕСТ
# =========================================================
elif tool == "📝 Генератор на тест (от въведени въпроси)":
    st.subheader("📝 Офлайн генератор и разбърквач на тестове")
    st.info("Въведете въпросите и отговорите, а приложението автоматично ще създаде **Група А и Група Б** с разбъркан ред и Word файл за печат.")

    col1, col2 = st.columns(2)
    with col1:
        subject = st.text_input("Предмет:", value="История и цивилизации")
    with col2:
        grade = st.selectbox("Клас:", [f"{i}. клас" for i in range(1, 13)], index=5)

    raw_questions = st.text_area(
        "Въпроси (формат: Въпрос | Верен отговор | Грешен 1 | Грешен 2 | Грешен 3):",
        height=180,
        value=(
            "През коя година е основана Българската държава? | 681 г. | 864 г. | 1018 г. | 1396 г.\n"
            "Кой владетел покръства българите? | Княз Борис I | Хан Аспарух | Цар Симеон I | Хан Крум\n"
            "Къде е първата българска столица? | Плиска | Велики Преслав | Търново | Охрид\n"
            "Кой създава глаголицата? | Св. св. Кирил и Методий | Климент Охридски | Паисий Хилендарски | Софроний Врачански"
        )
    )

    if st.button("Генерирай Група А и Група Б ✨", type="primary"):
        lines = [line.strip() for line in raw_questions.split("\n") if "|" in line]
        if not lines:
            st.warning("Моля, въведете поне един въпрос, разделен със знака '|'.")
        else:
            parsed_q = []
            for line in lines:
                parts = [p.strip() for p in line.split("|")]
                if len(parts) >= 2:
                    parsed_q.append((parts[0], parts[1], parts[1:]))

            output_text = ""
            answer_key = "\n--- КЛЮЧ С ВЕРНИТЕ ОТГОВОРИ ---\n"
            letters = ["А", "Б", "В", "Г", "Д"]

            for group_name in ["ГРУПА А", "ГРУПА Б"]:
                output_text += f"\n================ {group_name} ================\n\n"
                answer_key += f"\n{group_name}:\n"

                shuffled_questions = parsed_q.copy()
                random.shuffle(shuffled_questions)

                for i, (q_text, correct_ans, all_ans) in enumerate(shuffled_questions, 1):
                    shuffled_ans = all_ans.copy()
                    random.shuffle(shuffled_ans)

                    output_text += f"{i}. {q_text}\n"
                    key_written = False
                    for idx, ans in enumerate(shuffled_ans):
                        letter = letters[idx] if idx < len(letters) else str(idx + 1)
                        output_text += f"   {letter}) {ans}\n"
                        if ans == correct_ans and not key_written:
                            answer_key += f"{i}. {letter} ({correct_ans})\n"
                            key_written = True
                    output_text += "\n"

            full_test = output_text + answer_key
            st.markdown("### Преглед на теста:")
            st.text(full_test)

            word_doc = create_word_doc(f"Тест по {subject} – {grade}", full_test, is_test=True)
            st.download_button(
                label="📄 Свали готовия тест като Word (.docx)",
                data=word_doc,
                file_name=f"Test_{subject}_{grade}.docx",
                mime=WORD_MIME
            )

# =========================================================
# ИНСТРУМЕНТ 3: ПЛАН НА УРОК
# =========================================================
elif tool == "📋 Бърз план на урок (Шаблон)":
    st.subheader("📋 Конструктор на план-конспект за урок")

    c1, c2 = st.columns(2)
    with c1:
        subj = st.text_input("Учебен предмет:", placeholder="напр. Български език и литература")
        topic = st.text_input("Тема на урока:", placeholder="напр. Видове изречения по цел на изказване")
    with c2:
        grade = st.selectbox("Клас:", [f"{i}. клас" for i in range(1, 13)], index=4)
        lesson_type = st.selectbox("Вид на урока:", ["Нови знания", "Упражнение", "Обобщение", "Контрол и оценка"])

    c3, c4 = st.columns(2)
    with c3:
        duration = st.radio("Продължителност на часа:", [35, 40, 45, 80], index=1, horizontal=True)
    with c4:
        materials = st.multiselect(
            "Необходими материали:",
            ["Учебник и тетрадка", "Мултимедия / Презентация", "Работни листове", "Интерактивна дъска", "Табла / Карти", "Лабораторни уреди"],
            default=["Учебник и тетрадка", "Мултимедия / Презентация"]
        )

    methods = st.multiselect(
        "Методи на преподаване:",
        ["Беседа", "Обяснение / Лекция", "Работа в групи", "Мозъчна атака", "Дискусия", "Самостоятелна работа", "Ролева игра", "Решаване на казуси"],
        default=["Беседа", "Самостоятелна работа"]
    )

    goals = st.text_area(
        "Основни цели на урока (можете да редактирате):",
        height=90,
        value="1. Образователна: Учениците да усвоят ключовите понятия по темата.\n2. Практическа: Да прилагат наученото при решаване на конкретни задачи.\n3. Възпитателна: Да развиват умения за работа в екип и критично мислене."
    )

    homework = st.text_input("Домашна работа:", placeholder="напр. Учебна тетрадка, стр. 24, упр. 1 и 2")

    if st.button("Генерирай план-конспект ✨", type="primary"):
        steps = generate_lesson_steps(lesson_type, duration, topic)

        st.markdown("---")
        st.markdown(f"### 📄 План-конспект: {topic or 'Без заглавие'}")
        st.markdown(f"**Предмет:** {subj or '—'} | **Клас:** {grade} | **Вид:** {lesson_type} ({duration} мин.)")
        st.markdown(f"**Материали:** {', '.join(materials) if materials else '—'}")
        st.markdown(f"**Методи:** {', '.join(methods) if methods else '—'}")

        st.markdown("#### Цели:")
        st.write(goals)

        st.markdown("#### Ход на урока:")
        md_table = "| Време | Етап | Дейност |\n|---|---|---|\n"
        for t, s, a in steps:
            md_table += f"| **{t}** | {s} | {a} |\n"
        st.markdown(md_table)

        st.markdown(f"**Домашна работа:** {homework if homework.strip() else 'Няма зададена.'}")

        word_file = create_lesson_word(subj, grade, topic, lesson_type, duration, goals, materials, methods, steps, homework)
        st.download_button(
            label="📥 Свали план-конспекта в Word (.docx)",
            data=word_file,
            file_name=f"Plan_{subj or 'urok'}_{grade.replace('. ', '_')}.docx",
            mime=WORD_MIME
        )

# =========================================================
# ИНСТРУМЕНТ 4: КРИТЕРИАЛНА МАТРИЦА (РУБРИКА)
# =========================================================
elif tool == "📊 Критериална матрица (Рубрика)":
    st.subheader("📊 Генератор на критериална матрица")

    c1, c2 = st.columns(2)
    with c1:
        r_task = st.text_input("Задача / работа за оценяване:", placeholder="напр. Реферат за Васил Левски")
        r_subj = st.text_input("Предмет:", placeholder="напр. История и цивилизации", key="r_subj")
    with c2:
        r_grade = st.selectbox("Клас:", [f"{i}. клас" for i in range(1, 13)], index=5, key="r_grade")
        r_levels_n = st.radio("Брой нива:", [3, 4], index=1, horizontal=True)

    level_sets = {
        3: [("Отлично", 3), ("Добро", 2), ("Начално ниво", 1)],
        4: [("Отлично", 4), ("Добро", 3), ("Задоволително", 2), ("Необходимо подобрение", 1)],
    }
    levels = level_sets[r_levels_n]

    raw_criteria = st.text_area(
        "Критерии (по един на ред):",
        height=150,
        value="Съдържание и точност\nСтруктура и логика\nЕзик и правопис\nОформление\nУстно представяне"
    )

    # Описания по ниво - обобщени шаблони, които учителят може да редактира в Word
    generic_desc = {
        4: ["Напълно и убедително изпълнено.", "Изпълнено добре, с малки пропуски.", "Изпълнено частично, с отделни грешки.", "Изпълнено слабо или липсва."],
        3: ["Напълно и убедително изпълнено.", "Изпълнено частично, с пропуски.", "Изпълнено слабо или липсва."],
    }

    if st.button("Генерирай матрица ✨", type="primary"):
        crit_list = [c.strip() for c in raw_criteria.split("\n") if c.strip()]
        if not crit_list:
            st.warning("Моля, въведете поне един критерий.")
        else:
            criteria_rows = [(c, generic_desc[r_levels_n]) for c in crit_list]

            md = "| Критерий | " + " | ".join(f"{n} ({p} т.)" for n, p in levels) + " |\n"
            md += "|---|" + "---|" * len(levels) + "\n"
            for crit, descs in criteria_rows:
                md += f"| **{crit}** | " + " | ".join(descs) + " |\n"
            st.markdown(md)

            max_total = len(crit_list) * levels[0][1]
            st.markdown(f"**Максимален брой точки:** {max_total}")
            st.caption("Описанията са обобщени - след изтегляне можете да ги редактирате във Word според конкретната задача.")

            rubric_file = create_rubric_word(r_task, r_subj, r_grade, levels, criteria_rows)
            st.download_button(
                label="📥 Свали матрицата в Word (.docx)",
                data=rubric_file,
                file_name="Kriterialna_matritsa.docx",
                mime=WORD_MIME
            )

# =========================================================
# ИНСТРУМЕНТ 5: ИМЕЙЛ ДО РОДИТЕЛ (ШАБЛОНИ)
# =========================================================
elif tool == "✉️ Имейл до родител (Шаблони)":
    st.subheader("✉️ Шаблони за съобщения до родители")

    c1, c2 = st.columns(2)
    with c1:
        e_type = st.selectbox(
            "Вид съобщение:",
            [
                "Покана за родителска среща",
                "Похвала за ученик",
                "Притеснение за успеха",
                "Притеснение за поведението",
                "Отсъствия",
                "Домашни и материали",
            ]
        )
        parent_name = st.text_input("Към (напр. Уважаема г-жо Иванова):", placeholder="Уважаеми родители")
    with c2:
        student = st.text_input("Име на ученика:", placeholder="напр. Мария")
        teacher = st.text_input("Вашето име:", placeholder="напр. Петрова")

    e_subj = st.text_input("Предмет (по желание):", placeholder="напр. История")
    extra = st.text_input("Дата / час / детайл (по желание):", placeholder="напр. 12.12.2026 г., 18:00 ч., кабинет 14")

    greeting = parent_name.strip() or "Уважаеми родители"
    st_name = student.strip() or "Вашето дете"
    subj_txt = f" по {e_subj.strip()}" if e_subj.strip() else ""
    extra_txt = extra.strip()
    sign = teacher.strip() or "Класният ръководител"

    templates = {
        "Покана за родителска среща": (
            "Покана за родителска среща",
            f"{greeting},\n\nУчтиво Ви каня на родителска среща, която ще се проведе на: {extra_txt or '[дата, час и място]'}.\n\n"
            "Ще обсъдим успеха и поведението на класа, предстоящите дейности и организационни въпроси.\n"
            "Присъствието Ви е важно за съвместната ни работа.\n\nС уважение,\n" + sign
        ),
        "Похвала за ученик": (
            f"Положителна обратна връзка за {st_name}",
            f"{greeting},\n\nИскам да споделя с Вас, че {st_name} се представя много добре{subj_txt}. "
            "Проявява интерес, старание и добро отношение към съучениците си.\n"
            f"{('Особено ценя: ' + extra_txt + '.') if extra_txt else ''}\n"
            "Поздравления за постигнатото - моля, продължавайте да го подкрепяте!\n\nС уважение,\n" + sign
        ),
        "Притеснение за успеха": (
            f"Относно успеха на {st_name}",
            f"{greeting},\n\nПишa Ви във връзка с постиженията на {st_name}{subj_txt}. "
            "Напоследък забелязвам затруднения, които влияят на оценките.\n"
            f"{('Конкретно: ' + extra_txt + '.') if extra_txt else ''}\n"
            "Бих искал/а да обсъдим как заедно можем да подкрепим ученика - чрез допълнителна работа, консултация или по-редовна подготовка вкъщи.\n"
            "Моля, свържете се с мен за удобно време за разговор.\n\nС уважение,\n" + sign
        ),
        "Притеснение за поведението": (
            f"Относно поведението на {st_name}",
            f"{greeting},\n\nПишa Ви във връзка с поведението на {st_name} в час{subj_txt}. "
            f"{('Става дума за: ' + extra_txt + '.') if extra_txt else 'Наблюдавах ситуации, които нарушават работата в класа.'}\n"
            "Убеден/а съм, че със съвместни усилия ще намерим подходящо решение.\n"
            "Предлагам да си уговорим разговор.\n\nС уважение,\n" + sign
        ),
        "Отсъствия": (
            f"Отсъствия на {st_name}",
            f"{greeting},\n\nИнформирам Ви, че {st_name} има отсъствия, които не са обосновани с документ.\n"
            f"{('Период/детайл: ' + extra_txt + '.') if extra_txt else ''}\n"
            "Моля, представете необходимите документи (медицинска бележка или заявление от родител) в рамките на законовия срок.\n\n"
            "С уважение,\n" + sign
        ),
        "Домашни и материали": (
            f"Домашна работа и материали - {st_name}",
            f"{greeting},\n\nНапомням, че{subj_txt and ' по ' + e_subj.strip()} {st_name} има неизпълнени задачи/липсващи материали.\n"
            f"{('Подробности: ' + extra_txt + '.') if extra_txt else ''}\n"
            "Моля, подкрепете ученика да ги набави и изпълни навреме.\n\nС уважение,\n" + sign
        ),
    }

    subject_line, body_default = templates[e_type]
    body_default = "\n".join(l for l in body_default.split("\n") if l.strip() != "" or True)

    st.markdown("**Заглавие:**")
    email_subject = st.text_input("Тема на имейла", value=subject_line, label_visibility="collapsed")
    st.markdown("**Текст (можете да го редактирате):**")
    email_body = st.text_area(
        "Текст на имейла",
        value=body_default,
        height=300,
        label_visibility="collapsed",
        key=f"body_{e_type}_{st_name}_{subj_txt}_{extra_txt}_{greeting}_{sign}"
    )

    st.download_button(
        label="📥 Свали като Word (.docx)",
        data=create_email_word(email_subject, email_body),
        file_name="Imeyl_do_roditel.docx",
        mime=WORD_MIME
    )
    st.download_button(
        label="📄 Свали като текст (.txt)",
        data=f"{email_subject}\n\n{email_body}".encode("utf-8"),
        file_name="Imeyl_do_roditel.txt",
        mime="text/plain"
    )
