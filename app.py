import streamlit as st
from docx import Document
import io
import random
import json
import datetime
import pandas as pd
from pathlib import Path

# 1. Настройки на страницата
st.set_page_config(
    page_title="Учителски Помощник (Офлайн)",
    page_icon="🎓",
    layout="centered"
)

# 2. Персонализиран фон (Background) и стил
page_bg_css = """
<style>
/* Само полупрозрачен цветен нюанс върху фона на темата,
   така че текстът остава четим и в светъл, и в тъмен режим. */
[data-testid="stAppViewContainer"] {
    background-image: linear-gradient(
        135deg,
        rgba(56, 189, 248, 0.14) 0%,
        rgba(74, 222, 128, 0.10) 50%,
        rgba(250, 204, 21, 0.12) 100%
    );
}
[data-testid="stSidebar"] {
    border-right: 1px solid rgba(128, 128, 128, 0.3);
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



# ---------- Помощни функции за дневника ----------
JOURNAL_FILE = Path(__file__).with_name("dnevnik.json")
GRADE_TYPES = ["Устно изпитване", "Контролна работа", "Тест", "Домашна работа", "Проект / Реферат", "Активност в час", "Срочна / Годишна"]
ABS_KINDS = ["Неуважително", "Уважително"]
GR_COLS = ["student", "subject", "date", "grade", "type", "note"]
AB_COLS = ["student", "date", "kind", "hours", "note"]
GR_NAMES = {"student": "Ученик", "subject": "Предмет", "date": "Дата", "grade": "Оценка", "type": "Вид", "note": "Бележка"}
AB_NAMES = {"student": "Ученик", "date": "Дата", "kind": "Вид", "hours": "Часове", "note": "Бележка"}


def load_journal():
    data = {}
    if JOURNAL_FILE.exists():
        try:
            data = json.loads(JOURNAL_FILE.read_text(encoding="utf-8"))
        except Exception:
            # повреден файл - запазваме копие, за да не се загубят данните
            JOURNAL_FILE.replace(JOURNAL_FILE.with_suffix(".bak"))
            data = {}
    data.setdefault("students", [])
    data.setdefault("grades", [])
    data.setdefault("absences", [])
    return data


def save_journal(data):
    JOURNAL_FILE.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")


def pretty_df(df, mapping):
    d = df.copy()
    if "date" in d.columns and not d.empty:
        d = d.sort_values("date", ascending=False)
        d["date"] = pd.to_datetime(d["date"]).dt.strftime("%d.%m.%Y")
    return d.rename(columns=mapping)


def build_summary(data):
    rows = []
    for name in data["students"]:
        gr = [g["grade"] for g in data["grades"] if g["student"] == name]
        ab = [a for a in data["absences"] if a["student"] == name]
        exc = sum(int(a.get("hours", 1)) for a in ab if a.get("kind") == "Уважително")
        unexc = sum(int(a.get("hours", 1)) for a in ab if a.get("kind") != "Уважително")
        rows.append({
            "Ученик": name,
            "Брой оценки": len(gr),
            "Среден успех": round(sum(gr) / len(gr), 2) if gr else None,
            "Уважителни (ч.)": exc,
            "Неуважителни (ч.)": unexc,
            "Общо отсъствия (ч.)": exc + unexc,
        })
    return pd.DataFrame(rows)


def create_table_word(title, sections):
    doc = Document()
    doc.add_heading(title, level=1)
    for heading, df in sections:
        doc.add_heading(heading, level=2)
        if df.empty:
            doc.add_paragraph("Няма данни.")
            continue
        table = doc.add_table(rows=1, cols=len(df.columns))
        table.style = 'Table Grid'
        for i, col in enumerate(df.columns):
            table.rows[0].cells[i].text = str(col)
            table.rows[0].cells[i].paragraphs[0].runs[0].bold = True
        for _, row in df.iterrows():
            cells = table.add_row().cells
            for i, v in enumerate(row):
                cells[i].text = "" if pd.isna(v) else str(v)
    buffer = io.BytesIO()
    doc.save(buffer)
    buffer.seek(0)
    return buffer


def editor_to_grades(df):
    out = []
    for _, r in df.iterrows():
        if pd.isna(r["student"]) or pd.isna(r["grade"]) or pd.isna(r["date"]) or pd.isna(r["subject"]) or not str(r["subject"]).strip():
            continue
        out.append({
            "student": str(r["student"]),
            "subject": str(r["subject"]).strip(),
            "date": pd.to_datetime(r["date"]).date().isoformat(),
            "grade": int(r["grade"]),
            "type": "" if pd.isna(r["type"]) else str(r["type"]),
            "note": "" if pd.isna(r["note"]) else str(r["note"]),
        })
    return out


def editor_to_absences(df):
    out = []
    for _, r in df.iterrows():
        if pd.isna(r["student"]) or pd.isna(r["date"]):
            continue
        out.append({
            "student": str(r["student"]),
            "date": pd.to_datetime(r["date"]).date().isoformat(),
            "kind": r["kind"] if not pd.isna(r["kind"]) else "Неуважително",
            "hours": 1 if pd.isna(r["hours"]) else int(r["hours"]),
            "note": "" if pd.isna(r["note"]) else str(r["note"]),
        })
    return out


# 3. Странично меню
st.sidebar.header("🛠️ Инструменти")
tool = st.sidebar.radio(
    "Изберете функция:",
    [
        "📒 Дневник (оценки и отсъствия)",
        "📝 Генератор на тест (от въведени въпроси)",
        "📋 Бърз план на урок (Шаблон)",
        "📊 Критериална матрица (Рубрика)",
        "✉️ Имейл до родител (Шаблони)",
        "🤖 Чат помощник за учители (офлайн)"
    ]
)

# =========================================================
# ИНСТРУМЕНТ: ДНЕВНИК ЗА ОЦЕНКИ И ОТСЪСТВИЯ
# =========================================================
if tool == "📒 Дневник (оценки и отсъствия)":
    st.subheader("📒 Дневник за оценки и отсъствия")

    if "journal" not in st.session_state:
        st.session_state.journal = load_journal()
    J = st.session_state.journal
    st.caption(f"Данните се записват във файла **{JOURNAL_FILE.name}** до приложението. Правете от време на време копие на този файл.")

    tab_st, tab_gr, tab_ab, tab_rep = st.tabs(["👥 Ученици", "📝 Оценки", "🗓️ Отсъствия", "📊 Справки"])

    # ---------- УЧЕНИЦИ ----------
    with tab_st:
        names_text = st.text_area(
            "Ученици (по един на ред):",
            value="\n".join(J["students"]),
            height=250,
            key="students_text"
        )
        if st.button("💾 Запази списъка", key="save_students"):
            new_list = []
            for n in names_text.split("\n"):
                n = n.strip()
                if n and n not in new_list:
                    new_list.append(n)
            J["students"] = new_list
            save_journal(J)
            st.success(f"Записани са {len(new_list)} ученици.")
        st.caption("Ако махнете ученик от списъка, оценките и отсъствията му остават във файла, но не се показват в справките.")

    # ---------- ОЦЕНКИ ----------
    with tab_gr:
        if not J["students"]:
            st.info("Първо добавете ученици в раздел „Ученици“.")
        else:
            with st.form("grade_form"):
                c1, c2 = st.columns(2)
                with c1:
                    g_student = st.selectbox("Ученик:", J["students"])
                    g_subject = st.text_input("Предмет:", value=st.session_state.get("last_subject", ""))
                    g_date = st.date_input("Дата:", value=datetime.date.today())
                with c2:
                    g_grade = st.selectbox("Оценка:", [6, 5, 4, 3, 2])
                    g_type = st.selectbox("Вид:", GRADE_TYPES)
                    g_note = st.text_input("Бележка (по желание):")
                if st.form_submit_button("➕ Добави оценка", type="primary"):
                    if not g_subject.strip():
                        st.warning("Моля, въведете предмет.")
                    else:
                        J["grades"].append({
                            "student": g_student, "subject": g_subject.strip(),
                            "date": g_date.isoformat(), "grade": int(g_grade),
                            "type": g_type, "note": g_note.strip()
                        })
                        save_journal(J)
                        st.session_state.last_subject = g_subject.strip()
                        st.success(f"Добавена оценка {g_grade} на {g_student}.")

            with st.expander("📋 Бързо въвеждане за целия клас (напр. след контролна)"):
                with st.form("bulk_grade_form"):
                    b1, b2, b3 = st.columns(3)
                    with b1:
                        b_subject = st.text_input("Предмет:", value=st.session_state.get("last_subject", ""), key="b_subject")
                    with b2:
                        b_date = st.date_input("Дата:", value=datetime.date.today(), key="b_date")
                    with b3:
                        b_type = st.selectbox("Вид:", GRADE_TYPES, index=1, key="b_type")
                    base = pd.DataFrame({
                        "Ученик": J["students"],
                        "Оценка": pd.Series([None] * len(J["students"]), dtype="object")
                    })
                    edited = st.data_editor(
                        base, hide_index=True, disabled=["Ученик"], key="bulk_editor",
                        column_config={"Оценка": st.column_config.SelectboxColumn("Оценка", options=["2", "3", "4", "5", "6"])}
                    )
                    if st.form_submit_button("➕ Запиши попълнените оценки", type="primary"):
                        if not b_subject.strip():
                            st.warning("Моля, въведете предмет.")
                        else:
                            added = 0
                            for _, r in edited.iterrows():
                                if r["Оценка"] is not None and not pd.isna(r["Оценка"]):
                                    J["grades"].append({
                                        "student": r["Ученик"], "subject": b_subject.strip(),
                                        "date": b_date.isoformat(), "grade": int(r["Оценка"]),
                                        "type": b_type, "note": ""
                                    })
                                    added += 1
                            if added:
                                save_journal(J)
                                st.session_state.last_subject = b_subject.strip()
                            st.success(f"Записани оценки: {added}.")

        st.markdown("#### Записани оценки")
        gdf = pd.DataFrame(J["grades"], columns=GR_COLS)
        if gdf.empty:
            st.info("Още няма въведени оценки.")
        else:
            f1, f2 = st.columns(2)
            f_student = f1.selectbox("Покажи ученик:", ["Всички"] + sorted(gdf["student"].unique()), key="gr_f_student")
            f_subject = f2.selectbox("Предмет:", ["Всички"] + sorted(gdf["subject"].unique()), key="gr_f_subject")
            view = gdf
            if f_student != "Всички":
                view = view[view["student"] == f_student]
            if f_subject != "Всички":
                view = view[view["subject"] == f_subject]
            st.dataframe(pretty_df(view, GR_NAMES), hide_index=True)
            if not view.empty:
                st.caption(f"Среден успех на показаните оценки: **{view['grade'].mean():.2f}** (брой: {len(view)})")

            with st.expander("✏️ Редактиране / изтриване на оценки"):
                st.caption("Променете клетка или изберете ред и натиснете Delete, за да го изтриете. След това натиснете „Запази промените“.")
                edit_df = gdf.copy()
                edit_df["date"] = pd.to_datetime(edit_df["date"]).dt.date
                edited_gr = st.data_editor(
                    edit_df, num_rows="dynamic", hide_index=True, key="grades_editor",
                    column_config={
                        "student": st.column_config.SelectboxColumn("Ученик", options=J["students"]),
                        "subject": st.column_config.TextColumn("Предмет"),
                        "date": st.column_config.DateColumn("Дата"),
                        "grade": st.column_config.NumberColumn("Оценка", min_value=2, max_value=6, step=1),
                        "type": st.column_config.SelectboxColumn("Вид", options=GRADE_TYPES),
                        "note": st.column_config.TextColumn("Бележка"),
                    }
                )
                if st.button("💾 Запази промените", key="save_grades_edit"):
                    J["grades"] = editor_to_grades(edited_gr)
                    save_journal(J)
                    st.success("Промените са записани.")
                    st.rerun()

    # ---------- ОТСЪСТВИЯ ----------
    with tab_ab:
        if not J["students"]:
            st.info("Първо добавете ученици в раздел „Ученици“.")
        else:
            with st.form("absence_form"):
                a1, a2 = st.columns(2)
                with a1:
                    a_students = st.multiselect("Отсъстващи ученици:", J["students"])
                    a_date = st.date_input("Дата:", value=datetime.date.today(), key="a_date")
                with a2:
                    a_kind = st.radio("Вид:", ABS_KINDS, horizontal=True)
                    a_hours = st.number_input("Брой часове:", min_value=1, max_value=10, value=1, step=1,
                                              help="За цял учебен ден въведете броя часове по програма.")
                a_note = st.text_input("Бележка (по желание, напр. болест, медицинска бележка):")
                if st.form_submit_button("➕ Добави отсъствие", type="primary"):
                    if not a_students:
                        st.warning("Изберете поне един ученик.")
                    else:
                        for st_name in a_students:
                            J["absences"].append({
                                "student": st_name, "date": a_date.isoformat(), "kind": a_kind,
                                "hours": int(a_hours), "note": a_note.strip()
                            })
                        save_journal(J)
                        st.success(f"Записани отсъствия: {len(a_students)}.")

        st.markdown("#### Записани отсъствия")
        adf = pd.DataFrame(J["absences"], columns=AB_COLS)
        if adf.empty:
            st.info("Още няма въведени отсъствия.")
        else:
            fa = st.selectbox("Покажи ученик:", ["Всички"] + sorted(adf["student"].unique()), key="ab_f_student")
            aview = adf if fa == "Всички" else adf[adf["student"] == fa]
            st.dataframe(pretty_df(aview, AB_NAMES), hide_index=True)
            if not aview.empty:
                exc_h = int(aview.loc[aview["kind"] == "Уважително", "hours"].sum())
                unexc_h = int(aview.loc[aview["kind"] != "Уважително", "hours"].sum())
                st.caption(f"Уважителни: **{exc_h} ч.** | Неуважителни: **{unexc_h} ч.** | Общо: **{exc_h + unexc_h} ч.**")

            with st.expander("✏️ Редактиране / изтриване на отсъствия"):
                st.caption("Променете клетка или изберете ред и натиснете Delete, за да го изтриете. След това натиснете „Запази промените“.")
                edit_ab = adf.copy()
                edit_ab["date"] = pd.to_datetime(edit_ab["date"]).dt.date
                edited_ab = st.data_editor(
                    edit_ab, num_rows="dynamic", hide_index=True, key="absences_editor",
                    column_config={
                        "student": st.column_config.SelectboxColumn("Ученик", options=J["students"]),
                        "date": st.column_config.DateColumn("Дата"),
                        "kind": st.column_config.SelectboxColumn("Вид", options=ABS_KINDS),
                        "hours": st.column_config.NumberColumn("Часове", min_value=1, max_value=10, step=1),
                        "note": st.column_config.TextColumn("Бележка"),
                    }
                )
                if st.button("💾 Запази промените", key="save_abs_edit"):
                    J["absences"] = editor_to_absences(edited_ab)
                    save_journal(J)
                    st.success("Промените са записани.")
                    st.rerun()

    # ---------- СПРАВКИ ----------
    with tab_rep:
        if not J["students"]:
            st.info("Първо добавете ученици в раздел „Ученици“.")
        else:
            summary = build_summary(J)
            st.markdown("#### Обобщение за класа")
            m1, m2, m3 = st.columns(3)
            m1.metric("Ученици", len(J["students"]))
            all_grades = [g["grade"] for g in J["grades"] if g["student"] in J["students"]]
            m2.metric("Среден успех на класа", f"{sum(all_grades) / len(all_grades):.2f}" if all_grades else "—")
            m3.metric("Отсъствия (ч.)", int(summary["Общо отсъствия (ч.)"].sum()))
            st.dataframe(summary, hide_index=True)

            d1, d2 = st.columns(2)
            with d1:
                st.download_button(
                    "📥 Справка за класа (Word)",
                    data=create_table_word("Справка за класа - оценки и отсъствия", [("Обобщение по ученици", summary.fillna("—"))]),
                    file_name="Spravka_klas.docx", mime=WORD_MIME
                )
            with d2:
                st.download_button(
                    "📥 Справка за класа (CSV за Excel)",
                    data=summary.to_csv(index=False).encode("utf-8-sig"),
                    file_name="Spravka_klas.csv", mime="text/csv"
                )

            st.markdown("---")
            st.markdown("#### Справка за отделен ученик")
            sel = st.selectbox("Ученик:", J["students"], key="rep_student")
            sg = pd.DataFrame([g for g in J["grades"] if g["student"] == sel], columns=GR_COLS)
            sa = pd.DataFrame([a for a in J["absences"] if a["student"] == sel], columns=AB_COLS)

            if sg.empty:
                by_subject = pd.DataFrame(columns=["Предмет", "Брой оценки", "Среден успех"])
                st.info("Този ученик още няма оценки.")
            else:
                by_subject = sg.groupby("subject")["grade"].agg(["count", "mean"]).round(2).reset_index()
                by_subject.columns = ["Предмет", "Брой оценки", "Среден успех"]
                st.markdown("**Среден успех по предмети:**")
                st.dataframe(by_subject, hide_index=True)
                st.markdown("**Всички оценки:**")
                st.dataframe(pretty_df(sg, GR_NAMES), hide_index=True)

            if sa.empty:
                st.info("Този ученик няма отсъствия.")
            else:
                st.markdown("**Отсъствия:**")
                st.dataframe(pretty_df(sa, AB_NAMES), hide_index=True)

            st.download_button(
                f"📥 Справка за {sel} (Word)",
                data=create_table_word(
                    f"Справка за ученика: {sel}",
                    [("Среден успех по предмети", by_subject),
                     ("Оценки", pretty_df(sg, GR_NAMES)),
                     ("Отсъствия", pretty_df(sa, AB_NAMES))]
                ),
                file_name=f"Spravka_{sel.replace(' ', '_')}.docx", mime=WORD_MIME
            )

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


# =========================================================
# ИНСТРУМЕНТ 6: ЧАТ ПОМОЩНИК ЗА УЧИТЕЛИ (БЕЗ API)
# =========================================================
elif tool == "🤖 Чат помощник за учители (офлайн)":
    st.subheader("🤖 Чат помощник за учители")
    st.caption("Работи изцяло офлайн, без интернет и без API. Отговаря от вградена база с практични съвети.")

    KB = [
        {
            "title": "Дисциплина и шумен клас",
            "stems": ["дисципл", "шум", "поведен", "разсейв", "неспокой", "бъбр", "тишин", "крещ"],
            "answer": (
                "**Съвети за шумен клас:**\n"
                "1. **Ясни правила** в началото на годината, формулирани позитивно (\"Говорим един по един\", а не \"Не шумете\").\n"
                "2. **Не надвиквайте класа.** Спрете, изчакайте или понижете тон. Работи и уговорен сигнал (вдигната ръка, звънче).\n"
                "3. **Кратки преходи** между дейностите. Шумът най-често идва от празни моменти.\n"
                "4. **Говорете насаме** с ученика, а не пред класа.\n"
                "5. **Похвалете** тези, които спазват правилото, вместо да коментирате нарушителите.\n"
                "6. Сменяйте дейността на всеки 10-15 минути."
            ),
        },
        {
            "title": "Мотивация на учениците",
            "stems": ["мотивац", "интерес", "скуч", "неохот", "мързел", "безразлич", "не искат", "заинтерес"],
            "answer": (
                "**Как да повишите интереса:**\n"
                "1. Започнете урока с **въпрос, загадка или кратка история**, свързана с темата.\n"
                "2. Покажете **къде се прилага** наученото в реалния живот.\n"
                "3. Давайте **избор** (две задачи, от които да изберат една), това увеличава ангажираността.\n"
                "4. Използвайте **работа по двойки или в групи** и кратки състезания.\n"
                "5. Дайте **конкретна и навременна обратна връзка**, а не само оценка.\n"
                "6. Поставяйте **постижими цели**, за да виждат напредък."
            ),
        },
        {
            "title": "Оценяване и контролни",
            "stems": ["оценя", "оценк", "контролн", "изпит", "изпитван", "точки", "скала"],
            "answer": (
                "**Справедливо оценяване:**\n"
                "1. Обявявайте **критериите предварително**. Използвайте инструмента *Критериална матрица* от менюто.\n"
                "2. Комбинирайте **формално** (тест, контролна) и **текущо** оценяване (участие, проекти).\n"
                "3. Давайте писмена обратна връзка: какво е добро и какво да се подобри.\n"
                "4. За тестове използвайте *Генератор на тест*, който прави две групи с разбъркан ред срещу преписване.\n"
                "5. Оставяйте възможност за **поправка**, така оценката отразява знанията, а не лош ден."
            ),
        },
        {
            "title": "Тестове",
            "stems": ["тест", "въпрос", "преписван", "групи"],
            "answer": (
                "**За тестове:**\n"
                "- Смесвайте типове въпроси: избор на отговор, кратък отговор, една по-голяма задача.\n"
                "- Верният отговор да не е винаги най-дългият или на една и съща позиция.\n"
                "- Грешните отговори да са правдоподобни.\n"
                "- Пробвайте теста сами, за да видите колко време отнема (учениците ще имат нужда от 2-3 пъти повече).\n"
                "- Инструментът **📝 Генератор на тест** в менюто прави Група А и Б и Word файл за печат."
            ),
        },
        {
            "title": "Работа с родители",
            "stems": ["родител", "майка", "баща", "майки", "бащи", "семейств"],
            "answer": (
                "**Комуникация с родители:**\n"
                "1. Започвайте с **нещо добро** за детето, после преминавайте към проблема.\n"
                "2. Описвайте **факти и наблюдения**, а не оценки (\"не е донесъл домашно 3 пъти\", не \"е мързелив\").\n"
                "3. Предлагайте **конкретно решение** и следваща стъпка.\n"
                "4. Пазете писмена следа (имейл), особено при по-сериозни теми.\n"
                "5. Шаблони за съобщения има в **✉️ Имейл до родител**."
            ),
        },
        {
            "title": "Начало на урока",
            "stems": ["начал", "увод", "въвед", "започн", "старт", "първите минути", "организацион"],
            "answer": (
                "**Идеи за начало на урок (3-5 мин.):**\n"
                "- **Въпрос за размисъл** или провокативно твърдение на дъската.\n"
                "- **Мини-тест** от 3 въпроса върху миналия урок.\n"
                "- **Снимка, предмет или кратко видео**, за които учениците да предположат темата.\n"
                "- **Верен/грешен**: четете твърдения, учениците вдигат ръка.\n"
                "- **Мозъчна атака:** какво знаем вече за темата?"
            ),
        },
        {
            "title": "Групова работа",
            "stems": ["групов", "екип", "отбор", "двойк", "сътруднич"],
            "answer": (
                "**Успешна групова работа:**\n"
                "1. Групи от **3-4 ученика**, смесени по способности.\n"
                "2. Дайте **роли**: ръководител, секретар, говорител, хронометрист.\n"
                "3. Ясна **задача и срок**, написани на дъската.\n"
                "4. Всеки да отговаря за част, за да няма \"пътници\".\n"
                "5. Накрая - **представяне** и кратка самооценка на групата."
            ),
        },
        {
            "title": "Игри и дейности за преговор",
            "stems": ["игра", "игри", "викторин", "преговор", "забавл", "състезан", "дейност"],
            "answer": (
                "**Идеи за преговор без техника:**\n"
                "- **Отборна викторина** с точки (като \"Стани богат\" на дъската).\n"
                "- **Хвърли топката:** който я хване, отговаря на въпрос и подава нататък.\n"
                "- **Кръстословица или осмосмерка**, направени от понятията на темата.\n"
                "- **Ходещ преговор:** въпроси по стените, учениците обикалят и записват отговори.\n"
                "- **Обърнат изпит:** учениците сами съставят въпроси за другия отбор.\n\n"
                "**С интернет:** Kahoot, Wordwall, Quizizz, Mentimeter."
            ),
        },
        {
            "title": "Ученици със затруднения",
            "stems": ["слаб", "затруднен", "изоставащ", "догон", "не разбир", "трудност", "изостав"],
            "answer": (
                "**Подкрепа за ученици със затруднения:**\n"
                "1. Разберете **къде точно** е пропускът: понякога е в по-стар материал.\n"
                "2. Разделяйте задачите на **малки стъпки** с примери.\n"
                "3. Работа в **двойка** с по-силен съученик.\n"
                "4. Кратки **допълнителни консултации** и ясен малък план.\n"
                "5. Хвалете **напредъка**, а не само резултата.\n"
                "6. При системни трудности се консултирайте с психолога/ресурсния учител."
            ),
        },
        {
            "title": "Напреднали ученици",
            "stems": ["талант", "напреднал", "отличн", "скучае", "бърз", "изпреварв"],
            "answer": (
                "**Работа с напреднали ученици:**\n"
                "- **Задачи с по-висока сложност** (анализ, оценка, създаване), не просто повече задачи.\n"
                "- Роля на **помощник-наставник** за кратки периоди.\n"
                "- **Проекти по избор**, самостоятелни проучвания, олимпиади и състезания.\n"
                "- Допълнителни четива и \"въпроси с повишена трудност\"."
            ),
        },
        {
            "title": "Конфликти и тормоз",
            "stems": ["тормоз", "бул", "конфликт", "бой", "обиж", "кавга", "присмех", "агресив"],
            "answer": (
                "**При конфликт или тормоз:**\n"
                "1. Реагирайте **веднага и спокойно**, не оставяйте ситуацията \"да мине\".\n"
                "2. Разговаряйте с участниците **поотделно**, после - заедно.\n"
                "3. Фокусирайте се върху **поведението**, а не върху характера.\n"
                "4. Уведомете **класния ръководител, директора и родителите**.\n"
                "5. При системен тормоз спазвайте **училищния механизъм** за справяне с насилие и привлечете психолога.\n"
                "6. Следете ситуацията и в следващите седмици."
            ),
        },
        {
            "title": "Умора и стрес на учителя",
            "stems": ["умор", "стрес", "изгаряне", "претовар", "изтощ", "напрежен", "изморе"],
            "answer": (
                "**За вашето благосъстояние:**\n"
                "- Правете **кратки паузи** между часовете (вода, 2 минути тишина).\n"
                "- **Повторно използвайте** материали, не започвайте всичко от нулата.\n"
                "- Поставете **граници** за работа вечер и през почивните дни.\n"
                "- Споделяйте с колеги, обменът на идеи облекчава.\n"
                "- Ако натоварването е продължително и силно, поговорете със специалист."
            ),
        },
        {
            "title": "Домашна работа",
            "stems": ["домашн", "задач", "самоподготов"],
            "answer": (
                "**Домашна работа, която работи:**\n"
                "- **Кратка и целенасочена**: по-добре 10 добри минути, отколкото час преписване.\n"
                "- Свързана с урока и с **ясна инструкция** на дъската.\n"
                "- Давайте **избор** от задачи с различна трудност.\n"
                "- Проверявайте я редовно, дори и бързо, иначе учениците я спират.\n"
                "- Понякога заменяйте писането с **творческо задание** (кратко проучване, плакат)."
            ),
        },
        {
            "title": "Дигитални инструменти",
            "stems": ["kahoot", "презентац", "интерактив", "технолог", "мултимед", "дигитал", "приложен", "canva"],
            "answer": (
                "**Полезни безплатни инструменти:**\n"
                "- **Kahoot / Quizizz / Wordwall** - викторини и игри.\n"
                "- **Canva** - презентации, плакати, работни листове.\n"
                "- **Google Forms** - тестове с автоматично оценяване.\n"
                "- **Mentimeter / Padlet** - мозъчна атака и анкети на живо.\n"
                "- **Genially** - интерактивни презентации.\n"
                "Започнете с един инструмент и го овладейте, вместо да пробвате всичко."
            ),
        },
        {
            "title": "Самооценка и рубрики",
            "stems": ["самооцен", "рубрик", "критери", "матриц", "обратна връзка"],
            "answer": (
                "**Самооценка и обратна връзка:**\n"
                "- В края на урока: **\"3-2-1\"**: 3 неща, които научих; 2, които ме затрудниха; 1 въпрос.\n"
                "- **Светофар:** зелено (разбирам), жълто (донякъде), червено (не разбирам).\n"
                "- Покажете критериите **преди** задачата.\n"
                "- Инструментът **📊 Критериална матрица** прави готова таблица за Word."
            ),
        },
    ]

    def find_answers(query):
        tokens = [t.strip(".,!?;:()\"'-") for t in query.lower().split()]
        scored = []
        for entry in KB:
            score = 0
            for stem in entry["stems"]:
                if any(tok.startswith(stem) or (" " in stem and stem in query.lower()) for tok in tokens):
                    score += 1
            if score:
                scored.append((score, entry))
        scored.sort(key=lambda x: -x[0])
        return scored

    if "tc_history" not in st.session_state:
        st.session_state.tc_history = [{
            "role": "assistant",
            "content": "Здравейте! Аз съм помощник за учители. Попитайте ме за дисциплина, мотивация, оценяване, родители, групова работа, игри за преговор и други."
        }]

    if st.button("🗑️ Нов разговор"):
        st.session_state.tc_history = st.session_state.tc_history[:1]
        st.rerun()

    for msg in st.session_state.tc_history:
        with st.chat_message(msg["role"]):
            st.markdown(msg["content"])

    st.write("💡 **Бързи теми:**")
    quick_list = ["Шумен клас", "Мотивация", "Оценяване", "Родители", "Игри за преговор", "Ученици със затруднения"]
    q_cols = st.columns(3)
    quick_clicked = None
    for i, q in enumerate(quick_list):
        if q_cols[i % 3].button(q, key=f"tc_q_{i}"):
            quick_clicked = q

    typed = st.chat_input("Напишете въпрос...")
    user_q = quick_clicked or typed

    if user_q:
        st.session_state.tc_history.append({"role": "user", "content": user_q})
        results = find_answers(user_q)
        if results:
            reply = f"### {results[0][1]['title']}\n\n{results[0][1]['answer']}"
            if len(results) > 1:
                related = ", ".join(r[1]["title"] for r in results[1:3])
                reply += f"\n\n---\n*Може да ви е полезно и: {related}.*"
        else:
            topics = "\n".join(f"- {e['title']}" for e in KB)
            reply = "Не намерих точен отговор в базата. Опитайте с други думи или изберете тема:\n\n" + topics
        st.session_state.tc_history.append({"role": "assistant", "content": reply})
        st.rerun()
