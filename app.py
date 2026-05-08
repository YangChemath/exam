
import io
import re
import json
from datetime import date
from typing import Dict, List, Any, Tuple

import pandas as pd
import streamlit as st
from docx import Document
from docx.shared import Pt, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH

APP_TITLE = "楊澈數學｜知識點出卷系統"


# -----------------------------
# 1. Word 題庫解析
# -----------------------------
def clean_text(s: str) -> str:
    s = s.replace("\u3000", " ")
    s = re.sub(r"[ \t]+", " ", s)
    return s.strip()


def read_docx_text(uploaded_file) -> str:
    doc = Document(uploaded_file)
    parts = []
    for p in doc.paragraphs:
        t = clean_text(p.text)
        if t:
            parts.append(t)
    # 讀取表格內容，避免有些題目藏在表格
    for table in doc.tables:
        for row in table.rows:
            cells = [clean_text(cell.text) for cell in row.cells if clean_text(cell.text)]
            if cells:
                parts.append(" ".join(cells))
    return "\n".join(parts)


def parse_questions_from_text(text: str) -> List[Dict[str, Any]]:
    """
    針對目前楊澈數學 Word 題庫格式設計：
    - 高一上第三章3-1...
    - 知識點A：...
    - A-1：...
    - 題型一：...
    - 1. 題目
      【答案】...
      【詳解】...
    """
    lines = [clean_text(x) for x in text.splitlines() if clean_text(x)]

    current = {
        "chapter": "",
        "section": "",
        "knowledge_point": "",
        "unit": "",
        "question_type": "",
    }

    questions = []
    current_q = None
    mode = "question"

    def finish_q():
        nonlocal current_q
        if current_q:
            for k in ["question", "answer", "explanation"]:
                current_q[k] = clean_text(current_q.get(k, ""))
            # 題目太短通常是解析雜訊
            if len(current_q.get("question", "")) >= 4:
                questions.append(current_q)
            current_q = None

    for line in lines:
        # 章節 / 單元層級
        if re.match(r"^高一上第三章", line):
            finish_q()
            current["chapter"] = "高一上第三章 多項式"
            current["section"] = line
            continue

        if re.match(r"^知識點[一二三四五六七八九十A-ZＡ-Ｚ]", line):
            finish_q()
            current["knowledge_point"] = line
            current["unit"] = ""
            current["question_type"] = ""
            continue

        if re.match(r"^[A-Z]-\d+[:：]", line):
            finish_q()
            current["unit"] = line
            current["question_type"] = ""
            continue

        if re.match(r"^題型[一二三四五六七八九十]+[:：]", line):
            finish_q()
            current["question_type"] = line
            continue

        # 新題號：1. / 2. / 10.
        m = re.match(r"^(\d+)[\.\、]\s*(.*)", line)
        if m and "【答案】" not in line and "【詳解】" not in line:
            finish_q()
            qid = len(questions) + 1
            current_q = {
                "id": f"YC-POLY-{qid:04d}",
                **current,
                "number": m.group(1),
                "question": m.group(2).strip(),
                "answer": "",
                "explanation": "",
                "difficulty": "未標註",
                "points": 5,
            }
            mode = "question"
            continue

        if current_q is None:
            continue

        # 答案與詳解
        if line.startswith("【答案】"):
            mode = "answer"
            current_q["answer"] += line.replace("【答案】", "").strip() + "\n"
            continue

        if line.startswith("【詳解】") or line.startswith("【解題】"):
            mode = "explanation"
            line2 = line.replace("【詳解】", "").replace("【解題】", "").strip()
            if line2:
                current_q["explanation"] += line2 + "\n"
            continue

        if mode == "question":
            current_q["question"] += "\n" + line
        elif mode == "answer":
            current_q["answer"] += line + "\n"
        elif mode == "explanation":
            current_q["explanation"] += line + "\n"

    finish_q()
    return questions


# -----------------------------
# 2. 範例題庫
# -----------------------------
SAMPLE_QUESTIONS = [
    {
        "id": "YC-DEMO-0001",
        "chapter": "高一上第三章 多項式",
        "section": "3-1 多項式的運算",
        "knowledge_point": "知識點A：多項式的定義",
        "unit": "A-1：認識多項式",
        "question_type": "題型一：多項式判定",
        "number": "1",
        "question": "下列哪些為 x 的多項式？\n(1) 100\n(2) x＋1\n(3) 1/x\n(4) √x＋1\n(5) |x²＋1|",
        "answer": "(1)(2)",
        "explanation": "(1) ○：零次多項式也是 x 的多項式。\n(2) ○。\n(3) ×：x 不得出現在分母。\n(4) ×：x 不得出現在根式。\n(5) ×：x 不得出現在絕對值內。",
        "difficulty": "基礎",
        "points": 5,
    },
    {
        "id": "YC-DEMO-0002",
        "chapter": "高一上第三章 多項式",
        "section": "3-1 多項式的運算",
        "knowledge_point": "知識點A：多項式的定義",
        "unit": "A-1：認識多項式",
        "question_type": "題型二：多項式的次方",
        "number": "1",
        "question": "設 f(x)、g(x) 均為多項式，且 deg f(x)=5、deg g(x)=3，則下列何者正確？\n(1) deg[f(x)+g(x)]=5\n(2) deg[f(x)-g(x)]=3\n(3) deg[f(x)g(x)]=15\n(4) deg[f(x)g(x)]=8\n(5) f(x) 除以 g(x) 之商式次數為 2",
        "answer": "(1)(4)(5)",
        "explanation": "次方低者與次方高者作加減時，次方仍以高次方為主。\n乘法次數相加，所以 deg[f(x)g(x)]=5+3=8。\n除法商式次數為 5-3=2。",
        "difficulty": "基礎",
        "points": 5,
    },
    {
        "id": "YC-DEMO-0003",
        "chapter": "高一上第三章 多項式",
        "section": "3-1 多項式的運算",
        "knowledge_point": "知識點B：多項式的運算",
        "unit": "B-2：多項式求值",
        "question_type": "題型一：操作綜合除法",
        "number": "1",
        "question": "已知 f(x)=21x⁴−112x³＋42x²−41x＋19，求 f(x) 除以 x−5 的商式與餘式。",
        "answer": "商式：21x³−7x²＋7x−6，餘式：−11",
        "explanation": "利用綜合除法或餘式定理。餘式為 f(5)=−11。",
        "difficulty": "中等",
        "points": 8,
    },
]


# -----------------------------
# 3. Word 匯出
# -----------------------------
def add_paragraph_with_runs(doc, text, bold=False, size=12):
    p = doc.add_paragraph()
    run = p.add_run(text)
    run.bold = bold
    run.font.size = Pt(size)
    return p


def export_exam_docx(selected: List[Dict[str, Any]], meta: Dict[str, Any], include_answer=False) -> bytes:
    doc = Document()

    sec = doc.sections[0]
    sec.top_margin = Inches(0.65)
    sec.bottom_margin = Inches(0.65)
    sec.left_margin = Inches(0.7)
    sec.right_margin = Inches(0.7)

    style = doc.styles["Normal"]
    style.font.name = "Microsoft JhengHei"
    style.font.size = Pt(11)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = title.add_run(meta.get("title", "楊澈數學考卷"))
    r.bold = True
    r.font.size = Pt(18)

    sub = doc.add_paragraph()
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.add_run(
        f"班級：{meta.get('class_name','')}　姓名：__________　日期：{meta.get('exam_date','')}　時間：{meta.get('duration','')} 分鐘"
    )

    doc.add_paragraph(f"總題數：{len(selected)} 題　總分：{sum(int(q.get('points', 0)) for q in selected)} 分")
    doc.add_paragraph("")

    for idx, q in enumerate(selected, 1):
        header = f"{idx}.（{q.get('points', 5)}分）[{q.get('question_type', '')}]"
        add_paragraph_with_runs(doc, header, bold=True, size=11)

        for line in str(q.get("question", "")).splitlines():
            doc.add_paragraph(line)

        if include_answer:
            p = doc.add_paragraph()
            rr = p.add_run("【答案】")
            rr.bold = True
            p.add_run(str(q.get("answer", "")))

            p = doc.add_paragraph()
            rr = p.add_run("【詳解】")
            rr.bold = True
            doc.add_paragraph(str(q.get("explanation", "")))

        doc.add_paragraph("")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


# -----------------------------
# 4. Streamlit UI
# -----------------------------
st.set_page_config(page_title=APP_TITLE, layout="wide", page_icon="🧮")

st.title(APP_TITLE)
st.caption("第一版原型：上傳 Word 題庫 → 依知識點 / 題型篩選 → 勾選題目 → 組卷 → 匯出 Word")

if "questions" not in st.session_state:
    st.session_state.questions = SAMPLE_QUESTIONS.copy()

if "selected_ids" not in st.session_state:
    st.session_state.selected_ids = []


with st.sidebar:
    st.header("① 題庫來源")
    uploaded = st.file_uploader("上傳題庫 Word（.docx）", type=["docx"])

    if uploaded is not None:
        try:
            text = read_docx_text(uploaded)
            parsed = parse_questions_from_text(text)
            if parsed:
                st.session_state.questions = parsed
                st.success(f"已解析 {len(parsed)} 題")
            else:
                st.warning("沒有解析到題目，請檢查 Word 格式。")
        except Exception as e:
            st.error(f"解析失敗：{e}")

    st.divider()
    st.header("② 篩選條件")

questions = st.session_state.questions
df = pd.DataFrame(questions)

def opts(col):
    if col not in df.columns:
        return []
    return sorted([x for x in df[col].dropna().unique().tolist() if str(x).strip()])

with st.sidebar:
    kp = st.multiselect("知識點", opts("knowledge_point"))
    unit = st.multiselect("小單元", opts("unit"))
    qtype = st.multiselect("題型", opts("question_type"))
    difficulty = st.multiselect("難度", opts("difficulty"))
    keyword = st.text_input("關鍵字搜尋")

filtered = questions
if kp:
    filtered = [q for q in filtered if q.get("knowledge_point") in kp]
if unit:
    filtered = [q for q in filtered if q.get("unit") in unit]
if qtype:
    filtered = [q for q in filtered if q.get("question_type") in qtype]
if difficulty:
    filtered = [q for q in filtered if q.get("difficulty") in difficulty]
if keyword:
    filtered = [
        q for q in filtered
        if keyword.lower() in (q.get("question","") + q.get("answer","") + q.get("explanation","")).lower()
    ]

left, right = st.columns([2.2, 1])

with left:
    st.subheader("題目列表")
    st.caption(f"目前符合條件：{len(filtered)} 題")

    col_a, col_b, col_c = st.columns([1, 1, 2])
    with col_a:
        if st.button("全選目前篩選結果"):
            ids = [q["id"] for q in filtered]
            st.session_state.selected_ids = sorted(list(set(st.session_state.selected_ids + ids)))
            st.rerun()
    with col_b:
        if st.button("清空選取"):
            st.session_state.selected_ids = []
            st.rerun()

    for q in filtered:
        with st.container(border=True):
            top1, top2 = st.columns([0.08, 0.92])
            with top1:
                checked = st.checkbox("", key=f"check_{q['id']}", value=q["id"] in st.session_state.selected_ids)
                if checked and q["id"] not in st.session_state.selected_ids:
                    st.session_state.selected_ids.append(q["id"])
                if (not checked) and q["id"] in st.session_state.selected_ids:
                    st.session_state.selected_ids.remove(q["id"])

            with top2:
                st.markdown(f"**{q.get('id')}｜{q.get('knowledge_point','')}｜{q.get('question_type','')}**")
                st.write(q.get("question", ""))

                c1, c2, c3 = st.columns([1, 1, 1])
                with c1:
                    with st.expander("答案"):
                        st.write(q.get("answer", ""))
                with c2:
                    with st.expander("詳解"):
                        st.write(q.get("explanation", ""))
                with c3:
                    pts = st.number_input("配分", min_value=0, max_value=100, value=int(q.get("points", 5)), key=f"pts_{q['id']}")
                    q["points"] = pts

with right:
    st.subheader("組卷籃")
    selected = [q for q in questions if q["id"] in st.session_state.selected_ids]
    st.metric("已選題數", len(selected))
    st.metric("目前總分", sum(int(q.get("points", 0)) for q in selected))

    if selected:
        grouped = pd.DataFrame(selected).groupby(["knowledge_point", "question_type"]).size().reset_index(name="題數")
        st.dataframe(grouped, use_container_width=True, hide_index=True)

    st.divider()
    st.subheader("考卷設定")
    title = st.text_input("考卷名稱", "高一上第三章多項式小考")
    class_name = st.text_input("班級", "")
    duration = st.number_input("考試時間（分鐘）", min_value=1, max_value=300, value=25)
    exam_date = st.date_input("日期", value=date.today())

    meta = {
        "title": title,
        "class_name": class_name,
        "duration": duration,
        "exam_date": str(exam_date),
    }

    st.divider()
    st.subheader("匯出")
    if not selected:
        st.info("請先勾選題目。")
    else:
        student_docx = export_exam_docx(selected, meta, include_answer=False)
        teacher_docx = export_exam_docx(selected, meta, include_answer=True)

        st.download_button(
            "下載學生版 Word",
            data=student_docx,
            file_name=f"{title}_學生版.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )
        st.download_button(
            "下載教師詳解版 Word",
            data=teacher_docx,
            file_name=f"{title}_教師詳解版.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            use_container_width=True,
        )

st.divider()
with st.expander("目前版本說明"):
    st.markdown(
        """
        **v0.1 原型功能**
        - 可上傳 `.docx` 題庫。
        - 可依「知識點 / 小單元 / 題型 / 難度 / 關鍵字」篩選。
        - 可勾選題目加入組卷籃。
        - 可調整每題配分。
        - 可匯出學生版 Word 與教師詳解版 Word。

        **提醒**
        - Word 內若使用複雜方程式物件，純文字解析可能會遺失部分公式。
        - 正式版建議使用「題目資料 + 原始 Word 區塊 / 圖片」混合儲存，才能保留版面與公式。
        """
    )
