import os
import random
import re
import shutil
import subprocess
import tempfile

import streamlit as st
import sympy as sp
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

x = sp.symbols("x")
m = sp.symbols("m")
QUESTION_TYPES = ["一元二次方程式的判別", "解或根的判別", "零乘積性質",
                  "提公因式解方程式", "十字交乘法解方程式", "平方差公式解方程式",
                  "完全平方與重根", "先移項再提公因式", "先展開再因式分解",
                  "已知一根求參數與另一根"]


def math_inline(value):
    return r"\(" + str(value) + r"\)"


def render_math_markdown(text):
    """只於網頁呈現時轉成 Streamlit 支援的公式分隔符。"""
    text = re.sub(r"\\\[(.*?)\\\]", lambda match: "$$" + match.group(1) + "$$",
                  text, flags=re.DOTALL)
    text = re.sub(r"\\\((.*?)\\\)", lambda match: "$" + match.group(1) + "$",
                  text, flags=re.DOTALL)
    st.markdown(text)


def factor_latex(expr):
    return r"\left(" + sp.latex(expr) + r"\right)"


def product_latex(factors):
    return "".join(factor_latex(factor) for factor in factors)


def roots_latex(roots):
    return r"\quad\text{或}\quad ".join("x=" + sp.latex(root) for root in roots)


def make_question(kind, bound):
    """依已核對的單元觀念創作題目；求根詳解只使用因式分解。"""
    if kind not in QUESTION_TYPES or not isinstance(bound, int) or bound < 2:
        raise ValueError("不支援的題型，或數值範圍小於 2。")
    nz = lambda: random.choice([i for i in range(-bound, bound + 1) if i])
    a, b, c, d = (nz() for _ in range(4))
    lhs = rhs = None
    factors = []
    trace = []
    lines = []
    prompt = "利用因式分解解下列一元二次方程式："
    parameters = {}
    answer = None
    is_equation = True

    if kind == "一元二次方程式的判別":
        mode = random.randrange(4)
        prompt = "判斷下列式子是否為一元二次方程式，並說明理由："
        if mode == 0:
            lhs, rhs = a*x**2+b*x+c, sp.Integer(d)
            latex = sp.latex(lhs) + "=" + sp.latex(rhs)
            correct = True
        elif mode == 1:
            lhs, rhs = a*x**2+b*x+c, a*x**2+d
            latex = sp.latex(lhs) + "=" + sp.latex(rhs)
            correct = False
        elif mode == 2:
            lhs, rhs = (a*x+b)*(x+c), sp.Integer(d)
            latex = product_latex([a*x+b, x+c]) + "=" + str(d)
            correct = True
        else:
            lhs, rhs = a*x**2+b*x+c, sp.Integer(0)
            latex = sp.latex(lhs)
            correct, is_equation = False, False
        polynomial = sp.expand(lhs-rhs)
        answer = correct
        answer_latex = r"\text{是}" if correct else r"\text{否}"
        if not is_equation:
            lines.append("此式沒有等號，是一元二次式，不是一元二次方程式。")
        else:
            lines.append("先展開與移項，整理為：" + math_inline(sp.latex(polynomial)+"=0"))
            if correct:
                lines.append("只有一種未知數，且化簡後最高次數為二次，二次項係數不為零，所以是一元二次方程式。")
            else:
                lines.append("兩邊二次項抵消後只剩一次項，所以不是一元二次方程式。")
        return {"kind":kind, "question_text":prompt+math_inline(latex),
                "expr_latex":latex, "answer_latex":answer_latex,
                "steps":"\n\n".join(lines), "expression":polynomial,
                "lhs":lhs, "rhs":rhs, "is_equation":is_equation,
                "answer":answer, "roots":[], "trace":[], "parameters":{}}

    if kind == "解或根的判別":
        r, s = nz(), nz()
        lhs, rhs = sp.expand((x-r)*(x-s))+d, sp.Integer(d)
        if random.choice([True, False]):
            candidate = sp.Integer(random.choice([r,s]))
        else:
            candidate = sp.Integer(random.choice([i for i in range(-bound-2, bound+3) if i not in [r,s]]))
        latex = sp.latex(lhs)+"="+str(d)
        prompt = "判斷 "+math_inline("x="+sp.latex(candidate))+" 是否為下列方程式的解："
        left_value, right_value = lhs.subs(x,candidate), rhs
        correct = bool(left_value == right_value)
        lines = ["將指定的數代入原方程式，分別計算兩邊。",
                 "左邊："+math_inline(sp.latex(lhs).replace("x", factor_latex(candidate))+"="+sp.latex(left_value)),
                 "右邊："+math_inline(sp.latex(right_value)),
                 "兩邊"+("相等，因此是原方程式的解。" if correct else "不相等，因此不是原方程式的解。")]
        return {"kind":kind, "question_text":prompt+math_inline(latex),
                "expr_latex":latex, "answer_latex":r"\text{是原方程式的解}" if correct else r"\text{不是原方程式的解}",
                "steps":"\n\n".join(lines), "expression":sp.expand(lhs-rhs),
                "lhs":lhs, "rhs":rhs, "candidate":candidate, "answer":correct,
                "roots":sorted(set(map(sp.Integer,[r,s]))), "trace":[], "parameters":{}}

    if kind == "零乘積性質":
        factors = [a*x+b, c*x+d]
        lhs, rhs = sp.prod(factors), sp.Integer(0)
        latex = product_latex(factors)+"=0"
        lines.append("乘積等於零時，至少有一個因式等於零。")
    elif kind == "提公因式解方程式":
        factors = [x, a*x+b]
        lhs, rhs = sp.expand(sp.prod(factors)), sp.Integer(0)
        latex = sp.latex(lhs)+"=0"
        lines.append("先提出公因式 x。不可直接除以 x，以免遺失 x=0 的解。")
    elif kind == "十字交乘法解方程式":
        # 兩個不同的一次因式確保二次三項式與兩相異根。
        while a*d+b*c == 0 or a*d == b*c:
            a, b, c, d = (nz() for _ in range(4))
        factors = [a*x+b, c*x+d]
        lhs, rhs = sp.expand(sp.prod(factors)), sp.Integer(0)
        latex = sp.latex(lhs)+"=0"
        lines.append("用十字交乘法找出兩個一次因式；展開後須與原二次式相同。")
        lines.append("二次項、一次項、常數項係數依序為：" +
                     math_inline(sp.latex(a*c))+"、"+math_inline(sp.latex(a*d+b*c))+"、"+math_inline(sp.latex(b*d))+"。")
    elif kind == "平方差公式解方程式":
        a, b = random.randint(1,bound), random.randint(1,bound)
        factors = [a*x+c-b, a*x+c+b]
        lhs, rhs = (a*x+c)**2, sp.Integer(b*b)
        latex = sp.latex(lhs)+"="+sp.latex(rhs)
        trace.append((sp.expand(lhs-rhs),sp.Integer(0)))
        lines.append("先移項使一邊為零，再用平方差公式分解：")
        lines.append(math_inline(sp.latex(lhs-rhs)+"=0"))
    elif kind == "完全平方與重根":
        factors = [a*x+b, a*x+b]
        lhs, rhs = sp.expand((a*x+b)**2), sp.Integer(0)
        latex = sp.latex(lhs)+"=0"
        lines.append("使用完全平方公式，將二次式分解成兩個相同的一次因式。")
    elif kind == "先移項再提公因式":
        # 共同因式保留在等號兩邊；移項後仍有二次項。
        while c == a:
            c = nz()
        common, left, right = x-b, a*x+d, c*x
        lhs, rhs = common*left, common*right
        latex = product_latex([common,left])+"="+product_latex([common,right])
        factors = [common, sp.expand(left-right)]
        lines.append("不可直接約去兩邊共同的含 x 因式；該因式等於零時也可能是解。")
        lines.append("移項後："+math_inline(product_latex([common,left])+"-"+product_latex([common,right])+"=0"))
        trace.append((lhs-rhs,sp.Integer(0)))
    elif kind == "先展開再因式分解":
        r, s = nz(), nz()
        # 選出同和、不同積的兩根，構造右邊非零的乘積等式。
        u = r + random.randint(1,bound)
        v = r+s-u
        if u*v == r*s:
            u = max(r,s)+1
            v = r+s-u
        lhs, rhs = (x-u)*(x-v), sp.Integer(u*v-r*s)
        latex = product_latex([x-u,x-v])+"="+sp.latex(rhs)
        factors = [x-r,x-s]
        lines.append("乘積不等於零，不能直接把各因式設為零。先展開，再移項整理。")
        lines.append("展開："+math_inline(sp.latex(sp.expand(lhs))+"="+sp.latex(rhs)))
        lines.append("移項："+math_inline(sp.latex(sp.expand(lhs-rhs))+"=0"))
        trace.extend([(sp.expand(lhs),rhs),(sp.expand(lhs-rhs),sp.Integer(0))])
    elif kind == "已知一根求參數與另一根":
        r, s = nz(), nz()
        while s == r:
            s = nz()
        lhs, rhs = x*x-(r+s)*x+m, sp.Integer(0)
        latex = sp.latex(lhs)+"=0"
        prompt = "已知方程式 "+math_inline(latex)+" 的一根為 "+math_inline("x="+str(r))+"，求 m 的值及另一根。"
        parameters = {m:sp.Integer(r*s)}
        substituted = sp.expand(lhs.subs(x,r))
        lines.append("將已知根代入，求參數："+math_inline(sp.latex(substituted)+"=0"))
        lines.append(math_inline("m="+sp.latex(parameters[m])))
        factors = [x-r,x-s]
        trace.append((lhs.subs(parameters),rhs))
        lines.append("代回參數後："+math_inline(sp.latex(lhs.subs(parameters))+"=0"))

    polynomial = sp.expand((lhs-rhs).subs(parameters))
    if sp.Poly(polynomial,x).degree() != 2:
        raise ValueError("產生的方程式不是一元二次方程式。")
    factored = sp.prod(factors)
    if sp.expand(factored-polynomial) != 0:
        raise ValueError("因式分解與原方程式不一致。")
    trace.append((factored,sp.Integer(0)))
    roots = sorted(set(sp.simplify(-factor.subs(x,0)/sp.expand(factor).coeff(x)) for factor in factors))
    for root in roots:
        if sp.simplify(polynomial.subs(x,root)) != 0:
            raise ValueError("根代回原方程式未通過檢核。")
    lines.append("因式分解："+math_inline(product_latex(factors)+"=0"))
    distinct_factors = list(dict.fromkeys(factors))
    lines.append("由零乘積性質："+math_inline(r"\quad\text{或}\quad ".join(sp.latex(factor)+"=0" for factor in distinct_factors)))
    solution = roots_latex(roots)
    if len(roots) == 1:
        solution += r"\quad\text{（重根）}"
        lines.append("兩個一次因式給出相同的根，稱為重根；只有一個相異的解。")
    lines.append("解得："+math_inline(solution))
    lines.append("檢核：將所得的根分別代回原方程式，左右兩邊均相等。")
    if kind == "已知一根求參數與另一根":
        answer = {"parameter":parameters[m],"other_root":sp.Integer(s)}
        answer_latex = "m="+sp.latex(parameters[m])+r"\quad\text{另一根為}\quad x="+str(s)
        question_text = prompt
    else:
        answer, answer_latex = roots, solution
        question_text = prompt+math_inline(latex)
    return {"kind":kind, "question_text":question_text, "expr_latex":latex,
            "answer_latex":answer_latex, "steps":"\n\n".join(lines),
            "expression":polynomial, "lhs":lhs, "rhs":rhs, "answer":answer,
            "roots":roots, "trace":trace, "parameters":parameters}


def generate_questions(n, question_type, max_coefficient):
    """同份試卷不重複題幹；混合模式平均輪流涵蓋各題型。"""
    if not isinstance(n,int) or not 1 <= n <= 50 or not isinstance(max_coefficient,int) or max_coefficient < 2:
        raise ValueError("題數須為 1～50，數值範圍須至少為 2。")
    if question_type not in ["混合題型"]+QUESTION_TYPES:
        raise ValueError("不支援的題型")
    questions, used = [], set()
    cycle = random.sample(QUESTION_TYPES,len(QUESTION_TYPES))
    for _ in range(n*200):
        if len(questions) >= n:
            break
        kind = cycle[len(questions)%len(cycle)] if question_type == "混合題型" else question_type
        item = make_question(kind,max_coefficient)
        if item["question_text"] in used:
            continue
        used.add(item["question_text"])
        questions.append(item)
    return questions


def build_exam_markdown(items):
    header = "# 因式分解解一元二次方程式練習\n\n班級：＿＿＿＿＿＿ 姓名：＿＿＿＿＿＿ 座號：＿＿＿＿\n\n"
    return header + "\n\n".join(f"{i}. {item['question_text']}" for i,item in enumerate(items,1)) + "\n"


def build_answer_markdown(items):
    blocks = []
    for i,item in enumerate(items,1):
        blocks.append(f"{i}. {item['question_text']}\n\n   詳解：{item['steps'].replace(chr(10)+chr(10), chr(10)+chr(10)+'   ')}\n\n   答案：{math_inline(item['answer_latex'])}")
    return "# 因式分解解一元二次方程式練習 — 參考答案與詳解\n\n" + "\n\n".join(blocks) + "\n"


def find_pandoc():
    executable = shutil.which("pandoc")
    if executable:
        return executable
    try:
        import pypandoc
        return pypandoc.get_pandoc_path()
    except (ImportError, OSError):
        return None

def apply_exam_layout(docx_path, header_paras=2, blank_lines=4):
    """
    微調試卷 Word 排版：
    1. 前 header_paras 段（標題 + 班級姓名座號）維持單欄
    2. 題目區改為接續本頁的雙欄排版
    3. 每道題目後方插入 blank_lines 個空行 (Enter)
    """
    doc = Document(docx_path)

    # 1. 在「班級姓名座號」段落結束第一節（單欄）
    if len(doc.paragraphs) > header_paras:
        p_header_end = doc.paragraphs[header_paras - 1]
        pPr = p_header_end._p.get_or_add_pPr()
        sectPr_1 = OxmlElement("w:sectPr")
        cols_1 = OxmlElement("w:cols")
        cols_1.set(qn("w:num"), "1")
        sectPr_1.append(cols_1)
        pPr.append(sectPr_1)

    # 2. 設定第二節（題目區）為「接續本頁」且「雙欄」
    sectPr_2 = doc.sections[-1]._sectPr
    sect_type = sectPr_2.find(qn("w:type"))
    if sect_type is None:
        sect_type = OxmlElement("w:type")
        sectPr_2.append(sect_type)
    sect_type.set(qn("w:val"), "continuous")

    cols_2 = sectPr_2.find(qn("w:cols"))
    if cols_2 is None:
        cols_2 = OxmlElement("w:cols")
        sectPr_2.append(cols_2)
    cols_2.set(qn("w:num"), "2")
    cols_2.set(qn("w:space"), "425")

    # 3. 每道題目後方插入 4 個 Enter（空段落）
    question_paras = list(doc.paragraphs[header_paras:])
    for p in question_paras:
        for _ in range(blank_lines):
            p._p.addnext(OxmlElement("w:p"))

    doc.save(docx_path)


@st.cache_data(show_spinner=False)
def markdown_to_docx(md_text, is_exam=False):
    """寫入暫存檔 → 呼叫 Pandoc →（若為試卷則套用雙欄與空行）→ 讀回 docx 位元組。"""
    executable = find_pandoc()
    if not executable:
        st.error("Word 匯出需要 Pandoc；可安裝 pypandoc_binary 或使用系統 Pandoc。")
        return None
    try:
        with tempfile.TemporaryDirectory() as tmp:
            src = os.path.join(tmp, "doc.md")
            out = os.path.join(tmp, "doc.docx")

            with open(src, "w", encoding="utf-8") as f:
                f.write(md_text)

            subprocess.run(
                [executable, "--from=markdown+tex_math_single_backslash", src, "-o", out],
                check=True,
                capture_output=True,
                text=True,
            )

            if is_exam:
                apply_exam_layout(out, header_paras=2, blank_lines=4)

            # Word「中等」邊界：上下 1 英吋、左右 0.75 英吋。
            # 在試卷分節完成後套用，確保標題區、雙欄題目區與詳解皆一致。
            from docx.shared import Inches
            doc = Document(out)
            for section in doc.sections:
                section.top_margin = Inches(1)
                section.bottom_margin = Inches(1)
                section.left_margin = Inches(0.75)
                section.right_margin = Inches(0.75)
            doc.save(out)

            with open(out, "rb") as f:
                return f.read()

    except FileNotFoundError:
        st.error("找不到 Pandoc，請確認環境已安裝 Pandoc。")
        return None
    except subprocess.CalledProcessError as e:
        st.error("Word 匯出失敗，請確認 Pandoc 可正常執行後重試。")
        return None



def render_app():
    st.set_page_config(page_title="因式分解解一元二次方程式出題機", page_icon="🧮", layout="wide")
    st.info(
        "📱 **找不到題目設定？** 手機或窄螢幕請先點網頁左上角的「»」（展開側邊欄）。\n\n"
        "展開後，選擇題目類型、題目數量與數值範圍，再按「🎲 產生題目」。"
        "電腦版若已看到左側「⚙️ 題目設定」，可直接操作。\n\n"
        "💡 調整設定後，請再按一次「產生題目」，才會更新題目；"
        "Word 匯出按鈕位於題目預覽下方。"
    )
    st.title("🧮 因式分解解一元二次方程式出題機")
    st.write("115 學年度・康軒國中數學第三冊・4-1 因式分解解一元二次方程式")
    st.caption("已核對教材資料庫。依本單元觀念隨機產生原創練習題，非教材原題逐字重製；不含配方法、公式解或跨單元應用問題。")
    st.sidebar.header("⚙️ 題目設定")
    question_type = st.sidebar.selectbox("題目類型", ["混合題型"] + QUESTION_TYPES)
    num_questions = st.sidebar.number_input("題目數量", min_value=5, max_value=50, value=10, step=5)
    max_coefficient = st.sidebar.selectbox("出題用基礎整數的絕對值上限", [5,9,12,15], index=1)
    st.sidebar.caption("因式係數或設計根的基礎整數依設定抽取；展開係數、平方數、位移後常數及答案可能超過上限。每份試卷避免相同題幹；不同份試卷可能重複。")
    if st.sidebar.button("🎲 產生題目",type="primary",use_container_width=True):
        new_questions = generate_questions(int(num_questions), question_type, int(max_coefficient))
        if len(new_questions) < num_questions:
            st.warning(f"目前產生 {len(new_questions)} 題不重複題目，可調大數值範圍或改用混合題型。")
        st.session_state["quadratic_questions"] = new_questions
        st.session_state["quadratic_exam_md"] = build_exam_markdown(new_questions)
        st.session_state["quadratic_answer_md"] = build_answer_markdown(new_questions)
    if "quadratic_questions" not in st.session_state:
        st.info("請從左側設定題目條件，按下「產生題目」開始使用。")
        return
    items = st.session_state["quadratic_questions"]
    st.subheader("📝 題目預覽")
    if not items:
        st.warning("目前沒有題目，請重新產生。")
        return
    for i,item in enumerate(items,1):
        with st.container(border=True):
            st.markdown(f"**第 {i} 題・{item['kind']}**")
            render_math_markdown(item["question_text"])
            with st.expander("查看答案與解題步驟"):
                st.markdown("**答案：**")
                st.latex(item["answer_latex"])
                render_math_markdown(item["steps"])
    st.divider()
    st.subheader("📄 匯出 Word")
    if not find_pandoc():
        st.warning("目前未安裝 Pandoc，仍可產生及預覽題目；安裝 pypandoc_binary 後即可匯出 Word。")
        return
    col1,col2 = st.columns(2)
    with col1:
        exam_docx = markdown_to_docx(st.session_state["quadratic_exam_md"],is_exam=True)
        if exam_docx:
            st.download_button("匯出 Word 試卷（雙欄）",exam_docx,"因式分解解一元二次方程式試卷.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)
    with col2:
        answer_docx = markdown_to_docx(st.session_state["quadratic_answer_md"],is_exam=False)
        if answer_docx:
            st.download_button("匯出 Word 答案與詳解",answer_docx,"因式分解解一元二次方程式答案與詳解.docx",
                               mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",use_container_width=True)


def main():
    render_app()
    st.divider()
    st.caption("© Yuan的康軒國中數學教室")


if __name__ == "__main__":
    main()
