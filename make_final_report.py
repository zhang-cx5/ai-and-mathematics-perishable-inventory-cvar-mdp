# -*- coding: utf-8 -*-
"""生成按标准论文格式排版的终期报告 docx（公式为 Word 原生 OMML）。"""
import os
from xml.sax.saxutils import escape

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import etree

_HERE = os.path.dirname(os.path.abspath(__file__))
if os.path.isdir(os.path.join(_HERE, "report")) and os.path.isdir(os.path.join(_HERE, "figures")):
    OUT = os.path.join(_HERE, "report")
    FIG = os.path.join(_HERE, "figures")
else:
    OUT = r"D:\学校\课程\人工智能与数学\终期"
    FIG = os.path.join(OUT, "figures")
M = "http://schemas.openxmlformats.org/officeDocument/2006/math"
BLACK = RGBColor(0, 0, 0)

doc = Document()


def setup_section(sec):
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.5)
    sec.bottom_margin = Cm(2.5)
    sec.left_margin = Cm(2.8)
    sec.right_margin = Cm(2.8)


setup_section(doc.sections[0])

# ---------------- OMML 解析与构造 ----------------
MATH_SYMBOLS = {
    "alpha": "α", "beta": "β", "eta": "η", "lambda": "λ", "mu": "μ",
    "pi": "π", "sigma": "σ", "theta": "θ", "infty": "∞",
    "le": "≤", "ge": "≥", "ne": "≠", "equiv": "≡", "times": "×",
    "cdot": "·", "sum": "∑", "prod": "∏", "ldots": "…", "dots": "…",
    "prime": "′", "to": "→", "rightarrow": "→", "in": "∈", "approx": "≈",
    "quad": " ", "qquad": "  ", ",": " ", ";": " ",
}


def mr(t, upright=False):
    if upright:
        return (f'<m:r><m:rPr><m:sty m:val="p"/></m:rPr>'
                f'<m:t xml:space="preserve">{escape(str(t))}</m:t></m:r>')
    return f'<m:r><m:t xml:space="preserve">{escape(str(t))}</m:t></m:r>'


class MathParser:
    def __init__(self, s):
        self.s = s
        self.i = 0

    def skip(self):
        while self.i < len(self.s) and self.s[self.i] in " \t\n":
            self.i += 1

    def parse(self):
        out = self.seq(None)
        return out

    def seq(self, stop):
        parts = []
        while True:
            self.skip()
            if self.i >= len(self.s):
                break
            if stop and self.s[self.i] == stop:
                break
            atom, kind = self.atom()
            self.skip()
            sub = None
            sup = None
            while self.i < len(self.s) and self.s[self.i] in "_^":
                ch = self.s[self.i]
                self.i += 1
                script = self.arg()
                if ch == "_":
                    sub = script
                else:
                    sup = script
                self.skip()
            if sub is not None and sup is not None:
                atom = (f'<m:sSubSup><m:e>{atom}</m:e><m:sub>{sub}</m:sub>'
                        f'<m:sup>{sup}</m:sup></m:sSubSup>')
            elif sub is not None:
                if kind in ("min", "max", "argmin"):
                    atom = f'<m:limLow><m:e>{atom}</m:e><m:lim>{sub}</m:lim></m:limLow>'
                else:
                    atom = f'<m:sSub><m:e>{atom}</m:e><m:sub>{sub}</m:sub></m:sSub>'
            elif sup is not None:
                atom = f'<m:sSup><m:e>{atom}</m:e><m:sup>{sup}</m:sup></m:sSup>'
            parts.append(atom)
        return "".join(parts)

    def arg(self):
        self.skip()
        if self.i < len(self.s) and self.s[self.i] == "{":
            self.i += 1
            inner = self.seq("}")
            if self.i < len(self.s) and self.s[self.i] == "}":
                self.i += 1
            return inner
        atom, _ = self.atom()
        return atom

    def raw_group(self):
        self.skip()
        if self.i < len(self.s) and self.s[self.i] == "{":
            self.i += 1
            depth = 1
            start = self.i
            while self.i < len(self.s) and depth:
                if self.s[self.i] == "{":
                    depth += 1
                elif self.s[self.i] == "}":
                    depth -= 1
                self.i += 1
            return self.s[start:self.i - 1]
        return ""

    def atom(self):
        self.skip()
        if self.i >= len(self.s):
            return "", "plain"
        ch = self.s[self.i]
        if ch == "{":
            self.i += 1
            inner = self.seq("}")
            if self.i < len(self.s) and self.s[self.i] == "}":
                self.i += 1
            return inner, "group"
        if ch == "\\":
            self.i += 1
            start = self.i
            if self.i < len(self.s) and not self.s[self.i].isalpha():
                cmd = self.s[self.i]
                self.i += 1
            else:
                while self.i < len(self.s) and self.s[self.i].isalpha():
                    self.i += 1
                cmd = self.s[start:self.i]
            if cmd == "frac":
                num = self.arg()
                den = self.arg()
                return f'<m:f><m:num>{num}</m:num><m:den>{den}</m:den></m:f>', "plain"
            if cmd in ("mathrm", "text", "operatorname", "mathbf"):
                raw = self.raw_group()
                return mr(raw, upright=True), "plain"
            if cmd in ("min", "max", "argmin"):
                return mr(cmd, upright=True), cmd
            if cmd in MATH_SYMBOLS:
                return mr(MATH_SYMBOLS[cmd], upright=True), "plain"
            return mr(cmd, upright=True), "plain"
        # 普通字符：连续读到特殊符号或空白
        start = self.i
        while (self.i < len(self.s) and self.s[self.i] not in "_{}^\\"
               and self.s[self.i] not in " \t\n"):
            self.i += 1
        if self.i == start:
            self.i += 1
        return mr(self.s[start:self.i]), "plain"


def parse_math(expr):
    return MathParser(expr).parse()


def math_el(inner, display=False):
    if display:
        xml = (f'<m:oMathPara xmlns:m="{M}"><m:oMath>{inner}</m:oMath>'
               f'</m:oMathPara>')
    else:
        xml = f'<m:oMath xmlns:m="{M}">{inner}</m:oMath>'
    return etree.fromstring(xml.encode("utf-8"))


# ---------------- 文本与版式 ----------------
def set_run(run, size=12, bold=False, cn="宋体", en="Times New Roman",
            color=BLACK, italic=False):
    run.font.name = en
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), cn)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def add_inline(p, text, size=12, bold=False, cn="宋体"):
    i = 0
    n = len(text)
    buf = ""
    while i < n:
        if text[i] == "$":
            j = text.find("$", i + 1)
            if j < 0:
                buf += text[i]
                i += 1
                continue
            if buf:
                set_run(p.add_run(buf), size=size, bold=bold, cn=cn)
                buf = ""
            expr = text[i + 1:j]
            p._p.append(math_el(parse_math(expr), display=False))
            i = j + 1
        elif text[i] == "`":
            j = text.find("`", i + 1)
            if j < 0:
                buf += text[i]
                i += 1
                continue
            if buf:
                set_run(p.add_run(buf), size=size, bold=bold, cn=cn)
                buf = ""
            code = text[i + 1:j]
            set_run(p.add_run(code), size=max(size - 1.5, 8), bold=False,
                    cn="宋体", en="Consolas")
            i = j + 1
        elif text.startswith("**", i):
            j = text.find("**", i + 2)
            if j < 0:
                buf += text[i]
                i += 1
                continue
            if buf:
                set_run(p.add_run(buf), size=size, bold=bold, cn=cn)
                buf = ""
            seg = text[i + 2:j]
            # 允许加粗片段中再含行内公式
            add_inline(p, seg, size=size, bold=True, cn=cn)
            i = j + 2
        else:
            buf += text[i]
            i += 1
    if buf:
        set_run(p.add_run(buf), size=size, bold=bold, cn=cn)


def style_heading(name, size, before, after):
    st = doc.styles[name]
    st.font.name = "Times New Roman"
    st.font.size = Pt(size)
    st.font.bold = True
    st.font.color.rgb = BLACK
    st.element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), "黑体")
    st.paragraph_format.space_before = Pt(before)
    st.paragraph_format.space_after = Pt(after)
    st.paragraph_format.keep_with_next = True


style_heading("Heading 1", 14, 14, 8)
style_heading("Heading 2", 12, 10, 4)


def h1(text, center=True, page_break=False):
    p = doc.add_paragraph(style="Heading 1")
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.3
    p.paragraph_format.page_break_before = page_break
    add_inline(p, text, size=14, bold=True, cn="黑体")
    return p


def h2(text):
    p = doc.add_paragraph(style="Heading 2")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.line_spacing = 1.3
    add_inline(p, text, size=12, bold=True, cn="黑体")
    return p


def body(text, indent=True, size=12, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
         before=0, after=3, line=1.5):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = align
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if indent:
        pf.first_line_indent = Pt(size * 2)
    add_inline(p, text, size=size)
    return p


def bullet(text, size=12, n=None):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    pf.space_before = Pt(0)
    pf.space_after = Pt(2)
    pf.line_spacing = 1.5
    pf.left_indent = Pt(24)
    pf.first_line_indent = Pt(-24)
    prefix = f"（{n}）" if n is not None else "• "
    add_inline(p, prefix + text, size=size)
    return p


def numbered(items, size=12):
    for k, it in enumerate(items, 1):
        bullet(it, size=size, n=k)


def display_math(expr, size=12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.2
    p._p.append(math_el(parse_math(expr), display=True))
    return p


def caption(text, before=2, after=3, keep_next=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.15
    p.paragraph_format.keep_with_next = keep_next
    add_inline(p, text, size=10.5, cn="宋体")
    return p


def figure(name, cap, width=14.5):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    p.add_run().add_picture(os.path.join(FIG, name), width=Cm(min(width, 15.2)))
    caption(cap, before=0, after=8)


def _set_cell_border(cell, edge, sz="6"):
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = OxmlElement("w:tcBorders")
        tcPr.append(tcBorders)
    el = OxmlElement(f"w:{edge}")
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), sz)
    el.set(qn("w:space"), "0")
    el.set(qn("w:color"), "000000")
    tcBorders.append(el)


def table(headers, rows, widths, size=9.5):
    t = doc.add_table(rows=1, cols=len(headers))
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False
    tblPr = t._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "12")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    for edge in ("left", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "nil")
        borders.append(el)
    tblPr.append(borders)

    def fill_row(cells, values, bold=False):
        for i, v in enumerate(values):
            cell = cells[i]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.line_spacing = 1.1
            add_inline(p, str(v), size=size, bold=bold)
            cell.width = Cm(widths[i])

    fill_row(t.rows[0].cells, headers, bold=True)
    for c in t.rows[0].cells:
        _set_cell_border(c, "bottom", "6")
        trPr = t.rows[0]._tr.get_or_add_trPr()
        if trPr.find(qn("w:tblHeader")) is None:
            trPr.append(OxmlElement("w:tblHeader"))
    for row in rows:
        fill_row(t.add_row().cells, row, bold=False)
    # 保持整张表格不跨页：行禁止拆分，除最后一行外与下一行同页
    all_rows = t.rows
    for ri, row in enumerate(all_rows):
        trPr = row._tr.get_or_add_trPr()
        if trPr.find(qn("w:cantSplit")) is None:
            trPr.append(OxmlElement("w:cantSplit"))
        for c in row.cells:
            for p in c.paragraphs:
                p.paragraph_format.keep_with_next = (ri < len(all_rows) - 1)
    # 表格下方留一点空隙
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.0
    return t


def add_page_number(section, start=1):
    footer = section.footer
    footer.is_linked_to_previous = False
    p = footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    r = OxmlElement("w:r")
    t = OxmlElement("w:t")
    t.text = str(start)
    r.append(t)
    fld.append(r)
    p._p.append(fld)
    sectPr = section._sectPr
    pgNumType = sectPr.find(qn("w:pgNumType"))
    if pgNumType is None:
        pgNumType = OxmlElement("w:pgNumType")
        sectPr.append(pgNumType)
    pgNumType.set(qn("w:fmt"), "decimal")
    pgNumType.set(qn("w:start"), str(start))


# ---------------- 题目与摘要 ----------------
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(12)
p.paragraph_format.space_after = Pt(4)
set_run(p.add_run("《人工智能与数学》课程终期报告"), size=12, cn="宋体")

title_p = doc.add_paragraph()
title_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
title_p.paragraph_format.space_before = Pt(4)
title_p.paragraph_format.space_after = Pt(10)
title_p.paragraph_format.line_spacing = 1.3
set_run(title_p.add_run("CVaR 风险惩罚下年龄依赖易腐品库存 MDP 的\n最优补货结构研究"),
        size=18, bold=True, cn="黑体")

h1("摘要")
body("本文研究一类年龄依赖随机变质的易腐品库存系统。在有限期马尔可夫决策过程（MDP）中，"
     "需求服从截断泊松分布，每件货按年龄以不同概率独立变质，需求按 FIFO 满足，"
     "目标为期望运营成本加上对续期价值的嵌套 CVaR（条件风险价值）度量。核心问题 Q2 是："
     "在这种风险度量下，最优补货策略是否仍保持 base-stock（基准库存）阈值结构。",
     size=11.5, line=1.35)
body("方法上，本文用有限期后向动态规划精确求解（CVaR 在离散分布上精确计算，不使用采样），"
     "并另外实现了一套有理数（Fraction）精确动态规划，用于排除浮点误差与并列解造成的伪反例。"
     "研究流程按“先部署智能体、再用它做研究”组织：智能体读取文献摘要后提出 5 条可检验猜想，"
     "其中“总库存是否为充分统计量”被人工选中；智能体再调用反例搜索工具完成验证。"
     "在 573 组数值算例中，弱单调判据（某年龄库存增加时订货量不增）没有出现任何反例；"
     "强 base-stock 判据（存在单一水位 $S$，使 $y^{*}(x)=\\max(0,S-\\sum x)$）"
     "在风险中性时成立率为 69.1%（$L=2$）与 81.5%（$L=3$），并随 $\\alpha$ 上升提高到 96.3% 与 98.1%。"
     "但它在失效区域 108 组中有 3 组失效，全部位于 $\\alpha=0$、$b=5$；在极端 $\\alpha=0.95$ 处"
     "又出现新的失效，说明该判据的成立区间在 $\\alpha$ 上并不单调。", size=11.5, line=1.35)
body("严格结果方面，先用两个退化命题校验求解器：$L=1$ 退化为报童问题；$\\alpha=0$ 时嵌套 CVaR "
     "退化为期望 MDP。随后给出 Q2 的精确反例：$L=3$、$N=6$、$T=3$ 时，总库存同为 3 的状态 "
     "$(0,2,1)$ 订 2 件、$(0,3,0)$ 订 1 件，故总库存不是充分统计量，强 base-stock 不普遍成立。"
     "在 48 组小规模有理数算例中，8.3% 出现同类反例，该参数族中 $T=1$ 且 $N\\le 6$ 时无失效，"
     "$T=2$ 时 $N=6$ 首次出现，$T=3$ 时 $N=5$ 即可出现。本文进一步证明：单期且新订货本期不变质时"
     "（$T=1$、$p_1=0$），强 base-stock 必然成立，由此得到 Q3 的结构必要条件——任何反例都必须"
     "跨期或新货本身也会变质。对 $\\alpha=0.95$ 的失效点用 50 位十进制复算，66 个状态的策略与浮点解"
     "完全一致，$Q$ 差稳定在 0.084541，排除了数值伪影。全部数据由参数化仿真生成，不含企业数据。",
     size=11.5, line=1.35)
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
p.paragraph_format.space_before = Pt(3)
p.paragraph_format.space_after = Pt(2)
p.paragraph_format.line_spacing = 1.35
set_run(p.add_run("关键词："), size=11.5, bold=True, cn="黑体")
set_run(p.add_run("易腐品库存；马尔可夫决策过程；条件风险价值；base-stock 策略；反例；数学智能体"),
        size=11.5)

# ---------------- 正文另起一节并编页码 ----------------
sec2 = doc.add_section(WD_SECTION.NEW_PAGE)
setup_section(sec2)
add_page_number(sec2, start=1)

# ================= 一、问题与研究背景 =================
h1("一、问题与研究背景")
h2("1.1 现实背景")
body("生鲜、药品、血液制品等商品有有限货架期。库存放得越久，越可能在卖出去之前变质；"
     "补货太少会缺货，补货太多会持有并最终报废。与经典库存模型不同，"
     "同样 5 件库存，“5 件都是新货”和“5 件都临近过期”在未来的损失完全不同，"
     "因此年龄构成必须进入状态，而不能只用总库存概括。")
h2("1.2 已有研究与缺口")
body("已有研究可分为两支。第一支是年龄依赖随机变质的易腐库存 MDP，自 Nahmias 的综述以来形成了"
     "较完整的建模传统，但多数工作在期望成本目标下做数值研究，较少系统回答最优策略的结构。"
     "第二支是 CVaR 等风险度量下的库存模型，其中 Rockafellar 与 Uryasev 给出的 CVaR 优化表示"
     "是标准工具，但这支文献多针对固定货架期或非易腐品。")
body("两支文献的交集——年龄依赖随机提前变质、对续期价值施加 CVaR 惩罚、并判定最优补货是否保留"
     "阈值结构——尚无现成结论。此外，经典库存理论中的 base-stock 结论（如 Scarf 的 $(S,s)$ 最优性）"
     "依赖需求与成本的凸性结构，而“年龄构成影响未来损失”会破坏这种结构，这正是本文要判定的对象。")
body("把本文放到已有工作中，差异可以用表 1 说清：")
caption("表 1  与已有工作的定位差异", keep_next=True)
table(["文献线", "关心的问题", "与本文的差异"],
      [["Nahmias 综述", "易腐库存的建模与近似方法", "多在期望成本下做数值研究，不判定 CVaR 下的策略结构"],
       ["Scarf $(S,s)$", "一维状态下最优策略的阈值结构", "状态可压缩为一维；本文年龄构成不能压缩"],
       ["Rockafellar–Uryasev", "CVaR 的凸优化表示", "提供工具，不涉及库存策略"],
       ["Ruszczyński", "风险厌恶动态规划的时间一致性", "给出递归框架；本文在其框架内给出反例"],
       ["本文", "年龄依赖变质 + 嵌套 CVaR 的阈值结构判定", "弱单调无违例；给出失效区域与精确反例"]],
      widths=[3.5, 6.0, 5.7])
h2("1.3 研究问题")
body("本文把开放问题拆成三个可判定的子问题：")
body("Q1：弱单调判据是否成立？即某一年龄的库存多一件，最优订货量是否不增加；", indent=False)
body("Q2：强 base-stock 判据是否成立？即是否存在与年龄构成无关的单一水位 $S$；", indent=False)
body("Q3：若 Q2 不成立，失效发生在什么参数区域，CVaR 水平 $\\alpha$ 起什么作用。", indent=False)
h2("1.4 主要工作与贡献")
numbered([
    "**判定框架**：把“策略结构”写成两条可自动检验的判据，并实现精确求解器与有理数精确核验；",
    "**智能体参与提出问题**：部署接入 DeepSeek 的图结构研究智能体，由它提出 5 条候选猜想，"
    "人负责筛选与定口径；",
    "**数值判定**：621 组算例（573 组浮点精确 DP + 48 组有理数精确）给出弱单调无违例、"
    "强判据依参数而定的结论，并定位失效区域；",
    "**严格结果**：给出 Q2 的精确反例，以及 Q1 的单期成立边界与 Q3 的结构必要条件；"
    "$L=1$ 报童退化与 $\\alpha=0$ 期望 MDP 退化作为求解器校验；反例并不孤立"
    "（48 组精确反例族中 4 组出现）。",
])
h2("1.5 研究结构与分工")
body("本课题按“先部署智能体、再用它做研究”的顺序推进，而不是先做完实验、再补一个智能体。"
     "图 1 给出五个阶段上人、智能体与求解器各自的动作：横向是研究推进方向，"
     "纵向是同一阶段内三方各自承担的工作。")
figure("fig0_structure.png",
       "图 1  研究结构：人负责定题、定口径与可信度判断；智能体负责提出猜想、调用工具、组织证据；"
       "求解器提供确定性数值与精确核验", 15.2)
body("三条协作准则贯穿全程。第一，问题的一部分由智能体提出，但“什么值得做、什么算成立”由人决定，"
     "避免把智能体降格为执行器。第二，所有数字都必须由求解器产生，智能体只负责选择工具与组织证据，"
     "不得编造。第三，结论必须带边界：数值判定不说成定理，反例与定理严格区分。")
body("按环节划分，人承担的工作是：确定选题与创新边界、建立模型与两条判据、编写精确求解器、"
     "设计参数网格、判断结果是否可信、确认命题口径、复核精确反例。智能体承担的工作是："
     "梳理两支文献的缺口、提出 5 条可检验猜想、按需调用 9 个工具取数、对每个结果生成 claim_id、"
     "把失败步骤写入 failed_path、按“结论—证据—claim_id—边界”的格式作答。两者共同完成的是："
     "AI 提猜想、人筛选；AI 调工具、人判断可信度；AI 写解释、人删去夸大表述。")

# ================= 二、模型 =================
h1("二、模型")
h2("2.1 状态与决策时刻")
body("离散决策期 $t=0,1,\\ldots,T-1$。状态为各年龄库存向量 $x=(x_1,\\ldots,x_L)$，"
     "$x_i$ 表示年龄为 $i$ 的库存件数，库存上限 $\\sum x\\le N$。约定每个决策期开始时货架上"
     "不存在年龄 1 的货（上期订的货若存活已变为年龄 2），因此 $x_1$ 恒为 0；本期订货 $y$ "
     "以年龄 1 到货并参与本期需求。该约定把状态空间压到 $C(N+L-1,L-1)$ 量级："
     "$L=2$、$N=10$ 时为 11 个状态，$L=3$、$N=10$ 时为 66 个状态。")
h2("2.2 需求、变质与 FIFO")
body("需求 $D$ 服从截断泊松分布（均值 $\\lambda$，尾部并入 $N+10$），独立同分布；"
     "需求按 FIFO（先卖旧货）满足，未满足部分计缺货。期末，年龄 $i<L$ 的每件货以概率 $p_i$ "
     "独立发生伯努利变质（$0\\le p_i\\le 1$，实验中取非降序列），年龄达到 $L$ 的货期末全部到期。"
     "存活品年龄加 1，成为下一期状态。")
body("FIFO 与年龄依赖变质共同决定了本文的核心困难：给定总库存，年龄构成不同，"
     "下一期的状态分布就不同，因此“总库存”未必是充分统计量。")
h2("2.3 单期成本")
body("单期成本由四部分组成：订货成本 $c\\cdot y$、缺货成本 $b\\cdot$(未满足需求)、"
     "持有成本 $h\\cdot$(期末存活件数)、报废损失 $v\\cdot$(期末未存活件数，含随机变质与到期报废)。"
     "$h$ 与 $v$ 互补：活下来才计 $h$，没活下来（随机变质或到期）计 $v$——这一点决定了 $L=1$ 时"
     "模型退化为“剩余全部计 $v$”的报童问题，而不是“剩余计 $h$”的版本。")
h2("2.4 目标：嵌套 CVaR")
body("为使风险度量在时间上一致，本文采用嵌套形式：本期单期成本取期望，"
     "下一期起的续期价值用 CVaR 度量，二者相加后逐期递归：")
display_math("V_{t}(x)=\\min_{y}\\{E[C_{t}]+\\mathrm{CVaR}_{\\alpha}(V_{t+1}(x'))\\}")
display_math("\\mathrm{CVaR}_{\\alpha}(Z)=\\min_{\\eta}\\{\\eta+\\frac{1}{1-\\alpha}E[(Z-\\eta)^{+}]\\}")
body("$\\alpha=0$ 时 CVaR 退化为期望，对应风险中性基线；$\\alpha$ 越大越关注最坏 $(1-\\alpha)$ "
     "分位的平均损失。该写法避免了“期望成本 + 独立 CVaR 项”那种不满足时间一致递归的写法。")
h2("2.5 两条结构判据")
body("弱单调判据：对任一年龄 $i\\ge 1$，若 $x+e_i$ 仍在库存上限内，则")
display_math("y^{*}(x+e_{i})\\le y^{*}(x)")
body("强 base-stock 判据：存在常数 $S$，使对所有状态")
display_math("y^{*}(x)=\\max(0,S-\\sum x)")
body("弱判据允许“平台”（相邻总库存对应同一订货量）；强判据要求每一件库存都恰好抵扣一件订货，"
     "与年龄构成无关。两条判据都是可自动检验的判定对象，适合交给智能体反复调用。")

# ================= 三、方法 =================
h1("三、求解方法与可复现性")
h2("3.1 精确后向动态规划（有限期 MDP）")
body("本文的问题是一个有限期离散时间马尔可夫决策过程（Markov Decision Process，MDP）："
     "状态空间有限、动作集有限、转移概率已知、期数有限。按 Bellman 最优性原理，"
     "最优值函数满足后向递归；终止条件为 $V_T(x)\\equiv 0$。对每个状态枚举全部可行订货量，"
     "计算期望单期成本与下一期状态分布，再用 CVaR 聚合续期价值，逐期回推到 $t=0$，"
     "即得每一期每个状态的精确最优动作：")
display_math("Q_{t}(x,y)=E[C_{t}(x,y)]+\\mathrm{CVaR}_{\\alpha}(V_{t+1}(X'))")
display_math("y^{*}(x)=\\mathrm{arg}\\;\\min_{y}Q_{t}(x,y),\\quad V_{t}(x)=\\min_{y}Q_{t}(x,y)")
body("本文的求解器是自研的精确动态规划求解器：不调用商用优化求解器，也不做近似或采样。"
     "状态数为 $C(N+L-1,L-1)$（$L=2$、$N=10$ 为 11；$L=3$、$N=10$ 为 66），"
     "每个状态的动作数不超过 $N+1$，每个动作要枚举需求与各年龄段剩余件数的联合分布。"
     "在普通笔记本上，$L=3$、$N=10$、$T=8$ 的单次求解约 0.2 秒，"
     "因此 621 组算例可以在数分钟内全部跑完。")
h2("3.2 CVaR 的离散精确计算")
body("条件风险价值（Conditional Value at Risk，CVaR）采用 Rockafellar–Uryasev 表示：")
display_math("\\mathrm{CVaR}_{\\alpha}(Z)=\\min_{\\eta}\\{\\eta+\\frac{1}{1-\\alpha}E[(Z-\\eta)^{+}]\\}")
body("该式把“尾部平均”化为一维凸优化。对离散分布，最优 $\\eta$ 必在某个取值点上取到："
     "把续期价值排序后，依次令 $\\eta$ 取第 $j$ 个值计算 "
     "$\\eta+(1/(1-\\alpha))\\sum_{k}p_k(v_k-\\eta)^{+}$，取最小即可，"
     "复杂度为状态数平方量级，不需要优化求解器。$\\alpha=0$ 时直接返回期望值。")
h2("3.3 有理数精确核验")
body("浮点求解存在两类风险：一是并列最优解在容差内随机取一个，可能造出伪反例；"
     "二是尾部分布的舍入误差在 $\\alpha$ 接近 1 时被放大。为排除这两种风险，"
     "本文另写了一套以 Fraction 为算术类型的动态规划，需求取有理离散分布"
     "（如 $P(D=0)=P(D=2)=P(D=4)=P(D=6)=1/4$），其余参数取有理数，全程无浮点、无采样。"
     "第 6.2 节的反例即由该程序输出。")
h2("3.4 求解器校验")
body("两点校验。其一，令 $L=1$，此时全部剩余都到期、计入 $v$，$h$ 不生效，"
     "模型退化为“剩余计 $v$”的报童问题；$b=8$、$v=5$、$c=1$ 时临界分位数为 "
     "$(b-c)/(b+v)=7/13\\approx 0.538$，泊松 $\\lambda=2/4/6$ 对应的最优订货为 "
     "$2/4/6$，与主求解器逐点比对一致。其二，令 $\\alpha=0$，嵌套 CVaR 应退化为期望 MDP，"
     "程序在该设置下与独立实现的期望值一致。")
h2("3.5 方法的取舍：为什么不用其他路线")
numbered([
    "**不用强化学习（Reinforcement Learning，RL）**：状态与动作有限、规模可控，动态规划直接给出"
    "精确最优；强化学习只能给近似解，近似误差无法与“反例”区分，而本文要判定的恰恰是逐状态的"
    "最优动作是否相等。",
    "**不用整数规划或线性规划**：带 CVaR 的 MDP 本可写成线性规划，但本文 CVaR 是一维的 $\\eta$，"
    "离散分布上排序枚举即可精确求解；且商业求解器不做有理数精确算术，无法复现第 6.2 节的反例。",
    "**不用蒙特卡洛仿真**：采样误差会掩盖 $\\alpha=0.95$ 时 0.084541 这一量级的 $Q$ 值差，"
    "使“是否失效”无法判定；本文所有数值均为精确枚举。",
    "**用解析解做校验**：$L=1$ 退化为报童问题，临界分位数有闭式解；$\\alpha=0$ 退化为期望 MDP。"
    "两者作为校验基准，保证求解器“算得对”再用于判定。",
])
h2("3.6 代码框架：三层模块与单向依赖")
body("代码分为三层，依赖方向单向：智能体层 → 工具层 → 数值内核；数值内核不依赖任何大模型。"
     "这样更换模型或更换编排方式都不会改变数值结果。")
numbered([
    "**数值内核（不含大模型）**：`model.py` 定义状态、转移与单期成本；`solver.py` 实现后向动态规划"
    "与嵌套 CVaR；`structure.py` 实现两条结构判据；`experiments.py` 提供单例求解与网格扫描。",
    "**工具层**：`agent/tools.py` 提供 5 个基础工具与统一派发；`agent/research.py` 提供 4 个研究型 "
    "skill 与 claim_id；`agent/verify.py` 负责数字对账、claim 登记与轨迹落盘；`agent/llm.py` 为 "
    "DeepSeek 客户端；`agent/app.py` 与 `agent/web.py` 为命令行与网页入口。",
    "**智能体层**：`agent/graph_agent.py` 基于开源 LangGraph 的 StateGraph 编排四节点状态图，"
    "通过条件边决定继续循环或收尾；`agent/loop.py` 为改造前的旧版基线，保留用于对比。",
    "**研究与验证脚本**：`propositions.py` 给出退化校验、精确反例与成立边界；`final_studies.py` 跑"
    "失效区域、$\\alpha$ 细扫、大网格与反例族；`final_precision_check.py` 用 50 位十进制复核高 "
    "$\\alpha$ 失效；`final_figures.py` 出图；`verify_claim.py` 按 claim_id 复算；`test_core.py` "
    "为基础单元测试。",
])
h2("3.7 可复现性设计")
body("每个关键数值结果都附 claim_id：把参数与结果规范化后取 SHA-256 的前 16 位。"
     "报告中的关键结论均标注对应 claim_id，读者可用 `verify_claim.py` 复算并核对。"
     "全部脚本、CSV 与图位于代码包中，不依赖外部数据。")

# ================= 四、智能体 =================
h1("四、数学智能体的设计与 AI 的作用")
h2("4.1 设计目标：推进可判定对象")
body("通用聊天式智能体容易停留在“解释概念”。本文的智能体被限定为推进可判定对象："
     "面对一个问题，它必须先判断该问题对应结构判定、反例搜索、参数对比还是术语解释，"
     "再选择工具、读取真实数值、给出带边界的结论。数值一律来自确定性求解器，"
     "大模型负责选择工具与组织表述，输出前经数字对账。")
h2("4.2 图结构编排：基于开源 LangGraph 的改造")
body("本智能体以开源项目 LangGraph（MIT 协议，v1.3.4）为基线，用其 StateGraph 构建显式四节点"
     "状态图；改造前的旧版单文件循环保留在 `agent/loop.py` 作为对照。图的拓扑为：")
p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
p.paragraph_format.space_before = Pt(3)
p.paragraph_format.space_after = Pt(3)
p.paragraph_format.line_spacing = 1.15
set_run(p.add_run("START → planner → {tool_executor, reporter}；tool_executor → verifier；\n"
                  "verifier → {planner, reporter}；reporter → END"),
        size=9.5, cn="宋体", en="Consolas")
body("planner 负责任务分解与工具选择，tool_executor 负责调用工具并把结果写回状态，"
     "verifier 检查本轮是否推进了可判定对象（是否拿到 claim_id、是否出现失败），"
     "reporter 负责按“结论—证据—claim_id—边界”的格式撰写回答。"
     "相对 LangGraph 的最小工具调用图，本文的改造点包括：定义 AgentState 统一承载消息、工具观测、"
     "claim_id、failed_path 与轨迹；把 verifier 设为条件边节点决定继续循环或收尾"
     "（`MAX_STEPS=6`）；接入 4 个研究型 skill 与数字对账；保留规则兜底模式，"
     "断网或未配置密钥时仍可复现全部结论。本文没有修改 LangGraph 源码，只使用其公开 API；"
     "上游地址、版本与许可证见 `UPSTREAM.md`。")
figure("fig0_architecture.png",
       "图 2  智能体架构：LLM 负责规划与解释，工具层调用数值内核，记忆模块维持多轮上下文", 14.0)
h2("4.3 工具层")
body("工具层共 9 个工具，前 5 个负责“算”，后 4 个负责“判定”“找反例”“缩规模”与“自动扫描”：")
caption("表 2  智能体工具清单", keep_next=True)
table(["工具", "作用", "输出要点"],
      [["`solve_model`", "构建并求解 MDP，检验两条判据", "$V_0$、判据、$t=0$ 策略"],
       ["`policy_map`", "输出指定期的完整策略表", "每个状态的 $y^{*}$"],
       ["`compare_alpha`", "固定其他参数比较不同 $\\alpha$", "逐 $\\alpha$ 判据与 $V_0$"],
       ["`sweep`", "参数网格扫描", "成立比例与 CSV 路径"],
       ["`explain`", "解释术语（CVaR、base-stock 等）", "术语定义"],
       ["`structure_check`", "单组参数的结构判定（skill）", "弱/强判据、水位 $S$、claim_id"],
       ["`counterexample_search`", "按总库存分组搜索同库存不同订货（skill）", "反例状态组、claim_id"],
       ["`minimize_counterexample`", "把反例缩到最小规模（skill）", "最小 $(N,T)$、所用曲线、claim_id"],
       ["`auto_research`", "自动研究循环：设计网格 → 批量求解 → 统计（skill）", "失效清单、首个反例、claim_id"]],
      widths=[4.0, 6.4, 4.8], size=9.0)
body("所有数值类工具的输出都带 claim_id；工具异常时写入 failed_path（步骤、错误、障碍类别），"
     "使失败也可追溯，而不是被静默重试。reporter 输出前还会做一次数字对账：回答中的小数必须在"
     "工具返回的数值集合里，否则在文末标出“[核对] 以下数值未在工具输出中找到”，"
     "从机制上防止措辞改写数字。每轮轨迹另存为 `results/traces/*.jsonl`，"
     "可用 `verify_claim.py` 按 claim_id 重跑比对。")
body("除上述工具能力外，智能体还具备三项运行能力：一是多轮上下文，记住上一轮的参数与结果，"
     "支持“把 $\\alpha$ 改成 0.9”这类增量提问；二是双模式，配置密钥时由 DeepSeek 负责规划与解释，"
     "未配置密钥或断网时退化为规则模式，两种模式共用同一套工具与求解器，数值结论一致；"
     "三是会话隔离，网页入口按浏览器 cookie 为每个会话分配独立实例，多标签页互不干扰。")
h2("4.4 AI 提出的候选猜想")
body("按课程要求，流程是先部署智能体、再用它做研究。智能体接通 DeepSeek 后，"
     "第一件事不是执行人给定的参数，而是阅读两支文献的摘要并提出可检验猜想："
     "每条猜想都包含陈述、判据、可能反例与所需工具。真实对话记录见 `证据/AI候选猜想.md`。")
caption("表 3  智能体提出的 5 条候选猜想与判定方式", keep_next=True)
table(["编号", "智能体提出的候选猜想", "判定方式"],
      [["1", "联合 base-stock 在年龄构成下不一定成立", "结构判据"],
       ["2", "期望成本目标下弱单调可能失效", "反例搜索"],
       ["3", "$\\alpha$ 与补货水位可能非单调", "$\\alpha$ 扫描"],
       ["4", "总库存是否为充分统计量（被选中）", "年龄构成反例"],
       ["5", "年龄依赖是否比固定货架期更易破坏结构", "对照实验"]],
      widths=[1.6, 9.0, 4.0])
body("人工筛选标准有两条：一是现有求解器可直接判定，二是结论能直接回答 Q2。"
     "第 4 条同时满足，被选为验证对象；第 3 条（$\\alpha$ 与水位可能非单调）在 5.4 节被数值证实；"
     "其余三条未在本文展开。需要说明的是，“提出问题”由 AI 完成，“判断什么问题值得做、"
     "什么口径算成立”由人完成，这也是本文对“AI 能否提出新的数学问题”的回答方式："
     "AI 能稳定产出可检验的候选问题，但筛选与定口径仍需要人。")
h2("4.5 一次真实调用链")
body("下面是规则模式下的一次真实执行（可用 `python -m agent.graph_agent --no-llm --demo` 复现）："
     "planner 把“总库存相同但年龄构成不同时，最优订货是否不同”识别为反例搜索，"
     "tool_executor 调用 counterexample_search（$L=3$、$N=10$、$\\lambda=4$、"
     "$p=(0.02,0.10,0.30)$、$b=5$、$h=1$、$v=2$、$\\alpha=0$、$T=8$），"
     "verifier 检查到结果含 claim_id 后转入 reporter，输出：")
body("“找到反例：总库存 2 时，$[0,0,2]\\to 4$；$[0,1,1]\\to 3$；$[0,2,0]\\to 3$。"
     "同一总库存对应不同最优订货，说明总库存不是充分统计量，强 base-stock 不成立。”"
     "（claim_id：`84faea8da6b9c5e9`）", indent=False)

# ================= 五、数值结果 =================
h1("五、数值结果")
h2("5.1 风险中性基线")
body("先看 $L=2$、$N=10$、$\\lambda=4$、$p=(0.05,0.25)$、$b=8$、$h=1$、$v=5$、$T=8$ 的基线。"
     "$\\alpha=0$ 时 $t=0$ 的最优策略为 $y^{*}=5,4,3,3,2,1,0,\\ldots$：总库存从 2 增到 3 时"
     "订货量没有下降，出现平台，因此不存在能同时拟合全部状态的单一水位；但订货量随库存增加"
     "始终不上升，弱单调判据成立。空库存期望成本 $V_0=73.963$。")
figure("fig1_policy.png", "图 3  $\\alpha=0$ 与 $\\alpha=0.9$ 的最优补货策略对比（$L=2$，基线参数）", 14.2)
body("把 $\\alpha$ 提高到 0.9，策略变为 $y^{*}=5,4,3,2,1,0,\\ldots$，严格等于 "
     "$\\max(5-\\sum x,0)$，强 base-stock 在全部 8 期成立，$V_0$ 升到 80.116。"
     "表 4 给出逐期统计：$\\alpha=0$、0.5、0.7 时只有末期（单期报童型）满足强判据，"
     "$\\alpha=0.9$ 时 8 期全部满足。")
caption("表 4  $L=2$ 基线下强判据的逐期成立情况", keep_next=True)
table(["$\\alpha$", "强判据成立期数", "$t=0$ 水位 $S$", "$V_0$"],
      [["0.0", "1 / 8", "无", "73.963"],
       ["0.5", "1 / 8", "无", "78.455"],
       ["0.7", "1 / 8", "无", "79.913"],
       ["0.9", "8 / 8", "5", "80.116"]],
      widths=[2.2, 5.0, 4.2, 3.8])
h2("5.2 大网格上的稳健性")
body("为避免只在小参数集上得出结论，本文构造两组网格：$L=2$ 时 3 条变质曲线 × "
     "$\\lambda\\in\\{2,4,6\\}$ × $b\\in\\{2,5,8\\}$ × $v\\in\\{1,2,5\\}$ × "
     "$\\alpha\\in\\{0,0.5,0.9\\}$，共 243 组；$L=3$ 时 2 条曲线 × 同样的 $\\lambda$、$b$、$v$、"
     "$\\alpha$，共 162 组。结果见表 5。")
caption("表 5  405 组网格实验：弱单调无违例，强判据成立率随 $\\alpha$ 上升", keep_next=True)
table(["网格", "组数", "弱单调反例", "强判据成立", "$\\alpha=0$", "$\\alpha=0.5$", "$\\alpha=0.9$"],
      [["$L=2$", "243", "0", "209（86.0%）", "69.1%", "92.6%", "96.3%"],
       ["$L=3$", "162", "0", "148（91.4%）", "81.5%", "94.4%", "98.1%"]],
      widths=[1.8, 1.6, 2.4, 3.0, 2.1, 2.1, 2.2], size=9.0)
body("两点观察。第一，405 组中没有出现任何弱单调反例，配合 5.3 节（108 组）与 5.4 节（60 组）"
     "的算例，共 573 组数值算例均无违例，“库存越多、订货不增”这一方向在测试范围内相当稳健。"
     "第二，强判据成立率随 $\\alpha$ 单调上升，但即使在 $\\alpha=0.9$ 仍非 100%，"
     "说明它不是一个普遍结论。该大网格结果的 claim_id 为 `1a979427d5810bcf`。")
h2("5.3 失效区域")
body("进一步固定 $L=3$、$N=10$、$\\lambda=4$、$T=8$，把变质曲线分为平缓、中等、陡峭三档，"
     "$b$ 取 2/5/8，$v$ 取 1/2/5，$\\alpha$ 取 0/0.3/0.6/0.9，共 108 组。")
body("结果显示：弱单调 108/108 成立；强判据 105/108 成立，全部 3 个失效都发生在 $\\alpha=0$，"
     "且都集中在 $b=5$ 这一档——平缓曲线配 $v=5$，中等与陡峭曲线配 $v=2$。"
     "$\\alpha$ 提高到 0.3 之后，27 组配置全部恢复单一水位。换言之，失效区域是“风险中性 + "
     "缺货成本相对温和”的窄带，而不是整个参数空间。claim_id 为 `fb83b7edc32eda7d`。")
figure("fig1_region.png",
       "图 4  左：强判据成立组数随 $\\alpha$ 变化；右：$\\alpha=0$ 时各参数组合的通过情况"
       "（绿=成立，红=失效）", 15.2)
h2("5.4 $\\alpha$ 的非单调作用")
body("5.3 节容易让人以为“$\\alpha$ 越大越容易成立”。细扫 $\\alpha$（0 到 0.95，步长 0.05）后"
     "发现并非如此。取三组典型参数：")
caption("表 6  三组典型参数的 $\\alpha$ 细扫结果（每组 20 个 $\\alpha$）", keep_next=True)
table(["配置", "参数", "强判据失效的 $\\alpha$", "$S$ 的走向", "$V_0$ 增幅"],
      [["失效典型", "$p=(0.02,0.10,0.30)$，$b=5$，$v=2$", "0 到 0.15", "0.2 起 $S=5$", "9.477"],
       ["临界", "$p=(0.02,0.10,0.30)$，$b=8$，$v=5$", "无", "6 降到 5", "12.795"],
       ["偏保守", "$p=(0.01,0.03,0.08)$，$b=8$，$v=5$", "0.95", "6 降到 5", "13.669"]],
      widths=[1.8, 6.7, 2.9, 2.3, 1.7], size=8.8)
figure("fig2_alpha.png",
       "图 5  左：$V_0$ 随 $\\alpha$ 上升后饱和；右：单一水位 $S$ 随 $\\alpha$ 下降，"
       "高 $\\alpha$ 端重新失效", 15.2)
body("第一组说明：$\\alpha$ 从 0 到 0.2 之间存在“由失效到成立”的相变；第三组则说明："
     "$\\alpha$ 继续升高到 0.95，强判据又会失效。以第三组 $\\alpha=0.95$ 为例，"
     "唯一偏离单一水位的状态是总库存为 5、且 5 件库存全部为年龄 2 的状态 $(0,5,0)$："
     "它订 1 件，把水位顶到 6；其余总库存为 5 的状态（包括 5 件全为年龄 3 的 $(0,0,5)$）"
     "都订 0 件，水位为 5。两者总库存相同但订货不同，故不存在单一水位。该差异不是并列解造成的："
     "两个动作的 $Q$ 值分别约为 73.28998 与 73.20544，差值为 0.0845409。claim_id 为 "
     "`a0bcc7d049685cac`。")
body("这一差距很小，因此又做了一次独立复核：用 50 位十进制（decimal.Decimal）重写同一套动态规划"
     "与 CVaR，全程不依赖双精度浮点。结果 $t=0$ 的 66 个状态策略与浮点解完全一致，"
     "$Q(0)-Q(1)=0.0845409153644$，强判据依然失效。可见该现象不是浮点误差或并列解的产物，"
     "而是一个真实的、但幅度很小的结构偏差。")
body("因此更准确的结论是：强判据的成立区间在 $\\alpha$ 上是一个“中间段”，低 $\\alpha$ 端可能因"
     "年龄构成套利而失效，高 $\\alpha$ 端可能因尾部对冲而再次失效。需要强调，高 $\\alpha$ 端的失效"
     "幅度很小（$Q$ 差 0.084541），属于边缘现象，本文只把它作为“不能声称单调”的证据，"
     "不据此给出新的定理。")
h2("5.5 精确反例族")
body("数值判定只能说明“没找到反例”。为确认反例不是浮点或并列解的产物，本文用有理数精确动态规划"
     "在 $L=3$ 的小模型类中做族扫描：两组有理需求（D4：0/2/4/6 各 $1/4$；D3：0/1/3 各 $1/3$）"
     "× 四组变质概率 × 三组 $(b,v)$，分别在 $N=6$、$T=2$ 与 $N=6$、$T=3$ 两个规模上各跑 24 组。")
caption("表 7  有理数精确反例族（48 组中 4 组失效）", keep_next=True)
table(["规模", "组数", "出现反例", "典型反例"],
      [["$N=6$，$T=2$", "24", "2（8.3%）", "总库存 2：$(0,1,1)\\to 3$；$(0,0,2)\\to 4$"],
       ["$N=6$，$T=3$", "24", "2（8.3%）", "总库存 3：$(0,3,0)\\to 1$；$(0,0,3)\\to 2$"]],
      widths=[3.2, 1.4, 2.6, 8.0], size=9.0)
figure("fig3_exact.png", "图 6  精确反例族：反例在参数空间中并不孤立", 10.5)
body("进一步逐级放大规模，可以定位最小反例：固定需求 D4、$p=(1/50,1/2)$、$b=5$、$h=1$、$v=2$，"
     "当 $T=1$ 时 $N\\le 6$ 均无失效；$T=2$ 时 $N=6$ 首次出现；$T=3$ 时 $N=5$ 即出现。"
     "这说明反例需要一定的库存容量与至少两期决策，属于“规模到了才会显形”的结构性现象，"
     "而不是某个特殊参数的巧合。claim_id 为 `46c66ea800a59a16`。")

# ================= 六、严格结果 =================
h1("六、严格结果：否定 Q2，并界定 Q1 与 Q3 的边界")
body("第 5 节的数值实验给出线索：失效集中在 $\\alpha=0$、$b=5$；最小反例搜索在 $L=3$、$N=6$、"
     "$T=3$ 找到“同库存、不同订货”的状态对；随后改用 Fraction 有理数精确 DP 将其固定为可逐位"
     "复算的反例。严格结果按 Q1–Q3 组织：先给出两个退化校验，再否定 Q2，最后界定 Q1 与 Q3 的边界。")
h2("6.1 求解器校验：两个退化命题")
body("**命题 1（$L=1$ 退化为报童问题）**。当 $L=1$ 时库存只有一期寿命，期末剩余全部过期，"
     "单期成本为 $c\\cdot y+b\\cdot(D-y)^{+}+v\\cdot(y-D)^{+}$（不再计持有成本 $h$）。"
     "增加一件货的边际收益是 $b\\cdot P(D>y)$，边际成本是 $c+v\\cdot P(D\\le y)$；"
     "最优点在两者相交处，即临界分位数")
display_math("F_{D}(y^{*})\\ge\\frac{b-c}{b+v}")
body("且 $y^{*}$ 是满足该不等式的最小整数；当 $c=0$ 时退化为 $b/(b+v)$。"
     "数值校验：$b=8$、$v=5$、$c=1$ 时临界值为 $7/13\\approx 0.538$，"
     "泊松 $\\lambda=2/4/6$ 对应的最优订货为 $2/4/6$，与动态规划一致。"
     "这里有一个容易犯的错误：漏掉订货成本 $c$ 会得到临界值 0.615，$\\lambda=6$ 时会把最优订货"
     "误判为 7，因此该项不能省。该命题同时是求解器的解析校验：若程序在 $L=1$ 上偏离该式，"
     "说明实现有误。")
body("**命题 2（$\\alpha=0$ 时嵌套 CVaR 退化为期望 MDP）**。$\\alpha=0$ 时 "
     "$\\mathrm{CVaR}_0(Z)=E[Z]$。对 Bellman 递推按期数归纳可得")
display_math("V_{t}(x)=\\min_{y}E[C_{t}+V_{t+1}(x')]")
body("即标准的期望成本有限期 MDP。证明要点是 CVaR 在 $\\alpha=0$ 处退化为全体情景的平均，"
     "再由期望的线性性把两项合并。该命题为“$\\alpha=0$ 作为风险中性基线”提供依据，"
     "也说明 $\\alpha$ 的作用是逐步加入尾部惩罚，而不是替换原目标。")
h2("6.2 回答 Q2：强 base-stock 不普遍成立（精确反例，命题 3）")
body("在 $L=3$、$N=6$、$T=3$ 的模型类中，取有理离散需求 "
     "$P(D=0)=P(D=2)=P(D=4)=P(D=6)=1/4$，$p=(1/50,1/2,1)$，$c=1$、$h=1$、$b=5$、$v=2$、"
     "$\\alpha=0$，用 Fraction 精确动态规划求 $t=0$ 的最优策略，得到表 8：")
caption("表 8  精确反例的策略表（分数算术，无浮点、无采样）", keep_next=True)
table(["总库存", "状态 $(0,x_2,x_3)$", "最优订货 $y^{*}$"],
      [["3", "$(0,0,3)$", "2"], ["3", "$(0,1,2)$", "2"],
       ["3", "$(0,2,1)$", "2"], ["3", "$(0,3,0)$", "1"],
       ["4", "$(0,0,4)$", "2"], ["4", "$(0,1,3)$", "2"],
       ["4", "$(0,2,2)$", "1"], ["4", "$(0,3,1)$", "1"],
       ["4", "$(0,4,0)$", "0"]],
      widths=[2.4, 5.8, 4.6])
body("总库存同为 3 时，$(0,2,1)$ 的最优订货是 2，而 $(0,3,0)$ 的最优订货是 1：两者总库存相同、"
     "年龄构成不同，最优动作不同。因此总库存不是充分统计量，形如 $y^{*}(x)=\\max(0,S-\\sum x)$ "
     "的强 base-stock 判据在该模型类中不成立。该反例的 claim_id 为 `555c322d594444a4`，"
     "可用 `python propositions.py` 逐位复算。")
body("边界：反例使用有理离散需求，目的是可精确复算；主实验使用截断泊松需求。"
     "它说明“年龄依赖变质本身即可破坏单一水位”，但不声称对所有参数都失效——"
     "5.3 节显示，在 $\\alpha\\ge 0.3$ 的多数参数下强判据仍然成立。")
h2("6.3 回答 Q1 与 Q3：单期成立边界与反例的结构必要条件（命题 4）")
body("命题 3 给出了一个反例，但没有说明反例为什么需要这样的规模。为此补充一个可证明的边界命题，"
     "它的作用是划出反例出现的必要条件。")
body("设 $T=1$（只有一期决策），且新订的货本期不变质，即 $p_1=0$。记 $m=\\sum x$ 为当前总库存，"
     "$M=m+y$ 为订货后的总库存，$F_D$ 为需求分布函数。则最优订货为")
display_math("y^{*}(x)=\\max(0,S-m),\\quad S=\\min\\{M:F_{D}(M)\\ge\\frac{b-c}{b+h}\\}")
body("且弱单调与强 base-stock 两条判据同时成立。若上式给出的 $S$ 超过库存上限 $N$，"
     "则取 $S=\\min(S,N)$，单调性与单一水位结论不变。")
body("**证明**：订 $y$ 后，缺货成本 $b\\cdot E[(D-M)^{+}]$ 与持有成本 $h\\cdot E[(M-D)^{+}]$ "
     "只通过 $M$ 依赖决策；新货变质概率为 0，不产生变质损失；旧货按 FIFO 先被消耗，"
     "期末剩余只依赖需求与订货前状态 $x$，与 $y$ 无关。因此单期成本可写成")
display_math("C(y;x)=c\\cdot y+H(M)+G(x),\\quad H(M)=E[b\\cdot(D-M)^{+}+h\\cdot(M-D)^{+}]")
body("把 $c\\cdot y$ 改写为 $c\\cdot M-c\\cdot m$，得 "
     "$C=[H(M)+cM]+[G(x)-c\\cdot m]$，第二项与 $y$ 无关，故最优 $M$ 只通过 $m$ 依赖状态，"
     "与年龄构成无关。$H$ 为凸函数，$H(M)+cM$ 的一阶差分为 "
     "$c-b\\cdot P(D>M)+h\\cdot P(D\\le M)$，令其非负即得 "
     "$F_D(M)\\ge (b-c)/(b+h)$，最小最优点即上式中的 $S$。于是 "
     "$y^{*}=\\max(0,S-m)$，强判据成立；又 $y^{*}$ 对 $m$ 不增，弱单调判据也成立。（证毕）")
body("**推论（回答 Q3）**：若出现“同总库存、不同最优订货”，则必有 $T\\ge 2$ 或 $p_1>0$——"
     "反例必须跨期，或新货本身也会坏，二者至少满足一条。命题 3 的参数正是 $T=3$、"
     "$p_1=1/50>0$；而我们跑过的 $T=1$ 算例（含逐级放大到 $N=6$）均未出现反例，与该推论一致。"
     "这条推论把“找到一个反例”提升为“知道反例何时才可能出现”。")
h2("6.4 严格结果的边界")
body("本文的严格部分包括两个退化校验、Q2 的精确反例，以及 Q1 的单期成立边界与 Q3 的结构必要条件。"
     "其中弱单调判据在 $T=1$ 且 $p_1=0$ 时已由命题 4 证明，其余情形只有数值证据"
     "（573 组无违例），尚未证明；$\\alpha$ 上的非单调现象也只是数值观察，且高 $\\alpha$ 端差异很小。"
     "把“未发现反例”写成“定理成立”是这类研究最常见的错误，本文在表述上严格区分二者。")

# ================= 七、讨论 =================
h1("七、讨论")
h2("7.1 为什么年龄构成会破坏单一水位")
body("在 FIFO 下，需求先消耗旧货。若需求不足以卖完旧货，旧货在期末大概率变质并计 $v$；"
     "反过来，旧货对下一期的服务能力很弱。因此同样是 5 件库存，“含 2 件即将到期的货”"
     "实际上比“2 件年龄 2 的货”更接近“空库存”，订货自然更多。5.5 节的定向算例（$L=3$）中，"
     "$(0,0,2)$ 订 4 件、而 $(0,2,0)$ 只订 3 件，正是这个方向。")
body("精确反例把这一直觉变成了可核验的事实：在 6.2 节的参数下，同总库存为 3 的两个状态，"
     "最优订货相差 1 件；而在 48 组族扫描中有 4 组出现同类现象，说明它不是单一参数的巧合。")
h2("7.2 为什么 $\\alpha$ 会先把策略“拉回”单一水位")
body("CVaR 惩罚提高了尾部情景（需求偏高且库存已过期）的权重。在这类情景里，多订一件的价值"
     "主要由“是否能避免缺货”决定，而年龄构成带来的差异被压缩，于是各状态的续期价值更接近，"
     "补货更接近统一水位。5.1 节的基线（$\\alpha=0.9$ 时 8/8 期成立、$S=5$）与 5.2 节 405 组"
     "网格（成立率由 69.1%/81.5% 升到 96.3%/98.1%）都支持这一解释。")
body("但这只是解释性假说，不是证明。5.4 节的第三组参数表明：当 $\\alpha$ 高到 0.95，"
     "尾部几乎只剩最坏情景，库存恰好处于“本期不过期、下期集中过期”的状态 $(0,5,0)$ 会提前"
     "多订一件，把下一期的库存结构变年轻，以对冲最坏情景下的缺货；这种“提前一期”的年轻化对冲"
     "使单一水位再次失效。换言之，年龄构成通过两条方向相反的渠道影响订货：老龄库存接近无价值"
     "（风险中性时导致多订），而中间年龄库存在极高 $\\alpha$ 下可被用于提前对冲（导致再多订一件）。"
     "两条渠道在不同 $\\alpha$ 区间各自主导，这正是成立区间呈“中间段”的原因。")
h2("7.3 管理含义")
body("对易腐品经营者，结论可以落到两条可操作建议：若只按期望成本决策，补货规则必须看年龄构成，"
     "用单一水位会系统性偏离最优；若管理层更厌恶变质造成的极端损失（$\\alpha$ 较高），"
     "采用统一水位反而是合理近似，但不应把 $\\alpha$ 推到极端，否则又会回到“按年龄差异化”的需求。")
h2("7.4 与文献的关系")
body("本文没有推翻经典 base-stock 结论，而是给出它的边界：当状态可以压缩为一维库存水平时，"
     "Scarf 型结论成立；当年龄构成携带未来损失信息时，一维压缩失效。对风险度量文献，"
     "本文补充了一个反例：CVaR 并不自动恢复阈值结构，其作用依赖 $\\alpha$ 所处的区间。")

# ================= 八、局限 =================
h1("八、局限")
bullet("弱单调一般情形只有数值证据，没有证明；573 组无违例不能替代定理；单期且 $p_1=0$ 的"
       "成立边界只覆盖 $T=1$、$p_1=0$。")
bullet("规模受限：$L\\le 3$、$N\\le 10$、$T\\le 8$，未涉及 $L=4$ 及更大状态空间。")
bullet("主实验需求为截断泊松，精确反例族为小支撑有理离散分布；换成重尾需求后，尾部结构可能改变结论。")
bullet("高 $\\alpha$ 端的失效幅度很小（$Q$ 差 0.084541），属于边缘现象，需更精细的数值与解析工作确认。")
bullet("文献仅对比 6 条代表性工作，检索范围有限；智能体的作用集中在问题提出、工具编排与结果归纳，"
       "不参与定理证明，“AI 提出猜想”也不等于“AI 证明猜想”。")

# ================= 九、结论 =================
h1("九、结论")
body("本文围绕 Q1–Q3 得到以下结论。")
body("**Q1（弱单调）**：在 573 组数值算例中，弱单调判据没有出现反例，“某年龄库存增加时订货量不增”"
     "在测试范围内稳健；$T=1$ 且新货不坏的情形另有命题 4 的严格证明，一般多期情形尚未证明。")
body("**Q2（强 base-stock）**：强 base-stock 不普遍成立。风险中性时成立率只有 69.1%（$L=2$）"
     "与 81.5%（$L=3$），并可由 6.2 节的有理数精确反例否定；$\\alpha$ 提高到 0.9 时成立率升到"
     " 96.3% 与 98.1%。")
body("**Q3（失效区域与 $\\alpha$ 的作用）**：失效集中在 $\\alpha=0$、$b=5$（失效区域 108 组中"
     " 3 组失效）；$\\alpha$ 的作用不是单调的——低 $\\alpha$ 端存在“失效→成立”的相变"
     "（典型组在 $\\alpha=0.2$ 处恢复），高 $\\alpha$ 端（0.95）又可能出现新的失效，"
     "但仅状态 $(0,5,0)$ 偏离、$Q$ 差 0.084541，属边缘现象。命题 4 进一步证明：反例必须满足 "
     "$T\\ge 2$ 或 $p_1>0$。这把结论从“存在一个反例”推进到“知道反例在什么条件下才可能出现”。")

# ================= 参考文献 =================
references = [
    "Nahmias, S. Perishable Inventory Theory: A Review. Operations Research, 1982, 30(4): 680-708.",
    "Scarf, H. The Optimality of (S,s) Policies in the Dynamic Inventory Problem. "
    "Mathematical Methods in the Social Sciences, 1960: 196-202.",
    "Zipkin, P. Foundations of Inventory Management. McGraw-Hill, 2000.",
    "Rockafellar, R. T., Uryasev, S. Optimization of Conditional Value-at-Risk. "
    "Journal of Risk, 2000, 2(3): 21-42.",
    "Puterman, M. L. Markov Decision Processes: Discrete Stochastic Dynamic Programming. "
    "Wiley, 1994.",
    "Ruszczyński, A. Risk-Averse Dynamic Programming for Markov Decision Processes. "
    "Mathematical Programming, 2010, 125(2): 235-261.",
]
doc.add_page_break()
h1("参考文献")
for idx, ref in enumerate(references, 1):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(4)
    pf.line_spacing = 1.25
    pf.left_indent = Pt(24)
    pf.first_line_indent = Pt(-24)
    pf.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    set_run(p.add_run(f"[{idx}]  {ref}"), size=10.5)

out = os.path.join(OUT, "终期报告.docx")
doc.save(out)
print("saved:", out)
