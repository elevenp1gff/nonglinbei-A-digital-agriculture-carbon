"""
论文生成器 — python-docx
严格遵循电工杯论文格式规范：
- A4, 2.5cm 页边距
- 宋体小四正文, 1.5 倍行距
- 黑体标题层级
- 三线表、SCI 风格图
- 公式居中、编号右对齐
"""
import os
from pathlib import Path
from docx import Document
from docx.shared import Pt, Cm, Inches, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn, nsdecls
from docx.oxml import parse_xml
import re

from config import DOCX_STYLE as S, PAPER_DIR, FIG_DIR, TAB_DIR


# ============================================================
# 文档初始化
# ============================================================

def create_paper(filename: str = "农林杯A题_论文.docx") -> Document:
    """创建格式规范的空白论文文档"""
    doc = Document()

    # --- 页面设置 ---
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.5)
    section.bottom_margin = Cm(2.5)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)

    # 添加页码（从第 2 节开始）
    # 摘要页之前用分节符处理

    # --- 默认段落样式 ---
    style = doc.styles["Normal"]
    style.font.name = S["body_font_name"]
    style.font.size = Pt(S["body_font_size"])
    style.element.rPr.rFonts.set(qn("w:eastAsia"), S["body_font_name"])
    style.paragraph_format.line_spacing = S["line_spacing"]
    style.paragraph_format.first_line_indent = Pt(S["body_font_size"] * S["first_line_indent"])

    # 设置西文字体
    rPr = style.element.get_or_add_rPr()
    rFonts = parse_xml(f'<w:rFonts {nsdecls("w")} w:ascii="{S["body_font_name_en"]}" '
                        f'w:hAnsi="{S["body_font_name_en"]}" '
                        f'w:eastAsia="{S["body_font_name"]}"/>')
    rPr.insert(0, rFonts)

    return doc


# ============================================================
# 标题样式
# ============================================================

HEADING_STYLES = {
    1: {"name": "Heading 1", "font_size": 16, "bold": True},
    2: {"name": "Heading 2", "font_size": 14, "bold": True},
    3: {"name": "Heading 3", "font_size": 12, "bold": True},
}

def add_heading_styles(doc: Document):
    """注册标题样式"""
    for level, cfg in HEADING_STYLES.items():
        try:
            style = doc.styles[cfg["name"]]
        except KeyError:
            style = doc.styles.add_style(cfg["name"], 1)  # WD_STYLE_TYPE.PARAGRAPH

        style.font.name = "黑体"
        style.font.size = Pt(cfg["font_size"])
        style.font.bold = cfg["bold"]
        style.font.color.rgb = RGBColor(0, 0, 0)
        style.element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
        style.paragraph_format.space_before = Pt(12)
        style.paragraph_format.space_after = Pt(6)
        style.paragraph_format.line_spacing = 1.5
        style.paragraph_format.first_line_indent = Pt(0)  # 标题无缩进


def add_heading1(doc: Document, text: str):
    """一级标题：一、二、三、..."""
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 1"]
    run = p.add_run(text)
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    return p


def add_heading2(doc: Document, chapter: int, section_num: int, text: str):
    """二级标题：X.1 X.2"""
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 2"]
    run = p.add_run(f"{chapter}.{section_num}  {text}")
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    return p


def add_heading3(doc: Document, chapter: int, section: int, sub: int, text: str):
    """三级标题：X.Y.Z"""
    p = doc.add_paragraph()
    p.style = doc.styles["Heading 3"]
    run = p.add_run(f"{chapter}.{section}.{sub}  {text}")
    run.font.name = "黑体"
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")
    return p


# ============================================================
# 正文段落
# ============================================================

def add_body(doc: Document, text: str):
    """添加正文段落"""
    p = doc.add_paragraph(text)
    return p


def add_body_no_indent(doc: Document, text: str):
    """添加正文段落（无首行缩进，用于公式后文字）"""
    p = doc.add_paragraph(text)
    p.paragraph_format.first_line_indent = Pt(0)
    return p


# ============================================================
# 公式（使用 MathType / Word 公式域）
# ============================================================

_eq_counter = [0]  # 全局公式计数器

def add_equation(doc: Document, latex: str, label: str = None):
    """
    添加居中公式
    
    在 python-docx 中，公式通常以图片或 OMML 格式插入。
    此处使用居中段落+图片的方式。
    建议后期使用 MathType 替换。
    
    Parameters
    ----------
    latex : LaTeX 公式字符串（用于文档展示和后续渲染）
    label : 公式标签，如 "E = Σ(T_i × δ_i)"
    """
    _eq_counter[0] += 1
    eq_num = _eq_counter[0]

    # 公式段落：公式内容居中
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    p.paragraph_format.space_before = Pt(6)
    p.paragraph_format.space_after = Pt(6)

    # 公式文本（作为占位符，用 Times New Roman 斜体）
    run = p.add_run(f"  {latex}    ({eq_num})")
    run.font.name = S["body_font_name_en"]
    run.font.italic = True
    run.font.size = Pt(S["body_font_size"])
    run._element.rPr.rFonts.set(qn("w:eastAsia"), S["body_font_name"])

    return eq_num


def reset_equation_counter():
    _eq_counter[0] = 0


# ============================================================
# 三线表
# ============================================================

_table_counter = [0]

def add_three_line_table(
    doc: Document,
    headers: list,
    rows: list,
    title: str = "",
    col_widths: list = None,
    caption: str = "",
) -> object:
    """
    插入三线表
    
    顶线(12pt)、表头下线(6pt)、底线(12pt)，中间无线
    表题在上，编号连续
    """
    _table_counter[0] += 1
    table_num = _table_counter[0]

    # 表题
    if title:
        p_title = doc.add_paragraph()
        p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_title.paragraph_format.first_line_indent = Pt(0)
        p_title.paragraph_format.space_before = Pt(6)
        p_title.paragraph_format.space_after = Pt(3)
        run = p_title.add_run(f"表 {table_num}  {title}")
        run.font.name = "宋体"
        run.font.size = Pt(S["table_title_font_size"])
        run.font.bold = True
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    # 创建表格
    n_rows = len(rows) + 1  # +1 for header
    n_cols = len(headers)
    table = doc.add_table(rows=n_rows, cols=n_cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # 设置列宽
    if col_widths:
        for i, width in enumerate(col_widths):
            for row in table.rows:
                row.cells[i].width = Cm(width)

    # 填充表头
    for j, header in enumerate(headers):
        cell = table.rows[0].cells[j]
        cell.text = ""
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        run = p.add_run(str(header))
        run.font.name = "宋体"
        run.font.size = Pt(9)
        run.font.bold = True
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    # 填充数据行
    for i, row_data in enumerate(rows):
        for j, val in enumerate(row_data):
            cell = table.rows[i + 1].cells[j]
            cell.text = ""
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(str(val))
            run.font.name = S["body_font_name_en"]
            run.font.size = Pt(9)
            run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    # 三线表格式（去除所有默认边框，重新绘制）
    tbl = table._tbl
    tblPr = tbl.tblPr if tbl.tblPr is not None else parse_xml(f'<w:tblPr {nsdecls("w")}/>')

    # 移除所有单元格边框
    for row in table.rows:
        for cell in row.cells:
            tcPr = cell._tc.get_or_add_tcPr()
            tcBorders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                f'<w:top w:val="nil"/>'
                f'<w:left w:val="nil"/>'
                f'<w:bottom w:val="nil"/>'
                f'<w:right w:val="nil"/>'
                f'</w:tcBorders>'
            )
            tcPr.append(tcBorders)

    # 顶线：12pt
    for j in range(n_cols):
        _set_cell_border(table.rows[0].cells[j], "top", "single", 12)
    # 底线
    for j in range(n_cols):
        _set_cell_border(table.rows[-1].cells[j], "bottom", "single", 12)
    # 表头下线：6pt
    for j in range(n_cols):
        _set_cell_border(table.rows[0].cells[j], "bottom", "single", 6)

    # 表注
    if caption:
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_cap.paragraph_format.first_line_indent = Pt(0)
        p_cap.paragraph_format.space_before = Pt(2)
        run = p_cap.add_run(f"注：{caption}")
        run.font.size = Pt(8)
        run.font.name = S["body_font_name_en"]

    return table


def _set_cell_border(cell, border_name, style, size):
    """设置单元格边框"""
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = tcPr.find(qn("w:tcBorders"))
    if tcBorders is None:
        tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}/>')
        tcPr.append(tcBorders)

    border = parse_xml(
        f'<w:{border_name} {nsdecls("w")} '
        f'w:val="{style}" w:sz="{size}" w:space="0" w:color="000000"/>'
    )
    # 移除旧边框
    old = tcBorders.find(qn(f"w:{border_name}"))
    if old is not None:
        tcBorders.remove(old)
    tcBorders.append(border)


def reset_table_counter():
    _table_counter[0] = 0


# ============================================================
# 图片
# ============================================================

_fig_counter = [0]

def add_figure(doc: Document, image_path: str, caption: str = "", width: float = 14.0):
    """
    插入图片（居中）
    
    Parameters
    ----------
    image_path : 图片路径
    caption : 图题（在下）
    width : 图片宽度 (cm)
    """
    _fig_counter[0] += 1
    fig_num = _fig_counter[0]

    # 图片
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.first_line_indent = Pt(0)
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)

    if os.path.exists(image_path):
        run = p_img.add_run()
        run.add_picture(image_path, width=Cm(width))
    else:
        run = p_img.add_run(f"[图 {fig_num}: {caption} — 图片文件未找到: {image_path}]")
        run.font.size = Pt(8)
        run.font.color.rgb = RGBColor(180, 0, 0)

    # 图题
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.first_line_indent = Pt(0)
    p_cap.paragraph_format.space_before = Pt(1)
    p_cap.paragraph_format.space_after = Pt(6)
    run = p_cap.add_run(f"图 {fig_num}  {caption}")
    run.font.name = "宋体"
    run.font.size = Pt(S["fig_title_font_size"])
    run.font.bold = True
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    return fig_num


def reset_fig_counter():
    _fig_counter[0] = 0


# ============================================================
# 参考文献
# ============================================================

def add_references(doc: Document, refs: list):
    """
    添加参考文献列表
    
    Parameters
    ----------
    refs : list of str
        格式: "[1] 作者. 论文名[J]. 杂志名, 年, 卷(期): 页码."
    """
    p_title = add_heading2(doc, 0, 0, "参考文献")
    # 手动修正标题为一、二、三形式
    p_title.clear()
    run = p_title.add_run("参考文献")
    run.font.name = "黑体"
    run.font.size = Pt(16)
    run.font.bold = True
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    for ref in refs:
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Pt(0)
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2)
        run = p.add_run(ref)
        run.font.name = S["body_font_name_en"]
        run.font.size = Pt(S["ref_font_size"])
        run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")


# ============================================================
# 摘要页
# ============================================================

def add_abstract_page(doc: Document, title: str, abstract: str, keywords: str):
    """
    添加摘要页（第 2 页）
    不翻译成英文，页码从 1 开始
    """
    # 论文标题
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.first_line_indent = Pt(0)
    p_title.paragraph_format.space_before = Pt(24)
    p_title.paragraph_format.space_after = Pt(12)
    run = p_title.add_run(title)
    run.font.name = "黑体"
    run.font.size = Pt(18)
    run.font.bold = True
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    # 摘要
    p_label = doc.add_paragraph()
    p_label.paragraph_format.first_line_indent = Pt(0)
    run = p_label.add_run("摘  要")
    run.font.name = "黑体"
    run.font.size = Pt(14)
    run.font.bold = True
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    p_abs = doc.add_paragraph(abstract)

    # 关键词
    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.first_line_indent = Pt(0)
    run = p_kw.add_run(f"关键词：{keywords}")
    run.font.name = "宋体"
    run.font.size = Pt(S["body_font_size"])
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "宋体")

    return doc


# ============================================================
# 目录页（第 1 页）
# ============================================================

def add_toc_page(doc: Document):
    """添加目录页（使用 Word 域代码）"""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.first_line_indent = Pt(0)
    run = p.add_run("目  录")
    run.font.name = "黑体"
    run.font.size = Pt(16)
    run.font.bold = True
    run._element.rPr.rFonts.set(qn("w:eastAsia"), "黑体")

    # TOC 域
    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.first_line_indent = Pt(0)

    # 插入 TOC 域代码
    fldChar_begin = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText>')
    fldChar_sep = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    fldChar_end = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')

    run_toc = p_toc.add_run()
    run_toc._r.append(fldChar_begin)
    run_toc._r.append(instrText)
    run_toc._r.append(fldChar_sep)
    run_toc._r.append(fldChar_end)

    # 分页
    doc.add_page_break()


# ============================================================
# 完整的论文生成入口
# ============================================================

def build_paper(
    title: str = "农业数字经济与农业低碳发展协调分析建模",
    abstract: str = "",
    keywords: str = "农业数字经济；农业碳排放效率；耦合协调度；面板门槛回归；SBM-DEA",
    output_name: str = "农林杯A题_论文.docx",
) -> str:
    """构建完整论文框架"""
    doc = create_paper()
    add_heading_styles(doc)

    # 第 1 页：目录
    add_toc_page(doc)

    # 第 2 页：摘要
    add_abstract_page(doc, title, abstract, keywords)

    # 重置计数器
    reset_equation_counter()
    reset_table_counter()
    reset_fig_counter()

    # 暂存，后续逐步填充正文
    output_path = PAPER_DIR / output_name
    doc.save(str(output_path))

    return str(output_path)


if __name__ == "__main__":
    path = build_paper(
        title="农业数字经济与农业低碳发展协调分析建模",
        abstract=(
            "本文基于2015—2021年中国29个省（区、市）面板数据，"
            "围绕农业数字经济与农业低碳发展的协调关系展开系统性建模分析。"
            "首先，从数字经济发展基础、农村数字基础设施、农业数字化产业发展、"
            "农村数字技术应用水平四大维度构建综合评价指标体系，采用熵权法测算"
            "各省农村数字经济发展综合指数。其次，基于IPCC碳排放系数法，核算六大"
            "碳源（化肥、农药、农膜、柴油、翻耕、灌溉）的农业碳排放总量，并采用"
            "非期望产出SBM-DEA模型评估各省农业碳排放效率。在此基础上，构建面板"
            "门槛回归模型与MLP神经网络模型，识别数字经济各细分维度对碳排放效率的"
            "非线性异质性影响，并测算二者的耦合协调度。最后，设置低速、中速、高速"
            "三种数字经济发展情景，预测各省碳排放效率与协调水平的动态演化趋势。"
        ),
        keywords="农业数字经济；农业碳排放效率；熵权法；SBM-DEA；耦合协调度；面板门槛回归",
    )
    print(f"论文框架已生成: {path}")
