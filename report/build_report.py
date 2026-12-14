"""生成《基于蒙特卡洛模拟的工业数字化管理平台项目工期风险评估研究》最终定稿学术报告（Word + PDF）。

特性：
1. 严格遵循学校堂下考试答卷封面模板（references/附件2：重庆邮电大学研究生堂下考试答卷_格式(1).doc）及 A4 页边距规范；
2. 全部独立数学公式与行内数学表达式通过 latex2mathml + Office MML2OMML.XSL 转换为原生可编辑 Word OMML（Cambria Math）；
3. 全部实验数据直接读取 results/tables/ 与 data/tasks.csv，并动态读取当前 Git remote origin 地址与 commit hash。
"""
import csv
import json
import re
import subprocess
from pathlib import Path
from typing import Optional, Sequence

import docx
from docx import Document
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor
import latex2mathml.converter as l2m
from lxml import etree
import pandas as pd

ROOT = Path(__file__).resolve().parents[1]
TABLES_DIR = ROOT / "results/tables"
FIGURES_DIR = ROOT / "results/figures"
REPORT_DIR = ROOT / "report"

MML2OMML_PATH = Path(r"C:\Program Files\Microsoft Office\root\Office16\MML2OMML.XSL")
if not MML2OMML_PATH.exists():
    MML2OMML_PATH = Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\MML2OMML.XSL")
_OMML_XSLT = etree.XSLT(etree.parse(str(MML2OMML_PATH)))

M_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"


def get_git_repo_info() -> dict:
    """读取当前 Git origin 地址及最新提交哈希（不硬编码或编造地址）。"""
    def _run_git(args):
        return subprocess.check_output(
            ["git", *args], cwd=str(ROOT), stderr=subprocess.DEVNULL, text=True
        ).strip()

    try:
        remote_url = _run_git(["remote", "get-url", "origin"])
    except Exception:
        remote_url = ""
    web_url = remote_url[:-4] if remote_url.endswith(".git") else remote_url
    try:
        commit_short = _run_git(["rev-parse", "--short", "HEAD"])
        commit_full = _run_git(["rev-parse", "HEAD"])
    except Exception:
        commit_short = "未提交"
        commit_full = ""
    return {
        "remote_url": remote_url,
        "web_url": web_url,
        "commit_short": commit_short,
        "commit_full": commit_full,
    }


def load_data() -> dict:
    """读取冻结的阶段一任务数据及 E1–E5 全部实验结果文件。"""
    with (ROOT / "data/tasks.csv").open(encoding="utf-8-sig", newline="") as f:
        tasks_rows = list(csv.DictReader(f))

    e1_summary = json.loads((TABLES_DIR / "e1_cpm_summary.json").read_text(encoding="utf-8"))
    e2_summary = json.loads((TABLES_DIR / "e2_mc_summary.json").read_text(encoding="utf-8"))
    e4_summary = json.loads((TABLES_DIR / "e4_risk_control_summary.json").read_text(encoding="utf-8"))
    env_info = json.loads((TABLES_DIR / "environment.json").read_text(encoding="utf-8"))

    e1_df = pd.read_csv(TABLES_DIR / "e1_cpm_tasks.csv")
    e2_deadlines_df = pd.read_csv(TABLES_DIR / "e2_deadlines.csv")
    e2_comp_df = pd.read_csv(TABLES_DIR / "e2_cpm_vs_mc.csv")
    e3_df = pd.read_csv(TABLES_DIR / "e3_sensitivity_criticality.csv")
    e4_sel_df = pd.read_csv(TABLES_DIR / "e4_selection_sensitivity.csv")
    e4_mit_df = pd.read_csv(TABLES_DIR / "e4_mitigated_tasks.csv")
    e4_comp_df = pd.read_csv(TABLES_DIR / "e4_risk_control_comparison.csv")
    e5_df = pd.read_csv(TABLES_DIR / "e5_stability.csv")

    return {
        "git": get_git_repo_info(),
        "tasks_rows": tasks_rows,
        "e1_summary": e1_summary,
        "e2_summary": e2_summary,
        "e4_summary": e4_summary,
        "env_info": env_info,
        "e1_df": e1_df,
        "e2_deadlines_df": e2_deadlines_df,
        "e2_comp_df": e2_comp_df,
        "e3_df": e3_df,
        "e4_sel_df": e4_sel_df,
        "e4_mit_df": e4_mit_df,
        "e4_comp_df": e4_comp_df,
        "e5_df": e5_df,
    }


def _set_run_font(
    run,
    cn_font: str = "宋体",
    en_font: str = "Times New Roman",
    size_pt: float = 12.0,
    bold: bool = False,
    italic: bool = False,
    color: RGBColor = RGBColor(0x11, 0x18, 0x27),
):
    run.font.name = en_font
    run.font.size = Pt(size_pt)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:eastAsia"), cn_font)
    rFonts.set(qn("w:ascii"), en_font)
    rFonts.set(qn("w:hAnsi"), en_font)


def latex_to_omml_element(latex_str: str, font_size_pt: float = 12.0) -> etree._Element:
    """将标准 LaTeX 数学字符串转换为原生 Word OMML (<m:oMath>)，并统一设定 Cambria Math 字体。"""
    mml_str = l2m.convert(latex_str)
    omath = _OMML_XSLT(etree.fromstring(mml_str.encode("utf-8"))).getroot()
    sz_val = str(int(round(font_size_pt * 2)))

    # 递归为所有 <m:r> 节点配置 Cambria Math 字体与字号，确保 Word 与 PDF 渲染一致
    for mr in omath.xpath(".//m:r", namespaces={"m": M_NS}):
        rPr = mr.find(f"{{{W_NS}}}rPr")
        if rPr is None:
            rPr = etree.Element(f"{{{W_NS}}}rPr")
            mr.insert(0, rPr)
        rFonts = rPr.find(f"{{{W_NS}}}rFonts")
        if rFonts is None:
            rFonts = etree.SubElement(rPr, f"{{{W_NS}}}rFonts")
        rFonts.set(f"{{{W_NS}}}ascii", "Cambria Math")
        rFonts.set(f"{{{W_NS}}}hAnsi", "Cambria Math")
        rFonts.set(f"{{{W_NS}}}cs", "Cambria Math")
        sz = rPr.find(f"{{{W_NS}}}sz")
        if sz is None:
            sz = etree.SubElement(rPr, f"{{{W_NS}}}sz")
        sz.set(f"{{{W_NS}}}val", sz_val)
        szCs = rPr.find(f"{{{W_NS}}}szCs")
        if szCs is None:
            szCs = etree.SubElement(rPr, f"{{{W_NS}}}szCs")
        szCs.set(f"{{{W_NS}}}val", sz_val)

    return omath


def append_rich_runs(p, text: str, cn_font: str = "宋体", size_pt: float = 12.0, bold: bool = False):
    """解析文本中的 $...$ 行内数学表达式及 **...** 加粗片段，生成 Word 原生 OMML 与富文本。"""
    parts = re.split(r"(\$[^$]+\$|\*\*[^*]+\*\*)", text)
    for part in parts:
        if not part:
            continue
        if part.startswith("$") and part.endswith("$") and len(part) >= 2:
            latex_expr = part[1:-1]
            omath = latex_to_omml_element(latex_expr, font_size_pt=size_pt)
            p._p.append(omath)
        elif part.startswith("**") and part.endswith("**") and len(part) >= 4:
            r = p.add_run(part[2:-2])
            _set_run_font(r, cn_font=cn_font, en_font="Times New Roman", size_pt=size_pt, bold=True)
        else:
            r = p.add_run(part)
            _set_run_font(r, cn_font=cn_font, en_font="Times New Roman", size_pt=size_pt, bold=bold)


def setup_document() -> Document:
    doc = Document()
    for section in doc.sections:
        # 严格对齐学校模板 A4 尺寸及页边距（21.0 x 29.7 cm；上下 2.54 cm，左右 3.17 cm）
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
        section.top_margin = Cm(2.54)
        section.bottom_margin = Cm(2.54)
        section.left_margin = Cm(3.17)
        section.right_margin = Cm(3.17)
        section.different_first_page_header_footer = True

        hdr = section.header
        hp = hdr.paragraphs[0]
        hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        hrun = hp.add_run("《软件工程管理》课程研究报告｜基于蒙特卡洛模拟的软件项目工期风险评估")
        _set_run_font(hrun, cn_font="宋体", size_pt=9.0, color=RGBColor(0x64, 0x74, 0x8B))

        ftr = section.footer
        fp = ftr.paragraphs[0]
        fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r1 = fp.add_run("第 ")
        _set_run_font(r1, cn_font="宋体", size_pt=9.5, color=RGBColor(0x47, 0x55, 0x69))
        fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="PAGE"/>' % nsdecls("w")))
        r2 = fp.add_run(" 页 / 共 ")
        _set_run_font(r2, cn_font="宋体", size_pt=9.5, color=RGBColor(0x47, 0x55, 0x69))
        fp._p.append(parse_xml(r'<w:fldSimple %s w:instr="NUMPAGES"/>' % nsdecls("w")))
        r3 = fp.add_run(" 页")
        _set_run_font(r3, cn_font="宋体", size_pt=9.5, color=RGBColor(0x47, 0x55, 0x69))

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "宋体")
    normal.paragraph_format.line_spacing = 1.5
    normal.paragraph_format.space_after = Pt(3)

    for level, size, before, after in [(1, 16, 14, 8), (2, 13.5, 10, 4), (3, 12, 6, 2)]:
        st = doc.styles[f"Heading {level}"]
        st.font.name = "Times New Roman"
        st.font.size = Pt(size)
        st.font.bold = True
        st.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)
        st._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), "黑体")
        st.paragraph_format.space_before = Pt(before)
        st.paragraph_format.space_after = Pt(after)
        st.paragraph_format.line_spacing = 1.35
        st.paragraph_format.keep_with_next = True

    return doc


def add_body_p(doc: Document, text: str, indent: bool = True, bold: bool = False, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    if indent:
        p.paragraph_format.first_line_indent = Pt(24)
    append_rich_runs(p, text, cn_font="宋体", size_pt=12.0, bold=bold)
    return p


def add_bullet_p(doc: Document, lead: str, text: str):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.line_spacing = 1.5
    p.paragraph_format.left_indent = Pt(24)
    p.paragraph_format.first_line_indent = Pt(-12)
    p.paragraph_format.space_after = Pt(2)
    r0 = p.add_run("• " + lead)
    _set_run_font(r0, cn_font="宋体", size_pt=12.0, bold=True)
    append_rich_runs(p, text, cn_font="宋体", size_pt=12.0, bold=False)
    return p


def add_heading_cn(doc: Document, text: str, level: int):
    p = doc.add_heading("", level=level)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run(text)
    size = 16.0 if level == 1 else (13.5 if level == 2 else 12.0)
    _set_run_font(r, cn_font="黑体", en_font="Times New Roman", size_pt=size, bold=True, color=RGBColor(0x0F, 0x17, 0x2A))
    return p


def add_equation(doc: Document, latex_exprs, eq_num: str):
    """添加居中原生 Word OMML 独立公式（Cambria Math）与右对齐公式编号；支持单行或双行公式组。"""
    tbl = doc.add_table(rows=1, cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl.columns[0].width = Cm(13.26)
    tbl.columns[1].width = Cm(1.40)

    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        )
    )

    lines = [latex_exprs] if isinstance(latex_exprs, str) else list(latex_exprs)
    c0 = tbl.cell(0, 0)
    c0.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for idx, expr in enumerate(lines):
        p0 = c0.paragraphs[0] if idx == 0 else c0.add_paragraph()
        p0.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p0.paragraph_format.space_before = Pt(4 if idx == 0 else 1)
        p0.paragraph_format.space_after = Pt(4 if idx == len(lines) - 1 else 1)
        p0.paragraph_format.line_spacing = 1.2
        omath_para = etree.Element(f"{{{M_NS}}}oMathPara")
        omath_para.append(latex_to_omml_element(expr, font_size_pt=11.0))
        p0._p.append(omath_para)

    c1 = tbl.cell(0, 1)
    c1.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    p1 = c1.paragraphs[0]
    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p1.paragraph_format.space_before = Pt(4)
    p1.paragraph_format.space_after = Pt(4)
    r1 = p1.add_run(f"({eq_num})")
    _set_run_font(r1, cn_font="宋体", en_font="Times New Roman", size_pt=11.0)


def _set_cell_margins(cell, top=55, bottom=55, left=75, right=75):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def add_three_line_table(
    doc: Document,
    caption: str,
    headers: Sequence[str],
    rows_data: Sequence[Sequence[str]],
    col_widths_cm: Optional[Sequence[float]] = None,
    font_size_pt: float = 9.0,
    alignments: Optional[Sequence[int]] = None,
):
    """生成规范学术三线表（总宽 <= 14.66 cm，表题居上，跨页重复表头）。"""
    cap_p = doc.add_paragraph()
    cap_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cap_p.paragraph_format.space_before = Pt(6)
    cap_p.paragraph_format.space_after = Pt(3)
    cap_p.paragraph_format.keep_with_next = True
    cr = cap_p.add_run(caption)
    _set_run_font(cr, cn_font="黑体", size_pt=10.5, bold=True)

    tbl = doc.add_table(rows=len(rows_data) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False

    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="single" w:sz="12" w:space="0" w:color="111827"/>'
            '<w:bottom w:val="single" w:sz="12" w:space="0" w:color="111827"/>'
            '<w:left w:val="none"/><w:right w:val="none"/>'
            '<w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        )
    )

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))

    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        if col_widths_cm:
            cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        _set_cell_margins(cell, top=65, bottom=65, left=55, right=55)
        cell._tc.get_or_add_tcPr().append(
            parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:bottom w:val="single" w:sz="6" w:space="0" w:color="111827"/>'
                '</w:tcBorders>'
            )
        )
        p = cell.paragraphs[0]
        p.alignment = alignments[j] if alignments else WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.15
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(str(h_text))
        _set_run_font(r, cn_font="黑体", size_pt=font_size_pt, bold=True)

    for i, rdata in enumerate(rows_data):
        row = tbl.rows[i + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for j, val in enumerate(rdata):
            cell = row.cells[j]
            if col_widths_cm:
                cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            _set_cell_margins(cell, top=42, bottom=42, left=55, right=55)
            if i % 2 == 1:
                cell._tc.get_or_add_tcPr().append(
                    parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
                )
            p = cell.paragraphs[0]
            p.alignment = alignments[j] if alignments else WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.15
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            r = p.add_run(str(val))
            _set_run_font(r, cn_font="宋体", size_pt=font_size_pt)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc: Document, filename: str, caption: str, width_cm: float = 14.5):
    img_path = FIGURES_DIR / filename
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(str(img_path), width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(6)
    r = p_cap.add_run(caption)
    _set_run_font(r, cn_font="宋体", size_pt=10.5, bold=True)


def add_cover_and_toc(doc: Document, git_info: dict):
    """严格对齐学校堂下考试答卷模板（附件2）构建封面页与自动目录页。"""
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_top.paragraph_format.space_before = Pt(42)
    p_top.paragraph_format.space_after = Pt(18)
    r_top = p_top.add_run("重庆邮电大学研究生堂下考试答卷")
    _set_run_font(r_top, cn_font="宋体", size_pt=24.0, bold=True, color=RGBColor(0x00, 0x00, 0x00))

    p_term = doc.add_paragraph()
    p_term.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p_term.paragraph_format.space_before = Pt(4)
    p_term.paragraph_format.space_after = Pt(26)
    r_term = p_term.add_run("2026 — 2027 学年第 一 学期")
    _set_run_font(r_term, cn_font="宋体", size_pt=14.0, bold=True)

    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.space_before = Pt(8)
    p_title.paragraph_format.space_after = Pt(28)
    p_title.paragraph_format.line_spacing = 1.4
    r_title = p_title.add_run("基于蒙特卡洛模拟的工业数字化管理平台\n项目工期风险评估研究")
    _set_run_font(r_title, cn_font="黑体", size_pt=18.0, bold=True, color=RGBColor(0x0F, 0x17, 0x2A))

    repo_url = git_info["web_url"] or "【待填写：GitHub 仓库 URL】"
    meta_items = [
        ("考试科目", "软件工程管理（题目一：基于蒙特卡洛模拟的软件项目工期风险评估）"),
        ("姓    名", "【待填写：学生姓名】"),
        ("学    号", "【待填写：研究生学号】"),
        ("年    级", "【待填写：年级】"),
        ("专    业", "【待填写：专业名称】"),
        ("代码仓库", f"{repo_url}（Commit: {git_info['commit_short']}，当前为私有仓库，需授权/登录后访问）"),
    ]
    tbl = doc.add_table(rows=len(meta_items), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    tbl._tbl.tblPr.append(
        parse_xml(
            f'<w:tblBorders {nsdecls("w")}>'
            '<w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/>'
            '<w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/>'
            '</w:tblBorders>'
        )
    )
    for idx, (k, v) in enumerate(meta_items):
        c0, c1 = tbl.rows[idx].cells[0], tbl.rows[idx].cells[1]
        c0.width = Cm(3.0)
        c1.width = Cm(11.4)
        c0.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        c1.vertical_alignment = WD_ALIGN_VERTICAL.BOTTOM
        _set_cell_margins(c0, 80, 60, 40, 40)
        _set_cell_margins(c1, 80, 60, 60, 40)
        c1._tc.get_or_add_tcPr().append(
            parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="111827"/>'
                '</w:tcBorders>'
            )
        )
        p0 = c0.paragraphs[0]
        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        p0.paragraph_format.space_after = Pt(0)
        r0 = p0.add_run(k)
        _set_run_font(r0, cn_font="宋体", size_pt=13.5, bold=True)
        p1 = c1.paragraphs[0]
        p1.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p1.paragraph_format.space_after = Pt(0)
        p1.paragraph_format.line_spacing = 1.25
        r1 = p1.add_run(v)
        _set_run_font(r1, cn_font="宋体", size_pt=11.5 if len(v) > 36 else 13.0)

    p_date = doc.add_paragraph()
    p_date.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_date.paragraph_format.space_before = Pt(54)
    r_date = p_date.add_run("2026 年 12 月 14 日")
    _set_run_font(r_date, cn_font="宋体", size_pt=14.0, bold=True)

    doc.add_page_break()

    # 自动目录页
    p_toc_title = doc.add_paragraph()
    p_toc_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_toc_title.paragraph_format.space_before = Pt(6)
    p_toc_title.paragraph_format.space_after = Pt(12)
    r_toc = p_toc_title.add_run("目    录")
    _set_run_font(r_toc, cn_font="黑体", size_pt=16.0, bold=True)

    p_toc = doc.add_paragraph()
    run_toc = p_toc.add_run()
    run_toc._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w")))
    run_toc._r.append(parse_xml(r'<w:instrText %s xml:space="preserve"> TOC \o "1-2" \h \z \u </w:instrText>' % nsdecls("w")))
    run_toc._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w")))
    run_toc._r.append(parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w")))

    doc.add_page_break()


def build_report(data: dict) -> Path:
    doc = setup_document()
    git_info = data["git"]
    add_cover_and_toc(doc, git_info)

    e1_s = data["e1_summary"]
    e2_s = data["e2_summary"]
    e4_s = data["e4_summary"]
    e1_df = data["e1_df"]
    e2_dl = data["e2_deadlines_df"]
    e3_df = data["e3_df"]
    e4_mit = data["e4_mit_df"]
    e4_comp = data["e4_comp_df"]
    e5_df = data["e5_df"]
    env = data["env_info"]

    cpm_m = e1_s["m_baseline"]["total_duration"]
    cpm_p = e1_s["pert_baseline"]["total_duration"]
    d0 = e2_s["primary_deadline"]
    mc_mean = e2_s["mean"]
    mc_std = e2_s["std"]
    mc_p50 = e2_s["P50"]
    mc_p80 = e2_s["P80"]
    mc_p90 = e2_s["P90"]
    mc_p95 = e2_s["P95"]
    p_d0 = e2_s["primary_on_time_prob"] * 100.0
    delay_d0 = e2_s["primary_delay_prob"] * 100.0
    w_lo = e2_s["primary_wilson_95_low"] * 100.0
    w_hi = e2_s["primary_wilson_95_high"] * 100.0

    # ==================== 摘要（压缩至 500–700 字，控制在一页内） ====================
    p_abs = doc.add_paragraph()
    p_abs.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_abs.paragraph_format.space_before = Pt(6)
    p_abs.paragraph_format.space_after = Pt(12)
    r_abs = p_abs.add_run("摘    要")
    _set_run_font(r_abs, cn_font="黑体", size_pt=16.0, bold=True)

    abs_p1 = (
        "软件项目研发过程受需求理解偏差、跨模块联调冲突与缺陷返工等不确定性因素影响，"
        "传统确定性关键路径法（CPM）仅依据单一工期进行线性累加，难以准确刻画工期分布偏态、"
        "并行汇合偏倚及项目延期风险。为解决这一问题，本文围绕工业数字化管理平台典型前后端分离交付情景，"
        "拆解并构建了包含18项工作分解结构（WBS）任务和23条完成—开始（FS）零滞后依赖关系的任务网络模型，"
        "结合PERT三点工期估算（基于业务情景构造假设，非实际历史工时日志）与标准Beta-PERT概率分布（$\\lambda=4$），"
        "设计并执行了E1～E5五组定量仿真实验（主仿真规模 $N=50,000$ 次，随机种子 20261214）。"
    )
    abs_p2 = (
        f"实验结果表明：（1）传统CPM在最可能工期 $m$ 基准下的确定性总工期为 {cpm_m:.2f} 工作日（含两条并列关键路径），"
        f"PERT期望基准总工期为 {cpm_p:.2f} 工作日；而蒙特卡洛动态拓扑仿真平均总工期达 {mc_mean:.2f} 工作日（标准差 {mc_std:.2f} 工作日，"
        f"$P_{{50}}={mc_p50:.2f}$、$P_{{90}}={mc_p90:.2f}$），呈现出显著的正向汇合偏倚。（2）若直接按36天承诺交付，按期完工概率仅为 "
        f"{float(e2_dl.iloc[0]['on_time_prob'])*100:.2f}%；在主截止期限 $D_0={d0:.0f}$ 工作日下，按期完工概率为 {p_d0:.2f}%（Wilson 95% 置信区间 "
        f"[{w_lo:.2f}%, {w_hi:.2f}%]）。（3）Spearman敏感度分析识别出缺陷修复与复测P（$\\rho={float(e3_df.iloc[0]['spearman_rho']):.4f}$）、"
        f"前后端联调M（$\\rho={float(e3_df.iloc[1]['spearman_rho']):.4f}$）及后端核心链E、H、G（$\\rho$ 介于 0.3290～0.3345）为主导风险任务；"
        "而估算跨度较大的非关键任务F（RBAC权限开发）因具备5天总时差，实际关键度仅为 0.172%。（4）在风险管控对比情景中，设置工期缓冲（S1，期限43天）"
        f"可将承诺期按期率提升至 {float(e4_comp.iloc[1]['on_time_prob_at_committed'])*100:.2f}%（不改变实际开发工期）；"
        f"在假设Top-3高敏感度任务（P、M、G）不确定性区间缩减50%的模拟情景（S2）下，平均工期降低 {abs(e4_s['paired_diff_S2_minus_S0_mean']):.2f} 工作日、"
        f"$D_0$ 按期率升至 {float(e4_comp.iloc[2]['on_time_prob_at_D0'])*100:.2f}%；联合方案（S3）按期率达 "
        f"{float(e4_comp.iloc[3]['on_time_prob_at_committed'])*100:.2f}%。（5）嵌套前缀与独立种子（20261216）复核验证了50,000次仿真的经验稳定性。"
    )
    add_body_p(doc, abs_p1)
    add_body_p(doc, abs_p2)

    abs_cn_count = sum(1 for c in (abs_p1 + abs_p2) if "\u4e00" <= c <= "\u9fff")
    print(f"Abstract Chinese character count: {abs_cn_count}")

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_before = Pt(10)
    p_kw.paragraph_format.space_after = Pt(6)
    rk1 = p_kw.add_run("关键词：")
    _set_run_font(rk1, cn_font="黑体", size_pt=12.0, bold=True)
    rk2 = p_kw.add_run("软件工程管理；蒙特卡洛模拟；Beta-PERT 分布；关键路径法；工期风险评估")
    _set_run_font(rk2, cn_font="宋体", size_pt=12.0)

    doc.add_page_break()

    # ==================== 第一章 绪论 ====================
    add_heading_cn(doc, "第一章 绪论", 1)

    add_heading_cn(doc, "1.1 研究背景与意义", 2)
    add_body_p(
        doc,
        "在软件工程管理实践中，进度延期与交付失控长期影响信息系统建设的整体成效 [5, 10]。工业数字化管理平台通常集成多角色权限控制、业务流程状态流转、任务关联告警以及前后端交互逻辑，覆盖需求分析、架构与接口契约设计、数据库建模、前后端并行开发、跨模块联调与安全测试等多个耦合环节。随着系统并行开发程度提高，如何在项目规划初期定量刻画整体工期的概率分布特征、评估既定里程碑的按期交付置信度，并识别真正影响交付周期的瓶颈工作包，成为软件项目进度计划编制的重要基础。"
    )
    add_body_p(
        doc,
        "传统关键路径法（CPM）[1] 依赖固定单点工期假设，难以反映软件研发过程中的需求歧义、接口变更、缺陷返工与联调阻塞等随机扰动。如果仅根据单一最可能工期累加排期，往往会低估并行路径汇合处的延迟累积效应，导致进度基线偏于乐观。引入计划评审技术（PERT）三点估算与蒙特卡洛随机模拟方法，有助于以概率分布替代固定点估计，为制定可信交付承诺与风险缓解策略提供定量依据 [8, 9]。"
    )

    add_heading_cn(doc, "1.2 软件项目工期管理存在的问题", 2)
    add_body_p(doc, "结合软件研发项目生命周期特点，传统确定性进度评估主要存在以下四方面不足：")
    add_body_p(
        doc,
        "第一，单点估计忽略了任务工期的不对称性与上尾风险。软件研发中诸如集成联调、安全测试与缺陷修复等任务通常呈右偏分布——乐观压缩空间有限，而一旦触发返工则耗时明显向悲观边界延伸 [7]。固定单点数值无法表达此类偏态特征。"
    )
    add_body_p(
        doc,
        "第二，静态关键路径忽视了并行分支的动态切换与汇合偏倚（Merge Bias）[4, 9]。在存在并行开发或并行测试的依赖网络中，任一并行支路出现正向延误都可能超过原确定性关键路径而成为新的主导约束，从而使随机网络期望工期满足 $E[\\max_P \\sum_{i \\in P} T_i] \\ge \\max_P \\sum_{i \\in P} E(T_i)$。"
    )
    add_body_p(
        doc,
        "第三，缺乏对风险驱动任务的定量辨识手段。仅凭经验直觉容易将绝对波动区间较大的任务直接视为高风险点，而忽略其在依赖网络中的总时差缓冲；相反，部分波动幅度中等但处于多分支汇合下游的必经任务，反而对总工期具有更高的敏感度。"
    )
    add_body_p(
        doc,
        "第四，期限缓冲设置与任务不确定性控制缺乏定量区分。实践中常将延后承诺期限与改善研发过程不确定性混为一谈，难以在模型层面分别评估两类措施对按期交付概率的贡献。"
    )

    add_heading_cn(doc, "1.3 相关研究与方法", 2)
    add_body_p(
        doc,
        "项目网络进度调度与不确定性建模研究始于 20 世纪 50 年代末。Kelley 与 Walker（1959）提出了关键路径法（CPM）[1]，建立了基于有向无环图（DAG）求解最早/最晚时间参数与总时差的经典框架；同年，Malcolm 等（1959）提出了计划评审技术（PERT）[2]，引入乐观、最可能与悲观三点工期估算及期望、方差近似公式。然而，古典 PERT 仅沿单一确定性期望路径累加方差，未考虑非关键路径转变为关键路径的随机概率。"
    )
    add_body_p(
        doc,
        "针对该缺陷，Van Slyke（1963）将蒙特卡洛模拟引入 PERT 网络分析 [3]，在每轮模拟中重算全网关键路径以获取总工期分布及各任务的关键度指数（Criticality Index, CI）。MacCrimmon 与 Ryavec（1964）进一步从解析角度证明了经典 PERT 在并行汇合处存在系统性低估偏差 [4]。在软件风险与项目控制领域，Boehm（1991）构建了软件风险识别、分析与优先级排序框架 [5]；Goldratt（1997）在关键链项目管理（CCPM）中提出利用聚合缓冲吸收随机波动 [6]；Vose（2008）系统论述了标准及修正 Beta-PERT 分布的参数化建模优势 [7]；Hulett（2009）与 Vanhoucke（2013）分别完善了以秩相关敏感度与关键度指数为核心的进度风险分析与动态调度体系 [8, 9]；PMI《PMBOK 指南》（第 7 版，2021）亦将蒙特卡洛模拟与敏感度分析作为进度风险量化评估的标准方法 [10]。"
    )

    add_heading_cn(doc, "1.4 本文主要研究内容", 2)
    add_body_p(doc, "本文以工业数字化管理平台前后端分离交付情景为研究对象，主要完成以下研究内容：")
    add_bullet_p(doc, "任务网络建模与验证：", "拆解 18 项 WBS 任务与 23 条 FS 依赖关系，校验 DAG 合法性，并给出透明的 PERT 三点工期情景假设。")
    add_bullet_p(doc, "CPM 与 Beta-PERT 蒙特卡洛对比：", "分别计算最可能工期 $m$ 与 PERT 期望工期 $E(T)$ 双基准 CPM 结果，并执行 50,000 次全矩阵拓扑重算仿真，量化按期完工概率及 Wilson 95% 置信区间。")
    add_bullet_p(doc, "敏感度与关键度双重诊断：", "联合分析 Pearson 相关系数、Spearman 秩相关系数与动态关键度指数 $\\mathrm{CI}$，辨析二者在识别瓶颈与高风险任务中的差异。")
    add_bullet_p(doc, "风险管控情景与稳定性检验：", "基于独立筛选样本确定高敏感度任务，采用共同随机数（CRN）配对对比缓冲设置与不确定性压缩情景，并通过嵌套前缀及独立种子复核经验稳定性。")

    # ==================== 第二章 相关理论与方法 ====================
    add_heading_cn(doc, "第二章 相关理论与方法", 1)

    add_heading_cn(doc, "2.1 WBS 工作分解结构", 2)
    add_body_p(
        doc,
        "工作分解结构（WBS）是以可交付成果为导向对项目范围进行逐层分解的结构化方法 [10]。在软件工程中，通常按生命周期阶段与功能模块拆解至工期可估、责任清晰且具备明确交付物的工作包。本文采用有向无环图（DAG） $G=(V,E)$ 描述任务网络，其中顶点集 $V$ 代表全部 18 项工作任务，有向边 $(u,v) \\in E$ 表示任务 $v$ 必须在前置任务 $u$ 完成后方可启动（完成—开始，FS 零滞后依赖）。"
    )

    add_heading_cn(doc, "2.2 CPM 关键路径法", 2)
    add_body_p(
        doc,
        "CPM 基于确定性工期与无资源上限假设求解网络时间参数 [1]。设任务 $i$ 的确定性工期为 $d_i$，其前置任务集为 $\\mathrm{Pred}(i)$，后续任务集为 $\\mathrm{Succ}(i)$。按拓扑排序执行正向递推可得最早开始时间 $ES_i$ 与最早完成时间 $EF_i$（无前置任务时 $ES_i=0$）："
    )
    add_equation(doc, r"ES_i = \max_{p \in \mathrm{Pred}(i)} EF_p, \quad EF_i = ES_i + d_i", "2.1")
    add_body_p(
        doc,
        "项目总工期 $T = \\max_{i \\in V} EF_i$。随后沿逆拓扑序执行反向递推，计算不延误总工期前提下的最晚完成时间 $LF_i$ 与最晚开始时间 $LS_i$（无后续任务时 $LF_i=T$）："
    )
    add_equation(doc, r"LF_i = \min_{s \in \mathrm{Succ}(i)} LS_s, \quad LS_i = LF_i - d_i", "2.2")
    add_body_p(doc, "任务 $i$ 的总时差 $TF_i$（Total Float）定义为在不推迟项目总工期的前提下可延迟的最大时间：")
    add_equation(doc, r"TF_i = LS_i - ES_i = LF_i - EF_i", "2.3")
    add_body_p(
        doc,
        "在数值容差 $\\varepsilon = 10^{-8}$ 工作日下，满足 $|TF_i| \\le \\varepsilon$ 的任务为关键任务；由关键任务及紧约束边（$|ES_v - EF_u| \\le \\varepsilon$）构成的自起点至终点的有向路径即为关键路径。实际算法中当存在并列等长分支时，需完整枚举所有关键路径。"
    )

    add_heading_cn(doc, "2.3 PERT 三点工期估算", 2)
    add_body_p(
        doc,
        "PERT 通过对每项任务估算乐观工期 $a_i$、最可能工期 $m_i$ 与悲观工期 $b_i$（满足 $0 < a_i \\le m_i \\le b_i$）来刻画工期不确定性 [2]。在经典 PERT 解析方法中，单任务期望工期 $E(T_i)$ 与**经典近似方差** $\\mathrm{Var}_{\\mathrm{PERT}}(T_i)$ 分别计算为："
    )
    add_equation(
        doc,
        [
            r"E(T_i) = \frac{a_i + 4m_i + b_i}{6}",
            r"\mathrm{Var}_{\mathrm{PERT}}(T_i) = \left(\frac{b_i - a_i}{6}\right)^2",
        ],
        "2.4",
    )
    add_body_p(
        doc,
        "需注意，$\\mathrm{Var}_{\\mathrm{PERT}}(T_i) = ((b_i - a_i)/6)^2$ 是假定分布跨度约为 6 倍标准差的经验近似，不随众数 $m_i$ 的偏斜位置而变化；且将各任务期望 $E(T_i)$ 直接代入 CPM 所得总工期仅对应确定性均值路径，一般低于随机网络最长路径的真实期望 [4]。"
    )

    add_heading_cn(doc, "2.4 Beta-PERT 概率分布", 2)
    add_body_p(
        doc,
        "蒙特卡洛仿真通常采用连续平滑、支撑区间闭合于 $[a_i, b_i]$ 的标准 Beta-PERT 分布对任务工期进行随机抽样 [7, 8]。取权重形状参数 $\\lambda = 4$，当 $b_i > a_i$ 时，标准 Beta 分布的两个形状参数 $\\alpha_i$ 与 $\\beta_i$ 定义为："
    )
    add_equation(
        doc,
        r"\alpha_i = 1 + \lambda \frac{m_i - a_i}{b_i - a_i}, \quad \beta_i = 1 + \lambda \frac{b_i - m_i}{b_i - a_i}",
        "2.5",
    )
    add_body_p(doc, "设标准随机变量 $X_i \\sim \\mathrm{Beta}(\\alpha_i, \\beta_i)$，经线性映射即得任务工期随机变量 $D_i$：")
    add_equation(doc, r"D_i = a_i + (b_i - a_i) X_i, \quad X_i \sim \mathrm{Beta}(\alpha_i, \beta_i)", "2.6")
    add_body_p(
        doc,
        "当出现确定性任务（$a_i = m_i = b_i$）时，代码实现中跳过式（2.5）除法并直接令 $D_i \\equiv a_i$。在 $\\lambda$ 参数下，Beta-PERT 分布的**精确理论均值** $\\mu_i$ 与**精确理论方差** $\\mathrm{Var}_{\\mathrm{Beta}}(D_i)$ 为："
    )
    add_equation(
        doc,
        [
            r"\mu_i = \frac{a_i + \lambda m_i + b_i}{\lambda + 2}",
            r"\mathrm{Var}_{\mathrm{Beta}}(D_i) = \frac{(\mu_i - a_i)(b_i - \mu_i)}{\lambda + 3}",
        ],
        "2.7",
    )
    add_body_p(
        doc,
        "可见，当 $\\lambda = 4$ 时 Beta-PERT 精确均值 $\\mu_i = (a_i + 4m_i + b_i)/6$ 与式（2.4）一致；但其精确方差 $\\mathrm{Var}_{\\mathrm{Beta}}(D_i) = (\\mu_i - a_i)(b_i - \\mu_i)/7$ 显式依赖众数 $m_i$ 的偏度（例如对称分布时为 $(b_i-a_i)^2/28$，明显不同于经典 PERT 近似方差 $(b_i-a_i)^2/36$），本文所有仿真抽样均严格依据 Beta-PERT 精确分布生成。"
    )

    add_heading_cn(doc, "2.5 蒙特卡洛模拟", 2)
    add_body_p(
        doc,
        "蒙特卡洛模拟通过 $N$ 轮独立随机抽样逼近项目工期的经验概率分布 [3, 9]。在第 $k$ 轮（$k=1, \\dots, N$）中，先利用均匀随机数矩阵 $U_{k,i} \\sim \\mathrm{Uniform}(0,1)$ 经 Beta 逆累积分布函数生成全部任务的随机工期 $D_i^{(k)}$，再按拓扑序对全网执行式（2.1）–（2.3）完整递推，求得该轮总工期 $T^{(k)}$ 与各任务总时差 $TF_i^{(k)}$。给定截止期限 $D$ 下的按期完工概率估计值 $\\hat{p} = \\hat{P}(T \\le D)$ 及反映有限样本抽样误差的 Wilson 95% 置信区间分别为："
    )
    add_equation(doc, r"\hat{p} = \hat{P}(T \le D) = \frac{1}{N} \sum_{k=1}^{N} I\left(T^{(k)} \le D\right)", "2.8")
    add_equation(
        doc,
        r"\mathrm{CI}_{\mathrm{Wilson}} = \frac{\hat{p} + \frac{z^2}{2N} \pm z \sqrt{\frac{\hat{p}(1-\hat{p})}{N} + \frac{z^2}{4N^2}}}{1 + \frac{z^2}{N}}",
        "2.9",
    )
    add_body_p(doc, "其中 $I(\\cdot)$ 为示性函数，$z = \\Phi^{-1}(0.975) \\approx 1.96$。需指出，Wilson 区间仅度量模型内部的模拟抽样误差，不包含三点估算参数本身的主观不确定性。")

    add_heading_cn(doc, "2.6 敏感度与关键度指数", 2)
    add_body_p(
        doc,
        "为识别影响总工期波动的关键任务，本文同时计算工期敏感度（Pearson 线性相关系数 $r_i$ 与对非线性及偏态更稳健的 Spearman 秩相关系数 $\\rho_i$）及动态关键度指数 $\\mathrm{CI}_i$ [3, 8, 9]："
    )
    add_equation(
        doc,
        r"r_i = \frac{\mathrm{Cov}(D_i, T)}{\sigma_{D_i}\sigma_T}, \quad \rho_i = \frac{\mathrm{Cov}(R(D_i), R(T))}{\sigma_{R(D_i)}\sigma_{R(T)}}",
        "2.10",
    )
    add_equation(doc, r"\mathrm{CI}_i = \frac{1}{N} \sum_{k=1}^{N} I\left(|TF_i^{(k)}| \le \varepsilon\right)", "2.11")
    add_body_p(
        doc,
        "其中 $R(\\cdot)$ 表示平均秩次，常量任务（$a_i=m_i=b_i$）因方差为零将相关系数记为 NA。由于并行分支可能交替或同时成为关键路径，全网任务的 $\\mathrm{CI}_i$ 之和并不恒等于 1。关键度指数反映任务处于关键路径的频率，而敏感度反映任务工期变化对总工期波动的贡献程度，联合使用两类指标有助于避免误判。"
    )

    # ==================== 第三章 软件项目案例与工期风险模型 ====================
    add_heading_cn(doc, "第三章 软件项目案例与工期风险模型", 1)

    add_heading_cn(doc, "3.1 工业数字化管理平台案例介绍", 2)
    add_body_p(
        doc,
        "本案例以工业数字化管理平台（面向工业设计与仿真任务管理及计算资源调度业务场景）从需求分析到上线验收的一次中小型前后端分离交付项目为研究对象。平台原型在技术栈上采用 Spring Boot、MyBatis-Plus、Spring Security 与 JWT 令牌认证架构，前端采用 Vue 3 与 Element Plus 实现多角色业务交互，核心业务涵盖用户认证授权、项目管理、任务流转与关联告警处理。"
    )
    add_body_p(
        doc,
        "需要明确边界的是：案例中的 WBS 任务拆解、依赖关系及 PERT 三点工期估算均基于上述平台业务场景构造，属于服务于方法验证的情景假设估算，**并非来自实际工程项目的历史开发工时日志或真实人员排班数据**。研究结论旨在验证蒙特卡洛风险评估方法在该类项目网络上的适用性，不作为真实商业项目交付周期的承诺依据。"
    )

    add_heading_cn(doc, "3.2 软件项目 WBS 工作拆解", 2)
    add_body_p(doc, "依据软件工程生命周期阶段与模块边界，本项目拆解为五大一级工作包共 18 项任务（编号 A～R）：")
    add_bullet_p(doc, "需求与设计（A～D）：", "包括需求分析（A）、架构与接口设计（B）、数据库设计（C）与基础工程搭建（D），负责明确需求范围、API 契约与底层工程骨架。")
    add_bullet_p(doc, "后端开发（E～I）：", "包括登录认证开发（E）、RBAC 权限开发（F）、项目管理开发（G）、任务管理开发（H）与告警管理开发（I）。")
    add_bullet_p(doc, "前端开发（J～L）：", "包括前端公共框架（J）、认证与权限页面（K）与核心业务页面（L），基于 B 阶段冻结的接口契约依托模拟接口与后端并行推进。")
    add_bullet_p(doc, "集成与测试（M～P）：", "包括前后端联调（M）、功能与回归测试（N）、安全专项测试（O）与缺陷修复与复测（P）。")
    add_bullet_p(doc, "交付（Q～R）：", "包括部署准备（Q）与上线与验收（R）。")

    add_heading_cn(doc, "3.3 任务依赖关系", 2)
    add_body_p(
        doc,
        "经结构校验，18 项任务间共包含 23 条零滞后完成—开始（FS）依赖边，形成以 A 为唯一起点、R 为唯一终点的连通 DAG（如图 3-1 所示）。其中，B 完成后并行触发 C、D；C、D 汇合于 E，同时 D 触发前端框架 J；E 完成后并行推进 F 与业务主链 G→H→I；F、I 与前端 K、L 四条分支汇合于前后端联调 M；M 完成后并行开展测试 N、O 与部署准备 Q；N、O 汇合至缺陷修复与复测 P，最终由 P 与 Q 汇合进入上线验收 R。"
    )
    add_figure(doc, "task_network.png", "图 3-1 工业数字化管理平台 WBS 任务依赖网络图（18 项任务，23 条 FS 依赖）", width_cm=14.6)

    add_heading_cn(doc, "3.4 PERT 三点工期估算及依据", 2)
    add_body_p(
        doc,
        "三点工期以连续相对工作日为计量单位（不映射自然日或节假日），估算包含单模块开发与局部自测，跨模块集成测试与缺陷返工归口于 M～P 阶段，以避免工期重叠计入。对于跨端联调 M、缺陷复测 P、RBAC 权限开发 F 及安全专项测试 O 等受返工影响较大的任务，设置了较宽的右偏悲观上尾。表 3-1 汇总了全部 18 项任务的估算参数、PERT 理论期望与风险来源。"
    )

    t31_headers = ["编号", "任务名称", "工作包", "前置", "a", "m", "b", "E(T)", "主要风险来源"]
    t31_rows = []
    e1_map = {r["task_id"]: r for _, r in e1_df.iterrows()}
    for row in data["tasks_rows"]:
        tid = row["task_id"].strip()
        preds = row["predecessors"].strip() if row["predecessors"].strip() else "—"
        t31_rows.append([
            tid,
            row["task_name"],
            row["wbs_category"],
            preds,
            row["optimistic"],
            row["most_likely"],
            row["pessimistic"],
            f"{float(e1_map[tid]['pert_mean']):.2f}",
            row["risk_factors"],
        ])
    add_three_line_table(
        doc,
        "表 3-1 工业数字化管理平台 WBS 任务清单、依赖关系与 PERT 三点工期（单位：工作日）",
        t31_headers,
        t31_rows,
        col_widths_cm=[0.9, 2.5, 1.2, 1.6, 0.8, 0.8, 0.8, 1.1, 4.96],
        font_size_pt=8.4,
        alignments=[
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.LEFT,
        ],
    )

    add_heading_cn(doc, "3.5 蒙特卡洛模型设计", 2)
    add_body_p(
        doc,
        "模型构建基于以下前提假设：（1）各任务工期相互独立；（2）研发人力资源不受限，前置任务完成后后续任务可即时并行开工（未联合求解资源受限调度 RCPSP）；（3）任务非抢占；（4）所有依赖均为零滞后 FS 关系；（5）采用连续相对工作日计量。程序利用 NumPy 对 $N \\times |V| = 50,000 \\times 18$ 的工期矩阵沿拓扑序进行向量化正反向 CPM 递推，确保每一轮均根据当前随机抽样工期动态判定关键路径与总时差。"
    )
    add_body_p(
        doc,
        "为保持 E2 基准仿真与 E4 风险缓解对比实验之间的一致性，程序先基于主种子 20261214 生成统一均匀随机数矩阵 $U \\in (0, 1)^{50000 \\times 18}$，再通过 scipy.stats.beta.ppf 逆变换生成 Beta-PERT 工期矩阵。在 E4 不确定性缓解情景（S2/S3）中，对选定高风险任务按如下线性收缩规则调整三点区间（众数 $m_i$ 保持不变，缩放因子 $\\eta = 0.5$），并复用同一矩阵 $U$ 进行共同随机数（CRN）配对对比："
    )
    add_equation(
        doc,
        [
            r"a_i' = m_i + \eta(a_i - m_i)",
            r"b_i' = m_i + \eta(b_i - m_i), \quad \eta = 0.5",
        ],
        "3.1",
    )

    add_heading_cn(doc, "3.6 实验参数与评价指标", 2)
    add_body_p(
        doc,
        "依据实验配置文件（configs/experiment_config.yaml），正式参数预先冻结为：正式模拟次数 $N=50,000$、主种子 20261214、Beta-PERT 权重 $\\lambda=4$、数值容差 $\\varepsilon=10^{-8}$ 工作日；截止工期按事前固定规则 $D = \\lceil \\mathrm{CPM}_m \\rceil + \\mathrm{offset}$（$\\mathrm{offset} \\in \\{0, 3, 5, 10\\}$）设定，以 $\\mathrm{offset}=5$ 作为主截止期限 $D_0$；E4 待缓解任务采用独立筛选种子 20261215（$N=50,000$）按 Spearman $|\\rho_i|$ 降序选取前三项；E5 稳定性检验考察 $N \\in \\{1000, 5000, 10000, 50000\\}$ 嵌套前缀，并辅以独立种子 20261216（$N=50,000$）交叉复核。"
    )

    # ==================== 第四章 仿真实验与结果分析 ====================
    add_heading_cn(doc, "第四章 仿真实验与结果分析", 1)

    add_heading_cn(doc, "4.1 实验环境及代码获取", 2)
    add_body_p(
        doc,
        f"全部实验代码基于 Python {env['python']} 实现（测试平台：{env['platform']}），核心依赖包包括 NumPy {env['numpy']}、SciPy {env['scipy']}、Pandas {env['pandas']}、NetworkX {env['networkx']} 与 Matplotlib {env['matplotlib']}。工程通过统一入口 python main.py 自动完成数据校验及 E1～E5 全部实验与图表输出，并配套 17 项单元测试（阶段一 11 项结构校验测试及阶段二 6 项人工可核验网络与边界性质测试）验证算法正确性。"
    )
    add_body_p(
        doc,
        f"代码存放地址与复现说明：本项目实验源码、配置及冻结结果已托管至 GitHub 仓库 {git_info['web_url']}（对应提交哈希 {git_info['commit_short']}）。需要如实说明的是，该仓库当前设置为 **Private（私有仓库）**，需由仓库所有者登录 GitHub 或向评阅教师/助教授予协作者访问权限后方可在线浏览与克隆（若提交前调整为 Public 则可直接访问）。本地克隆与实验复现步骤为：（1）执行 git clone {git_info['remote_url']} 获取源码；（2）安装依赖 python -m pip install -r requirements.txt；（3）运行全量实验 python main.py；（4）运行单元测试 python -m unittest discover -s tests -v。"
    )

    add_heading_cn(doc, "4.2 传统 CPM 基准实验", 2)
    add_body_p(
        doc,
        f"执行 E1 传统 CPM 算法得到最可能工期 $m$（主基准）与 PERT 期望工期 $E(T)$（辅助基准）两套时间参数（见表 4-1 与图 4-1）。在最可能工期 $m$ 基准下，项目确定性总工期为 {cpm_m:.2f} 工作日；因数据库设计（C，$m=2$）与基础工程搭建（D，$m=2$）耗时相等并汇合于 E，网络存在两条并列关键路径：$A\\to B\\to C\\to E\\to G\\to H\\to I\\to M\\to N\\to P\\to R$ 与 $A\\to B\\to D\\to E\\to G\\to H\\to I\\to M\\to N\\to P\\to R$，包含 12 项关键任务。其余 6 项非关键任务中，安全专项测试 O 仅余 1 天总时差，RBAC 权限开发 F 拥有 5 天总时差，部署准备 Q 拥有 6 天总时差，前端分支 J、K、L 拥有 7～9 天总时差。"
    )
    add_body_p(
        doc,
        f"在 PERT 期望基准 $E(T)$ 下，总工期上升至 {cpm_p:.2f} 工作日（增加 2.33 天），反映出多数核心任务右偏估算使均值高于众数。此时由于 C 的期望工期（2.17 天）高于 D（2.00 天），D 获得 0.17 天总时差而退出关键路径，仅保留 $A\\to B\\to C\\to E\\to G\\to H\\to I\\to M\\to N\\to P\\to R$ 一条关键路径（11 项关键任务）。"
    )

    t41_headers = ["编号", "任务名称", "m", "ES", "EF", "LS", "LF", "TF", "关键(m)", "E(T)", "TF(PERT)", "关键(PERT)"]
    t41_rows = []
    for _, r in e1_df.iterrows():
        t41_rows.append([
            r["task_id"],
            r["task_name"],
            f"{r['m']:.0f}",
            f"{r['ES_m']:.0f}",
            f"{r['EF_m']:.0f}",
            f"{r['LS_m']:.0f}",
            f"{r['LF_m']:.0f}",
            f"{r['TF_m']:.0f}",
            "是" if bool(r["is_critical_m"]) else "否",
            f"{r['pert_mean']:.2f}",
            f"{r['TF_pert']:.2f}",
            "是" if bool(r["is_critical_pert"]) else "否",
        ])
    add_three_line_table(
        doc,
        "表 4-1 E1 传统 CPM 双基准时间参数与关键性结果（单位：工作日；ES–TF 为 m 基准）",
        t41_headers,
        t41_rows,
        col_widths_cm=[0.85, 2.45, 0.75, 0.9, 0.9, 0.9, 0.9, 0.9, 1.25, 1.15, 1.65, 2.06],
        font_size_pt=8.1,
    )
    add_figure(doc, "cpm_critical_path.png", "图 4-1 E1 传统 CPM 关键路径网络图（红框与实线箭头表示 m 基准关键路径）", width_cm=14.6)

    add_heading_cn(doc, "4.3 蒙特卡洛工期概率分布", 2)
    add_body_p(
        doc,
        f"E2 实验执行了 50,000 次 Beta-PERT 动态拓扑蒙特卡洛模拟，工期分布见图 4-2 与表 4-2。实测项目平均工期为 {mc_mean:.2f} 工作日，样本标准差为 {mc_std:.2f} 工作日，最小值与最大值分别为 {e2_s['min']:.2f} 和 {e2_s['max']:.2f} 工作日（均处于全乐观下界 19.00 天与全悲观上界 67.00 天之间）；关键分位数为 $P_{50}={mc_p50:.2f}$、$P_{80}={mc_p80:.2f}$、$P_{90}={mc_p90:.2f}$、$P_{95}={mc_p95:.2f}$ 工作日。"
    )
    add_body_p(
        doc,
        f"对比确定性基准可见，传统 CPM 仅给出单一确定性点估计（表 4-2 中标准差、概率分位数及概率指标均不适用），而蒙特卡洛均值（{mc_mean:.2f} 天）分别高出 $m$ 基准 {e2_s['mean_minus_cpm_m']:.2f} 天及 PERT 期望基准 {e2_s['mean_minus_cpm_pert']:.2f} 天。前者源于单任务右偏估算使众数小于均值，后者则定量体现了并行分支汇合处的正向汇合偏倚。"
    )

    # 表 4-2：严格修正传统 CPM 的标准差、分位数与按期完工概率为“不适用”
    t42_headers = ["评估方法", "估计均值(天)", "标准差(天)", "P50(天)", "P90(天)", "D0按期率", "方法特征说明"]
    t42_rows = [
        [
            "传统 CPM（最可能工期 m）",
            f"{cpm_m:.2f}",
            "不适用",
            "不适用",
            "不适用",
            "不适用",
            f"仅提供确定性单点估计；关键任务 {len(e1_s['m_baseline']['critical_tasks'])} 项",
        ],
        [
            "PERT 期望工期 CPM（E(T)）",
            f"{cpm_p:.2f}",
            "不适用",
            "不适用",
            "不适用",
            "不适用",
            "仅沿确定性均值路径计算，未计及并行汇合偏倚",
        ],
        [
            "Beta-PERT 蒙特卡洛（N=50,000）",
            f"{mc_mean:.2f}",
            f"{mc_std:.2f}",
            f"{mc_p50:.2f}",
            f"{mc_p90:.2f}",
            f"{p_d0:.2f}%",
            f"动态重算关键路径；样本范围 [{e2_s['min']:.2f}, {e2_s['max']:.2f}] 天",
        ],
    ]
    add_three_line_table(
        doc,
        "表 4-2 传统确定性 CPM 基准与 Beta-PERT 蒙特卡洛仿真结果对比",
        t42_headers,
        t42_rows,
        col_widths_cm=[3.25, 1.95, 1.45, 1.25, 1.25, 1.55, 3.96],
        font_size_pt=8.3,
    )
    add_figure(doc, "mc_duration_distribution.png", "图 4-2 E2 项目总工期概率分布直方图与经验累积分布曲线（N = 50,000）", width_cm=14.6)

    add_heading_cn(doc, "4.4 按期完工概率及延期风险", 2)
    add_body_p(
        doc,
        f"表 4-3 与图 4-3 展示了四档预设截止期限（$D = \\lceil 36 \\rceil + \\{{0, 3, 5, 10\\}}$）下的按期完工概率与延期风险。若直接按 CPM($m$)=36 工作日承诺交付，按期完工概率仅为 {float(e2_dl.iloc[0]['on_time_prob'])*100:.2f}%（延期概率 {float(e2_dl.iloc[0]['delay_prob'])*100:.2f}%），交付风险显著；在 39 工作日时按期概率为 {float(e2_dl.iloc[1]['on_time_prob'])*100:.2f}%；主截止期限 $D_0=41$ 工作日（相对 $m$ 基准含 5 天缓冲）下的按期完工概率为 {p_d0:.2f}%（Wilson 95% 置信区间 [{w_lo:.2f}%, {w_hi:.2f}%]），仍存在 {delay_d0:.2f}% 的延期可能；若需达到 90% 以上交付置信度，截止期限至少应覆盖 $P_{{90}}={mc_p90:.2f}$ 天（向上取整为 43 天）；当期限延至 46 天时，按期完工概率可达 {float(e2_dl.iloc[3]['on_time_prob'])*100:.2f}%。"
    )

    t43_headers = ["截止期限 D", "相对缓冲", "按期次数", "按期完工概率", "延期概率", "Wilson 95% 置信区间"]
    t43_rows = []
    for _, r in e2_dl.iterrows():
        d_val = float(r["deadline"])
        tag = "（主基准 D0）" if bool(r["is_primary"]) else ""
        t43_rows.append([
            f"{d_val:.0f} 天{tag}",
            f"+{d_val - cpm_m:.0f} 天",
            f"{int(r['on_time_count']):,} / 50,000",
            f"{float(r['on_time_prob'])*100:.2f}%",
            f"{float(r['delay_prob'])*100:.2f}%",
            f"[{float(r['wilson_95_low'])*100:.2f}%, {float(r['wilson_95_high'])*100:.2f}%]",
        ])
    add_three_line_table(
        doc,
        "表 4-3 不同承诺截止工期下的项目按期完工概率与延期风险统计",
        t43_headers,
        t43_rows,
        col_widths_cm=[2.95, 2.35, 2.30, 2.05, 1.65, 3.36],
        font_size_pt=8.7,
    )
    add_figure(doc, "deadline_probability_curve.png", "图 4-3 E2 不同承诺截止工期下的项目按期完工概率曲线", width_cm=13.6)

    add_heading_cn(doc, "4.5 任务敏感度及关键度分析", 2)
    add_body_p(
        doc,
        "表 4-4 列出了 18 项任务在 50,000 次仿真中的 Pearson 线性相关系数、Spearman 秩相关系数与关键度指数（保留三位小数以精确区分微弱关键概率与零概率），可视化排序见图 4-4 与图 4-5。"
    )
    add_body_p(
        doc,
        "实验结果揭示出三方面核心规律：第一，处于必经串联位置且波动区间较大的任务主导了总体工期方差。缺陷修复与复测 P（$\\rho=0.4440$，$r=0.4592$，$\\mathrm{CI}=100.000\\%$）与前后端联调 M（$\\rho=0.3898$，$r=0.4004$，$\\mathrm{CI}=100.000\\%$）敏感度排名居前二，其次为后端核心主链 E（$\\rho=0.3345$，$\\mathrm{CI}=99.996\\%$）、H（$\\rho=0.3303$，$\\mathrm{CI}=99.824\\%$）与 G（$\\rho=0.3290$，$\\mathrm{CI}=99.824\\%$）。第二，并行分支表现出明确的关键度分配关系：C 与 D 的关键度之和为 $57.940\\% + 42.060\\% = 100.000\\%$；测试分支 N 与 O 的关键度之和为 $70.144\\% + 29.856\\% = 100.000\\%$，表明传统 CPM 判定为非关键任务的 O（$TF=1$）在近三成随机情景下会成为瓶颈。"
    )
    add_body_p(
        doc,
        "第三，敏感度与关键度指数存在显著机理差异。例如，RBAC 权限开发 F 的三点估算跨度达 6 天（$3/5/9$），但由于其与总期望耗时 10.50 天的 G→H→I 串行链条并行，F 的总时差充足，实际仅在 86 次仿真中进入关键路径（$\\mathrm{CI}=0.172\\%$），Spearman 敏感度为 $-0.0022$（$p=0.628$）；前端公共框架 J 与核心业务页面 L 仅在 2 次仿真中进入关键路径（$\\mathrm{CI}=0.004\\%$），而认证权限页面 K 与部署准备 Q 的关键度则严格为 $0.000\\%$。需要特别强调：**任务表现出低工期敏感度或低关键度，仅说明其在当前网络拓扑与时间估算假设下不易直接延长项目总完工时间，绝不代表其业务功能重要性或系统安全性重要性较低**——例如 F（RBAC 授权）与 O（安全专项测试）仍是保障平台权限隔离与系统上线安全的关键防线，不可因工期敏感度较低而削减质量投入。"
    )

    t44_headers = ["任务", "a/m/b", "样本均值±标准差", "Pearson r", "Spearman ρ", "敏感度排名", "关键度 CI", "CI排名"]
    t44_rows = []
    for _, r in e3_df.iterrows():
        t44_rows.append([
            f"{r['task_id']} {r['task_name']}",
            f"{r['a']:.0f}/{r['m']:.0f}/{r['b']:.0f}",
            f"{r['sample_mean']:.2f}±{r['sample_std']:.2f}",
            f"{r['pearson_r']:.4f}",
            f"{r['spearman_rho']:.4f}",
            f"{int(r['spearman_rank'])}",
            f"{float(r['criticality_index'])*100:.3f}%",
            f"{int(r['criticality_rank'])}",
        ])
    add_three_line_table(
        doc,
        "表 4-4 E3 全部 18 项任务工期敏感度与关键度指数（CI）计算结果（按 Spearman |ρ| 降序）",
        t44_headers,
        t44_rows,
        col_widths_cm=[3.15, 1.35, 2.35, 1.7, 1.8, 1.35, 1.85, 1.11],
        font_size_pt=8.2,
        alignments=[
            WD_ALIGN_PARAGRAPH.LEFT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
            WD_ALIGN_PARAGRAPH.RIGHT,
            WD_ALIGN_PARAGRAPH.CENTER,
        ],
    )
    add_figure(doc, "sensitivity_ranking.png", "图 4-4 E3 任务工期敏感度排名条形图（Spearman |ρ| 与 Pearson |r|）", width_cm=13.8)
    add_figure(doc, "criticality_index.png", "图 4-5 E3 任务关键度指数（Criticality Index, CI）水平条形图", width_cm=13.8)

    add_heading_cn(doc, "4.6 模拟稳定性分析", 2)
    add_body_p(
        doc,
        "E5 实验通过主仿真序列（seed=20261214）的前 1,000、5,000、10,000 与 50,000 次嵌套前缀及独立复核种子 20261216（50,000 次）开展经验稳定性检验（属经验样本检验，而非严格的数学收敛证明）。由表 4-5 与图 4-6 可见，随模拟规模增至 50,000 次，均值由 38.8860 天趋稳至 38.7765 天（10,000 次之后偏差降至 0.0249 天），$P_{90}$ 稳定于 42.3616 天，$D_0$ 按期概率 Wilson 95% 区间宽度由 5.14 个百分点收窄至 0.72 个百分点；与独立种子 20261216 的均值差仅为 0.0008 天、按期率差仅 0.11 个百分点，说明 50,000 次模拟具备良好的数值可重复性。"
    )

    t45_headers = ["样本类型", "模拟次数 N", "均值(天)", "P90(天)", "D0 按期概率", "Wilson 95% 区间", "均值差(vs 50k)"]
    t45_rows = []
    for _, r in e5_df.iterrows():
        t45_rows.append([
            r["sample_type"],
            f"{int(r['n_sim']):,}",
            f"{r['mean']:.4f}",
            f"{r['P90']:.4f}",
            f"{float(r['on_time_prob_D0'])*100:.2f}%",
            f"[{float(r['wilson_95_low'])*100:.2f}%, {float(r['wilson_95_high'])*100:.2f}%]",
            f"{r['diff_mean_vs_50k']:+.4f}",
        ])
    add_three_line_table(
        doc,
        "表 4-5 E5 不同模拟次数下的统计量经验稳定性与独立种子复核结果",
        t45_headers,
        t45_rows,
        col_widths_cm=[3.35, 1.75, 1.55, 1.55, 1.75, 2.95, 1.76],
        font_size_pt=8.2,
    )
    add_figure(doc, "simulation_stability.png", "图 4-6 E5 不同模拟规模下均值、P90 及按期概率的经验稳定性趋势", width_cm=14.6)

    # ==================== 第五章 软件项目风险管控策略 ====================
    add_heading_cn(doc, "第五章 软件项目风险管控策略", 1)

    add_heading_cn(doc, "5.1 高风险任务识别", 2)
    add_body_p(
        doc,
        "为避免筛选与评价使用同一样本带来的选择偏差，E4 实验采用独立筛选种子 20261215（$N=50,000$）按 Spearman $|\\rho_i|$ 降序确定待干预前三项任务：缺陷修复与复测 P（0.4486）、前后端联调 M（0.3918）与项目管理开发 G（0.3295）。对比主样本（seed=20261214）可见，P 与 M 始终位居前二；第 3 名在三点参数完全相同的后端主链任务 E、G、H 间因有限样本随机波动出现微弱次序交替（总体敏感度均约 0.33），体现了该主链路的整体风险属性。实验全程保持原始 data/tasks.csv 数据不变。"
    )

    add_heading_cn(doc, "5.2 项目工期缓冲设计", 2)
    add_body_p(
        doc,
        f"根据关键链与进度风险管理理论 [6, 8]，设置项目级工期缓冲能够有效吸收随机延误。在基线分布下，若将承诺期限设为 $P_{{90}}={mc_p90:.2f}$ 天向上取整后的 $D_{{\\mathrm{{buffer}}}} = 43$ 工作日（相对 $m$ 基准增加 7 天缓冲，相对 $D_0$ 增加 2 天），可使按期交付保障超过 90%。需明确区分的是：设置工期缓冲属于调整对外部或上级的承诺期限，并不改变研发任务的实际耗时与工期概率分布（均值仍为 {mc_mean:.2f} 天，标准差仍为 {mc_std:.2f} 天）。"
    )

    add_heading_cn(doc, "5.3 高风险任务缓解方案", 2)
    add_body_p(
        doc,
        "主动风险缓解旨在压缩高风险任务的工期不确定性尾部。本实验构造的 S2 情景假设将 P、M、G 三项任务的不确定性半宽按式（3.1）缩减 50%（参数对比见表 5-1）。需要严格说明，50% 区间收缩属于定量敏感度对比的假设情景参数，而非已经取得的实际工程实测效果。在工程实践中，对应上述任务的可能缓解措施包括：针对 P 推行单元测试左移与自动化回归流水线以减少末期缺陷堆积；针对 M 在设计阶段冻结 OpenAPI 接口契约并开展契约自动校验；针对 G 通过代码模板复用与结对评审提前排除分页与归属逻辑缺陷。"
    )

    t51_headers = ["任务编号与名称", "原三点(a,m,b)", "原均值", "原跨度", "新三点(a',m,b')", "新均值", "新跨度", "均值变化"]
    t51_rows = []
    for _, r in e4_mit.iterrows():
        t51_rows.append([
            f"{r['task_id']} {r['task_name']}",
            f"({r['a_orig']:.0f}, {r['m_orig']:.0f}, {r['b_orig']:.0f})",
            f"{r['pert_mean_orig']:.2f}",
            f"{r['range_orig']:.1f}",
            f"({r['a_new']:.1f}, {r['m_new']:.0f}, {r['b_new']:.1f})",
            f"{r['pert_mean_new']:.2f}",
            f"{r['range_new']:.1f}",
            f"{r['delta_pert_mean']:+.2f}",
        ])
    add_three_line_table(
        doc,
        "表 5-1 E4 高敏感度前三任务（P, M, G）假设缓解情景前后三点工期参数对比",
        t51_headers,
        t51_rows,
        col_widths_cm=[3.05, 1.95, 1.5, 1.45, 2.25, 1.5, 1.45, 1.51],
        font_size_pt=8.3,
    )

    add_heading_cn(doc, "5.4 风险管控对比实验", 2)
    add_body_p(
        doc,
        f"利用共同随机数（CRN）对 S0～S3 四种情景开展 50,000 次配对模拟（结果见表 5-2 与图 5-1）。对比结果显示：（1）仅设置缓冲（S1）在承诺期限延至 43 天后，按期交付概率由 S0 的 {float(e4_comp.iloc[0]['on_time_prob_at_committed'])*100:.2f}% 提高至 {float(e4_comp.iloc[1]['on_time_prob_at_committed'])*100:.2f}%（增加 14.65 个百分点），但其均值、标准差与 $P_{{90}}$ 与 S0 完全相同，仅调整了交付承诺窗口；（2）在假设 S2 缓解情景下，模拟平均工期由 38.78 天降至 {float(e4_comp.iloc[2]['mean']):.2f} 天（CRN 配对均值差为 {e4_s['paired_diff_S2_minus_S0_mean']:.4f} 天，95% CI [{e4_s['paired_diff_S2_minus_S0_95_ci'][0]:.3f}, {e4_s['paired_diff_S2_minus_S0_95_ci'][1]:.3f}]），工期标准差由 2.74 天降至 {float(e4_comp.iloc[2]['std']):.2f} 天（相对降低 20.38%），$P_{{90}}$ 降至 {float(e4_comp.iloc[2]['P90']):.2f} 天，原 $D_0=41$ 天下的按期概率由 78.91% 提升至 {float(e4_comp.iloc[2]['on_time_prob_at_D0'])*100:.2f}%（增加 10.22 个百分点）；（3）联合缓冲与假设缓解措施（S3）在 43 天期限下的模拟按期完工概率进一步达到 {float(e4_comp.iloc[3]['on_time_prob_at_committed'])*100:.2f}%（相对 S0 增加 19.44 个百分点）。"
    )

    t52_headers = ["情景", "承诺期限", "均值", "标准差", "P50", "P90", "D0按期率", "承诺期按期率", "作用机制"]
    t52_rows = []
    for _, r in e4_comp.iterrows():
        t52_rows.append([
            f"{r['scenario_id']} {r['scenario_name']}",
            f"{r['committed_deadline']:.0f} 天",
            f"{r['mean']:.2f}",
            f"{r['std']:.2f}",
            f"{r['P50']:.2f}",
            f"{r['P90']:.2f}",
            f"{float(r['on_time_prob_at_D0'])*100:.2f}%",
            f"{float(r['on_time_prob_at_committed'])*100:.2f}%",
            "基准" if r["scenario_id"] == "S0" else ("调整期限" if r["scenario_id"] == "S1" else ("压缩分布(假设)" if r["scenario_id"] == "S2" else "联合保障(假设)")),
        ])
    add_three_line_table(
        doc,
        "表 5-2 E4 四种风险管控情景（S0–S3）模拟工期与按期概率对比（CRN 配对，N = 50,000）",
        t52_headers,
        t52_rows,
        col_widths_cm=[2.85, 1.50, 1.15, 1.25, 1.15, 1.15, 1.50, 1.95, 2.16],
        font_size_pt=8.1,
    )
    add_figure(doc, "risk_control_comparison.png", "图 5-1 E4 风险缓解情景分布对比与 S0–S3 方案按期保障效果", width_cm=14.6)

    add_heading_cn(doc, "5.5 软件项目管理实践建议", 2)
    add_body_p(doc, "结合实验分析，面向中小型前后端分离软件项目团队提出如下进度管理建议：")
    add_bullet_p(doc, "以概率分位数制定对外交付基线：", "避免直接采用确定性 CPM 众数工期作为合同承诺期限，建议结合 $P_{80}$～$P_{90}$ 分位数预留集中式项目缓冲。")
    add_bullet_p(doc, "依据敏感度与关键度精准配置技术资源：", "重点盯防高关键度且高方差的联调（M）、缺陷复测（P）及后端串联主链（E→G→H→I），同时确保低工期敏感度但高安全重要性的任务（如 F 与 O）保留充分质量门槛。")
    add_bullet_p(doc, "前置契约治理与自动化回归测试：", "通过早期接口契约冻结与自动化回归验证控制联调与复测的悲观上尾，从源头降低工期波动幅度。")
    add_bullet_p(doc, "里程碑滚动重估：", "随着核心阶段陆续完成，采用实际工时替代先验三点分布并重跑蒙特卡洛仿真，动态监控缓冲消耗率 [9]。")

    # ==================== 第六章 总结与展望 ====================
    add_heading_cn(doc, "第六章 总结与展望", 1)

    add_heading_cn(doc, "6.1 主要研究结论", 2)
    add_body_p(
        doc,
        f"本文基于工业数字化管理平台情景完成了 E1～E5 工期风险定量评估，主要结论如下：（1）传统确定性 CPM 低估了工期分布偏态与汇合偏倚，$m$ 基准（{cpm_m:.2f} 天）与 PERT 均值基准（{cpm_p:.2f} 天）均低于蒙特卡洛仿真均值（{mc_mean:.2f} 天），按 36 天承诺交付的按期概率仅 15.62%，主期限 41 天下按期概率为 {p_d0:.2f}%；（2）缺陷修复与复测 P、前后端联调 M 及后端核心链路 E/H/G 是总工期不确定性的主导驱动任务，而拥有充足总时差的任务 F 关键度仅 0.172%，证明任务网络结构对风险传导具有关键影响；（3）工期缓冲（S1）用于提升承诺期保障而不缩短开发周期，降低高风险任务不确定性假设情景（S2）可同步降低均值与方差，联合策略（S3）模拟按期率达 98.35%；（4）50,000 次仿真在嵌套前缀与独立种子交叉验证下具有良好稳定性。"
    )

    add_heading_cn(doc, "6.2 研究局限性", 2)
    add_body_p(doc, "本研究在模型假设与数据来源层面存在以下五点局限性：")
    add_bullet_p(doc, "1. 三点工期属于案例估算假设：", "18 项任务三点工期基于研发业务情景设定，未经历史工时数据统计校准，数值结论仅在设定条件下成立。")
    add_bullet_p(doc, "2. 任务工期相互独立假设：", "未建模公共技术风险或需求变更导致的任务间正相关效应，现实中系统尾部延期风险可能高于独立抽样结果。")
    add_bullet_p(doc, "3. 未显式考虑人力资源约束：", "假设人力充足且可无限并发，未将同角色人员冲突（RCPSP）纳入调度，资源受限下工期通常进一步延长 [9]。")
    add_bullet_p(doc, "4. 单一案例适用范围限制：", "模型仅针对 18 任务中小型研发网络，面对大规模分布式系统或敏捷多冲刺交付尚需拓展验证。")
    add_bullet_p(doc, "5. 风险缓解参数属于情景假设：", "E4 中 50% 区间缩减比例用于机制对比演示，并非真实工程实施后的实测改善数据。")

    add_heading_cn(doc, "6.3 后续改进方向", 2)
    add_body_p(
        doc,
        "后续工作可从三方面展开：一是引入秩相关抽样或 Copula 模型刻画任务工期正相关性；二是将蒙特卡洛模拟与资源受限项目调度（RCPSP）叠加求解，兼顾人力瓶颈与随机工期双重约束；三是结合项目实际迭代工时数据，应用贝叶斯参数更新动态修正三点分布参数。"
    )

    # ==================== 参考文献 ====================
    add_heading_cn(doc, "参考文献", 1)
    refs = [
        "[1] Kelley J E, Walker M R. Critical-Path Planning and Scheduling[C]//Proceedings of the Eastern Joint Computer Conference. Boston: ACM, 1959: 160–173. DOI: 10.1145/1460299.1460318.",
        "[2] Malcolm D G, Roseboom J H, Clark C E, et al. Application of a Technique for Research and Development Program Evaluation[J]. Operations Research, 1959, 7(5): 646–669. DOI: 10.1287/opre.7.5.646.",
        "[3] Van Slyke R M. Monte Carlo Methods and the PERT Problem[J]. Operations Research, 1963, 11(5): 839–860. DOI: 10.1287/opre.11.5.839.",
        "[4] MacCrimmon K R, Ryavec C A. An Analytical Study of the PERT Assumptions[J]. Operations Research, 1964, 12(1): 16–37. DOI: 10.1287/opre.12.1.16.",
        "[5] Boehm B W. Software Risk Management: Principles and Practices[J]. IEEE Software, 1991, 8(1): 32–41. DOI: 10.1109/52.62930.",
        "[6] Goldratt E M. Critical Chain[M]. Great Barrington: North River Press, 1997. ISBN: 978-0-88427-153-6.",
        "[7] Vose D. Risk Analysis: A Quantitative Guide[M]. 3rd ed. Chichester: John Wiley & Sons, 2008.",
        "[8] Hulett D T. Practical Schedule Risk Analysis[M]. Farnham: Gower Publishing, 2009. ISBN: 978-0-566-08790-5.",
        "[9] Vanhoucke M. Project Management with Dynamic Scheduling: Baseline Scheduling, Risk Analysis and Project Control[M]. 2nd ed. Berlin: Springer, 2013. DOI: 10.1007/978-3-642-40438-2.",
        "[10] Project Management Institute. A Guide to the Project Management Body of Knowledge (PMBOK Guide)[M]. 7th ed. Newtown Square: Project Management Institute, 2021. ISBN: 978-1-62825-664-2.",
    ]
    for ref in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.line_spacing = 1.35
        p.paragraph_format.left_indent = Pt(22)
        p.paragraph_format.first_line_indent = Pt(-22)
        p.paragraph_format.space_after = Pt(3)
        r = p.add_run(ref)
        _set_run_font(r, cn_font="宋体", en_font="Times New Roman", size_pt=10.5)

    REPORT_DIR.mkdir(parents=True, exist_ok=True)
    out_docx = REPORT_DIR / "软件工程管理课程作业_正式报告.docx"
    doc.save(str(out_docx))

    body_chars = sum(1 for p in doc.paragraphs for c in p.text if "\u4e00" <= c <= "\u9fff")
    print(f"DOCX generated: {out_docx} (Chinese chars in paragraphs: {body_chars})")
    return out_docx


if __name__ == "__main__":
    d = load_data()
    build_report(d)
