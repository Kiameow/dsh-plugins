"""Build Word documents that carry native OMML equations and figures.

Typical use::

    from docx import Document
    from docxmath import (setup_document, MathConverter, add_heading,
                          add_body_paragraph, add_display_equation,
                          add_figure, compile_tokens)

    conv = MathConverter()
    doc = Document()
    setup_document(doc)
    add_heading(doc, "1 引言", 1)
    add_body_paragraph(doc, "损失函数为 B_min，参见公式 1-1。",
                       conv, tokens=[(r"B_min", r"B_{\\min}")])
    add_display_equation(doc, conv, [r"\\hat{y}-y=(\\hat{d}-d)+e_{\\mathrm{fp}}"], number="1-1")
    add_figure(doc, "figs/fig01.png", "图 1-1 整体流程", width_cm=14.4)
    doc.save("out.docx")

Equations come from LaTeX through MathML and the Office-shipped MML2OMML.xsl
stylesheet, so the result is editable in Word rather than an image.
"""

from __future__ import annotations

import glob
import os
import re
from typing import Iterable, Sequence

import latex2mathml.converter
from lxml import etree
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

__all__ = [
    "find_office_xsl", "MathConverter", "compile_tokens",
    "setup_document", "add_heading", "add_body_paragraph",
    "add_inline_math", "add_display_equation", "add_figure",
    "iter_body_blocks", "describe_blocks",
]

_XSL_GLOBS = [
    r"C:\Program Files\Microsoft Office\root\Office*\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\root\Office*\MML2OMML.XSL",
    r"C:\Program Files\Microsoft Office\Office*\MML2OMML.XSL",
    r"C:\Program Files (x86)\Microsoft Office\Office*\MML2OMML.XSL",
    "/Applications/Microsoft Word.app/Contents/Resources/MML2OMML.XSL",
    "/usr/share/microsoft/office*/MML2OMML.XSL",
]


def find_office_xsl() -> str:
    """Return the first MML2OMML.XSL installed by Microsoft Office.

    Raises FileNotFoundError with the searched patterns so the caller can tell
    the user that Office (or at least the stylesheet) is required.
    """
    override = os.environ.get("MML2OMML_XSL")
    if override and os.path.isfile(override):
        return override
    for pattern in _XSL_GLOBS:
        hits = sorted(glob.glob(pattern), reverse=True)
        if hits:
            return hits[0]
    raise FileNotFoundError(
        "MML2OMML.XSL not found; set MML2OMML_XSL or install Microsoft Office. Searched: "
        + "; ".join(_XSL_GLOBS)
    )


class MathConverter:
    """Cache the XSLT and turn LaTeX into OMML elements."""

    def __init__(self, xsl_path: str | None = None) -> None:
        self.xsl_path = xsl_path or find_office_xsl()
        self._transform = etree.XSLT(etree.parse(self.xsl_path))

    def omath(self, latex: str):
        """Return an <m:oMath> element for a LaTeX fragment."""
        mml = latex2mathml.converter.convert(latex)
        omml = self._transform(etree.fromstring(mml.encode("utf-8"))).getroot()
        if omml is None:
            raise ValueError(f"empty OMML for: {latex!r}")
        return omml

    def omath_para(self, latex: str, align: str = "center"):
        """Return an <m:oMathPara> (display math) for a LaTeX fragment."""
        wrapper = parse_xml(
            f'<m:oMathPara {nsdecls("m", "w")}>'
            f'<m:oMathParaPr><m:jc m:val="{align}"/></m:oMathParaPr>'
            f"</m:oMathPara>"
        )
        wrapper.append(self.omath(latex))
        return wrapper

    def equation_array(self, rows: Sequence[str]):
        """Return an <m:oMath> holding an eqArr, one row per LaTeX fragment."""
        arr = parse_xml(f'<m:eqArr {nsdecls("m")}/>')
        for row in rows:
            cell = parse_xml(f'<m:e {nsdecls("m")}/>')
            for child in list(self.omath(row)):
                cell.append(child)
            arr.append(cell)
        holder = parse_xml(f'<m:oMath {nsdecls("m")}/>')
        holder.append(arr)
        return holder


def compile_tokens(tokens: Iterable[tuple[str, str]]):
    """Compile (regex, latex) pairs into one matcher.

    Order matters: the first alternative that matches at a position wins, so
    list the most specific patterns first (long expressions before short ones).
    Use lookbehind/lookahead context in a pattern so that only the variable part
    is captured, e.g. ``(?<=阶次 )p(?= )``.
    """
    pairs = list(tokens)
    pattern = "|".join(f"(?P<g{i}>{pat})" for i, (pat, _) in enumerate(pairs))
    mapping = {f"g{i}": latex for i, (_, latex) in enumerate(pairs)}
    return re.compile(pattern), mapping


def _set_run_font(run, size=12, bold=False, eastasia="宋体", ascii_font="Times New Roman"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.name = ascii_font
    rpr = run._element.get_or_add_rPr()
    rf = rpr.find(qn("w:rFonts"))
    if rf is None:
        rf = parse_xml(f'<w:rFonts {nsdecls("w")}/>')
        rpr.insert(0, rf)
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), eastasia)


def setup_document(doc, page_cm=(21.0, 29.7), margin_cm=(3.17, 3.17, 2.54, 2.54),
                   eastasia="宋体", ascii_font="Times New Roman", size=12,
                   line_spacing=1.5):
    """Apply A4 page setup and Chinese-report body/heading styles."""
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(page_cm[0]), Cm(page_cm[1])
    left, right, top, bottom = margin_cm
    sec.left_margin, sec.right_margin = Cm(left), Cm(right)
    sec.top_margin, sec.bottom_margin = Cm(top), Cm(bottom)

    normal = doc.styles["Normal"]
    normal.font.name = ascii_font
    normal.font.size = Pt(size)
    rpr = normal.element.get_or_add_rPr()
    rf = rpr.get_or_add_rFonts()
    rf.set(qn("w:ascii"), ascii_font)
    rf.set(qn("w:hAnsi"), ascii_font)
    rf.set(qn("w:eastAsia"), eastasia)
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE if line_spacing == 1.5 else None

    for style_name, pt in (("Heading 1", 15), ("Heading 2", 13)):
        style = doc.styles[style_name]
        style.font.name = ascii_font
        style.font.size = Pt(pt)
        style.font.bold = True
        style.font.italic = False
        style.font.color.rgb = RGBColor(0, 0, 0)
        hrpr = style.element.get_or_add_rPr()
        hrf = hrpr.get_or_add_rFonts()
        hrf.set(qn("w:ascii"), ascii_font)
        hrf.set(qn("w:hAnsi"), ascii_font)
        hrf.set(qn("w:eastAsia"), "黑体")
    return doc


def add_heading(doc, text: str, level: int = 1):
    """Add a level-1/2 heading in 黑体 with report-like spacing."""
    p = doc.add_paragraph(style=f"Heading {level}")
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.first_line_indent = Pt(0)
    if level == 1:
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(12)
        size = 15
    else:
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(6)
        size = 13
    run = p.add_run(text)
    _set_run_font(run, size=size, bold=True, eastasia="黑体")
    return p


def add_inline_math(par, conv: MathConverter, latex: str):
    """Append one inline formula to an existing paragraph."""
    par._p.append(conv.omath(latex))
    return par


def add_body_paragraph(doc, text: str, conv: MathConverter, tokens=None,
                       indent_pt: float = 24, size: int = 12,
                       align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    """Add a body paragraph, turning token matches into inline formulas.

    ``tokens`` is either an iterable of (regex, latex) pairs or a compiled
    (matcher, mapping) pair returned by :func:`compile_tokens`. Text outside the
    matches stays as ordinary runs, so units, citations, and figure sub-labels
    survive untouched.
    """
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.line_spacing_rule = WD_LINE_SPACING.ONE_POINT_FIVE
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.first_line_indent = Pt(indent_pt)
    p.alignment = align
    if not tokens:
        run = p.add_run(text)
        _set_run_font(run, size=size)
        return p
    matcher, mapping = tokens if isinstance(tokens, tuple) else compile_tokens(tokens)
    pos = 0
    for match in matcher.finditer(text):
        if match.start() > pos:
            _set_run_font(p.add_run(text[pos:match.start()]), size=size)
        p._p.append(conv.omath(mapping[match.lastgroup]))
        pos = match.end()
    if pos < len(text):
        _set_run_font(p.add_run(text[pos:]), size=size)
    return p


def add_display_equation(doc, conv: MathConverter, rows, number: str | None = None,
                         number_prefix: str = "公式", number_size: float = 10.5):
    """Add a display equation, one eqArr for multi-row, plus an optional label.

    ``rows`` is one LaTeX string or a sequence of them (split long equations
    yourself rather than letting Word wrap a single line).
    """
    rows = [rows] if isinstance(rows, str) else list(rows)
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if len(rows) == 1:
        p._p.append(conv.omath_para(rows[0]))
    else:
        wrapper = parse_xml(
            f'<m:oMathPara {nsdecls("m", "w")}>'
            f'<m:oMathParaPr><m:jc m:val="center"/></m:oMathParaPr>'
            f"</m:oMathPara>"
        )
        wrapper.append(conv.equation_array(rows))
        p._p.append(wrapper)
    if number:
        cap = doc.add_paragraph()
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cpf = cap.paragraph_format
        cpf.first_line_indent = Pt(0)
        cpf.space_before = Pt(0)
        cpf.space_after = Pt(6)
        cpf.line_spacing_rule = WD_LINE_SPACING.SINGLE
        _set_run_font(cap.add_run(f"{number_prefix} {number}"), size=number_size)
    return p


def add_figure(doc, path: str, caption: str, width_cm: float = 14.4,
               caption_size: float = 10.5):
    """Insert a centered picture followed by a centered caption paragraph."""
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    pf = p.paragraph_format
    pf.first_line_indent = Pt(0)
    pf.space_before = Pt(6)
    pf.space_after = Pt(3)
    pf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    p.add_run().add_picture(path, width=Cm(width_cm))

    cap = doc.add_paragraph()
    cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cpf = cap.paragraph_format
    cpf.first_line_indent = Pt(0)
    cpf.space_before = Pt(0)
    cpf.space_after = Pt(9)
    cpf.line_spacing_rule = WD_LINE_SPACING.SINGLE
    _set_run_font(cap.add_run(caption), size=caption_size)
    return p


def iter_body_blocks(doc):
    """Yield paragraphs and tables in body order (python-docx skips tables)."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            yield Table(child, doc)


def describe_blocks(doc) -> str:
    """Return a one-line-per-block structural dump for planning a rebuild."""
    from docx.table import Table
    from docx.text.paragraph import Paragraph

    out = []
    for i, block in enumerate(iter_body_blocks(doc)):
        if isinstance(block, Table):
            out.append(f"{i:04d} <TABLE {len(block.rows)}x{len(block.columns)}>")
            continue
        text = block.text
        drawings = len(block._p.findall(".//" + qn("w:drawing")))
        maths = len(block._p.findall(".//" + qn("m:oMath"))) + len(block._p.findall(".//" + qn("m:oMathPara")))
        style = block.style.name if block.style is not None else "?"
        flags = "".join(
            f" {label}={count}" for label, count in
            (("img", drawings), ("math", maths), ("len", len(text))) if count
        )
        out.append(f"{i:04d} <{style}>{flags} | {text[:120]}")
    return "\n".join(out)


if __name__ == "__main__":
    print("MML2OMML.XSL:", find_office_xsl())
    conv = MathConverter()
    print("smoke:", etree.tostring(conv.omath(r"B_{\min}=\max_{e}x_e"), encoding="unicode")[:80])
