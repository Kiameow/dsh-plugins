# -*- coding: utf-8 -*-
"""Prove the toolchain works on this machine, without touching the user's files.

Builds a throwaway DOCX in the temp directory that exercises every feature:
headings, inline symbol formulas with untouched units/citations, a single-line
display equation, a two-row eqArr equation, and a figure with a caption. Then it
asserts the structure so a broken Office/XSLT install fails loudly here, not in
the middle of the user's document.

Run it before starting real work::

    python scripts/selftest.py
    # then, optionally:
    & scripts/verify_with_word.ps1 -Docx <printed path> -Pdf <temp>\\selftest.pdf
"""

from __future__ import annotations

import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

from docx import Document
from docx.oxml.ns import qn

from docxmath import (MathConverter, add_body_paragraph, add_display_equation,
                      add_figure, add_heading, compile_tokens, find_office_xsl,
                      setup_document)


def make_sample_png(path: str) -> str:
    from PIL import Image, ImageDraw, ImageFont

    image = Image.new("RGB", (600, 240), "white")
    draw = ImageDraw.Draw(image)
    font = None
    for candidate in (r"C:\Windows\Fonts\simsun.ttc", r"C:\Windows\Fonts\msyh.ttc"):
        if os.path.exists(candidate):
            try:
                font = ImageFont.truetype(candidate, 40)
                break
            except OSError:
                pass
    draw.rectangle([10, 10, 589, 229], outline=(70, 110, 200), width=4)
    draw.text((70, 90), "selftest figure", fill=(30, 60, 140), font=font)
    image.save(path)
    return path


def main() -> int:
    workdir = os.path.join(os.environ.get("TEMP", "."), "docxmath-selftest")
    os.makedirs(workdir, exist_ok=True)

    print("MML2OMML.XSL:", find_office_xsl())
    conv = MathConverter()

    doc = Document()
    setup_document(doc)
    add_heading(doc, "1 自检章节", 1)
    add_heading(doc, "1.1 公式与符号", 2)

    tokens = compile_tokens([
        (r"2\^W", r"2^{W}"),
        (r"10⁻⁴", r"10^{-4}"),
        (r"B_min", r"B_{\min}"),
        (r"U_c\^inh", r"U_c^{\mathrm{inh}}"),
        (r"U_c", r"U_c"),
        (r"ℛ\*", r"\mathcal{R}^{*}"),
        (r"𝒯", r"\mathcal{T}"),
        (r"(?<=阶次 )p(?= )", r"p"),
    ])
    add_body_paragraph(
        doc,
        "数据树 𝒯 的阶次 p 由 2^W 决定，容量下界记为 B_min，其中 U_c^inh 与 U_c 均参与，"
        "恢复集合为 ℛ*，误差界取 10⁻⁴；单位 MiB/s、引用 [Ren-2024] 与子图标记 (a) 必须保持原样。",
        conv, tokens=tokens)
    add_display_equation(doc, conv, [r"B_{\min}=\max_{e\in\mathcal{E}}\sum_{c\in\mathcal{C}}M_c(e)"], number="1-1")
    add_display_equation(doc, conv, [
        r"\tilde{y}\in\left\{a\hat{r}_{p^*}+b,\ \mathbf{w}^{\mathrm{T}}\hat{\mathbf{r}}+b\right\},",
        r"\tilde{y}_c=a_c\hat{r}_{c\,\mathrm{mod}\,P}+b_c",
    ], number="1-2")
    png = make_sample_png(os.path.join(workdir, "sample.png"))
    add_figure(doc, png, "图 1-1 自检用图", width_cm=9.0)

    out = os.path.join(workdir, "selftest.docx")
    doc.save(out)

    reloaded = Document(out)
    empty = [i for i, p in enumerate(reloaded.paragraphs)
             if not p.text.strip()
             and not p._p.findall(".//" + qn("w:drawing"))
             and not p._p.findall(".//" + qn("m:oMath"))]
    maths = sum(len(p._p.findall(".//" + qn("m:oMath"))) for p in reloaded.paragraphs)
    inline = maths - len(reloaded.paragraphs) * 0  # display equations are counted too
    problems = []
    if empty:
        problems.append(f"unexpected empty paragraphs: {empty}")
    if len(reloaded.inline_shapes) != 1:
        problems.append(f"expected 1 picture, found {len(reloaded.inline_shapes)}")
    if maths < 9:
        problems.append(f"expected >=9 math objects, found {maths}")
    captions = [p.text for p in reloaded.paragraphs if p.text.startswith("图 ")]
    if not captions:
        problems.append("caption paragraph missing")

    print(f"built {out}")
    print(f"paragraphs={len(reloaded.paragraphs)} pictures={len(reloaded.inline_shapes)} math={maths}")
    if problems:
        for p in problems:
            print("FAIL:", p)
        return 1
    print("SELFTEST OK - next: verify the same file through Word and render the PDF.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
