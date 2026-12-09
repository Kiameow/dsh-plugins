# Pipeline notes

Detail behind the steps in `SKILL.md`. Read the section you need; the checklist at the end is the part to follow literally.

## 1. Inventory before editing

`python-docx` hides tables and content controls when you iterate `doc.paragraphs`, and a pasted manuscript has no useful styles. Dump the body in document order first:

```python
from docxmath import describe_blocks
from docx import Document
print(describe_blocks(Document("draft.docx")))
```

Look for:

- placeholder paragraphs that are exactly a marker (`【图 8-1】`, `【公式 8-1】`) — these are insertion points;
- empty paragraphs — usually the "extra blank lines" the user wants gone;
- headings that are `Normal` — a paste loses `Heading 1/2`, so the rebuild must restore levels itself;
- counts: how many markers vs how many figures/equations the source really has. Adjacent markers get dropped in a paste, so a missing `【公式 8-9】`/`【公式 8-10】` pair is normal and must be re-inserted at the sentence citing them.

## 2. Rebuild vs in-place

Rebuild when the text is a clean paste: it fixes blank lines, indentation, and heading levels in one pass and cannot corrupt run formatting that does not exist.

Keep in-place editing when the file has tracked changes, comments, content controls, cross-reference fields, headers/footers, or a house template. In that case use `docxmath` only for the inserted equations and figures, and leave existing runs untouched.

**Never** point the builder's input and output at the same path. A second run then reads its own output: picture paragraphs look "empty" (no text) and get skipped, and equations already replaced are not regenerated. Keep `<name>_原始备份.docx` as the immutable input.

## 3. LaTeX → OMML

```
LaTeX --latex2mathml--> MathML --MML2OMML.XSL (lxml XSLT)--> m:oMath
```

`find_office_xsl()` probes the usual Office 14/15/16 locations and honours `MML2OMML_XSL`.

- Inline math: append a bare `m:oMath` between `w:r` elements.
- Display math: wrap it in `m:oMathPara` with `m:jc=center`; Word then typesets it in display style (fractions stay full size).
- Multi-row: put an `m:eqArr` inside one `m:oMath`, one `m:e` per row.
- Do not add `w:rPr` with a text font to `m:r`; Word chooses Cambria Math. Forcing 宋体 or Times New Roman onto math is how you get tofu boxes.
- Numbering: if the target document already writes a centered `公式 N-M` line under the equation, match it (`add_display_equation(..., number="3-1")`). For GB-style right-aligned numbers, the practical route is a borderless 1×2 table (equation cell centered, number cell right-aligned) because `m:oMathPara` cannot share a paragraph with a run.

Known macro traps:

| Written | Result |
| --- | --- |
| `\bmod 2^{W}` | spacing disappears, prints `)mod2^W` |
| `\ \mathrm{mod}\ 2^{W}` | correct |
| `\arg\min` | can emit a garbage glyph |
| `\mathrm{arg\,min}` | correct |
| `\leqslant` / `\geqslant` | sometimes unsupported by the MathML layer; `\le` / `\ge` are safe |
| `\quad` inside an `eqArr` row | usable, but keep rows short instead |

## 4. Inline symbols → formulas

Build one matcher, alternatives ordered most-specific-first, and use context lookarounds so only the symbol matches:

```python
tokens = [
    (r'U_c=\[U_c\^inh, U_c\^new\]', r'U_c=[U_c^{\mathrm{inh}},U_c^{\mathrm{new}}]'),
    (r'T_f=T_\{f−1\}',              r'T_f=T_{f-1}'),
    (r'2\^W',                       r'2^{W}'),
    (r'10⁻⁴',                       r'10^{-4}'),
    (r'B_min',                      r'B_{\min}'),
    (r'U_c\^inh',                   r'U_c^{\mathrm{inh}}'),
    (r'U_c',                        r'U_c'),
    (r'ℛ\*',                        r'\mathcal{R}^{*}'),
    (r'ℬ_τ',                        r'\mathcal{B}_\tau'),
    (r'(?<=阶次 )p(?=[；，。])',      r'p'),
    (r'(?<=非首帧 )f(?=[，。；])',    r'f'),
    (r'(?<=集合 )C(?= )',            r'C'),
]
matcher, mapping = compile_tokens(tokens)
```

The order in the example is load-bearing: `U_c^inh` must be tried before `U_c`, and `T_f=T_{f-1}` before `T_f`.

After the rebuild, scan for what you missed instead of eyeballing 20 pages:

```python
import re
from docx.oxml.ns import qn
for i, p in enumerate(doc.paragraphs):
    text = "".join(t.text or "" for t in p._p.iter(qn("w:t")))   # runs only, no math
    for m in re.finditer(r"[A-Za-z]\w*[_^]", text):
        print(i, m.group(0))
    for m in re.finditer(r"(?<![A-Za-z])([A-Za-z])(?![A-Za-z])", text):
        print(i, "single", m.group(1), text[max(0, m.start()-12):m.end()+12])
```

Keep plain: units (`s`, `MiB/s`, `GiB`, `dB`, `B`), citation tags (`[Ren-2024]`, `Liang-2023a`), figure sub-labels (`(a)`), model/hardware names, and field names the source treats as labels. Convert the rest.

## 5. Figures

`crop_pdf_figures.py` handles the common academic layout:

1. caption = a block matching `^图\s*N\s` whose next block starts with `Fig.`;
2. column from the caption's x-extent (`x0 ≥ 300pt` right, `x1 ≤ 300pt` left, else full width);
3. scan ink rows upward from the caption and stop at the first gap wider than ~9 pt — that is the figure/prose boundary;
4. take the ink bounding box of the band, then render at 300 dpi.

Verify with `--contact`, then look at the sheet once. Typical fixes: a table above the figure inflates the band (raise the lower bound), a two-column page confuses the column test (inspect `get_text('blocks')` for that page), a figure taller than the remaining page (split across pages).

Multi-panel raster figures (a 2×2 grid of renders) are better composed from the embedded bitmaps with Pillow than cropped from the page: extract with `pypdf`/`pymupdf` image lists, resize to one cell size, paste with `(a)`, `(b)` labels drawn via `ImageFont.truetype(r"C:\Windows\Fonts\simsun.ttc", 34)`.

Figure width: full-width panels 14.4 cm on A4 with 3.17 cm margins; single-column panels ~9.4 cm so labels stay legible instead of being blown up.

## 6. Typography that matches a Chinese technical report

| Element | Setting |
| --- | --- |
| Body | 宋体 + Times New Roman, 12 pt, 1.5 line spacing, first-line indent 24 pt, justified |
| Heading 1 | 黑体 bold 15 pt, space before 18 pt, after 12 pt |
| Heading 2 | 黑体 bold 13 pt, space before 12 pt, after 6 pt |
| Caption | 宋体 10.5 pt, centered, single spacing, 3 pt before / 9 pt after |
| Equation label | 宋体 10.5 pt, centered line under the equation |
| Page | A4, margins 3.17 cm left/right, 2.54 cm top/bottom |

`setup_document()` applies all of it. If the target file already exists, read its `Normal` and `Heading 1/2` styles first and copy the numbers instead of assuming these.

## 7. Verification

```powershell
& scripts\verify_with_word.ps1 -Docx .\out.docx -Pdf .\out.pdf
# Windows PowerShell 5.1 has no pwsh; use `powershell -File ...` if you need a child process.
```

Then render pages and read them:

```
office_render(input="out.pdf", pages=[5, 11, 12], dpi=110)
```

Do not conclude from the DOCX preview alone. That renderer frames inline formulas and lacks Cambria Math, so 𝒯/𝒜/ℓ show as tofu and every inline formula looks boxed — both disappear in Word.

Structural assertions on the rebuilt file, not on the PDF:

```python
from docx import Document
from docx.oxml.ns import qn
d = Document("out.docx")
empty = [i for i, p in enumerate(d.paragraphs) if not p.text.strip()
         and not p._p.findall(".//" + qn("w:drawing"))
         and not p._p.findall(".//" + qn("m:oMath"))]
math = sum(len(p._p.findall(".//" + qn("m:oMath"))) for p in d.paragraphs)
print(len(d.paragraphs), len(d.inline_shapes), math, "empty:", empty)
```

## 8. Checklist

- [ ] Backup exists; builder reads the backup.
- [ ] Word export succeeds without a repair prompt.
- [ ] 0 empty paragraphs; picture count and caption count match the plan.
- [ ] Display equation count = `m:oMathPara` count; inline count plausible.
- [ ] No leftover `_`/`^` tokens, no stale chapter numbers, no placeholder markers.
- [ ] Every equation fits one line or is split on purpose.
- [ ] Final message states: changed files, backup path, how to re-run, any pip installs.
