---
name: docx-math-figures
description: Build or repair a Word .docx that needs native Word equations (OMML, not images), figures cropped out of a PDF, Chinese academic typography, and verified rendering. Use for papers, theses, and project reports where a LaTeX source or PDF must become an editable Word manuscript, or when a pasted Word draft has placeholder markers such as 【图 3-1】/【公式 3-1】, underscore symbols like B_min, and stray blank lines.
whenToUse: The user supplies a .docx and/or a PDF and asks for real equations, inserted figures, symbol-to-formula conversion, renumbering, consistent typography, or proof that the result opens and renders correctly in Word.
metadata:
  version: 1.0.0
  updated: 2026-12-01
  platforms: windows (Word COM verification); authoring helpers are cross-platform
  requires:
    office: MML2OMML.XSL from Microsoft Office (or MML2OMML_XSL)
    python: latex2mathml, pymupdf (python-docx, lxml, Pillow are bundled with DSH)
---

# Word manuscripts with real equations and figures

Word's own tools (`office_render`, `office_convert`) can inspect and convert a `.docx` but cannot create equations, insert pictures, or set paragraph styles. Do that with `python-docx`, and treat the Office tools as the acceptance test.

`resourceBase` for this skill is its directory: `scripts/` holds working code, `references/` holds the detailed notes.

## Load first

- `references/pipeline.md` — the six-step pipeline, the Word/OMML details, and the failure modes that cost the most time.
- `scripts/docxmath.py` — LaTeX→OMML and paragraph/heading/figure/equation builders. Put `scripts/` on `sys.path`, or copy the functions you need.
- `scripts/crop_pdf_figures.py` — crop figures out of a (possibly two-column) PDF by locating captions.
- `scripts/verify_with_word.ps1` — open the DOCX in Word via COM and export a PDF; this is the only trustworthy render check.
- `scripts/selftest.py` — run once before real work: builds a throwaway DOCX in `%TEMP%` that exercises every feature and asserts the structure. If it prints `SELFTEST OK`, the Office/XSLT toolchain is sound.

## Pipeline

1. **Never edit in place.** Copy the input to `<name>_原始备份.docx` (or `_backup`), and make the builder read the backup, never its own output. Reading and writing one path silently degrades the document (figures and equations disappear on the second run).
2. **Dump the structure before changing anything.** Walk the body (`w:p` + `w:tbl` in document order), print paragraph index, style, text length, drawing count, and `m:oMath` count. Note the placeholder markers, the empty paragraphs, and which headings are plain `Normal`.
3. **Decide the rebuild target.** A pasted manuscript is usually all `Normal` style with no formatting worth preserving: rebuild paragraph by paragraph into a fresh document and keep the text verbatim. Only use in-place edits when real formatting, tracked changes, comments, or content controls must survive.
4. **Convert LaTeX to OMML.** `latex2mathml` → MathML, then the Office-shipped `MML2OMML.XSL` through `lxml` XSLT. Never screenshot an equation unless the user demands an image.
5. **Insert figures** cropped from the PDF at 300 dpi, one picture run per paragraph, then a centered caption paragraph `图 N-M 图题`.
6. **Verify in Word, then render.** Export a PDF with Word COM (`& scripts\verify_with_word.ps1 -Docx out.docx -Pdf out.pdf`), then look at pages with `office_render`. Finally assert on the rebuilt file: 0 empty paragraphs, expected picture count, expected `m:oMath` count, no leftover `_`/`^` tokens, no stale chapter numbers.

## Enable the maths toolchain

Use the interpreter from `load_workspace_dependencies` and check imports before writing scripts:

```python
import docx, lxml, PIL            # bundled
import latex2mathml, pymupdf      # pip install latex2mathml pymupdf
```

`pypdf` (PDF text) and `fonttools` (glyph coverage checks) are optional. Record any install in the final message so the user can revert it.

Then make the helpers importable and resolve the stylesheet instead of hardcoding one path:

```python
import sys
sys.path.insert(0, r"<skill base>/scripts")
from docxmath import find_office_xsl, MathConverter
xsl = find_office_xsl()   # Office16/15/14, root/ and root (x86), plus MML2OMML_XSL override
```

On Windows the shell is often Windows PowerShell 5.1, where `pwsh` does not exist: call the script with `& <path>\verify_with_word.ps1 -Docx ... -Pdf ...` (or `powershell -File ...`).

## Hard-won rules

- **The preview renderer is not Word.** A LibreOffice-backed render draws a frame around every inline formula and shows tofu boxes for 𝒯/𝒜/ℓ when Cambria Math is absent. Confirm with `verify_with_word.ps1` before calling a document broken.
- **Give math runs no special font.** Word picks Cambria Math itself; forcing Times New Roman onto `m:r` produces tofu. Cambria Math does cover U+1D49C–U+1D4CF (script) and U+2110–U+212C, so `\mathcal{}`, 𝒯, ℓ, ℛ\* are safe.
- **Display equations go in `m:oMathPara`**, not a bare `m:oMath` in a paragraph; inline math is a bare `m:oMath` appended between runs.
- **Long equations wrap ugly.** Split them into rows of `m:eqArr` (one `m:oMathPara` per equation) instead of letting Word break a single display line.
- **Macros that break:** `\bmod` loses its spacing — write `\ \mathrm{mod}\ `. `\arg\min` can emit garbage — write `\mathrm{arg\,min}`. Prefer `\le`/`\ge` to `\leqslant`/`\geqslant`.
- **Inline symbols need lookarounds, longest first.** Replace with one combined regex whose alternatives are ordered by specificity, and use `(?<=阶次 )p(?= )`-style context so `Liang-2023a`, `MiB/s`, `7-Zip`, and figure sub-labels `(a)` are never italicized. After conversion, scan the runs: leftover `[A-Za-z]\w*[_^]` means a missed token; a bare single letter between CJK is usually a variable you still owe.
- **Keep units, tags, and labels as text.** `s`, `MiB/s`, `GiB`, `dB`, `[Ren-2024]`, `(a)`, field names like `U`/`V` stay plain.
- **Chinese report typography:** body 宋体 + Times New Roman 12 pt, 1.5 line spacing, first-line indent 24 pt (2 characters), justified; level-1 heading 黑体 bold 15 pt, level-2 13 pt; caption 宋体 10.5 pt centered below the figure; equation centered with a centered `公式 N-M` line beneath when the target document already does that, otherwise use a borderless 1×2 table (equation cell centered, number cell right-aligned) — `m:oMathPara` cannot share a paragraph with a run, so tab-stop numbering does not work.
- **Renumbering is a text pass, not a formatting pass.** When the user says the chapter number is unknown, apply `图 8-(\d+) → 图 2-\1` and `公式 8-(\d+) → 公式 2-\1` together so figures and equations stay consistent.
- **Deleted markers are normal.** A paste often drops adjacent placeholders; diff the marker list against the intended equation count and re-insert what is missing at the sentence that cites it.

## Figures out of a PDF

`crop_pdf_figures.py` finds each caption by `图N`/`图 N` followed by a `Fig.` block, decides the column from the caption's x-extent (`≥300pt` right, `≤300pt` left, else full width), scans rows upward from the caption for a whitespace gap, then takes the ink bounding box of that band. Always build a contact sheet and look at it once: mis-crops are cheap to spot and expensive to miss.

For a raster figure made of several panel images, compose them 2×2 with Pillow and draw the `(a) 红海` labels yourself; pulling the embedded bitmaps gives far higher resolution than cropping the rendered page.

## Acceptance checklist

- [ ] Word COM export succeeds (no repair prompt) and page count is plausible.
- [ ] `0` empty paragraphs unless the user wants spacing.
- [ ] Picture count equals the number of figures; every caption present and numbered.
- [ ] `m:oMath` count equals display + inline formulas you intended.
- [ ] No leftover placeholder markers, no `_`/`^` tokens, no stale `图 8-`/`公式 8-`.
- [ ] Rendered pages show: equations on one line or deliberately split, captions below figures, no tofu, no orphaned headings.
- [ ] Tell the user which files are new, which is the backup, and how to re-run the builder.
