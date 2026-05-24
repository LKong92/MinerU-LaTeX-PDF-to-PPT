---
name: mineru-latex-pdf-to-ppt
description: Convert MinerU LaTeX ZIP exports into editable PowerPoint decks. Use when the user provides a MinerU `MinerU_latex_*.zip`, `.tex`, or export folder and wants a PPT/PPTX rebuilt with editable OCR text plus faithful PDF/image crops for formulas, charts, and fragile math blocks.
---

# MinerU LaTeX PDF to PPT

## Overview

Use this skill to rebuild a slide PDF from a MinerU LaTeX export ZIP into a `.pptx` deck. The preferred output is a practical hybrid deck:

- editable text boxes for section titles and safe OCR body text
- non-editable but faithful PDF/image crops for equations, math-heavy lines, charts, and figures
- direct support for MinerU `MinerU_latex_*.zip` inputs
- no stretching of formulas or images
- 16:9 slide size with consistent title/body typography

This is not a pure LaTeX-to-PPT converter. The best path is: use the LaTeX ZIP as the user-facing input, then automatically use the sibling MinerU `*_content_list.json` and `*_origin.pdf` for layout coordinates and high-fidelity formula crops. If those files are absent, the script can fall back to a LaTeX-only flow, but that output is less faithful.

## Required Inputs

Primary input:

- `MinerU_latex_*.zip`: the LaTeX ZIP downloaded/exported from MinerU

For best results, the ZIP should sit in the original MinerU export directory beside:

- `*_content_list.json`: page index, block type, text, image paths, and `bbox`
- `*_origin.pdf`: original/source PDF used for faithful crops
- `images/`: image/chart assets referenced by the JSON

The script also accepts an already extracted folder or `.tex` file. If several `.tex` files exist, prefer `MinerU_latex_*.tex`.

## Default Deck Style

Use these defaults unless the user says otherwise:

- slide size: 16:9, `13.333333 x 7.5 in`
- title rule: only the topmost visible `text` or `header` block on each page is a title; do not trust MinerU `text_level=1` when it conflicts with vertical position
- title box: full slide width, fixed at the same position on every slide, centered text; never move it during vertical collision avoidance
- title font: `Comic Sans MS`, 36 pt, bright blue `#003BFF`
- body font: `Arial`, 24 pt, black
- crowded slides may reduce non-title body text to 23 pt or 22 pt as part of the page-level layout choice
- arrow glyphs from MinerU private-use text such as `\uf0e0` / ``: preserve as a separate `Wingdings` run, not ASCII `->`
- body text boxes: keep the left edge from MinerU, but extend the right edge close to the slide right margin to reduce wrapping and text overlap
- body text boxes may shift slightly left/right when a crowded page needs it; after shifting, still extend the right edge close to the slide right margin
- vertical spacing: collect each slide's non-title atoms first, then run a forward/backward layout pass so atoms can move down or back up as a group
- pictures/formula crops may be scaled only proportionally; allow shrinkage or enlargement up to 1.5x when the page-level layout score supports it
- bounds: never move any body/formula/image block outside the slide bottom; if no vertical room remains, clamp the block inside the slide rather than pushing it off-screen
- remove side copyright text such as `R. Gross, A. Marx...`
- remove footer/page-number blocks such as `Chap. 1 - 11`
- do not add decorative or background rectangles

## Layout Strategy

Treat text and images differently:

1. Map editable text horizontally to the full 16:9 page so it can breathe.
   Keep each body text box's left position, but widen its right edge to the slide right margin rather than preserving MinerU's narrow OCR bbox width.
2. Keep formulas, charts, and images at their original aspect ratio. Never stretch them to fill a widescreen bbox.
3. Choose layout at the page level, not as isolated sequential fixes. Try candidate combinations of body font size, picture scale, text-box x shift, and vertical flow. Prefer 24 pt text and picture scale near 1.0, but allow 23/22 pt text and proportional picture scaling when needed.
4. Apply vertical layout only to non-title blocks. First collect atoms with their candidate geometry, then run forward passes to remove overlaps and backward passes to reclaim top whitespace if a chain hits the slide bottom. Clamp final y positions so every atom remains inside the slide.
5. For `equation`, `image`, and `chart` blocks, use the MinerU image asset when available; otherwise crop from the original PDF using the block `bbox`.
6. For text blocks containing `$...$`, `\nabla`, `??`, `∀`, `triangledown`, or similarly fragile OCR/math content, crop from the PDF instead of rebuilding as editable text.
7. For lists containing formulas or OCR uncertainty, crop from the PDF; for plain lists, rebuild as editable body text.

This intentionally favors formula correctness and visual stability over making every glyph editable.

## Quick Start

Run the LaTeX script:

```bash
python scripts/convert_mineru_latex_to_pptx.py /path/to/MinerU_latex_*.zip /path/to/output.pptx
```

If `python-pptx`, `PyMuPDF`, or `Pillow` are unavailable, install dependencies into an isolated directory, then pass it with `--deps`:

```bash
python -m pip install --target .deps python-pptx pymupdf pillow
python scripts/convert_mineru_latex_to_pptx.py /path/to/MinerU_latex_*.zip /path/to/output.pptx --deps .deps
```

## Validation

After generating the deck:

1. Run a PPTX validator when available, or open the file in PowerPoint/Keynote/LibreOffice.

2. Check slide count and slide size:

   ```bash
   python -c "from pptx import Presentation; p=Presentation('/path/to/output.pptx'); print(len(p.slides), p.slide_width, p.slide_height)"
   ```

3. Visually inspect representative slides with heavy formulas and images. If formulas look distorted, confirm the image/figure path went through the aspect-preserving branch.

## Known Pitfalls

- Do not render complex LaTeX back into PPT if visual fidelity is the priority. Multi-line equations and OCR math often become distorted or wrong.
- Do not stretch equation crops or MinerU images to the full 16:9 width. This was the main failure mode during tuning.
- Do not treat every `text_level=1` block as a title; many slides contain section headings inside the body. Only the topmost line is the title.
- Do not choose title candidates by `text_level=1` first. MinerU sometimes marks large mid-slide headings as `text_level=1` while the real page header is a `header` block with no level.
- MinerU OCR may contain `??`, private-use arrow glyphs, or mistaken symbols. Prefer PDF crops for such blocks unless the user asks for manual cleanup.
- Do not normalize MinerU's Wingdings arrow glyph to `->`; it should remain a proper arrow symbol in PPT text runs.
- Do not keep OCR body text boxes at their original narrow width when using 24 pt body text; that causes wrapping and visual overlap.
- Do not use a one-way "push down then clamp bottom" algorithm. It creates bottom piles. Use forward/backward layout so overflowing chains can move upward into available whitespace.
- Do not solve font size, image scaling, horizontal text-box adjustment, and vertical movement as separate after-the-fact fixes. They interact and should be chosen together by the page-level layout scoring.
- Do not stretch pictures. Enlargement can go up to 1.5x, but only proportionally and only when it does not create overlap, overflow, or make picture text dominate body text.
- Do not move the title box. It is fixed at the same top position on every slide; only later body/formula/image blocks may move down.
- Do not include the title box in the vertical collision list. The title must be independent of body/formula/image movement.
