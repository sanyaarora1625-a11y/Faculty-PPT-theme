# AE/JE Dashboard Theme — Design System & Reusable Workflow

This documents the design rules extracted from `Sample.pptx` (the reference/theme
deck) and how they were applied to the CIL MT PYP source deck. It also explains
how to re-run the same process on a future source deck with zero manual design work.

## 1. What this workflow does

Takes a Testbook/SuperCoaching-style Q&A PYP deck (black background, plain white/
yellow text, Testbook logo) and re-skins it into the AE/JE dashboard look —
**without touching any question text, options, numbers, tables, or embedded
equation images.** Only color, font, logo, and one added badge shape change.

## 2. Design rules extracted from the reference theme

| Element | Rule |
|---|---|
| Background | Solid black (`#000000`) |
| Question/Answer statement (English) | Gold `#FFC000`, bold on the "Q./Ans." prefix |
| Question/Answer statement (Hindi translation) | White `#FFFFFF` |
| Answer options (English + Hindi) | White `#FFFFFF`, bold on the "A)/B)/C)/D)" prefix |
| Correct answer (on "Ans." slides) | Gold `#FFC000`, bold — replaces the source's orange highlight |
| Fonts | Latin script → **Cambria**; Devanagari (Hindi) → **Nirmala UI** |
| Logo | AE/JE mark, top-right corner, white circular badge behind it (from the reference's own crop treatment) |
| Corner badge | Red pill-shaped badge, top-left, bleeding slightly off the left edge, labeled "Question" or "Answer" |
| Tables | Left untouched structurally; text recolored using the same rules as body text |
| Embedded equation images | Never touched — preserved pixel-for-pixel |

## 3. Why some reference elements were intentionally *not* replicated

The reference deck's per-option **red circular letter badges** (A/B/C/D in
circles) were not added to the source deck. The source stores options in many
different shapes across different slides (single combined text box, split
per-letter text boxes, or equation-image grids), so pixel-positioning a circle
next to each option reliably across 200+ heterogeneous slides carried real risk
of visual misalignment. Keeping the source's existing bold "A)/B)/C)/D)" text
prefixes was the safer choice and still reads as clean and on-brand.

## 4. How the transformation works technically

1. **`patch_theme.py`** — edits `ppt/theme/theme1.xml` (and `theme2.xml`) so the
   deck's default major/minor fonts become Cambria (Latin) / Nirmala UI (complex
   script). Because the source deck's text runs never specify an explicit font,
   this single edit re-fonts every slide in the deck at once — no per-run editing
   needed.
2. **`transform.py`** — for each slide:
   - Finds the main question/answer text box (its first paragraph starts with
     "Q." or "Ans.") and colors that whole first paragraph gold.
   - Walks every other text frame and table cell on the slide, recoloring by
     the *existing* color value: yellow (Hindi) → white, orange (correct answer)
     → gold. White stays white. Nothing else is touched.
   - Finds the Testbook/SuperCoaching logo picture (always the small picture
     near the top of the slide) and swaps it for the AE/JE logo, preserving the
     original top-right anchor and correcting the aspect ratio.
   - Adds the red "Question"/"Answer" badge shape, scaled to the slide's own
     dimensions.

## 5. Re-running this for a future deck

You only need to provide a new **Source PPT** — the same reference theme rules
apply automatically. From a terminal with Python + python-pptx installed:

```bash
# 1. Copy your new source deck somewhere writable
cp NewSourceDeck.pptx working.pptx

# 2. Patch the fonts (one-time per file)
python3 patch_theme.py working.pptx

# 3. Apply the full retheme (adjust slide range as needed)
python3 transform.py working.pptx aeje_logo.png output.pptx 1 200
```

`transform.py` takes `(source.pptx, logo.png, output.pptx, start_slide, end_slide)`
— both slide numbers are 1-indexed and inclusive, so you can process any range,
not just 1–200.

### Assumptions this pipeline relies on

These matched the CIL MT deck and are typical of this Testbook PYP export format;
if a future source deck differs, the color/text detection rules in
`transform.py` may need small tweaks:

- Each question/answer text box's first paragraph starts with literally `Q.` or `Ans.`
- Correct answers are already highlighted in the source using orange (`#FFA500`)
- Hindi translation runs are already colored yellow (`#FFFF00`)
- The Testbook logo is the only small picture positioned near the top of each slide

## 6. Quality checks run on this output

- `validate.py --original` → all structural/schema checks passed
- Full text-content diff, shape-by-shape, against the original 200 slides → **0
  content mismatches** (only the added badge shape's own label differs)
- Picture count per slide compared against original → **matches exactly** on
  all 200 slides (confirms embedded equation images were never dropped)
- Visual thumbnail sweep across the full 200-slide range → consistent styling,
  no overflow, no leftover Testbook branding
