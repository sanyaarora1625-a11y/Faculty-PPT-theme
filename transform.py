"""
Reusable retheme pipeline: applies the AE/JE (Sample.pptx) design system to a
Testbook-style Q/A PYP source deck, preserving all original content.

Usage:
    python3 transform.py <source.pptx> <theme_logo.png> <output.pptx> <start_slide> <end_slide>

start_slide/end_slide are 1-indexed, inclusive.
"""
import sys
import re
from pptx import Presentation
from pptx.util import Emu, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn

GOLD = RGBColor(0xFF, 0xC0, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
BADGE_RED = RGBColor(0xB8, 0x04, 0x00)

DEVANAGARI_RE = re.compile(r'[\u0900-\u097F]')


def rgb_of(run):
    try:
        c = run.font.color
        if c and c.type is not None and c.type == 1:  # MSO_COLOR_TYPE.RGB
            return c.rgb
    except Exception:
        pass
    return None


def set_run_color(run, rgb):
    run.font.color.rgb = rgb


def find_logo_shape(slide):
    """Return the picture shape that references the shared Testbook logo (image1.png),
    identified as the picture referenced by every slide's relationship set (small, top-right)."""
    pics = [s for s in slide.shapes if s.shape_type == 13]  # PICTURE
    if not pics:
        return None
    # The logo is consistently the picture positioned at top region with small height (<0.5in)
    candidates = [p for p in pics if p.top is not None and p.top < Emu(700000) and p.height < Emu(500000)]
    if candidates:
        return candidates[0]
    return pics[0]


def swap_logo(slide, logo_image_path, slide_w, slide_h):
    old = find_logo_shape(slide)
    if old is None:
        return
    old_right = old.left + old.width
    old_top = old.top
    old.left  # noqa
    # remove old shape
    old_el = old._element
    old_el.getparent().remove(old_el)

    # New logo geometry, scaled proportionally to slide size (theme ref: 12192000x6858000 canvas)
    scale = slide_h / Emu(6858000)
    new_h = int(Emu(678480) * scale)
    new_w = int(new_h * (550757 / 678480))
    new_left = int(slide_w - new_w)
    new_top = 0

    pic = slide.shapes.add_picture(logo_image_path, new_left, new_top, width=new_w, height=new_h)
    # Apply the same crop as the reference theme (srcRect l=87037 b=71610, in 1000ths of a percent)
    blipFill = pic._element.spPr.getparent().find(qn('p:blipFill'))
    if blipFill is None:
        blipFill = pic._element.find(qn('p:blipFill'))
    blip = blipFill.find(qn('a:blip'))
    srcRect = blipFill.makeelement(qn('a:srcRect'), {'l': '87037', 'b': '71610'})
    blip.addnext(srcRect)


def add_badge(slide, is_answer, slide_w, slide_h):
    scale = slide_w / Emu(12192000)
    off_x = int(Emu(-658821) * scale)
    off_y = int(Emu(227258) * scale)
    ext_cx = int(Emu(2596317) * scale)
    ext_cy = int(Emu(523220) * scale)

    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, off_x, off_y, ext_cx, ext_cy)
    shape.adjustments[0] = 0.5
    shape.fill.solid()
    shape.fill.fore_color.rgb = BADGE_RED
    shape.line.fill.background()
    shape.shadow.inherit = False

    tb_left = int(Emu(339170) * scale)
    tb_top = int(Emu(288813) * scale)
    tb_w = int(Emu(1520730) * scale)
    tb_h = int(Emu(400110) * scale)
    tb = slide.shapes.add_textbox(tb_left, tb_top, tb_w, tb_h)
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "Answer" if is_answer else "Question"
    run.font.bold = True
    run.font.size = Pt(int(20 * scale))
    run.font.color.rgb = WHITE
    run.font.name = "Cambria"


def recolor_textframe(tf, is_stem_para0=False):
    for pi, para in enumerate(tf.paragraphs):
        for run in para.runs:
            if not run.text:
                continue
            if pi == 0 and is_stem_para0:
                set_run_color(run, GOLD)
                continue
            rgb = rgb_of(run)
            if rgb is None:
                continue
            if str(rgb) == 'FFFF00':
                set_run_color(run, WHITE)
            elif str(rgb) == 'FFA500':
                set_run_color(run, GOLD)
            # FFFFFF and others left as-is


def is_question_shape(shape):
    if not shape.has_text_frame:
        return False
    tf = shape.text_frame
    if not tf.paragraphs or not tf.paragraphs[0].runs:
        return False
    first_text = "".join(r.text for r in tf.paragraphs[0].runs).strip()
    return first_text.startswith("Q.") or first_text.startswith("Ans")


def transform_slide(slide, logo_image_path):
    slide_w = slide.part.package.presentation_part.presentation.slide_width
    slide_h = slide.part.package.presentation_part.presentation.slide_height

    all_shapes = list(slide.shapes)
    q_shape_id = None
    for shape in all_shapes:
        if is_question_shape(shape):
            q_shape_id = shape.shape_id
            break

    is_answer = False
    if q_shape_id is not None:
        q_shape = next(s for s in all_shapes if s.shape_id == q_shape_id)
        first_text = "".join(r.text for r in q_shape.text_frame.paragraphs[0].runs).strip()
        is_answer = first_text.startswith("Ans")

    # Recolor all text frames on the slide (including table cells)
    for shape in all_shapes:
        if shape.has_text_frame:
            recolor_textframe(shape.text_frame, is_stem_para0=(shape.shape_id == q_shape_id))
        if shape.has_table:
            for row in shape.table.rows:
                for cell in row.cells:
                    recolor_textframe(cell.text_frame, is_stem_para0=False)

    swap_logo(slide, logo_image_path, slide_w, slide_h)
    add_badge(slide, is_answer, slide_w, slide_h)


def main():
    src_path, logo_path, out_path, start, end = sys.argv[1:6]
    start, end = int(start), int(end)
    prs = Presentation(src_path)
    slides = list(prs.slides)
    for i in range(start - 1, min(end, len(slides))):
        transform_slide(slides[i], logo_path)
    prs.save(out_path)
    print(f"Saved {out_path} (slides {start}-{end})")


if __name__ == '__main__':
    main()
