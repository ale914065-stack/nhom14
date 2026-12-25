"""Build a clean, visual-first, minimal-text 22-slide ICTU PowerPoint presentation
strictly built on `report_latex/Phông pp-ictu.pptx` (using its exact master,
safe margins, official theme palette, and Arial typography), organized for
4 CONSECUTIVE PRESENTERS — each team member steps up ONCE to present their own
clearly badged section — covering both ABO/Lazada VN science and NAM-PM v2.5
real-world upgrades, plus the synced speaking script and 12-question defense Q&A
(Markdown + Word .docx).
"""

from __future__ import annotations

from pathlib import Path
from typing import List, Tuple

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Cm, Pt, RGBColor as DocRGB
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt as PptPt

from src.config import FIGURES_DIR, ROOT_DIR

PRES_DIR = ROOT_DIR / "presentation"
PRES_DIR.mkdir(parents=True, exist_ok=True)
ICTU_TEMPLATE = ROOT_DIR / "report_latex" / "Phông pp-ictu.pptx"

# Official theme palette extracted directly from `Phông pp-ictu.pptx`
ICTU_BLUE = RGBColor(6, 61, 121)      # #063D79 (accent1)
ICTU_MID = RGBColor(10, 78, 154)      # #0A4E9A
ICTU_LIGHT = RGBColor(235, 242, 250)  # Soft tint of ICTU_BLUE
ICTU_GREEN = RGBColor(0, 132, 57)     # #008439 (accent3)
GREEN_TINT = RGBColor(232, 246, 238)
ICTU_RED = RGBColor(185, 39, 0)       # #B92700 (accent2)
RED_TINT = RGBColor(253, 240, 236)
ICTU_GOLD = RGBColor(185, 112, 0)     # #B97000 (accent4)
GOLD_TINT = RGBColor(255, 246, 232)
GREY_LINE = RGBColor(216, 218, 220)   # #D8DADC (accent5)
DARK = RGBColor(34, 38, 44)
MUTED = RGBColor(96, 104, 116)
WHITE = RGBColor(255, 255, 255)
CARD_BG = RGBColor(248, 250, 252)

FONT_MAIN = "Arial"


def _clear_existing_slides(prs: Presentation) -> None:
    xml_slides = prs.slides._sldIdLst
    for sldId in list(xml_slides):
        rId = sldId.rId
        prs.part.drop_rel(rId)
        xml_slides.remove(sldId)


def _set_notes(slide, text: str) -> None:
    tf = slide.notes_slide.notes_text_frame
    tf.text = text.strip()


def _add_rect(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    fill: RGBColor,
    line: RGBColor | None = None,
    line_pt: float = 0.75,
    rounded: bool = True,
):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(w), Inches(h))
    if rounded and len(sh.adjustments) > 0:
        sh.adjustments[0] = 0.06
    sh.fill.solid()
    sh.fill.fore_color.rgb = fill
    if line is not None:
        sh.line.color.rgb = line
        sh.line.width = PptPt(line_pt)
    else:
        sh.line.fill.background()
    return sh


def _add_pill(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    text: str,
    fill: RGBColor = ICTU_BLUE,
    fg: RGBColor = WHITE,
    font_sz: float = 10.5,
    bold: bool = True,
    align=PP_ALIGN.CENTER,
):
    sh = _add_rect(slide, left, top, w, h, fill=fill, line=None, rounded=True)
    tf = sh.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = tf.margin_bottom = 0
    for idx, line in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.alignment = align
        r = p.add_run()
        r.text = line
        r.font.name = FONT_MAIN
        r.font.size = PptPt(font_sz)
        r.font.bold = bold
        r.font.color.rgb = fg
    return sh


def _add_slide(
    prs: Presentation,
    title: str,
    speaker_badge: str = "",
    badge_color: RGBColor = ICTU_BLUE,
    notes: str = "",
    title_sz: float = 15.8,
):
    """Add a content slide using official ICTU Layout 4 ('Nur Titel'),
    preserving the header divider (y=0.57) and bottom ICTU banner (y=5.02).
    """
    slide = prs.slides.add_slide(prs.slide_layouts[4])
    sh = slide.shapes.title
    if sh is not None:
        sh.left = Inches(0.42)
        sh.top = Inches(0.04)
        sh.width = Inches(6.76 if speaker_badge else 9.16)
        sh.height = Inches(0.48)
        sh.text = title
        sh.text_frame.word_wrap = True
        sh.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        sh.text_frame.margin_left = sh.text_frame.margin_right = 0
        sh.text_frame.margin_top = sh.text_frame.margin_bottom = 0
        for p in sh.text_frame.paragraphs:
            p.alignment = PP_ALIGN.LEFT
            for r in p.runs:
                r.font.name = FONT_MAIN
                r.font.size = PptPt(title_sz)
                r.font.bold = True
                r.font.color.rgb = ICTU_BLUE

    if speaker_badge:
        _add_pill(
            slide,
            7.30,
            0.11,
            2.32,
            0.34,
            speaker_badge,
            fill=badge_color,
            fg=WHITE,
            font_sz=9.0,
            bold=True,
        )

    if notes:
        _set_notes(slide, notes)
    return slide


def _add_section_divider(
    prs: Presentation,
    part_num: str,
    part_title: str,
    presenter_name: str,
    mssv: str,
    role_str: str,
    duration: str,
    agenda_items: List[str],
    accent: RGBColor,
    tint: RGBColor,
    notes: str = "",
):
    """Editorial 4-person section divider slide strictly inside Layout 4 safe bounds."""
    slide = prs.slides.add_slide(prs.slide_layouts[4])
    sh = slide.shapes.title
    if sh is not None:
        sh.left = Inches(0.42)
        sh.top = Inches(0.04)
        sh.width = Inches(9.16)
        sh.height = Inches(0.48)
        sh.text = f"Đồ án Học máy · Nhóm 14 · ICTU"
        sh.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        for p in sh.text_frame.paragraphs:
            p.alignment = PP_ALIGN.LEFT
            for r in p.runs:
                r.font.name = FONT_MAIN
                r.font.size = PptPt(12.5)
                r.font.bold = True
                r.font.color.rgb = MUTED

    # Left colored presenter panel
    _add_rect(slide, 0.45, 0.80, 3.20, 3.98, fill=accent, line=None, rounded=False)
    tb_l = slide.shapes.add_textbox(Inches(0.72), Inches(1.12), Inches(2.66), Inches(3.38))
    tf_l = tb_l.text_frame
    tf_l.word_wrap = True
    tf_l.margin_left = tf_l.margin_right = tf_l.margin_top = tf_l.margin_bottom = 0

    p_tag = tf_l.paragraphs[0]
    p_tag.space_after = PptPt(10)
    r_tag = p_tag.add_run()
    r_tag.text = f"PHẦN {part_num}"
    r_tag.font.name = FONT_MAIN
    r_tag.font.size = PptPt(26.0)
    r_tag.font.bold = True
    r_tag.font.color.rgb = WHITE

    p_sep = tf_l.add_paragraph()
    p_sep.space_after = PptPt(18)
    r_sep = p_sep.add_run()
    r_sep.text = "━━━━━━━━"
    r_sep.font.name = FONT_MAIN
    r_sep.font.size = PptPt(11.0)
    r_sep.font.color.rgb = RGBColor(215, 232, 248)

    p_lbl = tf_l.add_paragraph()
    p_lbl.space_after = PptPt(4)
    r_lbl = p_lbl.add_run()
    r_lbl.text = "NGƯỜI TRÌNH BÀY"
    r_lbl.font.name = FONT_MAIN
    r_lbl.font.size = PptPt(9.5)
    r_lbl.font.bold = True
    r_lbl.font.color.rgb = RGBColor(225, 238, 250)

    p_name = tf_l.add_paragraph()
    p_name.space_after = PptPt(6)
    r_name = p_name.add_run()
    r_name.text = presenter_name
    r_name.font.name = FONT_MAIN
    r_name.font.size = PptPt(18.5)
    r_name.font.bold = True
    r_name.font.color.rgb = WHITE

    p_id = tf_l.add_paragraph()
    p_id.space_after = PptPt(18)
    r_id = p_id.add_run()
    r_id.text = f"MSSV: {mssv}\n{role_str}"
    r_id.font.name = FONT_MAIN
    r_id.font.size = PptPt(11.0)
    r_id.font.color.rgb = RGBColor(240, 246, 252)

    _add_pill(
        slide,
        0.72,
        4.04,
        2.10,
        0.40,
        f"⏱  {duration}",
        fill=WHITE,
        fg=accent,
        font_sz=10.5,
        bold=True,
    )

    # Right white agenda panel
    _add_rect(slide, 3.65, 0.80, 5.90, 3.98, fill=WHITE, line=GREY_LINE, line_pt=1.0, rounded=False)
    tb_r = slide.shapes.add_textbox(Inches(4.02), Inches(1.06), Inches(5.16), Inches(0.86))
    tf_r = tb_r.text_frame
    tf_r.word_wrap = True
    tf_r.margin_left = tf_r.margin_right = tf_r.margin_top = tf_r.margin_bottom = 0
    pr = tf_r.paragraphs[0]
    rr = pr.add_run()
    rr.text = part_title
    rr.font.name = FONT_MAIN
    rr.font.size = PptPt(17.5)
    rr.font.bold = True
    rr.font.color.rgb = accent

    _add_rect(slide, 4.02, 1.94, 1.30, 0.05, fill=accent, line=None, rounded=False)

    n_items = len(agenda_items)
    step_h = 0.56 if n_items <= 4 else 0.46
    gap = 0.14 if n_items <= 4 else 0.09
    y_cur = 2.18
    for idx, ag in enumerate(agenda_items, 1):
        _add_rect(slide, 4.02, y_cur, 5.16, step_h, fill=tint, line=GREY_LINE, line_pt=0.6, rounded=True)
        _add_pill(slide, 4.14, y_cur + (step_h - 0.34) / 2, 0.44, 0.34, f"0{idx}", fill=accent, fg=WHITE, font_sz=10.0)
        tb_a = slide.shapes.add_textbox(Inches(4.70), Inches(y_cur + 0.04), Inches(4.36), Inches(step_h - 0.08))
        tf_a = tb_a.text_frame
        tf_a.word_wrap = True
        tf_a.vertical_anchor = MSO_ANCHOR.MIDDLE
        tf_a.margin_left = tf_a.margin_right = tf_a.margin_top = tf_a.margin_bottom = 0
        pa = tf_a.paragraphs[0]
        ra = pa.add_run()
        ra.text = ag
        ra.font.name = FONT_MAIN
        ra.font.size = PptPt(11.8)
        ra.font.bold = False
        ra.font.color.rgb = DARK
        y_cur += step_h + gap

    if notes:
        _set_notes(slide, notes)
    return slide


def _add_accent_card(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    title: str,
    bullets: List[str],
    accent: RGBColor = ICTU_BLUE,
    fill: RGBColor = CARD_BG,
    title_sz: float = 13.0,
    body_sz: float = 11.5,
):
    _add_rect(slide, left, top, w, h, fill=fill, line=GREY_LINE, line_pt=0.75, rounded=False)
    _add_rect(slide, left, top, 0.07, h, fill=accent, line=None, rounded=False)

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.10), Inches(w - 0.24), Inches(h - 0.16))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    p0 = tf.paragraphs[0]
    p0.space_after = PptPt(9 if h >= 2.0 else 4)
    r0 = p0.add_run()
    r0.text = title
    r0.font.name = FONT_MAIN
    r0.font.size = PptPt(title_sz)
    r0.font.bold = True
    r0.font.color.rgb = accent

    for line in bullets:
        p = tf.add_paragraph()
        p.space_after = PptPt(10 if h >= 2.0 else 3)
        r = p.add_run()
        r.text = f"•  {line}"
        r.font.name = FONT_MAIN
        r.font.size = PptPt(body_sz)
        r.font.color.rgb = DARK


def _add_kpi(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    value: str,
    label: str,
    accent: RGBColor = ICTU_GREEN,
    fill: RGBColor = GREEN_TINT,
    val_sz: float = 22.0,
    lbl_sz: float = 10.2,
):
    _add_rect(slide, left, top, w, h, fill=fill, line=accent, line_pt=1.2, rounded=True)
    tb = slide.shapes.add_textbox(Inches(left + 0.08), Inches(top + 0.04), Inches(w - 0.16), Inches(h - 0.08))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.CENTER
    r0 = p0.add_run()
    r0.text = value
    r0.font.name = FONT_MAIN
    r0.font.size = PptPt(val_sz)
    r0.font.bold = True
    r0.font.color.rgb = accent

    for ln in label.split("\n"):
        p1 = tf.add_paragraph()
        p1.alignment = PP_ALIGN.CENTER
        p1.space_before = PptPt(2)
        r1 = p1.add_run()
        r1.text = ln
        r1.font.name = FONT_MAIN
        r1.font.size = PptPt(lbl_sz)
        r1.font.color.rgb = DARK


def _add_pillar(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    num: str,
    title: str,
    points: List[str],
    formula: str,
    accent: RGBColor,
    tint: RGBColor,
):
    _add_rect(slide, left, top, w, h, fill=WHITE, line=GREY_LINE, line_pt=0.9, rounded=False)
    _add_rect(slide, left, top, w, 0.56, fill=accent, line=None, rounded=False)
    tb_h = slide.shapes.add_textbox(Inches(left + 0.12), Inches(top + 0.04), Inches(w - 0.24), Inches(0.48))
    tf_h = tb_h.text_frame
    tf_h.word_wrap = True
    tf_h.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf_h.paragraphs[0]
    r = p.add_run()
    r.text = f"{num}  {title}"
    r.font.name = FONT_MAIN
    r.font.size = PptPt(12.2)
    r.font.bold = True
    r.font.color.rgb = WHITE

    tb = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.78), Inches(w - 0.32), Inches(h - 1.54))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for idx, pt in enumerate(points):
        pp = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        pp.space_after = PptPt(14)
        rr = pp.add_run()
        rr.text = f"•  {pt}"
        rr.font.name = FONT_MAIN
        rr.font.size = PptPt(11.8)
        rr.font.color.rgb = DARK

    _add_pill(slide, left + 0.14, top + h - 0.56, w - 0.28, 0.42, formula, fill=tint, fg=accent, font_sz=10.2, bold=True)


def _add_picture_fit(
    slide,
    img_path: Path,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    border: RGBColor | None = None,
    caption: str = "",
):
    if not img_path.exists():
        return
    cap_h = 0.24 if caption else 0.0
    avail_h = max_h - cap_h
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    w, h = max_w, max_w / ratio
    if h > avail_h:
        h = avail_h
        w = avail_h * ratio
    x = left + (max_w - w) / 2.0
    y = top + (avail_h - h) / 2.0
    if border is not None:
        _add_rect(slide, x - 0.04, y - 0.04, w + 0.08, h + 0.08, fill=WHITE, line=border, line_pt=1.2, rounded=False)
    slide.shapes.add_picture(str(img_path), Inches(x), Inches(y), width=Inches(w), height=Inches(h))
    if caption:
        tb = slide.shapes.add_textbox(Inches(left), Inches(y + h + 0.04), Inches(max_w), Inches(0.22))
        tf = tb.text_frame
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = caption
        r.font.name = FONT_MAIN
        r.font.size = PptPt(9.5)
        r.font.italic = True
        r.font.color.rgb = MUTED


def _add_table(
    slide,
    left: float,
    top: float,
    w: float,
    h: float,
    headers: List[str],
    rows: List[List[str]],
    col_widths: List[float] | None = None,
    font_sz: float = 10.2,
    highlight_rows: set[int] | None = None,
):
    tbl_shape = slide.shapes.add_table(1 + len(rows), len(headers), Inches(left), Inches(top), Inches(w), Inches(h))
    tbl = tbl_shape.table
    if col_widths:
        for i, cw in enumerate(col_widths):
            tbl.columns[i].width = Inches(cw)

    for c_idx, h_txt in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = ICTU_BLUE
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = h_txt
        r.font.name = FONT_MAIN
        r.font.size = PptPt(font_sz)
        r.font.bold = True
        r.font.color.rgb = WHITE

    hl_set = highlight_rows or set()
    for r_idx, row in enumerate(rows):
        is_hl = r_idx in hl_set
        bg = GREEN_TINT if is_hl else (ICTU_LIGHT if r_idx % 2 == 1 else WHITE)
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT if c_idx == 0 else PP_ALIGN.CENTER
            r = p.add_run()
            sval = str(val)
            r.text = sval
            r.font.name = FONT_MAIN
            r.font.size = PptPt(font_sz - 0.5)
            is_pos = ("100%" in sval) or ("+" in sval and "%" in sval)
            r.font.bold = is_hl or is_pos or c_idx == 0
            r.font.color.rgb = ICTU_GREEN if (is_hl or is_pos) else (ICTU_BLUE if c_idx == 0 else DARK)


def _add_arrow_right(slide, left: float, top: float, w: float = 0.20, h: float = 0.24, color: RGBColor = ICTU_MID):
    sh = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(left), Inches(top), Inches(w), Inches(h))
    sh.fill.solid()
    sh.fill.fore_color.rgb = color
    sh.line.fill.background()


def build_pptx() -> Path:
    prs = Presentation(str(ICTU_TEMPLATE))
    _clear_existing_slides(prs)

    # ==================================================================
    # SLIDE 1: Official ICTU Cover (Layout 0 — Titelfolie)
    # ==================================================================
    s1 = prs.slides.add_slide(prs.slide_layouts[0])
    ph_title = s1.placeholders[0]
    ph_title.left = Inches(0.50)
    ph_title.top = Inches(1.62)
    ph_title.width = Inches(9.00)
    ph_title.height = Inches(1.28)
    ph_title.text = (
        "NGHIÊN CỨU MÔ HÌNH ĐỐI KHỚP SẢN PHẨM ĐA PHƯƠNG THỨC\n"
        "THÍCH NGHI VỚI NHIỄU DỮ LIỆU TRONG THƯƠNG MẠI ĐIỆN TỬ"
    )
    ph_title.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    for p in ph_title.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        p.space_after = PptPt(4)
        for r in p.runs:
            r.font.name = FONT_MAIN
            r.font.size = PptPt(19.0)
            r.font.bold = True
            r.font.color.rgb = ICTU_BLUE

    _add_rect(s1, 3.80, 3.00, 2.40, 0.05, fill=ICTU_GREEN, line=None, rounded=False)

    ph_sub = s1.placeholders[1]
    ph_sub.left = Inches(0.75)
    ph_sub.top = Inches(3.18)
    ph_sub.width = Inches(8.50)
    ph_sub.height = Inches(1.75)
    ph_sub.text = (
        "Kiến trúc đề xuất: NAM-PM v2.5  (Noise-Adaptive Multimodal Product Matching)\n"
        "Học phần: Học máy   |   GVHD: TS. Trần Quang Quý   |   ICTU 2026\n\n"
        "Nhóm 14:  Dương Công Lực · Lê Thanh An · Lê Mạnh Thắng · Nguyễn Tuấn Vũ"
    )
    for idx, p in enumerate(ph_sub.text_frame.paragraphs):
        p.alignment = PP_ALIGN.CENTER
        p.space_after = PptPt(4)
        for r in p.runs:
            r.font.name = FONT_MAIN
            r.font.size = PptPt(13.0 if idx == 0 else (11.5 if idx == 1 else 12.0))
            r.font.bold = idx in (0, 3)
            r.font.color.rgb = ICTU_GREEN if idx == 0 else (ICTU_BLUE if idx == 3 else DARK)

    _set_notes(
        s1,
        "[Lượt 1 — Dương Công Lực mở đầu — 30 giây]\n"
        "Em xin kính chào thầy TS. Trần Quang Quý và các bạn. Hôm nay Nhóm 14 xin trình bày báo cáo đồ án Học máy: "
        "'Nghiên cứu mô hình đối khớp sản phẩm đa phương thức thích nghi với nhiễu dữ liệu trong thương mại điện tử' — "
        "hệ thống NAM-PM v2.5. Bài báo cáo được chia làm 4 phần nối tiếp, mỗi thành viên sẽ lên trình bày trọn vẹn 1 phần của mình.",
    )

    # ==================================================================
    # SLIDE 2: Phân công 4 phần trình bày nối tiếp (Overview Map)
    # ==================================================================
    s2 = _add_slide(
        prs,
        "Nội dung báo cáo & Phân công 4 lượt nối tiếp (Nhóm 14)",
        notes=(
            "[Lượt 1 — Dương Công Lực giới thiệu bố cục — 30 giây]\n"
            "Mỗi thành viên của Nhóm 14 sẽ lên trình bày đúng 1 lượt liên mạch từ đầu đến cuối:\n"
            "- Phần 1 (Slide 3–7): Em là Dương Công Lực — Đặt vấn đề và kiến trúc NAM-PM v2.5.\n"
            "- Phần 2 (Slide 8–12): Bạn Lê Thanh An (Trưởng nhóm) — Kiểm toán dữ liệu và Stress-test nhiễu đầu vào.\n"
            "- Phần 3 (Slide 13–16): Bạn Lê Mạnh Thắng — Nhiễu nhãn, phân tích lỗi và kiểm chứng 8 miền OOD.\n"
            "- Phần 4 (Slide 17–22): Bạn Nguyễn Tuấn Vũ — Ứng dụng thực tế Shopee/Lazada, tự học liên tục, chạy Demo sống và tổng kết."
        ),
    )

    team_cards = [
        ("LƯỢT 1", "Dương Công Lực", "DTC235200479 · Thành viên", "Slide 3 – 7", "~4 phút",
         ["Đặt vấn đề & 4 dạng nhiễu", "Cơ sở lý thuyết CLIP", "Kiến trúc lõi QCA-Gate", "Nâng cấp v2.5 (5 tầng)"],
         ICTU_BLUE, ICTU_LIGHT),
        ("LƯỢT 2", "Lê Thanh An", "DTC235200003 · Trưởng nhóm", "Slide 8 – 12", "~3,5 phút",
         ["Dữ liệu & 0% rò rỉ", "So sánh 8 mô hình (CI)", "Stress-test 0% → 50%", "Hành vi cổng QCA-Gate"],
         ICTU_GREEN, GREEN_TINT),
        ("LƯỢT 3", "Lê Mạnh Thắng", "DTC235200866 · Thành viên", "Slide 13 – 16", "~3 phút",
         ["Chống nhiễu nhãn 30%", "Phân tích lỗi & 4 Case", "Sàn Lazada VN 2024", "8 miền OOD chống học vẹt"],
         ICTU_GOLD, GOLD_TINT),
        ("LƯỢT 4", "Nguyễn Tuấn Vũ", "DTC235200996 · Thành viên", "Slide 17 – 22", "~4,5 phút",
         ["Web Workbench & Gom cụm", "Extension v2.3 & Tự học", "Tiến độ 5 giai đoạn", "Kết luận + Demo sống"],
         ICTU_MID, ICTU_LIGHT),
    ]
    for i, (turn, name, sub, srange, dur, items, acc, tint) in enumerate(team_cards):
        lx = 0.42 + i * 2.34
        _add_rect(s2, lx, 0.80, 2.16, 3.44, fill=WHITE, line=acc, line_pt=1.2, rounded=False)
        _add_rect(s2, lx, 0.80, 2.16, 0.42, fill=acc, line=None, rounded=False)
        tb_top = s2.shapes.add_textbox(Inches(lx + 0.08), Inches(0.84), Inches(2.00), Inches(0.34))
        tf_top = tb_top.text_frame
        tf_top.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf_top.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        r = p.add_run()
        r.text = f"{turn}  ·  {srange}"
        r.font.name = FONT_MAIN
        r.font.size = PptPt(10.0)
        r.font.bold = True
        r.font.color.rgb = WHITE

        tb_n = s2.shapes.add_textbox(Inches(lx + 0.10), Inches(1.30), Inches(1.96), Inches(0.62))
        tf_n = tb_n.text_frame
        tf_n.word_wrap = True
        pn = tf_n.paragraphs[0]
        pn.alignment = PP_ALIGN.CENTER
        rn = pn.add_run()
        rn.text = name
        rn.font.name = FONT_MAIN
        rn.font.size = PptPt(13.0)
        rn.font.bold = True
        rn.font.color.rgb = acc
        ps = tf_n.add_paragraph()
        ps.alignment = PP_ALIGN.CENTER
        rs = ps.add_run()
        rs.text = sub
        rs.font.name = FONT_MAIN
        rs.font.size = PptPt(8.5)
        rs.font.color.rgb = MUTED

        _add_rect(s2, lx + 0.18, 1.98, 1.80, 0.03, fill=GREY_LINE, line=None, rounded=False)

        tb_b = s2.shapes.add_textbox(Inches(lx + 0.14), Inches(2.10), Inches(1.88), Inches(1.52))
        tf_b = tb_b.text_frame
        tf_b.word_wrap = True
        tf_b.margin_left = tf_b.margin_right = tf_b.margin_top = tf_b.margin_bottom = 0
        for idx, it in enumerate(items):
            pi = tf_b.paragraphs[0] if idx == 0 else tf_b.add_paragraph()
            pi.space_after = PptPt(9)
            ri = pi.add_run()
            ri.text = f"•  {it}"
            ri.font.name = FONT_MAIN
            ri.font.size = PptPt(10.2)
            ri.font.color.rgb = DARK

        _add_pill(s2, lx + 0.34, 3.74, 1.48, 0.34, f"⏱  {dur}", fill=tint, fg=acc, font_sz=9.8)
        if i < 3:
            _add_arrow_right(s2, lx + 2.18, 2.38, 0.15, 0.22, color=ICTU_MID)

    _add_pill(
        s2, 0.42, 4.42, 9.16, 0.44,
        "Tổng thời lượng:  ~15 phút thuyết trình (4 lượt nối tiếp)  +  3 phút Demo trực tiếp  +  Hỏi đáp (Q&A)",
        fill=ICTU_LIGHT, fg=ICTU_BLUE, font_sz=10.8,
    )

    # ==================================================================
    # PHẦN 1 — DƯƠNG CÔNG LỰC (Slide 3 → 7)
    # ==================================================================
    BADGE_P1 = "PHẦN 1 · DƯƠNG CÔNG LỰC"
    _add_section_divider(
        prs, "01",
        "Đặt vấn đề, Cơ sở lý thuyết\n& Kiến trúc đề xuất NAM-PM v2.5",
        "Dương Công Lực", "DTC235200479", "Thành viên · Kiến trúc lõi", "~4 phút",
        [
            "Đặt vấn đề & 4 dạng nhiễu thực tế trên TMĐT",
            "Cơ sở lý thuyết nền tảng (CLIP, GMU, SCE)",
            "Kiến trúc lõi NAM-PM & Cơ chế cổng QCA-Gate",
            "Nâng cấp kiến trúc thực chiến NAM-PM v2.5 (5 tầng)",
        ],
        ICTU_BLUE, ICTU_LIGHT,
        notes="[Dương Công Lực — 15 giây]\nEm xin phép bắt đầu Phần 1: Đặt vấn đề, nền tảng lý thuyết và thiết kế kiến trúc NAM-PM v2.5.",
    )

    # Slide 4: Đặt vấn đề & 4 dạng nhiễu TMĐT
    s4 = _add_slide(
        prs,
        "1.1. Đặt vấn đề & 4 dạng nhiễu thực tế TMĐT",
        BADGE_P1, ICTU_BLUE,
        notes=(
            "[Dương Công Lực — 1 phút]\n"
            "Trên Shopee, Lazada, Amazon, cùng 1 sản phẩm vật lý bị hàng chục shop đăng với ảnh đóng khung khuyến mãi, ảnh mờ, "
            "tiêu đề spam SEO, thiếu chữ hoặc gán nhãn sai. Ghép nối tĩnh giữ trọng số cố định nên chỉ cần 1 kênh bẩn là kéo sai cả cặp. "
            "Nhóm mô phỏng trực tiếp 4 dạng nhiễu này lên pixel ảnh RGB và chuỗi tiêu đề gốc (không cộng nhiễu giả lên vector)."
        ),
    )
    _add_picture_fit(s4, FIGURES_DIR / "fig2_noise_examples.png", 0.36, 0.68, 9.28, 2.75)

    noise_tags = [
        ("1. Nhiễu Hình ảnh", "Banner KM · Mờ\nChe khuất · Mất ảnh", ICTU_GOLD, GOLD_TINT),
        ("2. Nhiễu Văn bản", "Spam SEO · Mất từ\nChính tả · Thiếu chữ", ICTU_BLUE, ICTU_LIGHT),
        ("3. Lệch pha chéo", "Đứt gãy ngữ nghĩa\nẢnh ↔ Tiêu đề", ICTU_GREEN, GREEN_TINT),
        ("4. Nhiễu Nhãn", "10%–30% cặp Train\nbị gán sai nhãn", ICTU_RED, RED_TINT),
    ]
    for i, (nt, nb, acc, tint) in enumerate(noise_tags):
        lx = 0.42 + i * 2.34
        _add_rect(s4, lx, 3.58, 2.16, 1.24, fill=tint, line=acc, line_pt=1.1, rounded=True)
        tb = s4.shapes.add_textbox(Inches(lx + 0.08), Inches(3.64), Inches(2.00), Inches(1.12))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        p0.space_after = PptPt(4)
        r0 = p0.add_run()
        r0.text = nt
        r0.font.name = FONT_MAIN
        r0.font.size = PptPt(11.3)
        r0.font.bold = True
        r0.font.color.rgb = acc
        for ln in nb.split("\n"):
            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ln
            r.font.name = FONT_MAIN
            r.font.size = PptPt(10.3)
            r.font.color.rgb = DARK

    # Slide 5: Cơ sở lý thuyết nền tảng
    s5 = _add_slide(
        prs,
        "1.2. Cơ sở lý thuyết nền tảng",
        BADGE_P1, ICTU_BLUE,
        notes=(
            "[Dương Công Lực — 55 giây]\n"
            "Đề tài kế thừa 3 trụ cột khoa học: (1) Không gian chung 512 chiều CLIP (Radford et al., ICML 2021) và chưng cất đa ngôn ngữ "
            "cho tiếng Việt (Reimers & Gurevych, EMNLP 2020); (2) Hợp nhất có cổng GMU, Trusted Multi-View và Modality Dropout để trọng số "
            "tự thay đổi theo từng mẫu; (3) Symmetric Cross-Entropy và Early-Learning để không ghi nhớ nhãn sai."
        ),
    )
    _add_pillar(
        s5, 0.42, 0.78, 2.90, 4.02, "01", "CLIP & Đa ngôn ngữ",
        [
            "Ảnh & chữ chung không gian 512 chiều [12, 20]",
            "Đo nhất quán nội tại (s_IT) & chéo (s_c)",
            "Chưng cất đa ngôn ngữ cho tiếng Việt [18]",
        ],
        "e_I, e_T ∈ R^512 (L2-norm)",
        ICTU_BLUE, ICTU_LIGHT,
    )
    _add_pillar(
        s5, 3.55, 0.78, 2.90, 4.02, "02", "Hợp nhất có cổng",
        [
            "Trọng số động theo từng mẫu (GMU, TMC) [13, 14]",
            "Modality Dropout chống mất phương thức [21]",
            "Cấp tín hiệu chất lượng không cần nhãn",
        ],
        "h = g_img·h_I + g_txt·h_T",
        ICTU_GREEN, GREEN_TINT,
    )
    _add_pillar(
        s5, 6.68, 0.78, 2.90, 4.02, "03", "Chống nhiễu nhãn",
        [
            "BCE dễ ghi nhớ nhãn sai (memorization) [7, 10]",
            "Symmetric Cross-Entropy có cận trên [9]",
            "Hạ trọng số mẫu loss cao sau Warmup [8, 22]",
        ],
        "L_SCE = α·BCE + β·RCE",
        ICTU_GOLD, GOLD_TINT,
    )

    # Slide 6: Kiến trúc lõi NAM-PM
    s6 = _add_slide(
        prs,
        "1.3. Kiến trúc lõi NAM-PM & Cơ chế QCA-Gate",
        BADGE_P1, ICTU_BLUE,
        notes=(
            "[Dương Công Lực — 1 phút]\n"
            "Kiến trúc lõi NAM-PM tính 12 tín hiệu chất lượng nội tại không cần nhãn (6 ảnh: Laplacian mờ, bão hòa viền 18% bắt banner, "
            "ảnh phẳng...; 6 chữ: tỷ lệ spam SEO, độ dài, mã số...). Bộ cổng QCA-Gate đọc 34 đặc trưng chẩn đoán để sinh trọng số mềm "
            "(g_img, g_txt) và cổng cầu nối g_cross, huấn luyện với Modality Dropout (28% ảnh + 28% chữ) cùng hàm mất mát NAM-Loss."
        ),
    )
    _add_picture_fit(s6, FIGURES_DIR / "nampm_architecture.png", 0.35, 0.66, 9.30, 3.72)
    badges_s6 = [
        ("12 tín hiệu không nhãn (<1 ms)", ICTU_BLUE, ICTU_LIGHT),
        ("QCA-Gate động (g_img, g_txt)", ICTU_GREEN, GREEN_TINT),
        ("Cross-Modal Bridge (ảnh ↔ chữ)", ICTU_GOLD, GOLD_TINT),
        ("NAM-Loss (α=0,65 · β=0,35)", ICTU_MID, ICTU_LIGHT),
    ]
    for i, (txt, acc, tint) in enumerate(badges_s6):
        _add_pill(s6, 0.42 + i * 2.34, 4.46, 2.16, 0.38, txt, fill=tint, fg=acc, font_sz=9.8)

    # Slide 7: Nâng cấp kiến trúc thực chiến NAM-PM v2.5 (5 tầng)
    s7 = _add_slide(
        prs,
        "1.4. Nâng cấp thực chiến: Kiến trúc NAM-PM v2.5 (5 tầng)",
        BADGE_P1, ICTU_BLUE,
        notes=(
            "[Dương Công Lực — 1 phút + Chuyển lời sang Lê Thanh An]\n"
            "Khi triển khai thực tế lên Shopee/Lazada, nhóm tiếp tục nâng cấp lên NAM-PM v2.5 gồm 5 tầng: bổ sung RapidOCR đọc chữ bao bì "
            "khi tiêu đề toàn spam, Cross-Encoder mmarco-mMiniLMv2 so khớp từng từ chéo, rút gọn mạng NAM-PM v2 từ 1,13 triệu xuống 139 nghìn "
            "tham số để chống học vẹt, thêm bộ kiểm định Thương hiệu/SKU/Combo, và vòng lặp Tự học Liên tục có Diagonal Fisher EWC.\n"
            "→ CHUYỂN LƯỢT: Sau đây bạn Lê Thanh An sẽ trình bày Phần 2 về kiểm toán dữ liệu và các bài Stress-test nhiễu đầu vào."
        ),
    )
    stages = [
        ("TẦNG 1", "Truy xuất vector", "CLIP ViT-B/32\n+ mCLIP 512-d\nKho 1.680+ SP", ICTU_BLUE, ICTU_LIGHT),
        ("TẦNG 2", "OCR & Chéo", "RapidOCR bao bì\n+ Cross-Encoder\nmmarco-mMiniLM", ICTU_MID, ICTU_LIGHT),
        ("TẦNG 3", "NAM-PM v2", "QCA-Gate + Temp.\n139K tham số\nCảnh báo OOD", ICTU_GREEN, GREEN_TINT),
        ("TẦNG 4", "Kiểm định SKU", "Hãng Zero-Shot\nModel · Dung tích\nCombo x2 / x3", ICTU_GOLD, GOLD_TINT),
        ("TẦNG 5", "Tự học liên tục", "Live Data Lake\nFisher EWC + Replay\nCloud HF Sync", ICTU_RED, RED_TINT),
    ]
    for i, (st_tag, st_name, st_desc, acc, tint) in enumerate(stages):
        lx = 0.38 + i * 1.88
        _add_rect(s7, lx, 0.80, 1.72, 1.98, fill=tint, line=acc, line_pt=1.2, rounded=True)
        _add_pill(s7, lx + 0.14, 0.90, 1.44, 0.30, st_tag, fill=acc, fg=WHITE, font_sz=9.5)
        tb = s7.shapes.add_textbox(Inches(lx + 0.08), Inches(1.28), Inches(1.56), Inches(1.42))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p0 = tf.paragraphs[0]
        p0.alignment = PP_ALIGN.CENTER
        p0.space_after = PptPt(5)
        r0 = p0.add_run()
        r0.text = st_name
        r0.font.name = FONT_MAIN
        r0.font.size = PptPt(11.0)
        r0.font.bold = True
        r0.font.color.rgb = acc
        for ln in st_desc.split("\n"):
            p = tf.add_paragraph()
            p.alignment = PP_ALIGN.CENTER
            r = p.add_run()
            r.text = ln
            r.font.name = FONT_MAIN
            r.font.size = PptPt(9.6)
            r.font.color.rgb = DARK
        if i < 4:
            _add_arrow_right(s7, lx + 1.73, 1.66, 0.14, 0.22, color=ICTU_MID)

    _add_accent_card(
        s7, 0.42, 3.00, 4.44, 1.80,
        "NAM-PM v1 (Nghiên cứu gốc)",
        [
            "1,13M tham số (dễ quá khớp miền hẹp)",
            "Chưa có OCR bao bì & Cross-Encoder",
            "Lỗi cặp combo (3 chai vs 1 chai) & khác hãng",
        ],
        accent=ICTU_RED, fill=RED_TINT, title_sz=12.5, body_sz=11.0,
    )
    _add_accent_card(
        s7, 5.14, 3.00, 4.44, 1.80,
        "NAM-PM v2.5 (Bản thực chiến)",
        [
            "Giảm 8,1× tham số (139K) + Temperature Scaling",
            "RapidOCR thông minh + Brand/SKU/Combo Verifier",
            "Tự học liên tục (+8 cặp) + Holdout Gate an toàn",
        ],
        accent=ICTU_GREEN, fill=GREEN_TINT, title_sz=12.5, body_sz=11.0,
    )

    # ==================================================================
    # PHẦN 2 — LÊ THANH AN (Slide 8 → 12)
    # ==================================================================
    BADGE_P2 = "PHẦN 2 · LÊ THANH AN"
    _add_section_divider(
        prs, "02",
        "Kiểm toán dữ liệu\n& Stress-Test nhiễu đầu vào",
        "Lê Thanh An", "DTC235200003", "Trưởng nhóm · Dữ liệu & Thực nghiệm", "~3,5 phút",
        [
            "Bộ dữ liệu ABO / Lazada VN & Kiểm toán 0% rò rỉ",
            "So sánh 8 mô hình trên tập sạch (95% Bootstrap CI)",
            "Stress-Test nhiễu đầu vào đa kịch bản (0% → 50%)",
            "Điểm nhấn: Cơ chế tự đảo trọng số của QCA-Gate",
        ],
        ICTU_GREEN, GREEN_TINT,
        notes="[Lê Thanh An — 15 giây]\nCảm ơn bạn Lực. Tiếp theo em xin trình bày Phần 2: Quy trình kiểm toán dữ liệu chống rò rỉ và các thực nghiệm nhiễu đầu vào.",
    )

    # Slide 9: Bộ dữ liệu thực nghiệm & Kiểm toán 0% rò rỉ
    s9 = _add_slide(
        prs,
        "2.1. Bộ dữ liệu thực nghiệm & Kiểm toán 0% rò rỉ",
        BADGE_P2, ICTU_GREEN,
        notes=(
            "[Lê Thanh An — 1 phút]\n"
            "Nhóm tách dữ liệu theo item_id thay vì tách ngẫu nhiên theo cặp để tránh rò rỉ. Khi kiểm toán bộ ABO gốc, "
            "chúng em phát hiện và loại bỏ 33 item_id trùng giữa train và test, đưa độ giao thoa về đúng 0%. "
            "Ngoài 400 cặp Lazada VN Zero-Shot, ở bản v2.5 nhóm mở rộng thêm kho 1.489 sản phẩm thật Lazada VN (25.508 cặp) để chống học vẹt."
        ),
    )
    _add_pill(
        s9, 0.42, 0.74, 4.10, 0.50,
        "Kiểm toán ABO: Loại 33 mã trùng → 0% rò rỉ",
        fill=RED_TINT, fg=ICTU_RED, font_sz=10.2,
    )
    _add_table(
        s9, 0.42, 1.38, 4.10, 2.74,
        ["Tập dữ liệu", "Số cặp", "Đặc điểm"],
        [
            ["ABO Train", "16.000", "11.291 SP · Khớp scaler"],
            ["ABO Val", "2.048", "Chọn ngưỡng F1 tối ưu"],
            ["ABO Test", "7.812", "1.318 Hard Negatives"],
            ["Lazada VN '24", "400", "200 SP · Zero-Shot"],
            ["Lazada VN v2", "25.508", "1.489 SP · Tách SP"],
        ],
        col_widths=[1.26, 0.80, 2.04],
        font_sz=9.8,
        highlight_rows={4},
    )
    _add_pill(
        s9, 0.42, 4.28, 4.10, 0.48,
        "GPU: NVIDIA RTX 4050 · Peak VRAM v2.5: 1,70 GB",
        fill=ICTU_LIGHT, fg=ICTU_BLUE, font_sz=9.8,
    )
    _add_picture_fit(s9, FIGURES_DIR / "fig1_eda_dataset.png", 4.62, 0.68, 5.04, 4.16)

    # Slide 10: Kết quả 1 — Benchmark 8 mô hình tập sạch
    s10 = _add_slide(
        prs,
        "2.2. Kết quả 1: So sánh 8 mô hình trên tập sạch (95% CI)",
        BADGE_P2, ICTU_GREEN,
        notes=(
            "[Lê Thanh An — 50 giây]\n"
            "Trên 7.812 cặp kiểm thử sạch ABO, NAM-PM Full đạt F1 = 0,9643 (95% CI [0,9599; 0,9681]) và ROC-AUC = 0,9926, "
            "vượt có ý nghĩa thống kê toàn bộ các mô hình đơn phương thức và ghép nối tĩnh Naive Fusion (0,9533). "
            "Lưu ý TF-IDF (0,9901) chỉ cao trên ABO sạch vì tiêu đề vế phải trích nguyên cửa sổ từ vế trái — ra thực tế bị spam hay mất chữ sẽ gãy ngay."
        ),
    )
    _add_picture_fit(s10, FIGURES_DIR / "fig3_clean_benchmark.png", 0.34, 0.70, 6.08, 4.14)
    _add_kpi(s10, 6.56, 0.78, 3.00, 1.04, "F1 = 0,9643", "ROC-AUC 0,9926 · 95% CI", ICTU_GREEN, GREEN_TINT, val_sz=23.5)
    _add_kpi(s10, 6.56, 1.98, 3.00, 1.00, "+1,1% → +10,6%", "Vượt Naive & đơn phương thức", ICTU_BLUE, ICTU_LIGHT, val_sz=20.5)
    _add_kpi(s10, 6.56, 3.12, 3.00, 0.94, "0,007 ms / cặp", "Chuỗi Ablation tăng đều", ICTU_GOLD, GOLD_TINT, val_sz=19.5)
    tb10 = s10.shapes.add_textbox(Inches(6.56), Inches(4.18), Inches(3.02), Inches(0.68))
    tf10 = tb10.text_frame
    tf10.word_wrap = True
    p10 = tf10.paragraphs[0]
    r10 = p10.add_run()
    r10.text = "*TF-IDF cao ở ABO sạch do trùng cửa sổ từ, gãy khi spam / mất chữ / tiếng Việt."
    r10.font.name = FONT_MAIN
    r10.font.size = PptPt(9.4)
    r10.font.italic = True
    r10.font.color.rgb = MUTED

    # Slide 11: Kết quả 2 — Stress-Test nhiễu đầu vào 0% → 50%
    s11 = _add_slide(
        prs,
        "2.3. Kết quả 2: Stress-Test nhiễu đầu vào (0% → 50%)",
        BADGE_P2, ICTU_GREEN,
        notes=(
            "[Lê Thanh An — 50 giây]\n"
            "Ở cả 3 kịch bản nhiễu tăng dần từ 0% lên 50%, đường NAM-PM luôn nằm trên cùng và phẳng nhất. "
            "Tại mức 50% nhiễu hỗn hợp, Naive Fusion tụt còn 0,8835, trong khi NAM-PM giữ vững 0,9458 (+6,23% so với Naive "
            "và +3,52% so với đối chứng M4b Naive+NoiseAug) — chứng minh phần thắng đến trực tiếp từ kiến trúc QCA-Gate."
        ),
    )
    _add_picture_fit(s11, FIGURES_DIR / "fig4_input_noise_curves.png", 0.35, 0.68, 9.30, 3.02)
    _add_kpi(s11, 0.42, 3.82, 2.92, 0.98, "0,9458 (+6,23%)", "Nhiễu hỗn hợp 50%", ICTU_GREEN, GREEN_TINT, val_sz=20.0)
    _add_kpi(s11, 3.54, 3.82, 2.92, 0.98, "0,9575 (+3,00%)", "Nhiễu Hình ảnh 50%", ICTU_BLUE, ICTU_LIGHT, val_sz=20.0)
    _add_kpi(s11, 6.66, 3.82, 2.92, 0.98, "0,9292 (+9,65%)", "Nhiễu Văn bản 50%", ICTU_GOLD, GOLD_TINT, val_sz=20.0)

    # Slide 12: Điểm nhấn cốt lõi — Cơ chế tự điều chỉnh trọng số QCA-Gate
    s12 = _add_slide(
        prs,
        "2.4. Điểm nhấn: Tự điều chỉnh trọng số QCA-Gate",
        BADGE_P2, ICTU_GREEN,
        notes=(
            "[Lê Thanh An — 55 giây + Chuyển lời sang Lê Mạnh Thắng]\n"
            "Đây là biểu đồ chứng minh trực quan nhất: khi ảnh dính Banner khuyến mãi hoặc mất ảnh, QCA-Gate hạ trọng số ảnh xuống "
            "17,4%–17,6% và dồn 82,6% sang văn bản. Ngược lại khi tiêu đề bị Spam SEO hoặc thiếu chữ, cổng đẩy trọng số ảnh lên "
            "71,0%–91,7%, vượt Naive tới +30,02% F1 và vượt cả Image-Only nhờ Cross-Modal Bridge.\n"
            "→ CHUYỂN LƯỢT: Tiếp theo, bạn Lê Mạnh Thắng sẽ trình bày Phần 3 về khả năng chống nhiễu nhãn, phân tích lỗi và kiểm thử đa miền OOD."
        ),
    )
    _add_picture_fit(s12, FIGURES_DIR / "fig5_adaptive_gate_behavior.png", 0.32, 0.66, 6.42, 4.20)
    _add_kpi(s12, 6.86, 0.78, 2.70, 1.15, "+30,02% F1", "Spam SEO (0,8925 vs 0,5922)", ICTU_GREEN, GREEN_TINT, val_sz=22.5)
    _add_kpi(s12, 6.86, 2.12, 2.70, 1.15, "g_img ↓ 17,4%", "Banner KM → dồn 82,6% chữ", ICTU_GOLD, GOLD_TINT, val_sz=22.0)
    _add_kpi(s12, 6.86, 3.46, 2.70, 1.24, "g_img ↑ 91,7%", "Thiếu chữ → vượt Image-Only\nnhờ Cross-Modal Bridge", ICTU_BLUE, ICTU_LIGHT, val_sz=21.5)

    # ==================================================================
    # PHẦN 3 — LÊ MẠNH THẮNG (Slide 13 → 16)
    # ==================================================================
    BADGE_P3 = "PHẦN 3 · LÊ MẠNH THẮNG"
    _add_section_divider(
        prs, "03",
        "Chống nhiễu nhãn, Phân tích lỗi\n& Kiểm chứng 8 miền OOD Việt Nam",
        "Lê Mạnh Thắng", "DTC235200866", "Thành viên · Đánh giá & Phân tích lỗi", "~3 phút",
        [
            "Chống chịu nhiễu nhãn huấn luyện (0% → 30%)",
            "Phân tích lỗi & 4 Tình huống thực tế (Case Studies)",
            "Kiểm chứng sàn Lazada VN (Zero-Shot & 1.489 SP)",
            "Chống học vẹt trên 8 miền OOD hoàn toàn mới (v2.5)",
        ],
        ICTU_GOLD, GOLD_TINT,
        notes="[Lê Mạnh Thắng — 15 giây]\nCảm ơn bạn An. Tiếp theo em xin trình bày Phần 3 về khả năng chịu nhiễu nhãn, phân tích các ca lỗi thực tế và kiểm chứng tổng quát hóa đa miền.",
    )

    # Slide 14: Chống chịu nhiễu nhãn huấn luyện 0% → 30%
    s14 = _add_slide(
        prs,
        "3.1. Kết quả 3: Chống chịu nhiễu nhãn (0% → 30%)",
        BADGE_P3, ICTU_GOLD,
        notes=(
            "[Lê Mạnh Thắng — 45 giây]\n"
            "Khi đảo ngược ngẫu nhiên tới 30% nhãn tập Train (kết hợp 30% nhiễu đầu vào), Naive BCE suy giảm mạnh vì học thuộc nhãn sai. "
            "Nhờ Symmetric Cross-Entropy và Warmup Confidence Re-weighting sau 4 epoch đầu, NAM-PM giữ vững F1 = 0,9233 (+3,47% so với Naive BCE)."
        ),
    )
    _add_picture_fit(s14, FIGURES_DIR / "fig6_label_noise_robustness.png", 0.35, 0.68, 9.30, 2.84)
    _add_table(
        s14, 0.55, 3.62, 8.90, 1.18,
        ["Nhiễu nhãn Train", "Naive BCE (Mix 30%)", "NAM-PM SCE (Mix 30%)", "Cải thiện"],
        [
            ["0% (Sạch)", "0,9065", "0,9528", "+4,63%"],
            ["20% nhãn sai", "0,8910", "0,9404", "+4,94%"],
            ["30% nhãn sai", "0,8886", "0,9233", "+3,47%"],
        ],
        col_widths=[2.10, 2.30, 2.50, 2.00],
        font_sz=10.5,
        highlight_rows={2},
    )

    # Slide 15: Phân tích lỗi & 4 Case Studies
    s15 = _add_slide(
        prs,
        "3.2. Phân tích lỗi & 4 Tình huống thực tế (Case Studies)",
        BADGE_P3, ICTU_GOLD,
        notes=(
            "[Lê Mạnh Thắng — 55 giây]\n"
            "NAM-PM tăng +5,79% ở cặp dương và +3,11% ở cặp khó cùng hãng. Trên 4 cặp thật, mô hình phục hồi hoàn hảo ảnh dính Banner "
            "(hạ ảnh còn 8%) và tiêu đề Spam SEO (đẩy ảnh 75%). Riêng ca lỗi trung thực số 4 ở bản v1 (Combo 3 chai vs 1 chai dầu xả) "
            "đã được nhóm khắc phục triệt để trong bản v2.5 bằng bộ kiểm định Brand / SKU / Combo kết hợp OCR bao bì."
        ),
    )
    _add_picture_fit(s15, FIGURES_DIR / "fig7_error_analysis_confusion_calibration.png", 0.30, 0.66, 4.44, 3.72)
    _add_picture_fit(s15, FIGURES_DIR / "fig8_case_studies.png", 4.80, 0.66, 4.90, 3.72)
    _add_pill(
        s15, 0.42, 4.46, 4.95, 0.38,
        "✓ Phục hồi Banner (g_img = 8%) · Spam SEO (75%) · Cặp khó +3,1%",
        fill=GREEN_TINT, fg=ICTU_GREEN, font_sz=9.5,
    )
    _add_pill(
        s15, 5.48, 4.46, 4.10, 0.38,
        "✓ Ca lỗi v1 (Combo 3 vs 1) → Đã vá ở v2.5 (SKU/Combo)",
        fill=ICTU_LIGHT, fg=ICTU_BLUE, font_sz=9.5,
    )

    # Slide 16: Kiểm chứng sàn VN & 8 miền OOD (v1 vs v2.5)
    s16 = _add_slide(
        prs,
        "3.3. Kiểm chứng sàn Việt Nam & 8 miền OOD (v2.5)",
        BADGE_P3, ICTU_GOLD,
        notes=(
            "[Lê Mạnh Thắng — 1 phút 10 giây + Chuyển lời sang Nguyễn Tuấn Vũ]\n"
            "Ngoài Zero-Shot Lazada VN 2024 (AUC 0,9099 vs Naive sụp 0,4586), nhóm chạy kiểm định nghiêm ngặt chống học vẹt cho bản v2.5: "
            "(1) Tách theo sản phẩm chưa từng thấy trên 1.489 SP Lazada VN: AUC đạt 0,9966, F1 = 0,9624; "
            "(2) Bỏ hẳn toàn bộ ngành hàng electronic khỏi Train (LOCO): v2.5 vẫn đạt F1 = 0,9315 (+9,05% so với v1); "
            "(3) Kiểm thử 64 cặp thuộc 8 miền OOD hoàn toàn mới (PC, Smartphone, Giày, Thực phẩm, TPCN, Xe máy, Văn phòng, Gia dụng): "
            "v1 bị sụp còn F1 0,3243, còn v2.5 nhảy vọt lên F1 = 0,9841 (Precision 100%, Sibling FPR = 0%!).\n"
            "→ CHUYỂN LƯỢT: Sau đây bạn Nguyễn Tuấn Vũ sẽ trình bày ứng dụng thực tế, cơ chế tự học liên tục và chạy Demo sống."
        ),
    )
    _add_picture_fit(s16, FIGURES_DIR / "fig9_vn_lazada_zeroshot.png", 0.30, 0.68, 4.82, 3.60)
    _add_table(
        s16, 5.20, 0.78, 4.42, 2.74,
        ["Kịch bản kiểm chứng", "v1 / Naive", "NAM-PM v2.5", "Chênh lệch"],
        [
            ["Lazada VN Zero-Shot\n(400 cặp, AUC)", "0,4586", "0,9099", "+45,1%"],
            ["Unseen Lazada 1.489 SP\n(F1 · AUC)", "0,8212", "0,9624\n(0,9966)", "+14,1%"],
            ["LOCO ngành electronic\n(3.590 cặp, F1)", "0,8410", "0,9315", "+9,1%"],
            ["8 miền OOD hoàn toàn mới\n(64 cặp, F1)", "0,3243", "0,9841\n(P=100%)", "+66,0%"],
        ],
        col_widths=[1.72, 0.85, 1.02, 0.83],
        font_sz=9.0,
        highlight_rows={3},
    )
    _add_pill(
        s16, 5.20, 3.68, 4.42, 0.56,
        "Sibling FPR trên 8 miền OOD:  v1 = 93,8%  →  v2.5 = 0,0%\nECE hiệu chỉnh xác suất:  0,715  →  0,016",
        fill=GREEN_TINT, fg=ICTU_GREEN, font_sz=9.3,
    )
    _add_pill(
        s16, 0.42, 4.42, 9.16, 0.44,
        "✓  Gom cụm khử trùng lặp 33 tin đa sàn có nhiễu:   NAM-PM v2.5 đạt F1 = 100,0% · ARI = 1,000  (vs Naive 78,4%)",
        fill=ICTU_LIGHT, fg=ICTU_BLUE, font_sz=10.3,
    )

    # ==================================================================
    # PHẦN 4 — NGUYỄN TUẤN VŨ (Slide 17 → 22 + DEMO)
    # ==================================================================
    BADGE_P4 = "PHẦN 4 · NGUYỄN TUẤN VŨ"
    _add_section_divider(
        prs, "04",
        "Ứng dụng thực tế Shopee/Lazada,\nTự học Liên tục & Demo trực tiếp",
        "Nguyễn Tuấn Vũ", "DTC235200996", "Thành viên · Ứng dụng & Demo", "~4,5 phút + Demo",
        [
            "Web Workbench NAM-PM v2.5 & Gom cụm đa sàn",
            "Tiện ích Chrome Shopee/Lazada & Tự học Liên tục",
            "Duyệt tiến độ 5 giai đoạn của Nhóm 14 (100%)",
            "Kết luận, hướng phát triển & Chạy Demo trực tiếp",
        ],
        ICTU_MID, ICTU_LIGHT,
        notes="[Nguyễn Tuấn Vũ — 15 giây]\nCảm ơn bạn Thắng. Cuối cùng em xin trình bày Phần 4: Hệ thống ứng dụng thực tế NAM-PM v2.5 trên Shopee/Lazada, cơ chế tự học liên tục, tổng kết dự án và chạy Demo trực tiếp.",
    )

    # Slide 18: Web Workbench & Gom cụm đa sàn (REAL v2.5 screenshots!)
    s18 = _add_slide(
        prs,
        "4.1. Web Workbench NAM-PM v2.5 & Gom cụm đa sàn",
        BADGE_P4, ICTU_MID,
        notes=(
            "[Nguyễn Tuấn Vũ — 1 phút]\n"
            "Đây là ảnh chụp thực tế Web Workbench NAM-PM v2.5 (FastAPI, mở 1 chạm qua Mo_App_ThucTe_Nhom14.bat). "
            "Bên trái là màn hình Quét kho 1 sản phẩm trên 1.680+ SP thật, hiển thị thanh trọng số QCA-Gate và điểm Cross-Encoder CE. "
            "Bên phải là màn hình Gom cụm & so giá sản phẩm: dán nhanh hoặc tải CSV/Excel, AI tự gom nhóm cùng sản phẩm xếp từ giá rẻ nhất "
            "và chủ động chặn các cặp cùng hãng khác loại (như Son dưỡng Mediheal vs Tẩy tế bào chết Mediheal)."
        ),
    )
    _add_picture_fit(
        s18, FIGURES_DIR / "v25_workbench_search.png", 0.36, 0.70, 4.56, 2.98, border=ICTU_BLUE,
        caption="Quét kho 1 sản phẩm (QCA-Gate + Cross-Encoder CE)",
    )
    _add_picture_fit(
        s18, FIGURES_DIR / "v25_workbench_cluster.png", 5.08, 0.70, 4.56, 2.98, border=ICTU_GREEN,
        caption="Gom cụm & So giá đa sàn (tự chặn cặp cùng hãng khác loại)",
    )
    _add_accent_card(
        s18, 0.38, 3.82, 2.96, 1.00,
        "Quét kho 1.680+ SP",
        ["Dán ảnh Ctrl+V hoặc chọn mẫu", "Lọc CLIP + QCA-Gate + CE (<0,4s)"],
        accent=ICTU_BLUE, fill=ICTU_LIGHT, title_sz=11.2, body_sz=9.8,
    )
    _add_accent_card(
        s18, 3.52, 3.82, 2.96, 1.00,
        "Gom cụm & CSV/Excel",
        ["Tự gom shop trùng, xếp giá rẻ nhất", "Hỗ trợ xuất báo cáo Excel UTF-8"],
        accent=ICTU_GREEN, fill=GREEN_TINT, title_sz=11.2, body_sz=9.8,
    )
    _add_accent_card(
        s18, 6.66, 3.82, 2.96, 1.00,
        "Chặn nhầm cùng hãng",
        ["Phân biệt model / dung tích / combo", "Cảnh báo trực quan bằng tiếng Việt"],
        accent=ICTU_GOLD, fill=GOLD_TINT, title_sz=11.2, body_sz=9.8,
    )

    # Slide 19: Tiện ích Shopee/Lazada v2.3 & Tự học Liên tục
    s19 = _add_slide(
        prs,
        "4.2. Tiện ích Shopee/Lazada & Tự học Liên tục 4 người",
        BADGE_P4, ICTU_MID,
        notes=(
            "[Nguyễn Tuấn Vũ — 1 phút]\n"
            "Để dùng thực tế ngay trên sàn, nhóm xây dựng tiện ích Chrome/Edge Manifest V3 (bản v2.3). "
            "Bấm 1 chạm trên trang tìm kiếm Shopee/Lazada là tự quét hàng chục shop, gom bảng giá rẻ nhất nổi ngay góc màn hình. "
            "Đặc biệt, khi cả 4 thành viên lướt web, dữ liệu tự kết nối ngầm về 1 máy chủ chung (không cần dán link) "
            "và kích hoạt vòng lặp Tự học Liên tục: đủ +8 cặp mới là tự train bằng Diagonal Fisher EWC + Replay T0 + Holdout Gate, "
            "sau đó tự sao lưu Pull–Merge–Push lên Hugging Face Dataset riêng tư miễn phí 0 đồng."
        ),
    )
    _add_picture_fit(
        s19, FIGURES_DIR / "v25_shopee_extension.jpg", 0.36, 0.70, 4.56, 2.98, border=ICTU_GOLD,
        caption="Tiện ích Chrome/Edge v2.3 quét trực tiếp hàng chục shop Shopee",
    )
    _add_picture_fit(
        s19, FIGURES_DIR / "v25_workbench_continual.png", 5.08, 0.70, 4.56, 2.98, border=ICTU_BLUE,
        caption="Trung tâm Học liên tục (v2.5) · Xuất CSV/ZIP có ngày giờ",
    )
    _add_accent_card(
        s19, 0.38, 3.82, 2.96, 1.00,
        "Extension MV3 (v2.3)",
        ["Quét 50+ shop · Bảng nổi xếp giá", "Tự dò máy chủ nhóm qua GitHub"],
        accent=ICTU_GOLD, fill=GOLD_TINT, title_sz=11.2, body_sz=9.8,
    )
    _add_accent_card(
        s19, 3.52, 3.82, 2.96, 1.00,
        "Tự học nền (+8 cặp)",
        ["Fisher EWC + Replay + Holdout Gate", "Tự xuất CSV/ZIP có ghi ngày giờ"],
        accent=ICTU_GREEN, fill=GREEN_TINT, title_sz=11.2, body_sz=9.8,
    )
    _add_accent_card(
        s19, 6.66, 3.82, 2.96, 1.00,
        "Đồng bộ đám mây 0đ",
        ["Pull–Merge–Push không mất dữ liệu", "Kho riêng tư HF Dataset miễn phí"],
        accent=ICTU_BLUE, fill=ICTU_LIGHT, title_sz=11.2, body_sz=9.8,
    )

    # Slide 20: Duyệt tiến độ 5 giai đoạn — Nhóm 14 (100%)
    s20 = _add_slide(
        prs,
        "4.3. Duyệt tiến độ 5 giai đoạn — Nhóm 14 (100%)",
        BADGE_P4, ICTU_MID,
        notes=(
            "[Nguyễn Tuấn Vũ — 45 giây]\n"
            "Cả 5 giai đoạn của Nhóm 14 đều hoàn thành 100%, đóng gói đầy đủ mã nguồn sạch trên GitHub "
            "cùng bộ 28/28 bài kiểm thử tự động pytest đạt toàn bộ."
        ),
    )
    for i in range(5):
        lx = 0.42 + i * 1.86
        _add_pill(s20, lx, 0.76, 1.62, 0.42, f"GĐ {i+1}  ✓ 100%", fill=ICTU_GREEN, fg=WHITE, font_sz=10.2)
        if i < 4:
            _add_arrow_right(s20, lx + 1.65, 0.87, 0.18, 0.20, color=ICTU_BLUE)

    _add_table(
        s20, 0.42, 1.34, 9.16, 2.78,
        ["GĐ", "Hạng mục trọng tâm", "Minh chứng bàn giao", "Phụ trách", "Tiến độ"],
        [
            ["GĐ 1", "Dữ liệu ABO (0% rò rỉ)", "Loại 33 mã trùng · 25.860 cặp", "An, Lực", "100%"],
            ["GĐ 2", "Nhiễu TMĐT & CLIP GPU", "4 dạng nhiễu · 12 tín hiệu · OCR", "Lực, Thắng", "100%"],
            ["GĐ 3", "Kiến trúc NAM-PM v1 → v2.5", "8 mô hình · v2.5 (139K params, EWC)", "An, Thắng", "100%"],
            ["GĐ 4", "Đa miền OOD & Tự học", "Lazada 1.489 SP · 8 miền OOD · 28/28 test", "Cả 4 TV", "100%"],
            ["GĐ 5", "Workbench, Ext, LaTeX & Slide", "Web v2.5 · Ext v2.3 · PDF IEEE · Slide 4P", "Vũ, An", "100%"],
        ],
        col_widths=[0.65, 2.40, 3.56, 1.50, 1.05],
        font_sz=10.1,
        highlight_rows={3, 4},
    )
    _add_pill(
        s20, 0.42, 4.30, 9.16, 0.48,
        "✓ GitHub nhóm: ale914065-stack/nhom14  ·  Code · Data · LaTeX (36 trích dẫn IEEE) · Slide 4 lượt · Demo v2.5",
        fill=ICTU_LIGHT, fg=ICTU_BLUE, font_sz=10.2,
    )

    # Slide 21: Kết luận & Hướng phát triển
    s21 = _add_slide(
        prs,
        "4.4. Kết luận & Hướng phát triển",
        BADGE_P4, ICTU_MID,
        notes=(
            "[Nguyễn Tuấn Vũ — 45 giây]\n"
            "Tổng kết 4 chỉ số nổi bật nhất: F1 = 0,9643 trên ABO sạch, F1 = 0,9841 trên 8 miền OOD hoàn toàn mới của v2.5, "
            "F1 = 100% khi gom cụm 33 tin đa sàn có nhiễu, và 28/28 bài test tự động xanh. "
            "Nhóm cũng đề xuất rõ 3 hướng phát triển tiếp theo cho quy mô công nghiệp."
        ),
    )
    _add_kpi(s21, 0.42, 0.78, 2.16, 1.02, "0,9643", "F1 ABO sạch (v1)", ICTU_BLUE, ICTU_LIGHT, val_sz=22.5)
    _add_kpi(s21, 2.76, 0.78, 2.16, 1.02, "0,9841", "F1 8 miền OOD (v2.5)", ICTU_GREEN, GREEN_TINT, val_sz=22.5)
    _add_kpi(s21, 5.10, 0.78, 2.16, 1.02, "100,0%", "F1 Gom cụm đa sàn", ICTU_GOLD, GOLD_TINT, val_sz=22.5)
    _add_kpi(s21, 7.44, 0.78, 2.16, 1.02, "28 / 28", "Test tự động đạt (pytest)", ICTU_MID, ICTU_LIGHT, val_sz=22.5)

    _add_accent_card(
        s21, 0.42, 2.02, 4.44, 2.76,
        "Đóng góp chính của NAM-PM v2.5",
        [
            "Cổng QCA-Gate thích nghi nhiễu (+30% Spam SEO)",
            "Chống học vẹt 8 miền OOD (Sibling FPR = 0%)",
            "Tự học liên tục 4 người (EWC + Cloud HF 0đ)",
            "Dùng thực tế ngay trên Shopee / Lazada / Tiki",
        ],
        accent=ICTU_GREEN, fill=GREEN_TINT, title_sz=13.0, body_sz=11.5,
    )
    _add_accent_card(
        s21, 5.14, 2.02, 4.44, 2.76,
        "Hướng phát triển tiếp theo",
        [
            "Tinh chỉnh LoRA trên 10K+ cặp dữ liệu Việt Nam",
            "Bổ sung FAISS/HNSW cho kho hàng triệu SKU",
            "Triển khai máy chủ Cloud GPU chạy 24/7",
            "Xử lý ca mất đồng thời cả ảnh lẫn tiêu đề",
        ],
        accent=ICTU_BLUE, fill=ICTU_LIGHT, title_sz=13.0, body_sz=11.5,
    )

    # Slide 22: Official ICTU Closing / Live Demo / Q&A (Layout 0 — Titelfolie)
    s22 = prs.slides.add_slide(prs.slide_layouts[0])
    ph_t22 = s22.placeholders[0]
    ph_t22.left = Inches(0.50)
    ph_t22.top = Inches(1.82)
    ph_t22.width = Inches(9.00)
    ph_t22.height = Inches(1.08)
    ph_t22.text = "TRÂN TRỌNG CẢM ƠN!"
    ph_t22.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    for p in ph_t22.text_frame.paragraphs:
        p.alignment = PP_ALIGN.CENTER
        for r in p.runs:
            r.font.name = FONT_MAIN
            r.font.size = PptPt(32.0)
            r.font.bold = True
            r.font.color.rgb = ICTU_BLUE

    _add_rect(s22, 3.80, 2.98, 2.40, 0.05, fill=ICTU_GREEN, line=None, rounded=False)

    ph_s22 = s22.placeholders[1]
    ph_s22.left = Inches(0.80)
    ph_s22.top = Inches(3.20)
    ph_s22.width = Inches(8.40)
    ph_s22.height = Inches(1.62)
    ph_s22.text = (
        "MỜI THẦY VÀ CÁC BẠN THEO DÕI DEMO TRỰC TIẾP (NAM-PM v2.5) & ĐẶT CÂU HỎI (Q&A)\n\n"
        "Nhóm 14:  Dương Công Lực · Lê Thanh An · Lê Mạnh Thắng · Nguyễn Tuấn Vũ\n"
        "Học phần Học máy  —  Khoa CNTT, Trường ĐH CNTT & Truyền thông (ICTU)"
    )
    for idx, p in enumerate(ph_s22.text_frame.paragraphs):
        p.alignment = PP_ALIGN.CENTER
        p.space_after = PptPt(4)
        for r in p.runs:
            r.font.name = FONT_MAIN
            r.font.size = PptPt(13.5 if idx == 0 else (11.5 if idx == 2 else 11.0))
            r.font.bold = idx in (0, 2)
            r.font.color.rgb = ICTU_GREEN if idx == 0 else (ICTU_BLUE if idx == 2 else DARK)

    _set_notes(
        s22,
        "[Nguyễn Tuấn Vũ — Kết thúc & Mở Demo sống]\n"
        "Phần trình bày slide của Nhóm 14 xin kết thúc tại đây. Em cảm ơn thầy Trần Quang Quý và các bạn đã lắng nghe. "
        "Sau đây em xin chuyển sang trình duyệt đang mở sẵn Mo_App_ThucTe_Nhom14.bat (http://127.0.0.1:8000) để Demo trực tiếp 3 màn: "
        "(1) So sánh 1-vs-1 thử Banner/Mất ảnh/Spam, (2) Gom cụm đa sàn xếp giá rẻ nhất, (3) Tiện ích Chrome trên Shopee + tab Học liên tục (v2), "
        "và cả nhóm rất mong nhận được câu hỏi phản biện từ thầy và lớp!",
    )

    out_pptx = PRES_DIR / "ThuyetTrinh_Nhom14_NAM_PM.pptx"
    prs.save(str(out_pptx))
    return out_pptx


def build_script_and_qa() -> Tuple[Path, Path]:
    md = """# KỊCH BẢN THUYẾT TRÌNH 4 LƯỢT NỐI TIẾP & BỘ 12 CÂU HỎI PHẢN BIỆN (Q&A)

**Đề tài:** Nghiên cứu mô hình đối khớp sản phẩm đa phương thức thích nghi với nhiễu dữ liệu trong thương mại điện tử (**NAM-PM v2.5**)  
**Nhóm 14 — Học phần Học máy (ICTU 2026) — GVHD: TS. Trần Quang Quý**  
**Bố cục slide:** 22 Slide chuẩn phông ICTU (`Phông pp-ictu.pptx`), **mỗi thành viên lên đúng 1 lượt liên mạch** (chỉ chuyển mic đúng 3 lần).  
**Tổng thời lượng đề xuất:** ~15 phút thuyết trình + 3 phút Demo trực tiếp + Q&A.

---

## PHẦN 1: PHÂN CÔNG 4 LƯỢT THUYẾT TRÌNH NỐI TIẾP (22 SLIDE)

| Lượt | Thành viên | MSSV | Slide liền mạch | Thời lượng | Trọng tâm cần nắm chắc | Câu Q&A phụ trách |
| :---: | :--- | :---: | :---: | :---: | :--- | :---: |
| **Lượt 1** | **Dương Công Lực** | `DTC235200479` | **Slide 1 – 7** *(bìa + lộ trình + Phần 1)* | ~4 phút | Đặt vấn đề, 4 dạng nhiễu, CLIP/GMU/SCE, kiến trúc lõi QCA-Gate & **nâng cấp 5 tầng NAM-PM v2.5** | Câu **3, 5, 11, 12** |
| **Lượt 2** | **Lê Thanh An** *(Trưởng nhóm)* | `DTC235200003` | **Slide 8 – 12** *(Phần 2)* | ~3,5 phút | Kiểm toán 0% rò rỉ (loại 33 mã trùng ABO), benchmark 8 mô hình (95% CI), Stress-test 0%→50% & biểu đồ **QCA-Gate** | Câu **1, 2, 4** |
| **Lượt 3** | **Lê Mạnh Thắng** | `DTC235200866` | **Slide 13 – 16** *(Phần 3)* | ~3 phút | Nhiễu nhãn 0%→30% (+3,47%), phân tích lỗi & 4 Case Studies, Lazada VN Zero-Shot & **8 miền OOD v2.5** (`F1 0,9841`) | Câu **6, 7, 8, 9** |
| **Lượt 4** | **Nguyễn Tuấn Vũ** | `DTC235200996` | **Slide 17 – 22 + Demo** *(Phần 4)* | ~4,5 phút + Demo | Web Workbench & Gom cụm, Extension Shopee/Lazada `v2.3`, Tự học liên tục, Tiến độ 5 GĐ, Kết luận & **chạy Demo trực tiếp** | Câu **9, 10, 12** |

### Câu nối chuyển mic giữa 4 lượt
- **Lực kết thúc Slide 7 → gọi An:** *"Đó là toàn bộ thiết kế kiến trúc từ NAM-PM lõi đến bản nâng cấp 5 tầng v2.5. Sau đây bạn **Lê Thanh An** sẽ trình bày Phần 2: kiểm toán dữ liệu và các bài Stress-test nhiễu đầu vào."*
- **An kết thúc Slide 12 → gọi Thắng:** *"Như vậy QCA-Gate thích nghi rất tốt trước nhiễu đầu vào. Tiếp theo bạn **Lê Mạnh Thắng** sẽ trình bày Phần 3 về chống chịu nhiễu nhãn, phân tích các ca lỗi thực tế và kiểm chứng 8 miền OOD."*
- **Thắng kết thúc Slide 16 → gọi Vũ:** *"Để chứng minh hệ thống vận hành mượt mà ngoài thực tế Shopee/Lazada, sau đây bạn **Nguyễn Tuấn Vũ** sẽ trình bày Phần 4, tổng kết dự án và chạy Demo trực tiếp."*
- **Vũ kết thúc Slide 22:** *"Em xin cảm ơn thầy Trần Quang Quý và các bạn đã lắng nghe. Sau đây em xin chạy Demo trực tiếp NAM-PM v2.5 và cả nhóm rất mong nhận được câu hỏi góp ý từ thầy ạ!"*

---

## PHẦN 2: KỊCH BẢN CHẠY DEMO TRỰC TIẾP NAM-PM v2.5 (3 PHÚT)

1. **Chuẩn bị trước giờ bảo vệ 5 phút:** Bấm đúp `Mo_App_ThucTe_Nhom14.bat` (mở sẵn `http://127.0.0.1:8000`) và mở sẵn 1 tab tìm kiếm Shopee đã cài `chrome_extension` bản mới.
2. **Màn 1 — So sánh cặp 1-vs-1 (chứng minh QCA-Gate):**
   - Chọn mẫu thực tế → bật nhiễu Ảnh B = **Banner khuyến mãi** (nhấn mạnh `g_img` tụt xuống, `g_txt` tăng vọt).
   - Đổi Ảnh B sang **Mất ảnh (Missing)** → rồi đổi sang Ảnh sạch + **Tiêu đề Spam Shopee** → chỉ ngay cho thầy thấy trọng số đảo chiều tức thì, đối chiếu trực tiếp với `Naive Fusion`.
3. **Màn 2 — Gom cụm & So giá đa sàn:**
   - Mở tab **Gom cụm & CSV** → bấm chạy 1 chạm **Bộ mẫu đa sàn (33 tin có nhiễu)** hoặc **Dán nhanh 8 SP mẫu**.
   - Chỉ rõ: AI gom chuẩn các shop bán cùng 1 món xếp từ **Giá rẻ nhất** và tự chặn cặp cùng hãng khác loại (`Mediheal` son dưỡng ≠ tẩy tế bào chết).
4. **Màn 3 — Tiện ích Shopee thật & Học liên tục (v2.5):**
   - Chuyển sang tab Shopee → bấm icon **NAM-PM** hiện bảng danh sách các shop xếp theo giá rẻ nhất nổi ngay trên trang.
   - Quay về Workbench → mở tab **Học liên tục (v2)** giới thiệu kho `Live Data Lake`, lịch sử các phiên bản mô hình đã nâng cấp (`holdout=True`), nút xuất Excel CSV/ZIP có ngày giờ và sao lưu đám mây Hugging Face.

---

## PHẦN 3: 12 CÂU HỎI PHẢN BIỆN KHÓ CỦA GIẢNG VIÊN & CÁCH TRẢ LỜI CHUẨN

### Câu 1: *Tại sao trên tập sạch ABO, mô hình cổ điển `TF-IDF + LogReg` đạt F1 = 0,9901 cao hơn cả NAM-PM (0,9643)? Vậy cần gì học sâu?*
> **Trả lời chuẩn:** Đây là điểm nhóm đã chủ động phân tích minh bạch ở Chương 4. Trong bộ ABO gốc, tiêu đề vế phải (`right_text`) được tạo bằng cách trích một cửa sổ từ nguyên vẹn từ tiêu đề gốc (`left_text`) nên tỷ lệ trùng khớp từ vựng chính xác trên tập sạch rất cao, cực kỳ có lợi cho TF-IDF. Tuy nhiên, ngoài thực tế sàn Shopee/Lazada, hai shop hiếm khi viết giống nguyên từ vựng, chưa kể tiêu đề bị sai chính tả, spam từ khóa SEO hoặc để trống — khi đó mô hình thuần từ vựng TF-IDF gần như mất hoàn toàn tín hiệu, trong khi **NAM-PM** kết hợp hình ảnh và ngữ nghĩa CLIP vẫn giữ F1 = 0,8925 dưới spam SEO và 0,8748 khi mất hoàn toàn tiêu đề.

### Câu 2: *Làm sao chứng minh NAM-PM thắng `Naive Fusion` là nhờ kiến trúc `QCA-Gate`, chứ không phải chỉ nhờ có thêm dữ liệu tăng cường (Noise Augmentation)?*
> **Trả lời chuẩn:** Nhóm đã thiết kế riêng một mô hình đối chứng kiểm soát là **`M4b_Naive_Fusion_NoiseAug`** — dùng đúng kiến trúc ghép nối tĩnh nhưng huấn luyện với **cùng tỷ lệ tăng cường nhiễu 28% ảnh + 28% chữ** hệt như NAM-PM. Kết quả trên mọi mức nhiễu, NAM-PM vẫn vượt xa `Naive+NoiseAug`: +3,52% ở 50% nhiễu hỗn hợp (0,9458 vs 0,9106), +8,91% ở Spam SEO (0,8925 vs 0,8034) và +9,13% khi thiếu tiêu đề (0,8748 vs 0,7835). Điều đó chứng minh phần chênh lệch đến trực tiếp từ **QCA-Gate + Cross-Modal Bridge**.

### Câu 3: *Tại sao khi một bên mất hoàn toàn tiêu đề (`txt_missing`), NAM-PM đạt F1 = 0,8748 — cao hơn cả mô hình chuyên dùng ảnh `CLIP Image-Only` (0,8584)?*
> **Trả lời chuẩn:** Vì trong kịch bản thực tế có tính bất đối xứng (một shop đăng thiếu tiêu đề nhưng tin đăng chuẩn đối diện vẫn có đủ ảnh và tiêu đề). Nhờ nhánh **Cross-Modal Bridge** tận dụng không gian ngữ nghĩa chung của CLIP, NAM-PM không chỉ so ảnh với ảnh mà còn đối chiếu chéo **ảnh của tin đăng mất chữ với tiêu đề sạch của tin đăng kia**, mang lại thêm thông tin ngữ nghĩa mà mô hình chỉ dùng ảnh không có.

### Câu 4: *Tại sao phải chia tập Train/Val/Test theo `item_id` thay vì `train_test_split` ngẫu nhiên trên bảng các cặp?*
> **Trả lời chuẩn:** Nếu chia ngẫu nhiên theo cặp, cùng một sản phẩm A có thể xuất hiện trong cặp `(A, B)` ở Train và `(A, C)` ở Test, khiến mô hình học thuộc lòng đặc trưng riêng của sản phẩm A (data leakage) và tạo ra điểm số ảo. Khi kiểm toán bộ ABO gốc, nhóm thậm chí phát hiện 33 `item_id` bị trùng giữa Train/Test công bố ban đầu và đã loại bỏ triệt để để đảm bảo độ giao thoa bằng **0**.

### Câu 5: *12 tín hiệu chất lượng nội tại $q_I, q_T$ có dùng thông tin nhãn hay biết trước loại nhiễu không?*
> **Trả lời chuẩn:** Hoàn toàn **không**. Toàn bộ 6 tín hiệu ảnh (phương sai Laplacian đo độ nét, độ bão hòa dải viền 18% bắt banner, cờ ảnh phẳng, entropy...) và 6 tín hiệu chữ (độ dài, tỷ lệ từ khóa spam, mã số, đa dạng từ) đều tính trực tiếp từ đầu vào thô lúc suy luận với chi phí dưới 1 ms, không dùng nhãn và không biết trước loại nhiễu. Bộ chuẩn hóa `StandardScaler` cũng chỉ khớp duy nhất trên tập Train.

### Câu 6: *Hàm mất mát `NAM-Loss` chống nhiễu nhãn bằng cơ chế toán học nào?*
> **Trả lời chuẩn:** Kết hợp 2 lớp bảo vệ: (1) **Symmetric Cross-Entropy (SCE)** bổ sung thành phần Reverse Cross-Entropy bị chặn cận trên để hạn chế gradient bùng nổ khi nhãn bị đảo ngược; (2) **Warmup Confidence Re-weighting** tận dụng hiện tượng *early-learning*: sau 4 epoch đầu học quy luật sạch, các mẫu có mất mát vượt xa trung vị mini-batch bị giảm trọng số theo hàm mũ. Kết quả ở 30% nhãn sai + 30% nhiễu đầu vào, NAM-PM giữ F1 = 0,9233 (cao hơn Naive BCE +3,47%).

### Câu 7: *Vì sao khi đánh giá Zero-Shot trên Lazada Việt Nam 2024, ROC-AUC đạt tới 0,91 nhưng F1 chỉ khoảng 0,75–0,77?*
> **Trả lời chuẩn:** Đây là hiện tượng dịch chuyển phân phối xác suất khi chuyển miền Zero-Shot từ tiếng Anh (ABO) sang tiếng Việt (Lazada VN qua `clip-ViT-B-32-multilingual-v1`). ROC-AUC = 0,9099 (so với Naive Fusion sụp xuống 0,4586) chứng tỏ NAM-PM vẫn xếp hạng tách biệt sản phẩm khớp/khác rất tốt; F1 thấp hơn chỉ do nhóm giữ nguyên ngưỡng cố định `0,56` từ tập ABO. Khi hiệu chỉnh ngưỡng và thích nghi nhẹ ở bản v2.5 trên tập Lazada mở rộng (1.489 SP), Unseen Test đạt **AUC = 0,9966 và F1 = 0,9624**.

### Câu 8: *Nếu CẢ ảnh lẫn tiêu đề của cùng một tin đăng đều bị phá hủy hoàn toàn thì mô hình xử lý thế nào?*
> **Trả lời chuẩn:** Khi cả hai phương thức cùng mất thông tin, đây là giới hạn lý thuyết của mọi mô hình 2 kênh. Hướng giải quyết là bổ sung phương thức thứ 3 (thuộc tính bảng: giá bán, mã vạch GTIN, dung tích, thương hiệu) kết hợp ước lượng độ bất định (*Conformal / Temperature Scaling*) để tự động chuyển các ca bất định cao cho kiểm duyệt viên.

### Câu 9: *Ca lỗi combo 3 chai vs 1 chai dầu xả (Slide 15) giải quyết ra sao?*
> **Trả lời chuẩn:** Ở bản v1, biểu diễn toàn cục của CLIP kém nhạy với chữ số đóng gói nhỏ (`Pack of 3` vs `1 chai`). Trong **bản v2.5**, nhóm đã khắc phục triệt để bằng việc tích hợp **`RapidOCR`** đọc chữ bao bì (tự kích hoạt khi tiêu đề ngắn hoặc dài toàn spam) kết hợp tầng kiểm định **`Brand / SKU / Combo Verifier`** bắt tường minh các mẫu `combo 2`, `x2`, `set 3`, mã model và thương hiệu khác nhau.

### Câu 10: *Mô hình có chạy được trên hệ thống TMĐT hàng triệu sản phẩm theo thời gian thực không?*
> **Trả lời chuẩn:** Hoàn toàn khả thi theo kiến trúc 2 tầng tiêu chuẩn công nghiệp: Tầng 1 lưu sẵn vector CLIP/mCLIP 512 chiều vào cơ sở dữ liệu vector (FAISS/HNSW) để truy hồi Top-20 ứng viên trong vài mili-giây; Tầng 2 chạy `NAM-PM` xếp hạng lại với độ trễ chỉ `0,007 ms/cặp` trên GPU (Peak VRAM v2.5 chỉ `1,70 GB`).

### Câu 11 (Mới — v2.5): *Làm sao chứng minh bản NAM-PM v2.5 không học vẹt (overfitting) khi mở rộng dữ liệu Việt Nam?*
> **Trả lời chuẩn:** Nhóm kiểm định bằng 3 bài test độc lập nghiêm ngặt: (1) Tách theo `item_id` trên 1.489 SP Lazada VN → Unseen Test **AUC 0,9966, F1 0,9624**; (2) **LOCO (Leave-One-Category-Out)** bỏ hoàn toàn ngành `electronic` khỏi Train → v2.5 vẫn đạt **F1 = 0,9315** (v1 chỉ `0,8410`); (3) Bộ kiểm chứng **64 cặp thuộc 8 miền OOD hoàn toàn mới** (PC, Smartphone, Giày, Thực phẩm, TPCN, Xe máy, Văn phòng, Gia dụng) → v2.5 đạt **F1 = 0,9841, Precision = 100%, Sibling FPR = 0%**, so với v1 chỉ `F1 = 0,3243`. Đồng thời kích thước mạng giảm 8,1× (`1,13M → 139K` tham số).

### Câu 12 (Mới — v2.5): *Vòng lặp Tự học Liên tục (Continual Learning) làm sao không bị quên kiến thức cũ và đồng bộ giữa 4 máy?*
> **Trả lời chuẩn:** Khi cả 4 thành viên lướt Shopee/Lazada, dữ liệu được lưu vào SQLite `Live Data Lake` (bảo vệ nhãn người dùng không bị Teacher ghi đè). Cứ đủ **+8 cặp mới**, hệ thống huấn luyện ngầm trên bản sao độc lập (`copy.deepcopy`) pha trộn với **bộ đệm hồi tưởng T0** + chuẩn hóa **Diagonal Fisher EWC** và chỉ phê duyệt nâng cấp khi vượt qua **Holdout / Regression Gate**. Dữ liệu và trọng số mới tự động sao lưu **Pull–Merge–Push** không mất dữ liệu lên kho Hugging Face Dataset riêng tư (0 đồng), còn tiện ích Chrome tự dò địa chỉ máy chủ nhóm qua GitHub.
"""
    md_path = PRES_DIR / "Kich_ban_Thuyet_trinh_va_QA.md"
    md_path.write_text(md, encoding="utf-8")

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Cm(2.0)
        sec.bottom_margin = Cm(2.0)
        sec.left_margin = Cm(2.2)
        sec.right_margin = Cm(2.0)
    doc.styles["Normal"].font.name = "Times New Roman"
    doc.styles["Normal"].font.size = Pt(11.0)

    for line in md.splitlines():
        if line.startswith("# "):
            p = doc.add_heading(line[2:].strip(), level=0)
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        elif line.startswith("## "):
            doc.add_heading(line[3:].strip(), level=1)
        elif line.startswith("### "):
            doc.add_heading(line[4:].strip(), level=2)
        elif line.startswith("> "):
            p = doc.add_paragraph()
            p.paragraph_format.left_indent = Cm(0.8)
            r = p.add_run(line[2:].replace("**", ""))
            r.italic = True
            r.font.color.rgb = DocRGB(6, 61, 121)
        elif line.strip() and not line.startswith("---") and not line.startswith("| :---"):
            doc.add_paragraph(line.replace("**", "").replace("`", ""))

    docx_path = PRES_DIR / "Kich_ban_Thuyet_trinh_va_QA.docx"
    doc.save(docx_path)
    return md_path, docx_path


def main() -> None:
    pptx_path = build_pptx()
    md_path, docx_path = build_script_and_qa()
    print(f"[Presentation] Built ICTU 4-Presenter Deck (22 slides): {pptx_path}")
    print(f"[Presentation] Built Speaking Script & 12 Q&A: {md_path} | {docx_path}")


if __name__ == "__main__":
    main()
