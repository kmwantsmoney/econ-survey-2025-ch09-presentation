"""Generate a visual-first, minimal-word, animated 30-slide 16:9 PowerPoint deck
(India_Infrastructure_2047_Presentation.pptx) with bespoke flat illustrations,
proportional charts, punchy headlines, staggered PowerPoint animations,
smooth slide transitions, and full 20-minute spoken Presenter Notes.
"""

from __future__ import annotations

import pathlib
import re
import win32com.client
from PIL import Image
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT_DIR = pathlib.Path(__file__).resolve().parent
ASSETS_DIR = ROOT_DIR / "assets"
MD_PATH = ROOT_DIR / "Presentation_Script_6_Members.md"
PPTX_PATH = ROOT_DIR / "India_Infrastructure_2047_Presentation.pptx"

# Warm ruled-notebook palette
PAPER_BG = RGBColor(0xFA, 0xF7, 0xF0)
RULE_LINE = RGBColor(0xE7, 0xE0, 0xD0)
MARGIN_RULE = RGBColor(0xE6, 0xB8, 0xB3)
CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)
CARD_BORDER = RGBColor(0xCF, 0xC6, 0xB4)

INK_NAVY = RGBColor(0x1B, 0x26, 0x3B)
INK_MUTED = RGBColor(0x5A, 0x65, 0x77)
BAR_TRACK = RGBColor(0xEA, 0xE4, 0xD7)

PEN_BLUE = RGBColor(0x1E, 0x5B, 0xB8)
PEN_PURPLE = RGBColor(0x6D, 0x3F, 0xA8)
PEN_GREEN = RGBColor(0x1E, 0x7B, 0x4C)
PEN_TEAL = RGBColor(0x0E, 0x74, 0x90)
PEN_AMBER = RGBColor(0xC9, 0x7A, 0x00)
PEN_CRIMSON = RGBColor(0xC2, 0x3B, 0x35)

FILL_BLUE = RGBColor(0xEE, 0xF4, 0xFC)
FILL_PURPLE = RGBColor(0xF6, 0xF1, 0xFC)
FILL_GREEN = RGBColor(0xED, 0xF7, 0xF1)
FILL_TEAL = RGBColor(0xEC, 0xF7, 0xFA)
FILL_AMBER = RGBColor(0xFF, 0xF8, 0xEB)
FILL_CRIMSON = RGBColor(0xFD, 0xF2, 0xF2)

SPEAKER_COLORS = [PEN_BLUE, PEN_PURPLE, PEN_GREEN, PEN_TEAL, PEN_AMBER, PEN_CRIMSON]
SPEAKER_FILLS = [FILL_BLUE, FILL_PURPLE, FILL_GREEN, FILL_TEAL, FILL_AMBER, FILL_CRIMSON]

CLEAN_FONT = "Segoe UI"
SERIF_FONT = "Georgia"

# Verified PowerPoint COM enums
MSO_EFFECT_APPEAR = 1
MSO_EFFECT_FLY = 2
MSO_EFFECT_FADE = 10
MSO_EFFECT_WIPE = 22
MSO_EFFECT_ZOOM = 23

MSO_DIR_UP = 1
MSO_DIR_RIGHT = 2
MSO_DIR_DOWN = 3
MSO_DIR_LEFT = 4

PP_EFFECT_FADE = 1793
PP_EFFECT_PUSH_LEFT = 3853


def parse_script_notes(md_path: pathlib.Path) -> list[dict]:
    """Extract spoken presenter notes for Slides 1..30 from Presentation_Script_6_Members.md."""
    txt = md_path.read_text(encoding="utf-8")
    parts = re.split(r"^## Member (\d)", txt, flags=re.M)
    slides_meta: list[dict] = []
    for i in range(1, len(parts), 2):
        m_num = int(parts[i])
        body = parts[i + 1].split("\n---")[0]
        beats = re.split(r"^- \*\*`\[Cue @ ([^\]]+)\]`\*\*([^\n]*)\n", body, flags=re.M)
        for j in range(1, len(beats), 3):
            cue_hdr = beats[j].strip()
            dur_raw = beats[j + 1].strip()
            spoken_raw = beats[j + 2].strip()
            spoken_clean = re.sub(r"\*\*\*\[Our Analysis\]\*\*\*", "[OUR ANALYSIS]", spoken_raw)
            spoken_clean = re.sub(r"\*\*([^*]+)\*\*", r"\1", spoken_clean)
            spoken_clean = re.sub(r"\*([^*]+)\*", r"\1", spoken_clean)
            spoken_clean = re.sub(r"`([^`]+)`", r"\1", spoken_clean)
            spoken_clean = re.sub(r"\n\s+", "\n\n", spoken_clean)
            m_dur = re.search(r"(\d+)s", dur_raw)
            dur_s = int(m_dur.group(1)) if m_dur else 40
            time_part, title_part = cue_hdr.split("—", 1) if "—" in cue_hdr else (cue_hdr, "")
            slides_meta.append(
                {
                    "speaker": m_num,
                    "slide_num": len(slides_meta) + 1,
                    "cue_time": time_part.strip(),
                    "title": title_part.strip(),
                    "dur_s": dur_s,
                    "notes": f"[{cue_hdr.strip()}] ({dur_s}s)\n\n{spoken_clean}",
                }
            )
    return slides_meta


def set_anim(
    shape,
    order: int,
    effect: str = "fade",
    direction: str = "up",
    duration: float = 0.42,
    delay: float = 0.0,
    with_prev: bool = False,
):
    mode = "with" if with_prev else "after"
    shape.name = f"anim|{order:04d}|{effect}|{direction}|{duration:.2f}|{delay:.2f}|{mode}"
    return shape


def new_notebook_slide(prs: Presentation, meta: dict, headline: str, tag: str = "") -> object:
    """Create a spacious 16:9 warm ruled-notebook slide with punchy serif headline & presenter notes."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    sp_idx = meta["speaker"] - 1
    sp_col = SPEAKER_COLORS[sp_idx]
    sp_fill = SPEAKER_FILLS[sp_idx]
    sl_num = meta["slide_num"]

    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = PAPER_BG

    y = 1.28
    while y <= 6.80:
        ln = slide.shapes.add_connector(1, Inches(0.0), Inches(y), Inches(13.333), Inches(y))
        ln.line.color.rgb = RULE_LINE
        ln.line.width = Pt(0.75)
        y += 0.56

    m_line = slide.shapes.add_connector(1, Inches(0.54), Inches(0.0), Inches(0.54), Inches(7.5))
    m_line.line.color.rgb = MARGIN_RULE
    m_line.line.width = Pt(1.25)

    # Subtle kicker eyebrow
    eye = slide.shapes.add_textbox(Inches(0.74), Inches(0.14), Inches(9.0), Inches(0.26))
    tf = eye.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    r = tf.paragraphs[0].add_run()
    r.text = tag if tag else "INDIA'S INFRASTRUCTURE STRATEGY  •  KEY INSIGHTS"
    r.font.name = CLEAN_FONT
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = sp_col if tag else INK_MUTED

    # Speaker badge
    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.12), Inches(0.14), Inches(1.86), Inches(0.36)
    )
    badge.adjustments[0] = 0.28
    badge.fill.solid(); badge.fill.fore_color.rgb = sp_fill
    badge.line.color.rgb = sp_col; badge.line.width = Pt(1.5)
    btf = badge.text_frame; btf.vertical_anchor = MSO_ANCHOR.MIDDLE
    btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
    bp = btf.paragraphs[0]; bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run(); br.text = f"Member {meta['speaker']} / 6"
    br.font.name = CLEAN_FONT; br.font.size = Pt(10.5); br.font.bold = True; br.font.color.rgb = sp_col

    # Punchy Action Headline
    ttl = slide.shapes.add_textbox(Inches(0.74), Inches(0.40), Inches(10.30), Inches(0.48))
    ttf = ttl.text_frame; ttf.word_wrap = True
    ttf.margin_left = ttf.margin_top = ttf.margin_right = ttf.margin_bottom = 0
    tr = ttf.paragraphs[0].add_run()
    tr.text = headline
    tr.font.name = SERIF_FONT
    tr.font.size = Pt(20.5)
    tr.font.bold = True
    tr.font.color.rgb = INK_NAVY

    # Animated accent underline
    ul = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(0.92), Inches(7.4), Inches(0.04)
    )
    ul.fill.solid(); ul.fill.fore_color.rgb = sp_col; ul.line.fill.background()
    set_anim(ul, order=10, effect="wipe", direction="right", duration=0.45, with_prev=True)

    div = slide.shapes.add_connector(1, Inches(0.74), Inches(0.97), Inches(12.98), Inches(0.97))
    div.line.color.rgb = CARD_BORDER; div.line.width = Pt(0.9)

    # Bottom cue & progress bar
    foot_bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(7.04), Inches(12.24), Inches(0.32)
    )
    foot_bg.fill.solid(); foot_bg.fill.fore_color.rgb = RGBColor(0xF3, 0xEF, 0xE4)
    foot_bg.line.color.rgb = CARD_BORDER; foot_bg.line.width = Pt(0.8)

    prog_w = 12.24 * (sl_num / 30.0)
    prog = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(7.33), Inches(prog_w), Inches(0.05)
    )
    prog.fill.solid(); prog.fill.fore_color.rgb = sp_col; prog.line.fill.background()

    ftf = foot_bg.text_frame; ftf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ftf.margin_left = Inches(0.14); ftf.margin_right = Inches(0.14)
    ftf.margin_top = ftf.margin_bottom = 0
    fp = ftf.paragraphs[0]
    fr1 = fp.add_run()
    fr1.text = f"Slide {sl_num} / 30   •   Cue @ {meta['cue_time']} ({meta['dur_s']}s)   •   "
    fr1.font.name = CLEAN_FONT; fr1.font.size = Pt(9.5); fr1.font.bold = True; fr1.font.color.rgb = sp_col
    fr2 = fp.add_run()
    fr2.text = re.sub(r"^Slide \d+:\s*", "", meta["title"])
    fr2.font.name = CLEAN_FONT; fr2.font.size = Pt(9.5); fr2.font.color.rgb = INK_MUTED

    slide.notes_slide.notes_text_frame.text = meta["notes"]
    return slide


def add_picture_fit(
    slide,
    img_name: str,
    left: float,
    top: float,
    max_w: float,
    max_h: float,
    order: int = 25,
    effect: str = "fade",
    direction: str = "up",
    duration: float = 0.50,
):
    """Insert an asset image centered inside (left, top, max_w, max_h) preserving exact aspect ratio."""
    path = ASSETS_DIR / img_name
    with Image.open(path) as im:
        iw, ih = im.size
    ratio = min(max_w / iw, max_h / ih)
    w = iw * ratio
    h = ih * ratio
    px = left + (max_w - w) * 0.5
    py = top + (max_h - h) * 0.5
    pic = slide.shapes.add_picture(str(path), Inches(px), Inches(py), width=Inches(w), height=Inches(h))
    set_anim(pic, order=order, effect=effect, direction=direction, duration=duration)
    return pic


def add_chip_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    points: list[str],
    accent: RGBColor = PEN_BLUE,
    fill: RGBColor = CARD_BG,
    title_size: float = 15.0,
    point_size: float = 13.0,
    order: int = 20,
    effect: str = "fade",
    direction: str = "up",
):
    """Add a clean minimal card with ONLY crisp short phrases (3–7 words per line)."""
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    card.adjustments[0] = 0.06
    card.fill.solid(); card.fill.fore_color.rgb = fill
    card.line.color.rgb = accent; card.line.width = Pt(1.8)

    tf = card.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.18); tf.margin_right = Inches(0.14)
    tf.margin_top = Inches(0.10); tf.margin_bottom = Inches(0.10)

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(6)
    r0 = p0.add_run(); r0.text = title
    r0.font.name = SERIF_FONT; r0.font.size = Pt(title_size); r0.font.bold = True; r0.font.color.rgb = accent

    for pt_txt in points:
        p = tf.add_paragraph()
        p.space_after = Pt(4)
        r = p.add_run(); r.text = f"•  {pt_txt}"
        r.font.name = CLEAN_FONT; r.font.size = Pt(point_size); r.font.bold = True; r.font.color.rgb = INK_NAVY

    set_anim(card, order=order, effect=effect, direction=direction, duration=0.42)
    return card


def add_kpi_hero(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    label: str,
    value: str,
    tag: str = "",
    accent: RGBColor = PEN_BLUE,
    fill: RGBColor = CARD_BG,
    val_size: float = 28.0,
    order: int = 20,
    effect: str = "fade",
):
    """High-contrast big-number tile with crisp 3-word subtitle."""
    tile = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tile.adjustments[0] = 0.08
    tile.fill.solid(); tile.fill.fore_color.rgb = fill
    tile.line.color.rgb = accent; tile.line.width = Pt(2.0)

    tf = tile.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.10); tf.margin_right = Inches(0.10)
    tf.margin_top = Inches(0.06); tf.margin_bottom = Inches(0.06)

    p1 = tf.paragraphs[0]; p1.alignment = PP_ALIGN.CENTER; p1.space_after = Pt(2)
    r1 = p1.add_run(); r1.text = label
    r1.font.name = CLEAN_FONT; r1.font.size = Pt(9.5); r1.font.bold = True; r1.font.color.rgb = INK_MUTED

    p2 = tf.add_paragraph(); p2.alignment = PP_ALIGN.CENTER; p2.space_after = Pt(2)
    r2 = p2.add_run(); r2.text = value
    r2.font.name = CLEAN_FONT; r2.font.size = Pt(val_size); r2.font.bold = True; r2.font.color.rgb = accent

    if tag:
        p3 = tf.add_paragraph(); p3.alignment = PP_ALIGN.CENTER
        r3 = p3.add_run(); r3.text = tag
        r3.font.name = CLEAN_FONT; r3.font.size = Pt(11.5); r3.font.bold = True; r3.font.color.rgb = INK_NAVY

    set_anim(tile, order=order, effect=effect, direction="up", duration=0.40)
    return tile


def add_highlight_frame(
    slide, left: float, top: float, width: float, height: float,
    color: RGBColor, order: int = 90, oval: bool = False,
):
    kind = MSO_SHAPE.OVAL if oval else MSO_SHAPE.ROUNDED_RECTANGLE
    sh = slide.shapes.add_shape(kind, Inches(left), Inches(top), Inches(width), Inches(height))
    if not oval:
        sh.adjustments[0] = 0.06
    sh.fill.background()
    sh.line.color.rgb = color; sh.line.width = Pt(2.8)
    set_anim(sh, order=order, effect="zoom", direction="up", duration=0.45, delay=0.12)
    return sh


def add_vertical_bars_panel(
    slide, left: float, top: float, width: float, height: float,
    title: str, items: list[tuple[float, float, str, str, RGBColor]],
    max_val: float, start_order: int = 20, connectors: bool = False,
):
    """Crisp vector bar / waterfall chart with animated bar wipes."""
    panel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    panel.adjustments[0] = 0.04; panel.fill.solid(); panel.fill.fore_color.rgb = CARD_BG
    panel.line.color.rgb = CARD_BORDER; panel.line.width = Pt(1.25)
    set_anim(panel, order=start_order, effect="fade", duration=0.35)

    tbox = slide.shapes.add_textbox(Inches(left + 0.18), Inches(top + 0.10), Inches(width - 0.36), Inches(0.36))
    ttf = tbox.text_frame; ttf.margin_left = ttf.margin_top = 0
    tr = ttf.paragraphs[0].add_run(); tr.text = title
    tr.font.name = SERIF_FONT; tr.font.size = Pt(13.5); tr.font.bold = True; tr.font.color.rgb = INK_NAVY
    set_anim(tbox, order=start_order + 1, effect="fade", duration=0.28, with_prev=True)

    n = len(items)
    pad_l = left + 0.34
    plot_w = width - 0.68
    base_y = top + height - 0.72
    avail_h = height - 1.44
    slot_w = plot_w / n
    bar_w = min(0.95, slot_w * 0.64)

    base = slide.shapes.add_connector(1, Inches(pad_l - 0.08), Inches(base_y), Inches(pad_l + plot_w + 0.08), Inches(base_y))
    base.line.color.rgb = INK_MUTED; base.line.width = Pt(1.3)
    set_anim(base, order=start_order + 2, effect="wipe", direction="right", duration=0.28, with_prev=True)

    bars_created = []
    ord_cur = start_order + 5
    for i, (lo, hi, v_str, x_lbl, col) in enumerate(items):
        bx = pad_l + i * slot_w + (slot_w - bar_w) * 0.5
        bh = max(0.09, ((hi - lo) / max_val) * avail_h)
        by = base_y - (hi / max_val) * avail_h

        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bar_w), Inches(bh))
        bar.fill.solid(); bar.fill.fore_color.rgb = col; bar.line.color.rgb = INK_NAVY; bar.line.width = Pt(0.8)
        set_anim(bar, order=ord_cur, effect="wipe", direction="up", duration=0.32)
        bars_created.append((bar, bx, by, bar_w, bh))

        vt = slide.shapes.add_textbox(Inches(bx - 0.25), Inches(by - 0.34), Inches(bar_w + 0.50), Inches(0.32))
        vtf = vt.text_frame; vtf.margin_left = vtf.margin_right = vtf.margin_top = vtf.margin_bottom = 0
        vp = vtf.paragraphs[0]; vp.alignment = PP_ALIGN.CENTER
        vr = vp.add_run(); vr.text = v_str
        vr.font.name = CLEAN_FONT; vr.font.size = Pt(11.5); vr.font.bold = True; vr.font.color.rgb = col
        set_anim(vt, order=ord_cur + 1, effect="fade", duration=0.24, with_prev=True)

        xt = slide.shapes.add_textbox(Inches(bx - 0.26), Inches(base_y + 0.06), Inches(bar_w + 0.52), Inches(0.56))
        xtf = xt.text_frame; xtf.word_wrap = True
        xtf.margin_left = xtf.margin_right = xtf.margin_top = xtf.margin_bottom = 0
        xp = xtf.paragraphs[0]; xp.alignment = PP_ALIGN.CENTER
        xr = xp.add_run(); xr.text = x_lbl
        xr.font.name = CLEAN_FONT; xr.font.size = Pt(10.5); xr.font.bold = True; xr.font.color.rgb = INK_NAVY
        set_anim(xt, order=ord_cur + 2, effect="fade", duration=0.22, with_prev=True)

        if connectors and 1 <= i <= n - 2:
            cy = base_y - (hi / max_val) * avail_h
            next_bx = pad_l + (i + 1) * slot_w + (slot_w - bar_w) * 0.5
            cn = slide.shapes.add_connector(1, Inches(bx + bar_w), Inches(cy), Inches(next_bx), Inches(cy))
            cn.line.color.rgb = INK_MUTED; cn.line.width = Pt(1.0); cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            set_anim(cn, order=ord_cur + 3, effect="fade", duration=0.20, with_prev=True)

        ord_cur += 5
    return panel, bars_created


def build_all_slides(prs: Presentation, metas: list[dict]) -> None:
    """Build 30 visual-first, minimal-word slides paired with staggered animations."""

    # =========================================================================
    # MEMBER 1 (Slides 1-5)
    # =========================================================================

    # Slide 1: Hero Panorama + 6 Crisp Team Pills
    s = new_notebook_slide(prs, metas[0], "India's Infrastructure Pivot: From Asset Silos to Systems @2047")
    add_picture_fit(s, "illus_hero_panorama.png", 0.74, 1.06, 12.24, 3.35, order=20, effect="fade", duration=0.55)
    pills1 = [
        ("1. Capex Engine", "0:00 – 3:20", PEN_BLUE, FILL_BLUE),
        ("2. Private Finance", "3:20 – 6:40", PEN_PURPLE, FILL_PURPLE),
        ("3. Roads & Rail", "6:40 – 10:00", PEN_GREEN, FILL_GREEN),
        ("4. Skies & Ports", "10:00 – 13:20", PEN_TEAL, FILL_TEAL),
        ("5. Power & Grid", "13:20 – 16:40", PEN_AMBER, FILL_AMBER),
        ("6. Digital & Audit", "16:40 – 20:00", PEN_CRIMSON, FILL_CRIMSON),
    ]
    for idx, (pt, pw, pc, pf) in enumerate(pills1):
        add_kpi_hero(s, 0.74 + idx * 2.06, 4.78, 1.94, 1.88, f"MEMBER {idx+1}", pt, pw, accent=pc, fill=pf, val_size=14.5, order=35 + idx * 4)

    # Slide 2: Union Capex Waterfall + Big Multiplier Tiles
    s = new_notebook_slide(prs, metas[1], "Union Capex Reached ₹11.21L Cr — But FY25 Growth Dipped")
    _, bars2 = add_vertical_bars_panel(
        s, 0.74, 1.15, 7.90, 5.65,
        "Union Government Capital Outlay (₹ Lakh Crore)",
        [
            (0.0, 3.07, "₹3.07L", "FY19", INK_MUTED),
            (0.0, 5.92, "₹5.92L", "FY22\n(+92%)", PEN_BLUE),
            (5.92, 7.40, "+₹1.48L", "FY23", PEN_GREEN),
            (7.40, 9.49, "+₹2.09L", "FY24", PEN_GREEN),
            (9.49, 10.18, "+₹0.69L", "FY25\nDip", PEN_AMBER),
            (10.18, 11.21, "+₹1.03L", "FY26", PEN_GREEN),
            (0.0, 11.21, "₹11.21L", "FY26 BE", PEN_BLUE),
        ],
        max_val=12.6, start_order=20, connectors=True,
    )
    add_kpi_hero(s, 8.88, 1.15, 4.10, 1.75, "GDP MULTIPLIER", "2.5x – 3.5x", "Output per ₹1 capex", accent=PEN_BLUE, val_size=29, order=60)
    add_kpi_hero(s, 8.88, 3.10, 4.10, 1.75, "FY22 → FY26 EXPANSION", "+89%", "+92% earlier (FY19–22)", accent=PEN_GREEN, val_size=31, order=66)
    add_kpi_hero(s, 8.88, 5.05, 4.10, 1.75, "EXECUTION SIGNAL", "+₹0.69L Cr", "Sharp FY25 slowdown", accent=PEN_AMBER, fill=FILL_AMBER, val_size=26, order=72)
    fy25_b = bars2[4]
    add_highlight_frame(s, fy25_b[1] - 0.16, fy25_b[2] - 0.42, fy25_b[3] + 0.32, fy25_b[4] + 0.62, PEN_CRIMSON, order=85, oval=True)

    # Slide 3: Three-Layer Visual Stack (Minimal Chips Only)
    s = new_notebook_slide(prs, metas[2], "Three Coordination Layers Amplify Physical Capital Outlays")
    add_chip_card(
        s, 1.25, 1.22, 11.20, 1.56,
        "Layer 1  •  Spatial Planning",
        ["PM GatiShakti GIS Master Plan (2021)  |  PM GatiShakti Public Private Access"],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=16, point_size=14, order=20,
    )
    a1 = s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.62), Inches(2.84), Inches(0.45), Inches(0.32))
    a1.fill.solid(); a1.fill.fore_color.rgb = INK_NAVY; a1.line.fill.background(); set_anim(a1, order=26)
    add_chip_card(
        s, 1.25, 3.22, 11.20, 1.56,
        "Layer 2  •  Logistics Governance",
        ["National Logistics Policy  |  ULIP Freight APIs  |  LEADS State Ranking"],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=16, point_size=14, order=35,
    )
    a2 = s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.62), Inches(4.84), Inches(0.45), Inches(0.32))
    a2.fill.solid(); a2.fill.fore_color.rgb = INK_NAVY; a2.line.fill.background(); set_anim(a2, order=41)
    add_chip_card(
        s, 1.25, 5.22, 11.20, 1.56,
        "Layer 3  •  Digital Public Infrastructure (DPI)",
        ["BharatNet  •  5G  •  UPI  •  Aadhaar  •  DigiYatra  •  FASTag"],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=16, point_size=14, order=50,
    )

    # Slide 4: Execution Leaks Funnel Graphic + Big Headlines
    s = new_notebook_slide(prs, metas[3], "The 2.5x–3.5x Multiplier Erodes Without Lifecycle Contracting")
    add_picture_fit(s, "friction_funnel.png", 0.74, 1.18, 12.24, 4.10, order=20, effect="wipe", direction="right", duration=0.65)
    add_kpi_hero(s, 0.74, 5.38, 3.92, 1.42, "BIDDING REFORM", "Lifecycle Costing", "End L1 lowest-bid myopia", accent=PEN_TEAL, fill=FILL_TEAL, val_size=20, order=40)
    add_kpi_hero(s, 4.90, 5.38, 3.92, 1.42, "UPSTREAM QUALITY", "Standardised DPRs", "Tighten pre-bid feasibility", accent=PEN_BLUE, fill=FILL_BLUE, val_size=20, order=46)
    add_kpi_hero(s, 9.06, 5.38, 3.92, 1.42, "CONTRACTING SPEED", "Fast Arbitration", "Unlock stalled project capital", accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=20, order=52)

    # Slide 5: Diminishing Returns Curve + Federalism Visual Bars
    s = new_notebook_slide(prs, metas[4], "Two Fiscal Tests: Diminishing Returns & State Capacity", tag="OUR ANALYSIS  •  CRITICAL LENS")
    add_box_base = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.18), Inches(6.00), Inches(4.25))
    add_box_base.adjustments[0] = 0.04; add_box_base.fill.solid(); add_box_base.fill.fore_color.rgb = CARD_BG
    add_box_base.line.color.rgb = PEN_PURPLE; add_box_base.line.width = Pt(1.8); set_anim(add_box_base, order=20)
    add_picture_fit(s, "chart_diminishing_returns.png", 0.88, 1.32, 5.72, 3.95, order=25, effect="wipe", direction="right", duration=0.55)

    r_box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.98), Inches(1.18), Inches(6.00), Inches(4.25))
    r_box.adjustments[0] = 0.04; r_box.fill.solid(); r_box.fill.fore_color.rgb = CARD_BG
    r_box.line.color.rgb = PEN_AMBER; r_box.line.width = Pt(1.8); set_anim(r_box, order=35)
    add_picture_fit(s, "chart_federalism_gap.png", 7.12, 1.40, 5.72, 3.80, order=40, effect="wipe", direction="right", duration=0.55)

    add_kpi_hero(
        s, 0.74, 5.58, 12.24, 1.22,
        "HANDOFF TEST FOR MEMBER 2", "Does ₹11.21L Cr Crowd In Private Capital?",
        "Or simply migrate balance-sheet risk?", accent=PEN_BLUE, fill=FILL_BLUE, val_size=21, order=55,
    )

    # =========================================================================
    # MEMBER 2 (Slides 6-10)
    # =========================================================================

    # Slide 6: Bank Credit Horizontal Bars vs NBFC Surge
    s = new_notebook_slide(prs, metas[5], "Bank Infra Lending Slowed (4.6%) as NBFC Credit Surged (43.3%)")
    p6 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(7.75), Inches(5.65))
    p6.adjustments[0] = 0.04; p6.fill.solid(); p6.fill.fore_color.rgb = CARD_BG; p6.line.color.rgb = CARD_BORDER; p6.line.width = Pt(1.25)
    set_anim(p6, order=20)
    tb6 = s.shapes.add_textbox(Inches(0.95), Inches(1.25), Inches(7.3), Inches(0.42))
    r6 = tb6.text_frame.paragraphs[0].add_run(); r6.text = "Gross Bank Infra Credit (Oct 2025: ₹13.91L Cr)"
    r6.font.name = SERIF_FONT; r6.font.size = Pt(14); r6.font.bold = True; r6.font.color.rgb = INK_NAVY
    set_anim(tb6, order=22, with_prev=True)

    h_items = [
        ("Total Infra", 13.91, "₹13.91L Cr", INK_NAVY),
        ("Power", 7.44, "₹7.44L (53%)", PEN_CRIMSON),
        ("Roads", 3.38, "₹3.38L (24%)", PEN_BLUE),
        ("Other Infra", 2.00, "₹2.00L", PEN_TEAL),
        ("Telecom", 1.10, "₹1.10L", PEN_PURPLE),
    ]
    for idx, (hlbl, hval, hvstr, hcol) in enumerate(h_items):
        ry = 1.88 + idx * 0.90
        lb = s.shapes.add_textbox(Inches(0.95), Inches(ry + 0.05), Inches(1.45), Inches(0.40))
        lr = lb.text_frame.paragraphs[0].add_run(); lr.text = hlbl
        lr.font.name = CLEAN_FONT; lr.font.size = Pt(12); lr.font.bold = True; lr.font.color.rgb = INK_NAVY
        set_anim(lb, order=25 + idx * 4, duration=0.22, with_prev=True)

        bw = max(0.38, (hval / 15.0) * 4.25)
        hb = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.45), Inches(ry + 0.04), Inches(bw), Inches(0.48))
        hb.fill.solid(); hb.fill.fore_color.rgb = hcol; hb.line.color.rgb = INK_NAVY; hb.line.width = Pt(0.8)
        set_anim(hb, order=26 + idx * 4, effect="wipe", direction="right", duration=0.35)

        vl = s.shapes.add_textbox(Inches(2.55 + bw), Inches(ry + 0.06), Inches(1.90), Inches(0.40))
        vr = vl.text_frame.paragraphs[0].add_run(); vr.text = hvstr
        vr.font.name = CLEAN_FONT; vr.font.size = Pt(11.5); vr.font.bold = True; vr.font.color.rgb = hcol
        set_anim(vl, order=27 + idx * 4, duration=0.22, with_prev=True)

    add_highlight_frame(s, 2.34, 2.70, 4.10, 1.56, PEN_AMBER, order=55, oval=False)
    add_kpi_hero(s, 8.75, 1.15, 4.23, 1.75, "BANK INFRA CREDIT", "+4.6% YoY", "Avoids 2010s ALM NPAs", accent=PEN_BLUE, val_size=29, order=62)
    add_kpi_hero(s, 8.75, 3.10, 4.23, 1.75, "NBFC NET CREDIT", "43.3% CAGR", "Nearly 2× bank growth", accent=PEN_GREEN, val_size=29, order=68)
    add_kpi_hero(s, 8.75, 5.05, 4.23, 1.75, "BANK BOOK CONCENTRATION", "78% Share", "Power + Roads = ₹10.82L Cr", accent=PEN_AMBER, fill=FILL_AMBER, val_size=29, order=74)

    # Slide 7: REITs Cooling + Minimal Regulatory Chips
    s = new_notebook_slide(prs, metas[6], "REIT / InvIT Inflows Cooled After FY24 Despite Liquidity Reforms")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 6.20, 5.65,
        "REIT & InvIT Mobilisation (₹ Thousand Crore)",
        [
            (0.0, 6.36, "₹6.36k", "FY23", INK_MUTED),
            (0.0, 39.02, "₹39.02k", "FY24 Peak", PEN_BLUE),
            (0.0, 31.44, "₹31.44k", "FY25", PEN_TEAL),
            (0.0, 13.89, "₹13.89k", "FY26 Nov", PEN_AMBER),
        ],
        max_val=44.5, start_order=20,
    )
    add_highlight_frame(s, 3.80, 2.68, 2.80, 3.38, PEN_CRIMSON, order=50, oval=False)
    add_kpi_hero(s, 7.20, 1.15, 5.78, 1.72, "SM REIT THRESHOLD CUT 10×", "₹500 → ₹50 Cr", "Multi-scheme urban recycling", accent=PEN_PURPLE, fill=FILL_PURPLE, val_size=26, order=58)
    add_kpi_hero(s, 7.20, 3.08, 5.78, 1.72, "SEBI JAN 2026 RECLASSIFICATION", "Equity Status", "MF & SIF REIT participation eased", accent=PEN_BLUE, fill=FILL_BLUE, val_size=26, order=64)
    add_kpi_hero(s, 7.20, 5.01, 5.78, 1.79, "RBI DIRECTIONS (OCT 2025)", "Strict DCCO Rules", "Stops loan 'evergreening' + HML sync", accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=24, order=70)

    # Slide 8: PPPAC Approvals Surge + Big Pipeline Tiles
    s = new_notebook_slide(prs, metas[7], "Central PPP Approvals Surged 11× — Backed by a ₹17L+ Cr Pipeline")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 6.20, 5.65,
        "PPPAC Approved Cost (₹ Thousand Crore)",
        [
            (0.0, 8.89, "₹8.89k", "FY23 (6)", INK_MUTED),
            (0.0, 49.07, "₹49.07k", "FY24 (9)", PEN_BLUE),
            (0.0, 69.58, "₹69.58k", "FY25 (15)", PEN_TEAL),
            (0.0, 104.69, "₹104.69k", "FY26 Nov (28)", PEN_GREEN),
        ],
        max_val=120.0, start_order=20,
    )
    add_kpi_hero(s, 7.20, 1.15, 5.78, 1.72, "3-YEAR NATIONAL PIPELINE", "852 Projects  |  >₹17L Cr", "India = >90% of South Asia PPI", accent=PEN_BLUE, fill=FILL_BLUE, val_size=21, order=52)
    add_kpi_hero(s, 7.20, 3.08, 2.78, 1.72, "CUMULATIVE PPPAC", "₹5.61L Cr", "129 projects cleared", accent=PEN_GREEN, val_size=22, order=58)
    add_kpi_hero(s, 10.20, 3.08, 2.78, 1.72, "VGF GRANTS (72 PROJ.)", "40% / 80%", "Economic / Social capex", accent=PEN_TEAL, val_size=22, order=62)
    add_chip_card(
        s, 7.20, 5.01, 5.78, 1.79,
        "Bankability Toolkit",
        ["IIPDF ₹150 Cr Advisers  •  NIEI Readiness Index  •  Single-Stage Model RfP"],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14, point_size=12, order=68,
    )

    # Slide 9: Editorial Bridge Illustration (Greenfield Gap vs Brownfield Viaduct)
    s = new_notebook_slide(prs, metas[8], "Capital Prefers Brownfield Assets — Greenfield Falls on Banks")
    add_picture_fit(s, "illus_bridge_paradox.png", 0.74, 1.12, 12.24, 2.35, order=20, effect="fade", duration=0.55)
    add_chip_card(
        s, 0.74, 3.60, 5.92, 1.78,
        "Greenfield: Unpriceable Early Risk",
        ["Land acquisition & clearances", "Utility shifting & demand risk", "Remains bank balance-sheet heavy"],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15, point_size=12.5, order=35,
    )
    add_chip_card(
        s, 6.98, 3.60, 6.00, 1.78,
        "Brownfield: Institutional Yield Flood",
        ["Pensions, insurers, AIFs & InvITs", "Predictable operational toll cash", "De-risked post-construction"],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15, point_size=12.5, order=45,
    )
    add_kpi_hero(
        s, 0.74, 5.56, 12.24, 1.24,
        "REFORM PRIORITY", "Restore the 3rd 'P' — True Partnership",
        "Pre-construction state risk closure  +  predictable renegotiation & exit routes",
        accent=PEN_BLUE, fill=FILL_BLUE, val_size=21, order=60,
    )

    # Slide 10: Risk Migration Diagram + ULB Squeeze Chips
    s = new_notebook_slide(prs, metas[9], "Risk Shifted to NBFCs & Cities Lag Central PPP Capacity", tag="OUR ANALYSIS  •  FINANCING CRITIQUE")
    p10 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.18), Inches(6.00), Inches(4.22))
    p10.adjustments[0] = 0.04; p10.fill.solid(); p10.fill.fore_color.rgb = CARD_BG; p10.line.color.rgb = PEN_PURPLE; p10.line.width = Pt(1.8)
    set_anim(p10, order=20)
    add_picture_fit(s, "risk_migration_pipe.png", 0.88, 1.35, 5.72, 3.85, order=25, effect="wipe", direction="right", duration=0.55)

    add_chip_card(
        s, 6.98, 1.18, 6.00, 4.22,
        "Why States & Cities Trail",
        [
            "EPC vendor mindset ≠ 60-yr PPP",
            "Suppressed viable user charges",
            "Shallow municipal bond markets",
            "Public fear of 'asset selling'",
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=16, point_size=13.5, order=40,
    )
    add_kpi_hero(
        s, 0.74, 5.58, 12.24, 1.22,
        "HANDOFF TO MEMBER 3", "How Does This Shape Roads vs. Railways?",
        "Testing private participation across core surface transport", accent=PEN_GREEN, fill=FILL_GREEN, val_size=20, order=55,
    )

    # =========================================================================
    # MEMBER 3 (Slides 11-15)
    # =========================================================================

    # Slide 11: Highways 4 Giant Metrics + Compact Reform Badges
    s = new_notebook_slide(prs, metas[10], "Highways Scaled 10× on Expressways — Backed by ₹3.06L Cr Capex")
    kpis11 = [
        ("NATIONAL HIGHWAYS", "1,46,572 km", "+60% since FY14", PEN_BLUE),
        ("HIGH-SPEED CORRIDORS", "5,364 km", "~10× surge → 26k FY33", PEN_GREEN),
        ("CONSTRUCTION PACE", "9,704 km/yr", "2.3× decade step-up", PEN_TEAL),
        ("ROADS CAPEX FY26 BE", "₹3.06L Cr", "5.8× vs FY15", PEN_AMBER),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis11):
        add_kpi_hero(s, 0.74 + i * 3.10, 1.22, 2.94, 2.55, kl, kv, ks, accent=kc, val_size=24, order=20 + i * 5)

    add_kpi_hero(s, 0.74, 4.08, 3.92, 2.68, "MONETISATION ENGINE", "₹1.52L Cr + InvIT", "First Public InvIT in 2026\n+ ₹8.3L Cr PPP Pipeline", accent=PEN_BLUE, fill=FILL_BLUE, val_size=21, order=48)
    add_kpi_hero(s, 4.90, 4.08, 3.92, 2.68, "URBAN RING ROADS", "Value Capture", "Land pooling & bypasses for\n>1L pop. cities", accent=PEN_GREEN, fill=FILL_GREEN, val_size=21, order=54)
    add_kpi_hero(s, 9.06, 4.08, 3.92, 2.68, "QUALITY TECH STACK", "Drones + AIMC + AI", "Fixed-cost bidding &\nAI crack detection", accent=PEN_TEAL, fill=FILL_TEAL, val_size=21, order=60)

    # Slide 12: Rural Hero Stat Tiles + Giant Progress Gauge
    s = new_notebook_slide(prs, metas[11], "Rural Roads Exceed 99.7% — While FY26 NH Builds Hit 49.4% by Q3")
    add_kpi_hero(s, 0.74, 1.20, 5.85, 1.72, "PMGSY LAST-MILE COVERAGE", ">99.7% Connected", "Eligible rural habitations", accent=PEN_GREEN, fill=FILL_GREEN, val_size=27, order=20)
    add_kpi_hero(s, 0.74, 3.10, 2.82, 1.72, "PM-JANMAN", "8,000 km", "Tribal PVTGs (7.3k ok)", accent=PEN_TEAL, val_size=23, order=28)
    add_kpi_hero(s, 3.77, 3.10, 2.82, 1.72, "PMGSY-IV (FY25–29)", "₹70,125 Cr", "25,000 villages • 62.5k km", accent=PEN_BLUE, val_size=23, order=34)
    add_chip_card(s, 0.74, 5.02, 5.85, 1.76, "GIS Convergence", ["PM GatiShakti mapping + DA-JGUA alignment"], accent=PEN_GREEN, fill=CARD_BG, title_size=14, point_size=12.5, order=40)

    # Right Gauge
    gcard = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.88), Inches(1.20), Inches(6.10), Inches(5.58))
    gcard.adjustments[0] = 0.04; gcard.fill.solid(); gcard.fill.fore_color.rgb = CARD_BG; gcard.line.color.rgb = PEN_CRIMSON; gcard.line.width = Pt(2.0)
    set_anim(gcard, order=45)
    gt = s.shapes.add_textbox(Inches(7.15), Inches(1.42), Inches(5.55), Inches(0.55))
    gr = gt.text_frame.paragraphs[0].add_run(); gr.text = "FY26 National Highway Target Pace"
    gr.font.name = SERIF_FONT; gr.font.size = Pt(16); gr.font.bold = True; gr.font.color.rgb = PEN_CRIMSON
    set_anim(gt, order=48, with_prev=True)

    track = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.15), Inches(2.35), Inches(5.55), Inches(0.85))
    track.adjustments[0] = 0.22; track.fill.solid(); track.fill.fore_color.rgb = BAR_TRACK; track.line.color.rgb = INK_MUTED
    set_anim(track, order=50)
    fill_g = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.15), Inches(2.35), Inches(5.55 * 0.4938), Inches(0.85))
    fill_g.adjustments[0] = 0.22; fill_g.fill.solid(); fill_g.fill.fore_color.rgb = PEN_AMBER; fill_g.line.fill.background()
    set_anim(fill_g, order=55, effect="wipe", direction="right", duration=0.65)

    big_pct = s.shapes.add_textbox(Inches(7.15), Inches(3.45), Inches(5.55), Inches(1.15))
    bp = big_pct.text_frame.paragraphs[0]; bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run(); br.text = "49.4% Complete"
    br.font.name = CLEAN_FONT; br.font.size = Pt(28); br.font.bold = True; br.font.color.rgb = PEN_CRIMSON
    bp2 = big_pct.text_frame.add_paragraph(); bp2.alignment = PP_ALIGN.CENTER
    br2 = bp2.add_run(); br2.text = "4,938 km built out of 10,000 km target (to Dec 31)"
    br2.font.name = CLEAN_FONT; br2.font.size = Pt(12); br2.font.color.rgb = INK_NAVY
    set_anim(big_pct, order=60)

    add_chip_card(s, 7.15, 4.90, 5.55, 1.55, "Strategic Shift", ["Heavy Q4 bunching risk  •  Focus pivots from raw km to port nodes"], accent=PEN_AMBER, fill=FILL_AMBER, title_size=14, point_size=12, order=68)

    # Slide 13: Railways Bars + Clean Stat Grid
    s = new_notebook_slide(prs, metas[12], "Indian Railways: 99.1% Electrified & 96.4% Freight Corridors Live")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 3.00, 3.95,
        "TrackPace (km/yr)",
        [(0.0, 1499, "1,499", "2004–14", INK_MUTED), (0.0, 3118, "3,118", "2014–24", PEN_BLUE)],
        max_val=3650, start_order=20,
    )
    add_vertical_bars_panel(
        s, 3.88, 1.15, 3.00, 3.95,
        "Rail Capex (₹L Cr)",
        [(0.0, 0.99, "₹0.99L", "2014–19", INK_MUTED), (0.0, 2.65, "₹2.65L", "FY26 BE", PEN_GREEN)],
        max_val=3.15, start_order=32,
    )
    add_kpi_hero(s, 0.74, 5.26, 6.14, 1.52, "69,439 ROUTE-KM NETWORK", "99.1% Electrified", "+3,500 km FY26 extension target", accent=PEN_TEAL, val_size=24, order=45)

    r13 = [
        (7.14, 1.15, "DEDICATED FREIGHT (DFCs)", "96.4% Live", "2,741 / 2,843 km  •  EDFC 100%", PEN_BLUE, FILL_BLUE),
        (10.16, 1.15, "3 ECONOMIC CORRIDORS", "₹11.17L Cr", "434 GatiShakti rail projects", PEN_GREEN, FILL_GREEN),
        (7.14, 3.12, "MUMBAI–AHMEDABAD HSR", ">55% Done", "Full land & civil packages live", PEN_TEAL, FILL_TEAL),
        (10.16, 3.12, "STATIONS & SPEED", "1,337 Hubs", "78%+ track ≥110 kmph  •  Kavach", PEN_PURPLE, FILL_PURPLE),
    ]
    for idx, (rx, ry, rl, rv, rs, rc, rf) in enumerate(r13):
        add_kpi_hero(s, rx, ry, 2.82, 1.80, rl, rv, rs, accent=rc, fill=rf, val_size=22, order=52 + idx * 5)
    add_chip_card(s, 7.14, 5.10, 5.84, 1.68, "Safety & Signalling Overhaul", ["Kavach ATP  •  Electronic Interlocking  •  Auto Block Signalling"], accent=PEN_BLUE, fill=CARD_BG, title_size=14, point_size=12, order=75)

    # Slide 14: Proportional Scale Chart (Roads vs Rail PPPs)
    s = new_notebook_slide(prs, metas[13], "Modal PPP Gap: All Rail PPPs Equal Just 12% of One Year's Budget")
    p14 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(12.24), Inches(4.15))
    p14.adjustments[0] = 0.04; p14.fill.solid(); p14.fill.fore_color.rgb = CARD_BG; p14.line.color.rgb = CARD_BORDER; p14.line.width = Pt(1.25)
    set_anim(p14, order=20)
    add_picture_fit(s, "modal_ppp_scale.png", 0.90, 1.25, 11.90, 3.95, order=25, effect="wipe", direction="right", duration=0.60)

    add_kpi_hero(s, 0.74, 5.45, 5.95, 1.35, "ROADS MONETISATION", "₹1.52L Cr + 2026 InvIT", "Standardised HAM / TOT / BOT models", accent=PEN_GREEN, fill=FILL_GREEN, val_size=21, order=45)
    add_kpi_hero(s, 6.95, 5.45, 6.03, 1.35, "RAIL PPP FOOTPRINT", "18 Done + 7 Live + 15 Stns", "Barely 12% of ₹2.65L cr annual budget", accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=21, order=55)

    # Slide 15: Freight Cross-Subsidy Visual + Minimal Tradeoff KPIs
    s = new_notebook_slide(prs, metas[14], "Freight Cross-Subsidies & Capital-Heavy Rail Curb PPP Entry", tag="OUR ANALYSIS  •  POLITICAL ECONOMY")
    p15 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.18), Inches(6.00), Inches(4.22))
    p15.adjustments[0] = 0.04; p15.fill.solid(); p15.fill.fore_color.rgb = CARD_BG; p15.line.color.rgb = PEN_CRIMSON; p15.line.width = Pt(1.8)
    set_anim(p15, order=20)
    add_picture_fit(s, "chart_rail_subsidy.png", 0.88, 1.30, 5.72, 3.95, order=26, effect="wipe", direction="up", duration=0.55)

    add_chip_card(
        s, 6.98, 1.18, 6.00, 4.22,
        "2. Capital Intensity Trade-Off",
        [
            "Automated AIMC & bullet rail = capital-heavy",
            "Lower jobs per ₹1 cr vs. urban transit",
            "Returns depend on port & river links",
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=16, point_size=13.5, order=40,
    )
    add_kpi_hero(
        s, 0.74, 5.58, 12.24, 1.22,
        "HANDOFF TO MEMBER 4", "Aviation, Landlord Ports & Rivers",
        "Why maritime PPPs soared where rail stalled", accent=PEN_TEAL, fill=FILL_TEAL, val_size=21, order=55,
    )

    # =========================================================================
    # MEMBER 4 (Slides 16-20)
    # =========================================================================

    # Slide 16: Aviation Hero Numbers + Airport Density Bar Chart
    s = new_notebook_slide(prs, metas[15], "India Is #3 in Domestic Aviation — With 0.11 Airports Per Million")
    kpis16 = [
        ("AIRPORTS (2014 → 2025)", "74 → 164", "24 greenfield ok (Navi Mumbai live)", PEN_BLUE),
        ("PASSENGERS (FY25 → 31P)", "412M → 665M", "~575M/yr terminal capacity", PEN_GREEN),
        ("AIR CARGO & UDAN", "3.72 MMT", "657 routes (+120 targets)", PEN_TEAL),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis16):
        add_kpi_hero(s, 0.74 + i * 4.14, 1.18, 3.96, 1.92, kl, kv, ks, accent=kc, val_size=24, order=20 + i * 5)

    p16 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(3.30), Inches(6.60), Inches(3.48))
    p16.adjustments[0] = 0.04; p16.fill.solid(); p16.fill.fore_color.rgb = CARD_BG; p16.line.color.rgb = PEN_AMBER; p16.line.width = Pt(1.8)
    set_anim(p16, order=40)
    add_picture_fit(s, "chart_airport_density.png", 0.88, 3.42, 6.30, 3.25, order=44, effect="wipe", direction="right", duration=0.55)

    add_chip_card(
        s, 7.56, 3.30, 5.42, 3.48,
        "Leasing & MRO Reform Stack",
        [
            "Bharatiya Vayuyan Vidheyak (2024)",
            "Aircraft Objects Act (2025 Leasing)",
            "Domestic MRO + DigiYatra + Drone PLI",
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=15, point_size=13, order=55,
    )

    # Slide 17: Ports Bar Chart + Turnaround & Legal Hero KPIs
    s = new_notebook_slide(prs, metas[16], "Landlord Ports Cut Turnaround 31% & Grew PPPs by +377%")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 6.20, 5.65,
        "Ports Cargo & Capacity (MMT)",
        [
            (0.0, 1052, "1,052", "Cargo FY15", INK_MUTED),
            (0.0, 1602, "1,602", "Cargo FY25", PEN_BLUE),
            (0.0, 1561, "1,561", "Cap FY15", INK_MUTED),
            (0.0, 2771, "2,771", "Cap FY25", PEN_GREEN),
        ],
        max_val=3150, start_order=20,
    )
    add_kpi_hero(s, 7.20, 1.15, 5.78, 1.72, "CONTAINER TURNAROUND TIME", "43.4 → 30.1 Hours (-31%)", "2 ports in WB CPPI Top 30", accent=PEN_GREEN, val_size=23, order=50)
    add_kpi_hero(s, 7.20, 3.08, 2.78, 1.72, "PORT PPP AWARDS", "+377% Surge", "₹61,029 Cr (80% target)", accent=PEN_TEAL, fill=FILL_TEAL, val_size=22, order=56)
    add_kpi_hero(s, 10.20, 3.08, 2.78, 1.72, "VADHVAN + PIPELINE", "₹76,220 Cr", "+48 PPPs (₹23k Cr)", accent=PEN_BLUE, fill=FILL_BLUE, val_size=22, order=62)
    add_chip_card(s, 7.20, 5.01, 5.78, 1.79, "Five Modernised 2025 Maritime Acts", ["Single Window  •  Merchant  •  Coastal  •  Bills of Lading  •  Sea Carriage"], accent=PEN_TEAL, fill=CARD_BG, title_size=14, point_size=12, order=68)

    # Slide 18: 8x IWT Cargo Chart + 1/10th Kochi Cost Bar Chart
    s = new_notebook_slide(prs, metas[17], "River Cargo Jumped 8× — While Water Metros Cost 1/10th of Rail")
    p18l = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(5.95), Inches(4.05))
    p18l.adjustments[0] = 0.04; p18l.fill.solid(); p18l.fill.fore_color.rgb = CARD_BG; p18l.line.color.rgb = PEN_BLUE; p18l.line.width = Pt(1.8)
    set_anim(p18l, order=20)
    add_picture_fit(s, "chart_iwt_surge.png", 0.90, 1.25, 5.60, 3.85, order=25, effect="wipe", direction="up", duration=0.55)
    add_kpi_hero(s, 0.74, 5.36, 5.95, 1.44, "32 NATIONAL WATERWAYS (5,155 KM)", "NW-1 +220%  •  NE Links", "7.6 Cr pax  |  QPOM 5-min bridges  •  53 Arth Ganga jetties", accent=PEN_BLUE, fill=FILL_BLUE, val_size=18, order=35)

    p18r = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(6.95), Inches(1.15), Inches(6.03), Inches(4.05))
    p18r.adjustments[0] = 0.04; p18r.fill.solid(); p18r.fill.fore_color.rgb = CARD_BG; p18r.line.color.rgb = PEN_GREEN; p18r.line.width = Pt(1.8)
    set_anim(p18r, order=45)
    add_picture_fit(s, "chart_kochi_cost.png", 7.10, 1.25, 5.70, 3.85, order=50, effect="wipe", direction="up", duration=0.55)
    add_kpi_hero(s, 6.95, 5.36, 6.03, 1.44, "KOCHI WATER METRO (78 KM • 5M+ RIDERS)", "~1/10th Metro Cost", "LTO electric ferries  •  21-city replication study", accent=PEN_GREEN, fill=FILL_GREEN, val_size=19, order=60)

    # Slide 19: ₹69,725 Cr Shipbuilding 4 Clean Visual Pillars
    s = new_notebook_slide(prs, metas[18], "₹69,725 Crore ($8.3B) Package Launches Domestic Shipbuilding")
    p19 = [
        (0.74, 1.20, "1. SBFAS INCENTIVES (TO 2036)", "₹24,736 Cr", "+₹4,001 cr green shipbreaking", PEN_BLUE),
        (6.92, 1.20, "2. MARITIME DEVELOPMENT FUND", "₹25,000 Cr", "₹20k cr equity + ₹5k cr subvention", PEN_GREEN),
        (0.74, 3.22, "3. SHIPBUILDING DEV (SbDS)", "₹19,989 Cr", "4.5M GT/yr target + Mega clusters", PEN_TEAL),
        (6.92, 3.22, "4. HARMONISED MASTER LIST", "HML Infra Status", "Unlocks long-term vessel finance", PEN_PURPLE),
    ]
    for i, (px, py, pl, pv, ps, pc) in enumerate(p19):
        add_kpi_hero(s, px, py, 6.06, 1.82, pl, pv, ps, accent=pc, val_size=26, order=20 + i * 7)
    add_kpi_hero(
        s, 0.74, 5.26, 12.24, 1.54,
        "MARITIME AMRIT KAAL MODAL TARGETS", "2% → 5% IWT Modal Share",
        "200+ MMT Cargo by 2030  →  500 MMT by 2047", accent=PEN_AMBER, fill=FILL_AMBER, val_size=24, order=55,
    )

    # Slide 20: Clean Institutional Unlock vs Limits
    s = new_notebook_slide(prs, metas[19], "Why Ports Succeeded: Keeping Land While Exiting TAMP Controls", tag="OUR ANALYSIS  •  INSTITUTIONAL LESSON")
    add_chip_card(
        s, 0.74, 1.22, 5.95, 4.18,
        "Ports: Smart Deregulation Sequence",
        [
            "Public authorities kept land & sea channels",
            "Bidded out terminal ops to PPPs",
            "Withdrew TAMP tariff micromanagement",
            "Dynamic pricing drove +377% PPP surge",
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=16, point_size=13.5, order=20,
    )
    add_highlight_frame(s, 0.69, 1.17, 6.05, 4.28, PEN_TEAL, order=35, oval=False)
    add_chip_card(
        s, 6.95, 1.22, 6.03, 4.18,
        "Hard Boundaries in Skies & Rivers",
        [
            "Airlines exposed to global lease & FX cycles",
            "21-city Water Metros need year-round depth",
            "River siltation demands steady O&M budgets",
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=16, point_size=13.5, order=45,
    )
    add_kpi_hero(s, 0.74, 5.58, 12.24, 1.22, "HANDOFF TO MEMBER 5", "Power Scale, DISCOM Debt & Clean Grid Bottlenecks", "509 GW capacity vs. legacy debt & grid lags", accent=PEN_BLUE, fill=FILL_BLUE, val_size=20, order=60)

    # =========================================================================
    # MEMBER 5 (Slides 21-25)
    # =========================================================================

    # Slide 21: Power Convergence Bars + Big KPIs
    s = new_notebook_slide(prs, metas[20], "Rural Power Doubled to 22.6 Hours as National Deficit Hit Nil")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 6.20, 5.65,
        "Daily Power Supply Hours: Rural vs. Urban",
        [
            (0.0, 12.5, "12.5 h", "Rural FY14", INK_MUTED),
            (0.0, 22.6, "22.6 h", "Rural FY25", PEN_GREEN),
            (0.0, 22.1, "22.1 h", "Urban FY14", INK_MUTED),
            (0.0, 23.4, "23.4 h", "Urban FY25", PEN_BLUE),
        ],
        max_val=26.5, start_order=20,
    )
    add_highlight_frame(s, 1.25, 2.38, 2.50, 3.68, PEN_GREEN, order=50, oval=False)
    add_kpi_hero(s, 7.20, 1.15, 5.78, 1.72, "INSTALLED CAPACITY (NOV 2025)", "509.74 GW", "+11.6% YoY  |  Deficit 4.2% → Nil", accent=PEN_BLUE, val_size=29, order=56)
    add_kpi_hero(s, 7.20, 3.08, 5.78, 1.72, "ELECTRIFICATION CAPITAL", "₹1.85L Cr Invested", "DDUGJY 18,374 villages • 2.86 cr homes", accent=PEN_TEAL, fill=FILL_TEAL, val_size=24, order=62)
    add_kpi_hero(s, 7.20, 5.01, 5.78, 1.79, "RDSS DISTRIBUTION UPGRADE", "₹3.03L Cr Outlay", "₹2.8L cr ok for feeders & smart meters", accent=PEN_GREEN, fill=FILL_GREEN, val_size=24, order=68)

    # Slide 22: Giant Visual DISCOM Sliver vs Debt Tower!
    s = new_notebook_slide(prs, metas[21], "DISCOMs Turned +₹2,701 Cr Profit — Yet Debt Stock Hit ₹7.26L Cr")
    p22 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(6.45), Inches(5.65))
    p22.adjustments[0] = 0.04; p22.fill.solid(); p22.fill.fore_color.rgb = CARD_BG; p22.line.color.rgb = PEN_CRIMSON; p22.line.width = Pt(1.8)
    set_anim(p22, order=20)
    t22 = s.shapes.add_textbox(Inches(0.95), Inches(1.28), Inches(6.05), Inches(0.42))
    r22 = t22.text_frame.paragraphs[0].add_run(); r22.text = "Annual Flow PAT vs. Legacy Stock Overhang"
    r22.font.name = SERIF_FONT; r22.font.size = Pt(14); r22.font.bold = True; r22.font.color.rgb = PEN_CRIMSON
    set_anim(t22, order=22, with_prev=True)
    add_picture_fit(s, "chart_discom_debt_gap.png", 0.90, 1.78, 6.12, 4.80, order=26, effect="wipe", direction="up", duration=0.60)

    add_kpi_hero(s, 7.42, 1.15, 5.56, 1.72, "LPS ARREARS DISCIPLINE", "₹1.4L Cr → ₹4,927 Cr", "-96% drop in overdue generator bills", accent=PEN_GREEN, fill=FILL_GREEN, val_size=24, order=45)
    add_kpi_hero(s, 7.42, 3.08, 2.68, 1.72, "AT&C LOSSES", "15.04%", "Down from 22.62%", accent=PEN_BLUE, val_size=25, order=52)
    add_kpi_hero(s, 10.30, 3.08, 2.68, 1.72, "ACS–ARR GAP", "₹0.06 / kWh", "Down from ₹0.78", accent=PEN_TEAL, val_size=25, order=56)
    add_chip_card(s, 7.42, 5.01, 5.56, 1.79, "Prudential Norms Enforced", ["3% tariff-gap cap  •  7-instalment legacy clearance  •  Borrowing linked"], accent=PEN_BLUE, fill=FILL_BLUE, title_size=14, point_size=12, order=65)

    # Slide 23: Renewable Doughnut + -29% Transmission Drop
    s = new_notebook_slide(prs, metas[22], "Clean Capacity Hit 49.8% — As Transmission Additions Fell 29%")
    p23 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(5.65), Inches(5.65))
    p23.adjustments[0] = 0.04; p23.fill.solid(); p23.fill.fore_color.rgb = CARD_BG; p23.line.color.rgb = CARD_BORDER; p23.line.width = Pt(1.25)
    set_anim(p23, order=20)
    t23 = s.shapes.add_textbox(Inches(0.95), Inches(1.25), Inches(5.25), Inches(0.42))
    r23 = t23.text_frame.paragraphs[0].add_run(); r23.text = "Renewable Capacity Mix (253.96 GW)"
    r23.font.name = SERIF_FONT; r23.font.size = Pt(14); r23.font.bold = True; r23.font.color.rgb = INK_NAVY
    set_anim(t23, order=22, with_prev=True)

    cdata = CategoryChartData()
    cdata.categories = ["Solar 52%", "Wind 21%", "Hydro 20%", "Bio 5%", "Small Hydro 2%"]
    cdata.add_series("Share", (52, 21, 20, 5, 2))
    cf = s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(1.10), Inches(1.85), Inches(4.90), Inches(4.65), cdata)
    ch = cf.chart; ch.has_title = False; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.font.size = Pt(10); ch.legend.font.name = CLEAN_FONT
    dcols = [PEN_AMBER, PEN_BLUE, PEN_TEAL, PEN_GREEN, PEN_PURPLE]
    for i, pt in enumerate(ch.series[0].points):
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = dcols[i]
    set_anim(cf, order=30, effect="zoom", duration=0.55)

    c_lbl = s.shapes.add_textbox(Inches(2.55), Inches(3.40), Inches(2.00), Inches(0.90))
    ctf = c_lbl.text_frame; ctf.vertical_anchor = MSO_ANCHOR.MIDDLE; ctf.margin_left = ctf.margin_right = 0
    cp1 = ctf.paragraphs[0]; cp1.alignment = PP_ALIGN.CENTER
    cr1 = cp1.add_run(); cr1.text = "253.96 GW"; cr1.font.name = CLEAN_FONT; cr1.font.size = Pt(16); cr1.font.bold = True; cr1.font.color.rgb = INK_NAVY
    cp2 = ctf.add_paragraph(); cp2.alignment = PP_ALIGN.CENTER
    cr2 = cp2.add_run(); cr2.text = "49.83% RE"; cr2.font.name = CLEAN_FONT; cr2.font.size = Pt(13); cr2.font.bold = True; cr2.font.color.rgb = PEN_GREEN
    set_anim(c_lbl, order=34, with_prev=True)

    add_kpi_hero(s, 6.65, 1.15, 6.33, 1.72, "GENERATION ADDED (APR–NOV)", "+173%  (40,939 MW)", "Record +34.56 GW non-fossil (27.2 GW solar)", accent=PEN_GREEN, val_size=24, order=45)
    add_kpi_hero(s, 6.65, 3.05, 6.33, 1.72, "SUBSTATION TRANSFORMATION", "+55%  (60,260 MVA)", "Step-down capacity scaled", accent=PEN_BLUE, val_size=24, order=55)
    add_kpi_hero(s, 6.65, 4.95, 6.33, 1.85, "TRANSMISSION LINES ADDED", "-29%  (3,641 ckm)", "Curtailment risk until BESS & PSP scale", accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=24, order=65)
    add_highlight_frame(s, 6.59, 4.89, 6.45, 1.97, PEN_CRIMSON, order=75, oval=False)

    # Slide 24: Hub-and-Spoke Diagram + 4 Concise Use-Case KPIs
    s = new_notebook_slide(prs, metas[23], "India Energy Stack: Open Consent Rails Turn Consumers Into Sellers")
    p24 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(6.10), Inches(5.65))
    p24.adjustments[0] = 0.04; p24.fill.solid(); p24.fill.fore_color.rgb = CARD_BG; p24.line.color.rgb = CARD_BORDER; p24.line.width = Pt(1.25)
    set_anim(p24, order=20)
    t24 = s.shapes.add_textbox(Inches(0.95), Inches(1.25), Inches(5.65), Inches(0.40))
    r24 = t24.text_frame.paragraphs[0].add_run(); r24.text = "Non-Centralised Federated Power DPI"
    r24.font.name = SERIF_FONT; r24.font.size = Pt(14); r24.font.bold = True; r24.font.color.rgb = INK_NAVY
    set_anim(t24, order=22, with_prev=True)

    cx, cy = 3.79, 4.18
    nodes24 = [
        ("DISCOMs & Utilities", 1.10, 2.25, PEN_BLUE),
        ("Grid Operators", 4.35, 2.25, PEN_TEAL),
        ("Startups & AI", 4.55, 4.15, PEN_PURPLE),
        ("Prosumers / SHGs", 2.71, 5.88, PEN_AMBER),
        ("Regulators (Code)", 0.95, 4.15, PEN_CRIMSON),
    ]
    for i, (_, nx, ny, _) in enumerate(nodes24):
        cn = s.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(nx + 1.075), Inches(ny + 0.27))
        cn.line.color.rgb = INK_MUTED; cn.line.width = Pt(1.4); cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        set_anim(cn, order=31 + i * 3, duration=0.22)

    hub = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.85), Inches(cy - 0.85), Inches(1.70), Inches(1.70))
    hub.fill.solid(); hub.fill.fore_color.rgb = FILL_GREEN; hub.line.color.rgb = PEN_GREEN; hub.line.width = Pt(3.0)
    htf = hub.text_frame; htf.vertical_anchor = MSO_ANCHOR.MIDDLE
    hp = htf.paragraphs[0]; hp.alignment = PP_ALIGN.CENTER
    hr = hp.add_run(); hr.text = "INDIA\nENERGY\nSTACK"; hr.font.name = CLEAN_FONT; hr.font.size = Pt(12); hr.font.bold = True; hr.font.color.rgb = PEN_GREEN
    set_anim(hub, order=25, effect="zoom", duration=0.45)

    for i, (nlbl, nx, ny, ncol) in enumerate(nodes24):
        nd = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(ny), Inches(2.15), Inches(0.54))
        nd.adjustments[0] = 0.25; nd.fill.solid(); nd.fill.fore_color.rgb = CARD_BG; nd.line.color.rgb = ncol; nd.line.width = Pt(1.8)
        ntf = nd.text_frame; ntf.vertical_anchor = MSO_ANCHOR.MIDDLE; ntf.margin_left = ntf.margin_right = 0
        np_ = ntf.paragraphs[0]; np_.alignment = PP_ALIGN.CENTER
        nr = np_.add_run(); nr.text = nlbl; nr.font.name = CLEAN_FONT; nr.font.size = Pt(11); nr.font.bold = True; nr.font.color.rgb = ncol
        set_anim(nd, order=32 + i * 3, duration=0.28, with_prev=True)

    add_kpi_hero(s, 7.08, 1.15, 5.90, 1.72, "NODAL DESIGN (REC LTD.)", "Zero Central Database", "Consent-based data portability", accent=PEN_BLUE, fill=FILL_BLUE, val_size=22, order=55)
    add_kpi_hero(s, 7.08, 3.08, 5.90, 1.72, "DECENTRALISED MARKETS", "P2P Solar + EV Flex", "Prosumers earn directly", accent=PEN_GREEN, fill=FILL_GREEN, val_size=22, order=62)
    add_kpi_hero(s, 7.08, 5.01, 5.90, 1.79, "WOMEN'S LIVELIHOODS", "DAY–NRLM Jeevika SHGs", "Access → Energy Agency", accent=PEN_TEAL, fill=FILL_TEAL, val_size=21, order=69)

    # Slide 25: Federalism Clash + Grid Squeeze Pipe Graphic
    s = new_notebook_slide(prs, metas[24], "Central Enforcement Fixed Cash Flow — Not State Tariff Politics", tag="OUR ANALYSIS  •  FISCAL FEDERALISM")
    add_chip_card(
        s, 0.74, 1.18, 5.95, 2.75,
        "What Drove DISCOM PAT?",
        ["LPS automatic payment coercion", "Conditional RDSS borrowing links", "Farm/household subsidies untouched"],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.5, point_size=13.5, order=20,
    )
    add_chip_card(
        s, 6.95, 1.18, 6.03, 2.75,
        "Electricity (Amendment) Bill 2026",
        ["Retail competition test in states", "Cost-reflective tariff mandate", "₹7.26L cr legacy debt tension"],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=15.5, point_size=13.5, order=32,
    )
    p25 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(4.12), Inches(12.24), Inches(2.68))
    p25.adjustments[0] = 0.04; p25.fill.solid(); p25.fill.fore_color.rgb = CARD_BG; p25.line.color.rgb = PEN_BLUE; p25.line.width = Pt(1.8)
    set_anim(p25, order=44)
    add_picture_fit(s, "chart_grid_squeeze.png", 0.90, 4.25, 11.92, 2.40, order=48, effect="wipe", direction="right", duration=0.60)

    # =========================================================================
    # MEMBER 6 (Slides 26-30)
    # =========================================================================

    # Slide 26: Telecom Shock 4 KPIs + BharatNet Plateau Chart + 4 GW AI Card
    s = new_notebook_slide(prs, metas[25], "Data Crashed 97% (₹8.27/GB) — As AI Data Centres Target 4 GW")
    kpis26 = [
        ("DATA COST / GB", "₹269 → ₹8.27", "-97% shock since 2014", PEN_GREEN),
        ("MONTHLY USAGE", "25.24 GB", "409× consumption surge", PEN_BLUE),
        ("5G & BROADBAND", "99.9% Districts", "99.6 Cr broadband links", PEN_TEAL),
        ("ROW, PLI & CYBER", "451 → 40 Days", "₹1L cr PLI  •  ₹660 cr saved", PEN_PURPLE),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis26):
        add_kpi_hero(s, 0.74 + i * 3.10, 1.15, 2.94, 1.65, kl, kv, ks, accent=kc, val_size=21, order=20 + i * 5)

    add_vertical_bars_panel(
        s, 0.74, 3.00, 6.20, 3.80,
        "BharatNet Plateau: GPs (Lakh) & OFC (Lakh km)",
        [
            (0.0, 2.09, "2.09L", "GP Dec23", INK_MUTED),
            (0.0, 2.14, "2.14L", "GP Dec24", PEN_BLUE),
            (0.0, 2.15, "2.15L", "GP Dec25", PEN_TEAL),
            (0.0, 6.77, "6.77L", "OFC 23", INK_MUTED),
            (0.0, 6.93, "6.93L", "OFC 24", PEN_BLUE),
            (0.0, 6.95, "6.95L", "OFC 25", PEN_TEAL),
        ],
        max_val=8.1, start_order=44,
    )
    add_kpi_hero(s, 7.20, 3.00, 5.78, 1.80, "AI & CLOUD DATA CENTRES", "1,280 MW → 4 GW", "3× load surge by 2030 (179 DCs)", accent=PEN_AMBER, fill=FILL_AMBER, val_size=25, order=72)
    add_chip_card(s, 7.20, 4.98, 5.78, 1.82, "Grid Collision & Cloud", ["26 MeghRaj Cloud CSPs  •  4 GW tests regional grids"], accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=14, point_size=12, order=78)

    # Slide 27: Illustrated Icon Columns (Water Drop, Heritage Arch, Rocket)
    s = new_notebook_slide(prs, metas[26], "Water (>81% Taps), Tourism & Commercial Space Milestones")
    cols27 = [
        (0.74, "icon_water.png", "Water & Rivers", "15.76 Cr Homes", ["JJM extended to 2028 (₹67k cr)", "Namami Gange: 6,327 dolphins", "C-Flood & 145 River Cities"], PEN_TEAL, FILL_TEAL),
        (4.94, "icon_tourism.png", "Tourism Upgrades", "145 Destinations", ["Swadesh Darshan 2.0 (53 proj.)", "CBDD (38)  •  PRASHAD (54)", "₹4,634 cr utility modernisation"], PEN_AMBER, FILL_AMBER),
        (9.14, "icon_space.png", "Space Frontier", "56 Satellites", ["SpaDeX docking • NISAR • 100th GSLV", "300+ startups (₹1k cr IN-SPACe VC)", "2035 Station  •  2040 Lunar"], PEN_PURPLE, FILL_PURPLE),
    ]
    for i, (cx, ic, cttl, chero, cpts, cc, cf) in enumerate(cols27):
        box = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(cx), Inches(1.18), Inches(3.84), Inches(5.60))
        box.adjustments[0] = 0.05; box.fill.solid(); box.fill.fore_color.rgb = cf; box.line.color.rgb = cc; box.line.width = Pt(1.8)
        set_anim(box, order=20 + i * 10)
        add_picture_fit(s, ic, cx + 0.92, 1.32, 2.00, 1.55, order=23 + i * 10, effect="zoom", duration=0.45)

        tb = s.shapes.add_textbox(Inches(cx + 0.16), Inches(2.95), Inches(3.52), Inches(3.65))
        tf = tb.text_frame; tf.word_wrap = True
        p0 = tf.paragraphs[0]; p0.alignment = PP_ALIGN.CENTER; p0.space_after = Pt(4)
        r0 = p0.add_run(); r0.text = cttl; r0.font.name = SERIF_FONT; r0.font.size = Pt(15); r0.font.bold = True; r0.font.color.rgb = cc
        p1 = tf.add_paragraph(); p1.alignment = PP_ALIGN.CENTER; p1.space_after = Pt(10)
        r1 = p1.add_run(); r1.text = chero; r1.font.name = CLEAN_FONT; r1.font.size = Pt(22); r1.font.bold = True; r1.font.color.rgb = INK_NAVY
        for pt in cpts:
            pp = tf.add_paragraph(); pp.space_after = Pt(6)
            rp = pp.add_run(); rp.text = f"•  {pt}"; rp.font.name = CLEAN_FONT; rp.font.size = Pt(12); rp.font.bold = True; rp.font.color.rgb = INK_NAVY
        set_anim(tb, order=26 + i * 10, duration=0.35, with_prev=True)

    # Slide 28: Minimal 3 vs 3 Strategic Scorecard
    s = new_notebook_slide(prs, metas[27], "Strategic Balance Sheet: Three Wins vs. Three Structural Risks")
    wins = [
        ("1. SYSTEM INTEGRATION", "GatiShakti + ULIP + Corridors", "Cross-ministry multimodal planning"),
        ("2. REGULATORY MATURITY", "DCCO • SM REITs • TAMP Exit", "Predictable rules as markets deepen"),
        ("3. WIDENED SCOPE", "DPI + Clean Grid + Space", "Beyond physical concrete alone"),
    ]
    risks = [
        ("1. OUTPUT-HEAVY TRACKING", "km / Taps / GW Counts", "Eclipses durability & outcomes"),
        ("2. GREENFIELD AVERSION", "Centre ₹11.2L Cr Heavy Lift", "Private funds prefer brownfield"),
        ("3. GRID & STATE LAGS", "-29% Grid Lines vs 50% RE", "Weak ULB pricing & PPP cells"),
    ]
    for i, (wt, wv, ws) in enumerate(wins):
        add_kpi_hero(s, 0.74, 1.25 + i * 1.88, 5.95, 1.66, wt, wv, ws, accent=PEN_GREEN, fill=FILL_GREEN, val_size=19, order=20 + i * 6)
    for i, (rt, rv, rs) in enumerate(risks):
        add_kpi_hero(s, 6.98, 1.25 + i * 1.88, 6.00, 1.66, rt, rv, rs, accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=19, order=40 + i * 6)

    # Slide 29: Unmeasured Audit Tiles (Crisp Visual Punchline)
    s = new_notebook_slide(prs, metas[28], "Four Outcomes Still Missing From Infrastructure Scorecards", tag="OUR ANALYSIS  •  MEASUREMENT AUDIT")
    gaps29 = [
        (0.74, 1.20, "1. HARDWARE VS QUALITY", "Taps ≠ Safe Water", "No potability, aquifer or panchayat O&M metrics", PEN_TEAL, FILL_TEAL),
        (6.92, 1.20, "2. EXECUTION TRANSPARENCY", "Missing Overruns", "No ministry table of time/cost overrun rates", PEN_CRIMSON, FILL_CRIMSON),
        (0.74, 3.22, "3. ASSET DURABILITY", "O&M-to-Capex Gap", "Maintenance & utilisation ratios under-reported", PEN_AMBER, FILL_AMBER),
        (6.92, 3.22, "4. EQUITY & JOBS", "No Regional Audit", "Interstate divergence & job elasticity unknown", PEN_PURPLE, FILL_PURPLE),
    ]
    for i, (gx, gy, gl, gv, gs, gc, gf) in enumerate(gaps29):
        add_kpi_hero(s, gx, gy, 6.06, 1.82, gl, gv, gs, accent=gc, fill=gf, val_size=23, order=20 + i * 7)
    add_kpi_hero(
        s, 0.74, 5.26, 12.24, 1.54,
        "CORE EVALUATION LESSON", "Concrete & Gigawatts Measure Fiscal Effort — Not Developmental Return",
        "Shift tracking from physical inputs to durable service outcomes", accent=PEN_BLUE, fill=FILL_BLUE, val_size=19, order=55,
    )

    # Slide 30: Ascending 2047 Staircase Diagram + Clean Thank You
    s = new_notebook_slide(prs, metas[29], "The Next Frontier: Four Second-Generation Shifts Toward 2047")
    p30 = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.74), Inches(1.15), Inches(12.24), Inches(4.30))
    p30.adjustments[0] = 0.04; p30.fill.solid(); p30.fill.fore_color.rgb = CARD_BG; p30.line.color.rgb = CARD_BORDER; p30.line.width = Pt(1.25)
    set_anim(p30, order=20)
    add_picture_fit(s, "staircase_2047.png", 0.88, 1.25, 11.96, 4.10, order=25, effect="wipe", direction="right", duration=0.65)
    add_kpi_hero(
        s, 0.74, 5.62, 12.24, 1.18,
        "CLOSING DISCUSSION", "Thank You  •  Questions & Analytical Discussion",
        "Q&A Ready: Multipliers  •  NBFC Risk  •  Rail PPPs  •  DISCOM Debt  •  Grid Bottleneck",
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, val_size=21, order=45,
    )


def apply_powerpoint_animations_and_transitions(pptx_path: pathlib.Path, metas: list[dict]) -> None:
    ppt = win32com.client.gencache.EnsureDispatch("PowerPoint.Application")
    pres = ppt.Presentations.Open(str(pptx_path), False, False, False)
    try:
        handoff_slides = {1, 6, 11, 16, 21, 26}
        total_effects = 0
        for sl_idx in range(1, pres.Slides.Count + 1):
            sl = pres.Slides(sl_idx)
            dur_s = metas[sl_idx - 1]["dur_s"]
            trans = sl.SlideShowTransition
            trans.EntryEffect = PP_EFFECT_PUSH_LEFT if sl_idx in handoff_slides else PP_EFFECT_FADE
            trans.Duration = 0.65 if sl_idx in handoff_slides else 0.50
            trans.AdvanceOnClick = -1
            trans.AdvanceOnTime = 0
            trans.AdvanceTime = float(dur_s)

            tagged: list[tuple[int, object, str, str, float, float, str]] = []
            for sh_idx in range(1, sl.Shapes.Count + 1):
                sh = sl.Shapes(sh_idx)
                nm = sh.Name or ""
                if nm.startswith("anim|"):
                    _, ord_s, eff, dir_s, sdur_s, sdel_s, mode = nm.split("|")
                    tagged.append((int(ord_s), sh, eff, dir_s, float(sdur_s), float(sdel_s), mode))

            tagged.sort(key=lambda t: t[0])
            seq = sl.TimeLine.MainSequence
            eff_map = {"fade": MSO_EFFECT_FADE, "wipe": MSO_EFFECT_WIPE, "zoom": MSO_EFFECT_ZOOM, "fly": MSO_EFFECT_FLY, "appear": MSO_EFFECT_APPEAR}
            dir_map = {"up": MSO_DIR_UP, "right": MSO_DIR_RIGHT, "down": MSO_DIR_DOWN, "left": MSO_DIR_LEFT}

            for k, (_, sh, eff_k, dir_k, sdur, sdel, mode) in enumerate(tagged):
                trig = 2 if (k == 0 or mode == "with") else 3
                com_eff = seq.AddEffect(sh, eff_map.get(eff_k, MSO_EFFECT_FADE), 0, trig)
                com_eff.Timing.Duration = sdur
                if sdel > 0:
                    com_eff.Timing.TriggerDelayTime = sdel
                if eff_k in ("wipe", "fly"):
                    com_eff.EffectParameters.Direction = dir_map.get(dir_k, MSO_DIR_UP)
                sh.Name = f"elem_{sl_idx}_{k}"
                total_effects += 1

        pres.Save()
        print(f"Applied native PowerPoint transitions (30) & animations ({total_effects}) -> {pptx_path}")
    finally:
        pres.Close()
        ppt.Quit()


def main() -> None:
    metas = parse_script_notes(MD_PATH)
    assert len(metas) == 30, f"Expected 30 beats in script, got {len(metas)}"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    build_all_slides(prs, metas)
    prs.save(str(PPTX_PATH))
    print("Saved visual minimal-text PPTX:", PPTX_PATH)
    apply_powerpoint_animations_and_transitions(PPTX_PATH, metas)


if __name__ == "__main__":
    main()
