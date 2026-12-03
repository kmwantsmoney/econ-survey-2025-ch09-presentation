"""Generate a clean, non-AI institutional editorial 30-slide 16:9 PowerPoint deck
(India_Infrastructure_2047_Presentation.pptx) with Economist/FT visual discipline,
proportional charts, bespoke illustrations, native PowerPoint entrance animations,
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
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Inches, Pt

ROOT_DIR = pathlib.Path(__file__).resolve().parent
ASSETS_DIR = ROOT_DIR / "assets"
MD_PATH = ROOT_DIR / "Presentation_Script_6_Members.md"
PPTX_PATH = ROOT_DIR / "India_Infrastructure_2047_Presentation.pptx"

# Institutional Economist / Financial Times editorial palette
CANVAS_BG = RGBColor(0xF8, 0xF8, 0xF6)       # Crisp warm alabaster canvas
CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)         # Flat matte white panels
SURFACE_TINT = RGBColor(0xF2, 0xF4, 0xF7)    # Subtle slate surface contrast
HAIRLINE = RGBColor(0xDC, 0xE1, 0xE8)        # Quiet structural borders
RULE_DARK = RGBColor(0xC9, 0xD0, 0xDA)       # Header/footer divider rule
BAR_TRACK = RGBColor(0xE8, 0xEC, 0xF1)       # Progress meter track

INK_CHARCOAL = RGBColor(0x14, 0x1C, 0x24)    # Primary dark charcoal ink
INK_BODY = RGBColor(0x2B, 0x36, 0x44)        # Crisp secondary body text
INK_MUTED = RGBColor(0x5A, 0x65, 0x72)       # Kicker & metadata slate
HIST_SLATE = RGBColor(0x87, 0x92, 0xA2)      # Historical / baseline bars

# Restrained 4-tone semantic system
NAVY = RGBColor(0x1A, 0x36, 0x5D)            # Primary institutional authority
PINE = RGBColor(0x1F, 0x6E, 0x58)            # Reform / positive expansion
BRICK = RGBColor(0xB2, 0x3A, 0x2D)           # Risk / deficit / lag / critique
BRASS = RGBColor(0xA8, 0x6A, 0x14)           # Caution / intermediate shift
SLATE = RGBColor(0x3D, 0x4C, 0x5E)           # Structural neutral accent

CLEAN_FONT = "Calibri"
SERIF_FONT = "Georgia"

# Symmetric editorial grid (left = 0.55", width = 12.233", right margin = 0.55")
LM = 0.55
CW = 12.233
DX = -0.19  # Shifts legacy 0.74" grid cleanly to symmetric 0.55"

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


def flat(shape):
    """Strip PowerPoint's default shape drop-shadow and glowing style effects completely."""
    try:
        shape.shadow.inherit = False
    except Exception:
        pass
    el = shape._element
    spPr = el.find(qn("p:spPr"))
    if spPr is not None:
        old = spPr.find(qn("a:effectLst"))
        if old is not None:
            spPr.remove(old)
        spPr.append(parse_xml(f"<a:effectLst {nsdecls('a')}/>"))
    style = el.find(qn("p:style"))
    if style is not None:
        eff_ref = style.find(qn("a:effectRef"))
        if eff_ref is not None:
            eff_ref.set("idx", "0")
    return shape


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
    duration: float = 0.40,
    delay: float = 0.0,
    with_prev: bool = False,
):
    mode = "with" if with_prev else "after"
    shape.name = f"anim|{order:04d}|{effect}|{direction}|{duration:.2f}|{delay:.2f}|{mode}"
    return shape


def new_editorial_slide(prs: Presentation, meta: dict, headline: str, tag: str = "") -> object:
    """Create a spacious 16:9 Economist/FT-style editorial slide with zero clutter."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    sl_num = meta["slide_num"]
    is_analysis = bool(tag)
    hdr_col = BRICK if is_analysis else NAVY

    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = CANVAS_BG

    # Signature top-left editorial marker notch (0.62" wide, sharp rectangle)
    notch = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(LM), Inches(0.22), Inches(0.62), Inches(0.045)))
    notch.fill.solid(); notch.fill.fore_color.rgb = hdr_col; notch.line.fill.background()
    set_anim(notch, order=10, effect="wipe", direction="right", duration=0.40, with_prev=True)

    # Tracked uppercase section kicker
    eye = slide.shapes.add_textbox(Inches(LM + 0.72), Inches(0.16), Inches(8.60), Inches(0.24))
    tf = eye.text_frame; tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    r = tf.paragraphs[0].add_run()
    r.text = tag if tag else "INDIA'S INFRASTRUCTURE STRATEGY  |  KEY INSIGHTS"
    r.font.name = CLEAN_FONT; r.font.size = Pt(9.0); r.font.bold = True
    r.font.color.rgb = hdr_col if is_analysis else INK_MUTED

    # Quiet right-aligned speaker tag (borderless editorial text + thin underline tick)
    sp_box = slide.shapes.add_textbox(Inches(LM + CW - 2.30), Inches(0.16), Inches(2.30), Inches(0.24))
    stf = sp_box.text_frame; stf.word_wrap = False
    stf.margin_left = stf.margin_top = stf.margin_right = stf.margin_bottom = 0
    sp_p = stf.paragraphs[0]; sp_p.alignment = PP_ALIGN.RIGHT
    sr = sp_p.add_run(); sr.text = f"SPEAKER {meta['speaker']:02d}  /  06"
    sr.font.name = CLEAN_FONT; sr.font.size = Pt(9.0); sr.font.bold = True; sr.font.color.rgb = hdr_col

    # Punchy Georgia serif Action Headline
    ttl = slide.shapes.add_textbox(Inches(LM), Inches(0.44), Inches(CW), Inches(0.48))
    ttf = ttl.text_frame; ttf.word_wrap = True
    ttf.margin_left = ttf.margin_top = ttf.margin_right = ttf.margin_bottom = 0
    tr = ttf.paragraphs[0].add_run()
    tr.text = headline
    tr.font.name = SERIF_FONT; tr.font.size = Pt(20.5); tr.font.bold = True; tr.font.color.rgb = INK_CHARCOAL

    # Clean single hairline divider under header
    div = flat(slide.shapes.add_connector(1, Inches(LM), Inches(0.98), Inches(LM + CW), Inches(0.98)))
    div.line.color.rgb = RULE_DARK; div.line.width = Pt(0.85)

    # Minimal borderless footer rule + metadata
    fdiv = flat(slide.shapes.add_connector(1, Inches(LM), Inches(7.06), Inches(LM + CW), Inches(7.06)))
    fdiv.line.color.rgb = HAIRLINE; fdiv.line.width = Pt(0.75)

    ft = slide.shapes.add_textbox(Inches(LM), Inches(7.11), Inches(CW), Inches(0.28))
    ftf = ft.text_frame; ftf.margin_left = ftf.margin_right = ftf.margin_top = ftf.margin_bottom = 0
    fp = ftf.paragraphs[0]
    fr1 = fp.add_run()
    fr1.text = f"Slide {sl_num:02d} / 30   |   Cue @ {meta['cue_time']} ({meta['dur_s']}s)   |   "
    fr1.font.name = CLEAN_FONT; fr1.font.size = Pt(9.0); fr1.font.bold = True; fr1.font.color.rgb = NAVY
    fr2 = fp.add_run()
    fr2.text = re.sub(r"^Slide \d+:\s*", "", meta["title"])
    fr2.font.name = CLEAN_FONT; fr2.font.size = Pt(9.0); fr2.font.color.rgb = INK_MUTED

    # Subtle edge progress bar at very bottom
    ptrk = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(7.465), Inches(13.333), Inches(0.035)))
    ptrk.fill.solid(); ptrk.fill.fore_color.rgb = BAR_TRACK; ptrk.line.fill.background()
    prog = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.0), Inches(7.465), Inches(13.333 * (sl_num / 30.0)), Inches(0.035)))
    prog.fill.solid(); prog.fill.fore_color.rgb = hdr_col; prog.line.fill.background()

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
    pic = flat(slide.shapes.add_picture(str(path), Inches(px), Inches(py), width=Inches(w), height=Inches(h)))
    set_anim(pic, order=order, effect=effect, direction=direction, duration=duration)
    return pic


def add_panel(slide, left: float, top: float, width: float, height: float, accent: RGBColor | None = None, fill: RGBColor = CARD_BG, order: int = 20):
    """Add a sharp-cornered matte white card with hairline border and optional thin top rule."""
    panel = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)))
    panel.fill.solid(); panel.fill.fore_color.rgb = fill
    panel.line.color.rgb = HAIRLINE; panel.line.width = Pt(0.85)
    set_anim(panel, order=order, effect="fade", duration=0.35)
    if accent is not None:
        rule = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.04)))
        rule.fill.solid(); rule.fill.fore_color.rgb = accent; rule.line.fill.background()
        set_anim(rule, order=order + 1, effect="fade", duration=0.25, with_prev=True)
    return panel


def add_chip_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    points: list[str],
    accent: RGBColor = NAVY,
    fill: RGBColor = CARD_BG,
    title_size: float = 15.0,
    point_size: float = 13.0,
    order: int = 20,
    effect: str = "fade",
    direction: str = "up",
):
    """Editorial argument block: sharp white rectangle + crisp vertical left accent stripe."""
    card = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)))
    card.fill.solid(); card.fill.fore_color.rgb = fill
    card.line.color.rgb = HAIRLINE; card.line.width = Pt(0.85)

    tf = card.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.24); tf.margin_right = Inches(0.16)
    tf.margin_top = Inches(0.10); tf.margin_bottom = Inches(0.10)

    p0 = tf.paragraphs[0]
    p0.alignment = PP_ALIGN.LEFT
    p0.space_after = Pt(6)
    r0 = p0.add_run(); r0.text = title
    r0.font.name = SERIF_FONT; r0.font.size = Pt(title_size); r0.font.bold = True; r0.font.color.rgb = INK_CHARCOAL

    for pt_txt in points:
        p = tf.add_paragraph()
        p.space_after = Pt(4)
        r_b = p.add_run(); r_b.text = "—  "
        r_b.font.name = CLEAN_FONT; r_b.font.size = Pt(point_size); r_b.font.bold = True; r_b.font.color.rgb = accent
        r = p.add_run(); r.text = pt_txt
        r.font.name = CLEAN_FONT; r.font.size = Pt(point_size); r.font.bold = False; r.font.color.rgb = INK_BODY

    set_anim(card, order=order, effect=effect, direction=direction, duration=0.40)

    bar = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.055), Inches(height)))
    bar.fill.solid(); bar.fill.fore_color.rgb = accent; bar.line.fill.background()
    set_anim(bar, order=order + 1, effect="wipe", direction="down", duration=0.28, with_prev=True)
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
    accent: RGBColor = NAVY,
    fill: RGBColor = CARD_BG,
    val_size: float = 28.0,
    order: int = 20,
    effect: str = "fade",
    center: bool = False,
):
    """Editorial executive metric block: matte sharp box + thin top accent rule + crisp left-aligned figures."""
    tile = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)))
    tile.fill.solid(); tile.fill.fore_color.rgb = fill
    tile.line.color.rgb = HAIRLINE; tile.line.width = Pt(0.85)

    tf = tile.text_frame; tf.word_wrap = True; tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.20 if not center else 0.10)
    tf.margin_right = Inches(0.14 if not center else 0.10)
    tf.margin_top = Inches(0.08); tf.margin_bottom = Inches(0.06)

    align = PP_ALIGN.CENTER if center else PP_ALIGN.LEFT

    p1 = tf.paragraphs[0]; p1.alignment = align; p1.space_after = Pt(2)
    r1 = p1.add_run(); r1.text = label
    r1.font.name = CLEAN_FONT; r1.font.size = Pt(9.0); r1.font.bold = True; r1.font.color.rgb = INK_MUTED

    p2 = tf.add_paragraph(); p2.alignment = align; p2.space_after = Pt(3)
    r2 = p2.add_run(); r2.text = value
    r2.font.name = CLEAN_FONT; r2.font.size = Pt(val_size); r2.font.bold = True; r2.font.color.rgb = accent

    if tag:
        p3 = tf.add_paragraph(); p3.alignment = align
        r3 = p3.add_run(); r3.text = tag
        r3.font.name = CLEAN_FONT; r3.font.size = Pt(11.0); r3.font.bold = False; r3.font.color.rgb = INK_BODY

    set_anim(tile, order=order, effect=effect, direction="up", duration=0.38)

    bar = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(0.045)))
    bar.fill.solid(); bar.fill.fore_color.rgb = accent; bar.line.fill.background()
    set_anim(bar, order=order + 1, effect="wipe", direction="right", duration=0.28, with_prev=True)
    return tile


def add_highlight_frame(
    slide, left: float, top: float, width: float, height: float,
    color: RGBColor, order: int = 90,
):
    """Quiet editorial dashed rectangle callout (no clumsy oval strokes)."""
    sh = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)))
    sh.fill.background()
    sh.line.color.rgb = color; sh.line.width = Pt(1.4)
    sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
    set_anim(sh, order=order, effect="fade", direction="up", duration=0.40, delay=0.10)
    return sh


def add_vertical_bars_panel(
    slide, left: float, top: float, width: float, height: float,
    title: str, items: list[tuple[float, float, str, str, RGBColor]],
    max_val: float, start_order: int = 20, connectors: bool = False,
):
    """Crisp flat borderless vector bar / waterfall chart inside a matte white editorial panel."""
    panel = add_panel(slide, left, top, width, height, accent=None, fill=CARD_BG, order=start_order)

    tbox = slide.shapes.add_textbox(Inches(left + 0.20), Inches(top + 0.14), Inches(width - 0.40), Inches(0.36))
    ttf = tbox.text_frame; ttf.margin_left = ttf.margin_top = 0
    tr = ttf.paragraphs[0].add_run(); tr.text = title
    tr.font.name = SERIF_FONT; tr.font.size = Pt(13.5); tr.font.bold = True; tr.font.color.rgb = INK_CHARCOAL
    set_anim(tbox, order=start_order + 1, effect="fade", duration=0.25, with_prev=True)

    n = len(items)
    pad_l = left + 0.34
    plot_w = width - 0.68
    base_y = top + height - 0.72
    avail_h = height - 1.46
    slot_w = plot_w / n
    bar_w = min(0.90, slot_w * 0.60)

    # Subtle horizontal gridlines
    for frac in (0.33, 0.66):
        gy = base_y - frac * avail_h
        gl = flat(slide.shapes.add_connector(1, Inches(pad_l - 0.06), Inches(gy), Inches(pad_l + plot_w + 0.06), Inches(gy)))
        gl.line.color.rgb = HAIRLINE; gl.line.width = Pt(0.6); gl.line.dash_style = MSO_LINE_DASH_STYLE.ROUND_DOT
        set_anim(gl, order=start_order + 2, effect="fade", duration=0.20, with_prev=True)

    base = flat(slide.shapes.add_connector(1, Inches(pad_l - 0.08), Inches(base_y), Inches(pad_l + plot_w + 0.08), Inches(base_y)))
    base.line.color.rgb = RULE_DARK; base.line.width = Pt(1.1)
    set_anim(base, order=start_order + 2, effect="wipe", direction="right", duration=0.25, with_prev=True)

    bars_created = []
    ord_cur = start_order + 5
    for i, (lo, hi, v_str, x_lbl, col) in enumerate(items):
        bx = pad_l + i * slot_w + (slot_w - bar_w) * 0.5
        bh = max(0.09, ((hi - lo) / max_val) * avail_h)
        by = base_y - (hi / max_val) * avail_h

        bar = flat(slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bar_w), Inches(bh)))
        bar.fill.solid(); bar.fill.fore_color.rgb = col; bar.line.fill.background()
        set_anim(bar, order=ord_cur, effect="wipe", direction="up", duration=0.30)
        bars_created.append((bar, bx, by, bar_w, bh))

        vt = slide.shapes.add_textbox(Inches(bx - 0.25), Inches(by - 0.34), Inches(bar_w + 0.50), Inches(0.32))
        vtf = vt.text_frame; vtf.margin_left = vtf.margin_right = vtf.margin_top = vtf.margin_bottom = 0
        vp = vtf.paragraphs[0]; vp.alignment = PP_ALIGN.CENTER
        vr = vp.add_run(); vr.text = v_str
        vr.font.name = CLEAN_FONT; vr.font.size = Pt(11.5); vr.font.bold = True; vr.font.color.rgb = col
        set_anim(vt, order=ord_cur + 1, effect="fade", duration=0.22, with_prev=True)

        xt = slide.shapes.add_textbox(Inches(bx - 0.26), Inches(base_y + 0.06), Inches(bar_w + 0.52), Inches(0.56))
        xtf = xt.text_frame; xtf.word_wrap = True
        xtf.margin_left = xtf.margin_right = xtf.margin_top = xtf.margin_bottom = 0
        xp = xtf.paragraphs[0]; xp.alignment = PP_ALIGN.CENTER
        xr = xp.add_run(); xr.text = x_lbl
        xr.font.name = CLEAN_FONT; xr.font.size = Pt(10.5); xr.font.bold = True; xr.font.color.rgb = INK_BODY
        set_anim(xt, order=ord_cur + 2, effect="fade", duration=0.22, with_prev=True)

        if connectors and 1 <= i <= n - 2:
            cy = base_y - (hi / max_val) * avail_h
            next_bx = pad_l + (i + 1) * slot_w + (slot_w - bar_w) * 0.5
            cn = flat(slide.shapes.add_connector(1, Inches(bx + bar_w), Inches(cy), Inches(next_bx), Inches(cy)))
            cn.line.color.rgb = HIST_SLATE; cn.line.width = Pt(0.9); cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            set_anim(cn, order=ord_cur + 3, effect="fade", duration=0.20, with_prev=True)

        ord_cur += 5
    return panel, bars_created


def build_all_slides(prs: Presentation, metas: list[dict]) -> None:
    """Build 30 non-AI institutional editorial slides preserving 100% of content & animations."""

    # =========================================================================
    # MEMBER 1 (Slides 1-5)
    # =========================================================================

    # Slide 1: Hero Panorama + 6 Clean Architectural Agenda Strips
    s = new_editorial_slide(prs, metas[0], "India's Infrastructure Pivot: From Asset Silos to Systems @2047")
    add_picture_fit(s, "illus_hero_panorama.png", LM, 1.08, CW, 3.38, order=20, effect="fade", duration=0.55)
    pills1 = [
        ("1. Capex Engine", "0:00 – 3:20", NAVY),
        ("2. Private Finance", "3:20 – 6:40", SLATE),
        ("3. Roads & Rail", "6:40 – 10:00", PINE),
        ("4. Skies & Ports", "10:00 – 13:20", NAVY),
        ("5. Power & Grid", "13:20 – 16:40", BRASS),
        ("6. Digital & Audit", "16:40 – 20:00", BRICK),
    ]
    for idx, (pt, pw, pc) in enumerate(pills1):
        add_kpi_hero(s, LM + idx * 2.06, 4.78, 1.93, 1.88, f"MEMBER {idx+1}", pt, pw, accent=pc, fill=CARD_BG, val_size=14.5, order=35 + idx * 4, center=True)

    # Slide 2: Union Capex Waterfall + Executive KPI Stack
    s = new_editorial_slide(prs, metas[1], "Union Capex Reached ₹11.21L Cr — But FY25 Growth Dipped")
    _, bars2 = add_vertical_bars_panel(
        s, LM, 1.15, 7.90, 5.65,
        "Union Government Capital Outlay (₹ Lakh Crore)",
        [
            (0.0, 3.07, "₹3.07L", "FY19", HIST_SLATE),
            (0.0, 5.92, "₹5.92L", "FY22\n(+92%)", NAVY),
            (5.92, 7.40, "+₹1.48L", "FY23", PINE),
            (7.40, 9.49, "+₹2.09L", "FY24", PINE),
            (9.49, 10.18, "+₹0.69L", "FY25\nDip", BRICK),
            (10.18, 11.21, "+₹1.03L", "FY26", PINE),
            (0.0, 11.21, "₹11.21L", "FY26 BE", NAVY),
        ],
        max_val=12.6, start_order=20, connectors=True,
    )
    add_kpi_hero(s, 8.68, 1.15, 4.10, 1.75, "GDP MULTIPLIER", "2.5x – 3.5x", "Output per ₹1 capex", accent=NAVY, val_size=28, order=60)
    add_kpi_hero(s, 8.68, 3.10, 4.10, 1.75, "FY22 → FY26 EXPANSION", "+89%", "+92% earlier (FY19–22)", accent=PINE, val_size=30, order=66)
    add_kpi_hero(s, 8.68, 5.05, 4.10, 1.75, "EXECUTION SIGNAL", "+₹0.69L Cr", "Sharp FY25 slowdown", accent=BRICK, fill=SURFACE_TINT, val_size=26, order=72)
    fy25_b = bars2[4]
    add_highlight_frame(s, fy25_b[1] - 0.14, fy25_b[2] - 0.36, fy25_b[3] + 0.28, fy25_b[4] + 0.50, BRICK, order=85)

    # Slide 3: Three-Layer Architectural Stack
    s = new_editorial_slide(prs, metas[2], "Three Coordination Layers Amplify Physical Capital Outlays")
    add_chip_card(
        s, 1.06, 1.22, 11.20, 1.56,
        "Layer 1  •  Spatial Planning",
        ["PM GatiShakti GIS Master Plan (2021)  |  PM GatiShakti Public Private Access"],
        accent=NAVY, fill=CARD_BG, title_size=16, point_size=14, order=20,
    )
    a1 = flat(s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(6.50), Inches(2.90), Inches(0.32), Inches(0.20)))
    a1.rotation = 180; a1.fill.solid(); a1.fill.fore_color.rgb = HIST_SLATE; a1.line.fill.background(); set_anim(a1, order=26)
    add_chip_card(
        s, 1.06, 3.22, 11.20, 1.56,
        "Layer 2  •  Logistics Governance",
        ["National Logistics Policy  |  ULIP Freight APIs  |  LEADS State Ranking"],
        accent=SLATE, fill=SURFACE_TINT, title_size=16, point_size=14, order=35,
    )
    a2 = flat(s.shapes.add_shape(MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(6.50), Inches(4.90), Inches(0.32), Inches(0.20)))
    a2.rotation = 180; a2.fill.solid(); a2.fill.fore_color.rgb = HIST_SLATE; a2.line.fill.background(); set_anim(a2, order=41)
    add_chip_card(
        s, 1.06, 5.22, 11.20, 1.56,
        "Layer 3  •  Digital Public Infrastructure (DPI)",
        ["BharatNet  •  5G  •  UPI  •  Aadhaar  •  DigiYatra  •  FASTag"],
        accent=PINE, fill=CARD_BG, title_size=16, point_size=14, order=50,
    )

    # Slide 4: Execution Leaks Funnel Graphic + Big Headlines
    s = new_editorial_slide(prs, metas[3], "The 2.5x–3.5x Multiplier Erodes Without Lifecycle Contracting")
    add_picture_fit(s, "friction_funnel.png", LM, 1.16, CW, 4.10, order=20, effect="wipe", direction="right", duration=0.65)
    add_kpi_hero(s, LM, 5.38, 3.92, 1.42, "BIDDING REFORM", "Lifecycle Costing", "End L1 lowest-bid myopia", accent=PINE, fill=CARD_BG, val_size=20, order=40)
    add_kpi_hero(s, LM + 4.155, 5.38, 3.92, 1.42, "UPSTREAM QUALITY", "Standardised DPRs", "Tighten pre-bid feasibility", accent=NAVY, fill=CARD_BG, val_size=20, order=46)
    add_kpi_hero(s, LM + 8.31, 5.38, 3.92, 1.42, "CONTRACTING SPEED", "Fast Arbitration", "Unlock stalled project capital", accent=BRICK, fill=SURFACE_TINT, val_size=20, order=52)

    # Slide 5: Diminishing Returns Curve + Federalism Visual Bars
    s = new_editorial_slide(prs, metas[4], "Two Fiscal Tests: Diminishing Returns & State Capacity", tag="OUR ANALYSIS  |  CRITICAL LENS")
    add_panel(s, LM, 1.18, 6.00, 4.25, accent=NAVY, fill=CARD_BG, order=20)
    add_picture_fit(s, "chart_diminishing_returns.png", LM + 0.14, 1.32, 5.72, 3.95, order=25, effect="wipe", direction="right", duration=0.55)

    add_panel(s, LM + 6.233, 1.18, 6.00, 4.25, accent=BRASS, fill=CARD_BG, order=35)
    add_picture_fit(s, "chart_federalism_gap.png", LM + 6.373, 1.40, 5.72, 3.80, order=40, effect="wipe", direction="right", duration=0.55)

    add_kpi_hero(
        s, LM, 5.58, CW, 1.22,
        "HANDOFF TEST FOR MEMBER 2", "Does ₹11.21L Cr Crowd In Private Capital?",
        "Or simply migrate balance-sheet risk?", accent=NAVY, fill=SURFACE_TINT, val_size=21, order=55,
    )

    # =========================================================================
    # MEMBER 2 (Slides 6-10)
    # =========================================================================

    # Slide 6: Bank Credit Horizontal Bars vs NBFC Surge
    s = new_editorial_slide(prs, metas[5], "Bank Infra Lending Slowed (4.6%) as NBFC Credit Surged (43.3%)")
    add_panel(s, LM, 1.15, 7.75, 5.65, accent=None, fill=CARD_BG, order=20)
    tb6 = s.shapes.add_textbox(Inches(LM + 0.22), Inches(1.28), Inches(7.3), Inches(0.42))
    r6 = tb6.text_frame.paragraphs[0].add_run(); r6.text = "Gross Bank Infra Credit (Oct 2025: ₹13.91L Cr)"
    r6.font.name = SERIF_FONT; r6.font.size = Pt(14); r6.font.bold = True; r6.font.color.rgb = INK_CHARCOAL
    set_anim(tb6, order=22, with_prev=True)

    h_items = [
        ("Total Infra", 13.91, "₹13.91L Cr", SLATE),
        ("Power", 7.44, "₹7.44L (53%)", BRICK),
        ("Roads", 3.38, "₹3.38L (24%)", NAVY),
        ("Other Infra", 2.00, "₹2.00L", PINE),
        ("Telecom", 1.10, "₹1.10L", HIST_SLATE),
    ]
    for idx, (hlbl, hval, hvstr, hcol) in enumerate(h_items):
        ry = 1.90 + idx * 0.89
        lb = s.shapes.add_textbox(Inches(LM + 0.22), Inches(ry + 0.05), Inches(1.45), Inches(0.40))
        lr = lb.text_frame.paragraphs[0].add_run(); lr.text = hlbl
        lr.font.name = CLEAN_FONT; lr.font.size = Pt(12); lr.font.bold = True; lr.font.color.rgb = INK_CHARCOAL
        set_anim(lb, order=25 + idx * 4, duration=0.22, with_prev=True)

        bw = max(0.38, (hval / 15.0) * 4.25)
        hb = flat(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(LM + 1.72), Inches(ry + 0.04), Inches(bw), Inches(0.46)))
        hb.fill.solid(); hb.fill.fore_color.rgb = hcol; hb.line.fill.background()
        set_anim(hb, order=26 + idx * 4, effect="wipe", direction="right", duration=0.35)

        vl = s.shapes.add_textbox(Inches(LM + 1.84 + bw), Inches(ry + 0.06), Inches(1.90), Inches(0.40))
        vr = vl.text_frame.paragraphs[0].add_run(); vr.text = hvstr
        vr.font.name = CLEAN_FONT; vr.font.size = Pt(11.5); vr.font.bold = True; vr.font.color.rgb = hcol
        set_anim(vl, order=27 + idx * 4, duration=0.22, with_prev=True)

    add_highlight_frame(s, LM + 1.62, 2.71, 4.10, 1.54, BRICK, order=55)
    add_kpi_hero(s, 8.55, 1.15, 4.23, 1.75, "BANK INFRA CREDIT", "+4.6% YoY", "Avoids 2010s ALM NPAs", accent=NAVY, val_size=29, order=62)
    add_kpi_hero(s, 8.55, 3.10, 4.23, 1.75, "NBFC NET CREDIT", "43.3% CAGR", "Nearly 2× bank growth", accent=PINE, val_size=29, order=68)
    add_kpi_hero(s, 8.55, 5.05, 4.23, 1.75, "BANK BOOK CONCENTRATION", "78% Share", "Power + Roads = ₹10.82L Cr", accent=BRICK, fill=SURFACE_TINT, val_size=29, order=74)

    # Slide 7: REITs Cooling + Regulatory Chips
    s = new_editorial_slide(prs, metas[6], "REIT / InvIT Inflows Cooled After FY24 Despite Liquidity Reforms")
    add_vertical_bars_panel(
        s, LM, 1.15, 6.20, 5.65,
        "REIT & InvIT Mobilisation (₹ Thousand Crore)",
        [
            (0.0, 6.36, "₹6.36k", "FY23", HIST_SLATE),
            (0.0, 39.02, "₹39.02k", "FY24 Peak", NAVY),
            (0.0, 31.44, "₹31.44k", "FY25", PINE),
            (0.0, 13.89, "₹13.89k", "FY26 Nov", BRICK),
        ],
        max_val=44.5, start_order=20,
    )
    add_highlight_frame(s, LM + 3.06, 2.68, 2.80, 3.38, BRICK, order=50)
    add_kpi_hero(s, 7.00, 1.15, 5.78, 1.72, "SM REIT THRESHOLD CUT 10×", "₹500 → ₹50 Cr", "Multi-scheme urban recycling", accent=SLATE, fill=CARD_BG, val_size=26, order=58)
    add_kpi_hero(s, 7.00, 3.08, 5.78, 1.72, "SEBI JAN 2026 RECLASSIFICATION", "Equity Status", "MF & SIF REIT participation eased", accent=NAVY, fill=CARD_BG, val_size=26, order=64)
    add_kpi_hero(s, 7.00, 5.01, 5.78, 1.79, "RBI DIRECTIONS (OCT 2025)", "Strict DCCO Rules", "Stops loan 'evergreening' + HML sync", accent=BRICK, fill=SURFACE_TINT, val_size=24, order=70)

    # Slide 8: PPPAC Approvals Surge + Pipeline Tiles
    s = new_editorial_slide(prs, metas[7], "Central PPP Approvals Surged 11× — Backed by a ₹17L+ Cr Pipeline")
    add_vertical_bars_panel(
        s, LM, 1.15, 6.20, 5.65,
        "PPPAC Approved Cost (₹ Thousand Crore)",
        [
            (0.0, 8.89, "₹8.89k", "FY23 (6)", HIST_SLATE),
            (0.0, 49.07, "₹49.07k", "FY24 (9)", NAVY),
            (0.0, 69.58, "₹69.58k", "FY25 (15)", SLATE),
            (0.0, 104.69, "₹104.69k", "FY26 Nov (28)", PINE),
        ],
        max_val=120.0, start_order=20,
    )
    add_kpi_hero(s, 7.00, 1.15, 5.78, 1.72, "3-YEAR NATIONAL PIPELINE", "852 Projects  |  >₹17L Cr", "India = >90% of South Asia PPI", accent=NAVY, fill=CARD_BG, val_size=21, order=52)
    add_kpi_hero(s, 7.00, 3.08, 2.78, 1.72, "CUMULATIVE PPPAC", "₹5.61L Cr", "129 projects cleared", accent=PINE, val_size=22, order=58)
    add_kpi_hero(s, 10.00, 3.08, 2.78, 1.72, "VGF GRANTS (72 PROJ.)", "40% / 80%", "Economic / Social capex", accent=SLATE, val_size=22, order=62)
    add_chip_card(
        s, 7.00, 5.01, 5.78, 1.79,
        "Bankability Toolkit",
        ["IIPDF ₹150 Cr Advisers  •  NIEI Readiness Index  •  Single-Stage Model RfP"],
        accent=PINE, fill=SURFACE_TINT, title_size=14, point_size=12, order=68,
    )

    # Slide 9: Editorial Bridge Illustration (Greenfield Gap vs Brownfield Viaduct)
    s = new_editorial_slide(prs, metas[8], "Capital Prefers Brownfield Assets — Greenfield Falls on Banks")
    add_picture_fit(s, "illus_bridge_paradox.png", LM, 1.12, CW, 2.35, order=20, effect="fade", duration=0.55)
    add_chip_card(
        s, LM, 3.60, 5.95, 1.78,
        "Greenfield: Unpriceable Early Risk",
        ["Land acquisition & clearances", "Utility shifting & demand risk", "Remains bank balance-sheet heavy"],
        accent=BRICK, fill=CARD_BG, title_size=15, point_size=12.5, order=35,
    )
    add_chip_card(
        s, LM + 6.233, 3.60, 6.00, 1.78,
        "Brownfield: Institutional Yield Flood",
        ["Pensions, insurers, AIFs & InvITs", "Predictable operational toll cash", "De-risked post-construction"],
        accent=PINE, fill=CARD_BG, title_size=15, point_size=12.5, order=45,
    )
    add_kpi_hero(
        s, LM, 5.56, CW, 1.24,
        "REFORM PRIORITY", "Restore the 3rd 'P' — True Partnership",
        "Pre-construction state risk closure  +  predictable renegotiation & exit routes",
        accent=NAVY, fill=SURFACE_TINT, val_size=21, order=60,
    )

    # Slide 10: Risk Migration Diagram + ULB Squeeze Chips
    s = new_editorial_slide(prs, metas[9], "Risk Shifted to NBFCs & Cities Lag Central PPP Capacity", tag="OUR ANALYSIS  |  FINANCING CRITIQUE")
    add_panel(s, LM, 1.18, 6.00, 4.22, accent=BRICK, fill=CARD_BG, order=20)
    add_picture_fit(s, "risk_migration_pipe.png", LM + 0.14, 1.34, 5.72, 3.86, order=25, effect="wipe", direction="right", duration=0.55)

    add_chip_card(
        s, LM + 6.233, 1.18, 6.00, 4.22,
        "Why States & Cities Trail",
        [
            "EPC vendor mindset ≠ 60-yr PPP",
            "Suppressed viable user charges",
            "Shallow municipal bond markets",
            "Public fear of 'asset selling'",
        ],
        accent=BRASS, fill=CARD_BG, title_size=16, point_size=13.5, order=40,
    )
    add_kpi_hero(
        s, LM, 5.58, CW, 1.22,
        "HANDOFF TO MEMBER 3", "How Does This Shape Roads vs. Railways?",
        "Testing private participation across core surface transport", accent=PINE, fill=SURFACE_TINT, val_size=20, order=55,
    )

    # =========================================================================
    # MEMBER 3 (Slides 11-15)
    # =========================================================================

    # Slide 11: Highways 4 Metrics + 3 Reform Pillars
    s = new_editorial_slide(prs, metas[10], "Highways Scaled 10× on Expressways — Backed by ₹3.06L Cr Capex")
    kpis11 = [
        ("NATIONAL HIGHWAYS", "1,46,572 km", "+60% since FY14", NAVY),
        ("HIGH-SPEED CORRIDORS", "5,364 km", "~10× surge → 26k FY33", PINE),
        ("CONSTRUCTION PACE", "9,704 km/yr", "2.3× decade step-up", SLATE),
        ("ROADS CAPEX FY26 BE", "₹3.06L Cr", "5.8× vs FY15", BRASS),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis11):
        add_kpi_hero(s, LM + i * 3.10, 1.22, 2.93, 2.55, kl, kv, ks, accent=kc, val_size=24, order=20 + i * 5)

    add_kpi_hero(s, LM, 4.08, 3.92, 2.68, "MONETISATION ENGINE", "₹1.52L Cr + InvIT", "First Public InvIT in 2026\n+ ₹8.3L Cr PPP Pipeline", accent=NAVY, fill=SURFACE_TINT, val_size=21, order=48)
    add_kpi_hero(s, LM + 4.155, 4.08, 3.92, 2.68, "URBAN RING ROADS", "Value Capture", "Land pooling & bypasses for\n>1L pop. cities", accent=PINE, fill=SURFACE_TINT, val_size=21, order=54)
    add_kpi_hero(s, LM + 8.31, 4.08, 3.92, 2.68, "QUALITY TECH STACK", "Drones + AIMC + AI", "Fixed-cost bidding &\nAI crack detection", accent=SLATE, fill=SURFACE_TINT, val_size=21, order=60)

    # Slide 12: Rural Hero Stat Tiles + Flat Horizontal Gauge
    s = new_editorial_slide(prs, metas[11], "Rural Roads Exceed 99.7% — While FY26 NH Builds Hit 49.4% by Q3")
    add_kpi_hero(s, LM, 1.20, 5.85, 1.72, "PMGSY LAST-MILE COVERAGE", ">99.7% Connected", "Eligible rural habitations", accent=PINE, fill=CARD_BG, val_size=27, order=20)
    add_kpi_hero(s, LM, 3.10, 2.82, 1.72, "PM-JANMAN", "8,000 km", "Tribal PVTGs (7.3k ok)", accent=SLATE, val_size=23, order=28)
    add_kpi_hero(s, LM + 3.03, 3.10, 2.82, 1.72, "PMGSY-IV (FY25–29)", "₹70,125 Cr", "25,000 villages • 62.5k km", accent=NAVY, val_size=23, order=34)
    add_chip_card(s, LM, 5.02, 5.85, 1.76, "GIS Convergence", ["PM GatiShakti mapping + DA-JGUA alignment"], accent=PINE, fill=CARD_BG, title_size=14, point_size=12.5, order=40)

    # Right Gauge (Clean flat horizontal meter)
    add_panel(s, LM + 6.13, 1.20, 6.10, 5.58, accent=BRICK, fill=CARD_BG, order=45)
    gt = s.shapes.add_textbox(Inches(LM + 6.40), Inches(1.42), Inches(5.55), Inches(0.55))
    gr = gt.text_frame.paragraphs[0].add_run(); gr.text = "FY26 National Highway Target Pace"
    gr.font.name = SERIF_FONT; gr.font.size = Pt(16); gr.font.bold = True; gr.font.color.rgb = INK_CHARCOAL
    set_anim(gt, order=48, with_prev=True)

    track = flat(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(LM + 6.40), Inches(2.35), Inches(5.55), Inches(0.76)))
    track.fill.solid(); track.fill.fore_color.rgb = BAR_TRACK; track.line.color.rgb = HAIRLINE; track.line.width = Pt(0.75)
    set_anim(track, order=50)
    fill_g = flat(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(LM + 6.40), Inches(2.35), Inches(5.55 * 0.4938), Inches(0.76)))
    fill_g.fill.solid(); fill_g.fill.fore_color.rgb = BRICK; fill_g.line.fill.background()
    set_anim(fill_g, order=55, effect="wipe", direction="right", duration=0.65)

    big_pct = s.shapes.add_textbox(Inches(LM + 6.40), Inches(3.40), Inches(5.55), Inches(1.15))
    bp = big_pct.text_frame.paragraphs[0]; bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run(); br.text = "49.4% Complete"
    br.font.name = CLEAN_FONT; br.font.size = Pt(28); br.font.bold = True; br.font.color.rgb = BRICK
    bp2 = big_pct.text_frame.add_paragraph(); bp2.alignment = PP_ALIGN.CENTER
    br2 = bp2.add_run(); br2.text = "4,938 km built out of 10,000 km target (to Dec 31)"
    br2.font.name = CLEAN_FONT; br2.font.size = Pt(12); br2.font.color.rgb = INK_BODY
    set_anim(big_pct, order=60)

    add_chip_card(s, LM + 6.40, 4.90, 5.55, 1.55, "Strategic Shift", ["Heavy Q4 bunching risk  •  Focus pivots from raw km to port nodes"], accent=BRASS, fill=SURFACE_TINT, title_size=14, point_size=12, order=68)

    # Slide 13: Railways Bars + Clean Stat Grid
    s = new_editorial_slide(prs, metas[12], "Indian Railways: 99.1% Electrified & 96.4% Freight Corridors Live")
    add_vertical_bars_panel(
        s, LM, 1.15, 3.00, 3.95,
        "TrackPace (km/yr)",
        [(0.0, 1499, "1,499", "2004–14", HIST_SLATE), (0.0, 3118, "3,118", "2014–24", NAVY)],
        max_val=3650, start_order=20,
    )
    add_vertical_bars_panel(
        s, LM + 3.14, 1.15, 3.00, 3.95,
        "Rail Capex (₹L Cr)",
        [(0.0, 0.99, "₹0.99L", "2014–19", HIST_SLATE), (0.0, 2.65, "₹2.65L", "FY26 BE", PINE)],
        max_val=3.15, start_order=32,
    )
    add_kpi_hero(s, LM, 5.26, 6.14, 1.52, "69,439 ROUTE-KM NETWORK", "99.1% Electrified", "+3,500 km FY26 extension target", accent=PINE, val_size=24, order=45)

    r13 = [
        (LM + 6.39, 1.15, "DEDICATED FREIGHT (DFCs)", "96.4% Live", "2,741 / 2,843 km  •  EDFC 100%", NAVY, CARD_BG),
        (LM + 9.41, 1.15, "3 ECONOMIC CORRIDORS", "₹11.17L Cr", "434 GatiShakti rail projects", PINE, CARD_BG),
        (LM + 6.39, 3.12, "MUMBAI–AHMEDABAD HSR", ">55% Done", "Full land & civil packages live", SLATE, CARD_BG),
        (LM + 9.41, 3.12, "STATIONS & SPEED", "1,337 Hubs", "78%+ track ≥110 kmph  •  Kavach", BRASS, CARD_BG),
    ]
    for idx, (rx, ry, rl, rv, rs, rc, rf) in enumerate(r13):
        add_kpi_hero(s, rx, ry, 2.82, 1.80, rl, rv, rs, accent=rc, fill=rf, val_size=22, order=52 + idx * 5)
    add_chip_card(s, LM + 6.39, 5.10, 5.84, 1.68, "Safety & Signalling Overhaul", ["Kavach ATP  •  Electronic Interlocking  •  Auto Block Signalling"], accent=NAVY, fill=SURFACE_TINT, title_size=14, point_size=12, order=75)

    # Slide 14: Proportional Scale Chart (Roads vs Rail PPPs)
    s = new_editorial_slide(prs, metas[13], "Modal PPP Gap: All Rail PPPs Equal Just 12% of One Year's Budget")
    add_panel(s, LM, 1.15, CW, 4.15, accent=None, fill=CARD_BG, order=20)
    add_picture_fit(s, "modal_ppp_scale.png", LM + 0.16, 1.25, CW - 0.32, 3.95, order=25, effect="wipe", direction="right", duration=0.60)

    add_kpi_hero(s, LM, 5.45, 5.95, 1.35, "ROADS MONETISATION", "₹1.52L Cr + 2026 InvIT", "Standardised HAM / TOT / BOT models", accent=PINE, fill=CARD_BG, val_size=21, order=45)
    add_kpi_hero(s, LM + 6.20, 5.45, 6.03, 1.35, "RAIL PPP FOOTPRINT", "18 Done + 7 Live + 15 Stns", "Barely 12% of ₹2.65L cr annual budget", accent=BRICK, fill=SURFACE_TINT, val_size=21, order=55)

    # Slide 15: Freight Cross-Subsidy Visual + Minimal Tradeoff KPIs
    s = new_editorial_slide(prs, metas[14], "Freight Cross-Subsidies & Capital-Heavy Rail Curb PPP Entry", tag="OUR ANALYSIS  |  POLITICAL ECONOMY")
    add_panel(s, LM, 1.18, 6.00, 4.22, accent=BRICK, fill=CARD_BG, order=20)
    add_picture_fit(s, "chart_rail_subsidy.png", LM + 0.14, 1.30, 5.72, 3.95, order=26, effect="wipe", direction="up", duration=0.55)

    add_chip_card(
        s, LM + 6.233, 1.18, 6.00, 4.22,
        "2. Capital Intensity Trade-Off",
        [
            "Automated AIMC & bullet rail = capital-heavy",
            "Lower jobs per ₹1 cr vs. urban transit",
            "Returns depend on port & river links",
        ],
        accent=NAVY, fill=CARD_BG, title_size=16, point_size=13.5, order=40,
    )
    add_kpi_hero(
        s, LM, 5.58, CW, 1.22,
        "HANDOFF TO MEMBER 4", "Aviation, Landlord Ports & Rivers",
        "Why maritime PPPs soared where rail stalled", accent=PINE, fill=SURFACE_TINT, val_size=21, order=55,
    )

    # =========================================================================
    # MEMBER 4 (Slides 16-20)
    # =========================================================================

    # Slide 16: Aviation Hero Numbers + Airport Density Bar Chart
    s = new_editorial_slide(prs, metas[15], "India Is #3 in Domestic Aviation — With 0.11 Airports Per Million")
    kpis16 = [
        ("AIRPORTS (2014 → 2025)", "74 → 164", "24 greenfield ok (Navi Mumbai live)", NAVY),
        ("PASSENGERS (FY25 → 31P)", "412M → 665M", "~575M/yr terminal capacity", PINE),
        ("AIR CARGO & UDAN", "3.72 MMT", "657 routes (+120 targets)", SLATE),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis16):
        add_kpi_hero(s, LM + i * 4.135, 1.18, 3.96, 1.92, kl, kv, ks, accent=kc, val_size=24, order=20 + i * 5)

    add_panel(s, LM, 3.30, 6.60, 3.48, accent=BRICK, fill=CARD_BG, order=40)
    add_picture_fit(s, "chart_airport_density.png", LM + 0.14, 3.42, 6.30, 3.25, order=44, effect="wipe", direction="right", duration=0.55)

    add_chip_card(
        s, LM + 6.81, 3.30, 5.42, 3.48,
        "Leasing & MRO Reform Stack",
        [
            "Bharatiya Vayuyan Vidheyak (2024)",
            "Aircraft Objects Act (2025 Leasing)",
            "Domestic MRO + DigiYatra + Drone PLI",
        ],
        accent=NAVY, fill=SURFACE_TINT, title_size=15, point_size=13, order=55,
    )

    # Slide 17: Ports Bar Chart + Turnaround & Legal Hero KPIs
    s = new_editorial_slide(prs, metas[16], "Landlord Ports Cut Turnaround 31% & Grew PPPs by +377%")
    add_vertical_bars_panel(
        s, LM, 1.15, 6.20, 5.65,
        "Ports Cargo & Capacity (MMT)",
        [
            (0.0, 1052, "1,052", "Cargo FY15", HIST_SLATE),
            (0.0, 1602, "1,602", "Cargo FY25", NAVY),
            (0.0, 1561, "1,561", "Cap FY15", HIST_SLATE),
            (0.0, 2771, "2,771", "Cap FY25", PINE),
        ],
        max_val=3150, start_order=20,
    )
    add_kpi_hero(s, 7.00, 1.15, 5.78, 1.72, "CONTAINER TURNAROUND TIME", "43.4 → 30.1 Hours (-31%)", "2 ports in WB CPPI Top 30", accent=PINE, val_size=23, order=50)
    add_kpi_hero(s, 7.00, 3.08, 2.78, 1.72, "PORT PPP AWARDS", "+377% Surge", "₹61,029 Cr (80% target)", accent=NAVY, fill=CARD_BG, val_size=22, order=56)
    add_kpi_hero(s, 10.00, 3.08, 2.78, 1.72, "VADHVAN + PIPELINE", "₹76,220 Cr", "+48 PPPs (₹23k Cr)", accent=SLATE, fill=CARD_BG, val_size=22, order=62)
    add_chip_card(s, 7.00, 5.01, 5.78, 1.79, "Five Modernised 2025 Maritime Acts", ["Single Window  •  Merchant  •  Coastal  •  Bills of Lading  •  Sea Carriage"], accent=PINE, fill=SURFACE_TINT, title_size=14, point_size=12, order=68)

    # Slide 18: 8x IWT Cargo Chart + 1/10th Kochi Cost Bar Chart
    s = new_editorial_slide(prs, metas[17], "River Cargo Jumped 8× — While Water Metros Cost 1/10th of Rail")
    add_panel(s, LM, 1.15, 5.95, 4.05, accent=NAVY, fill=CARD_BG, order=20)
    add_picture_fit(s, "chart_iwt_surge.png", LM + 0.16, 1.25, 5.60, 3.85, order=25, effect="wipe", direction="up", duration=0.55)
    add_kpi_hero(s, LM, 5.36, 5.95, 1.44, "32 NATIONAL WATERWAYS (5,155 KM)", "NW-1 +220%  •  NE Links", "7.6 Cr pax  |  QPOM 5-min bridges  •  53 Arth Ganga jetties", accent=NAVY, fill=SURFACE_TINT, val_size=18, order=35)

    add_panel(s, LM + 6.20, 1.15, 6.03, 4.05, accent=PINE, fill=CARD_BG, order=45)
    add_picture_fit(s, "chart_kochi_cost.png", LM + 6.35, 1.25, 5.70, 3.85, order=50, effect="wipe", direction="up", duration=0.55)
    add_kpi_hero(s, LM + 6.20, 5.36, 6.03, 1.44, "KOCHI WATER METRO (78 KM • 5M+ RIDERS)", "~1/10th Metro Cost", "LTO electric ferries  •  21-city replication study", accent=PINE, fill=SURFACE_TINT, val_size=19, order=60)

    # Slide 19: ₹69,725 Cr Shipbuilding 4 Pillars
    s = new_editorial_slide(prs, metas[18], "₹69,725 Crore ($8.3B) Package Launches Domestic Shipbuilding")
    p19 = [
        (LM, 1.20, "1. SBFAS INCENTIVES (TO 2036)", "₹24,736 Cr", "+₹4,001 cr green shipbreaking", NAVY),
        (LM + 6.17, 1.20, "2. MARITIME DEVELOPMENT FUND", "₹25,000 Cr", "₹20k cr equity + ₹5k cr subvention", PINE),
        (LM, 3.22, "3. SHIPBUILDING DEV (SbDS)", "₹19,989 Cr", "4.5M GT/yr target + Mega clusters", SLATE),
        (LM + 6.17, 3.22, "4. HARMONISED MASTER LIST", "HML Infra Status", "Unlocks long-term vessel finance", BRASS),
    ]
    for i, (px, py, pl, pv, ps, pc) in enumerate(p19):
        add_kpi_hero(s, px, py, 6.06, 1.82, pl, pv, ps, accent=pc, val_size=26, order=20 + i * 7)
    add_kpi_hero(
        s, LM, 5.26, CW, 1.54,
        "MARITIME AMRIT KAAL MODAL TARGETS", "2% → 5% IWT Modal Share",
        "200+ MMT Cargo by 2030  →  500 MMT by 2047", accent=BRASS, fill=SURFACE_TINT, val_size=24, order=55,
    )

    # Slide 20: Institutional Unlock vs Limits
    s = new_editorial_slide(prs, metas[19], "Why Ports Succeeded: Keeping Land While Exiting TAMP Controls", tag="OUR ANALYSIS  |  INSTITUTIONAL LESSON")
    add_chip_card(
        s, LM, 1.22, 5.95, 4.18,
        "Ports: Smart Deregulation Sequence",
        [
            "Public authorities kept land & sea channels",
            "Bidded out terminal ops to PPPs",
            "Withdrew TAMP tariff micromanagement",
            "Dynamic pricing drove +377% PPP surge",
        ],
        accent=PINE, fill=CARD_BG, title_size=16, point_size=13.5, order=20,
    )
    add_chip_card(
        s, LM + 6.20, 1.22, 6.03, 4.18,
        "Hard Boundaries in Skies & Rivers",
        [
            "Airlines exposed to global lease & FX cycles",
            "21-city Water Metros need year-round depth",
            "River siltation demands steady O&M budgets",
        ],
        accent=BRICK, fill=CARD_BG, title_size=16, point_size=13.5, order=45,
    )
    add_kpi_hero(s, LM, 5.58, CW, 1.22, "HANDOFF TO MEMBER 5", "Power Scale, DISCOM Debt & Clean Grid Bottlenecks", "509 GW capacity vs. legacy debt & grid lags", accent=NAVY, fill=SURFACE_TINT, val_size=20, order=60)

    # =========================================================================
    # MEMBER 5 (Slides 21-25)
    # =========================================================================

    # Slide 21: Power Convergence Bars + Big KPIs
    s = new_editorial_slide(prs, metas[20], "Rural Power Doubled to 22.6 Hours as National Deficit Hit Nil")
    add_vertical_bars_panel(
        s, LM, 1.15, 6.20, 5.65,
        "Daily Power Supply Hours: Rural vs. Urban",
        [
            (0.0, 12.5, "12.5 h", "Rural FY14", HIST_SLATE),
            (0.0, 22.6, "22.6 h", "Rural FY25", PINE),
            (0.0, 22.1, "22.1 h", "Urban FY14", HIST_SLATE),
            (0.0, 23.4, "23.4 h", "Urban FY25", NAVY),
        ],
        max_val=26.5, start_order=20,
    )
    add_highlight_frame(s, LM + 0.50, 2.15, 2.52, 3.92, PINE, order=50)
    add_kpi_hero(s, 7.00, 1.15, 5.78, 1.72, "INSTALLED CAPACITY (NOV 2025)", "509.74 GW", "+11.6% YoY  |  Deficit 4.2% → Nil", accent=NAVY, val_size=29, order=56)
    add_kpi_hero(s, 7.00, 3.08, 5.78, 1.72, "ELECTRIFICATION CAPITAL", "₹1.85L Cr Invested", "DDUGJY 18,374 villages • 2.86 cr homes", accent=SLATE, fill=CARD_BG, val_size=24, order=62)
    add_kpi_hero(s, 7.00, 5.01, 5.78, 1.79, "RDSS DISTRIBUTION UPGRADE", "₹3.03L Cr Outlay", "₹2.8L cr ok for feeders & smart meters", accent=PINE, fill=SURFACE_TINT, val_size=24, order=68)

    # Slide 22: DISCOM Sliver vs Debt Tower
    s = new_editorial_slide(prs, metas[21], "DISCOMs Turned +₹2,701 Cr Profit — Yet Debt Stock Hit ₹7.26L Cr")
    add_panel(s, LM, 1.15, 6.45, 5.65, accent=BRICK, fill=CARD_BG, order=20)
    t22 = s.shapes.add_textbox(Inches(LM + 0.22), Inches(1.28), Inches(6.05), Inches(0.42))
    r22 = t22.text_frame.paragraphs[0].add_run(); r22.text = "Annual Flow PAT vs. Legacy Stock Overhang"
    r22.font.name = SERIF_FONT; r22.font.size = Pt(14); r22.font.bold = True; r22.font.color.rgb = INK_CHARCOAL
    set_anim(t22, order=22, with_prev=True)
    add_picture_fit(s, "chart_discom_debt_gap.png", LM + 0.16, 1.78, 6.12, 4.80, order=26, effect="wipe", direction="up", duration=0.60)

    add_kpi_hero(s, 7.22, 1.15, 5.56, 1.72, "LPS ARREARS DISCIPLINE", "₹1.4L Cr → ₹4,927 Cr", "-96% drop in overdue generator bills", accent=PINE, fill=CARD_BG, val_size=24, order=45)
    add_kpi_hero(s, 7.22, 3.08, 2.68, 1.72, "AT&C LOSSES", "15.04%", "Down from 22.62%", accent=NAVY, val_size=25, order=52)
    add_kpi_hero(s, 10.10, 3.08, 2.68, 1.72, "ACS–ARR GAP", "₹0.06 / kWh", "Down from ₹0.78", accent=SLATE, val_size=25, order=56)
    add_chip_card(s, 7.22, 5.01, 5.56, 1.79, "Prudential Norms Enforced", ["3% tariff-gap cap  •  7-instalment legacy clearance  •  Borrowing linked"], accent=NAVY, fill=SURFACE_TINT, title_size=14, point_size=12, order=65)

    # Slide 23: Renewable Doughnut + -29% Transmission Drop
    s = new_editorial_slide(prs, metas[22], "Clean Capacity Hit 49.8% — As Transmission Additions Fell 29%")
    add_panel(s, LM, 1.15, 5.65, 5.65, accent=None, fill=CARD_BG, order=20)
    t23 = s.shapes.add_textbox(Inches(LM + 0.22), Inches(1.28), Inches(5.25), Inches(0.42))
    r23 = t23.text_frame.paragraphs[0].add_run(); r23.text = "Renewable Capacity Mix (253.96 GW)"
    r23.font.name = SERIF_FONT; r23.font.size = Pt(14); r23.font.bold = True; r23.font.color.rgb = INK_CHARCOAL
    set_anim(t23, order=22, with_prev=True)

    cdata = CategoryChartData()
    cdata.categories = ["Solar 52%", "Wind 21%", "Hydro 20%", "Bio 5%", "Small Hydro 2%"]
    cdata.add_series("Share", (52, 21, 20, 5, 2))
    cf = flat(s.shapes.add_chart(XL_CHART_TYPE.DOUGHNUT, Inches(LM + 0.36), Inches(1.85), Inches(4.90), Inches(4.65), cdata))
    ch = cf.chart; ch.has_title = False; ch.has_legend = True; ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.font.size = Pt(10); ch.legend.font.name = CLEAN_FONT
    dcols = [BRASS, NAVY, PINE, SLATE, HIST_SLATE]
    for i, pt in enumerate(ch.series[0].points):
        pt.format.fill.solid(); pt.format.fill.fore_color.rgb = dcols[i]
    set_anim(cf, order=30, effect="zoom", duration=0.55)

    c_lbl = s.shapes.add_textbox(Inches(LM + 1.81), Inches(3.40), Inches(2.00), Inches(0.90))
    ctf = c_lbl.text_frame; ctf.vertical_anchor = MSO_ANCHOR.MIDDLE; ctf.margin_left = ctf.margin_right = 0
    cp1 = ctf.paragraphs[0]; cp1.alignment = PP_ALIGN.CENTER
    cr1 = cp1.add_run(); cr1.text = "253.96 GW"; cr1.font.name = CLEAN_FONT; cr1.font.size = Pt(16); cr1.font.bold = True; cr1.font.color.rgb = INK_CHARCOAL
    cp2 = ctf.add_paragraph(); cp2.alignment = PP_ALIGN.CENTER
    cr2 = cp2.add_run(); cr2.text = "49.83% RE"; cr2.font.name = CLEAN_FONT; cr2.font.size = Pt(13); cr2.font.bold = True; cr2.font.color.rgb = PINE
    set_anim(c_lbl, order=34, with_prev=True)

    add_kpi_hero(s, 6.45, 1.15, 6.33, 1.72, "GENERATION ADDED (APR–NOV)", "+173%  (40,939 MW)", "Record +34.56 GW non-fossil (27.2 GW solar)", accent=PINE, val_size=24, order=45)
    add_kpi_hero(s, 6.45, 3.05, 6.33, 1.72, "SUBSTATION TRANSFORMATION", "+55%  (60,260 MVA)", "Step-down capacity scaled", accent=NAVY, val_size=24, order=55)
    add_kpi_hero(s, 6.45, 4.95, 6.33, 1.85, "TRANSMISSION LINES ADDED", "-29%  (3,641 ckm)", "Curtailment risk until BESS & PSP scale", accent=BRICK, fill=SURFACE_TINT, val_size=24, order=65)

    # Slide 24: Hub-and-Spoke Diagram (Overlap cleanly fixed + sharp architectural nodes!)
    s = new_editorial_slide(prs, metas[23], "India Energy Stack: Open Consent Rails Turn Consumers Into Sellers")
    add_panel(s, LM, 1.15, 6.10, 5.65, accent=None, fill=CARD_BG, order=20)
    t24 = s.shapes.add_textbox(Inches(LM + 0.22), Inches(1.28), Inches(5.65), Inches(0.40))
    r24 = t24.text_frame.paragraphs[0].add_run(); r24.text = "Non-Centralised Federated Power DPI"
    r24.font.name = SERIF_FONT; r24.font.size = Pt(14); r24.font.bold = True; r24.font.color.rgb = INK_CHARCOAL
    set_anim(t24, order=22, with_prev=True)

    cx, cy = LM + 3.05, 4.20
    nodes24 = [
        ("DISCOMs & Utilities", LM + 0.45, 2.02, NAVY),
        ("Grid Operators", LM + 3.72, 2.02, SLATE),
        ("Startups & AI", LM + 4.10, 3.94, PINE),
        ("Prosumers / SHGs", LM + 2.09, 5.90, BRASS),
        ("Regulators (Code)", LM + 0.16, 3.94, BRICK),
    ]
    for i, (_, nx, ny, _) in enumerate(nodes24):
        cn = flat(s.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(nx + 0.92), Inches(ny + 0.26)))
        cn.line.color.rgb = HIST_SLATE; cn.line.width = Pt(1.2); cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        set_anim(cn, order=31 + i * 3, duration=0.22)

    hub = flat(s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.78), Inches(cy - 0.78), Inches(1.56), Inches(1.56)))
    hub.fill.solid(); hub.fill.fore_color.rgb = CARD_BG; hub.line.color.rgb = PINE; hub.line.width = Pt(2.6)
    htf = hub.text_frame; htf.vertical_anchor = MSO_ANCHOR.MIDDLE
    hp = htf.paragraphs[0]; hp.alignment = PP_ALIGN.CENTER
    hr = hp.add_run(); hr.text = "INDIA\nENERGY\nSTACK"; hr.font.name = CLEAN_FONT; hr.font.size = Pt(11.5); hr.font.bold = True; hr.font.color.rgb = PINE
    set_anim(hub, order=25, effect="zoom", duration=0.45)

    for i, (nlbl, nx, ny, ncol) in enumerate(nodes24):
        nd = flat(s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(nx), Inches(ny), Inches(1.84), Inches(0.52)))
        nd.fill.solid(); nd.fill.fore_color.rgb = CARD_BG; nd.line.color.rgb = ncol; nd.line.width = Pt(1.4)
        ntf = nd.text_frame; ntf.vertical_anchor = MSO_ANCHOR.MIDDLE; ntf.margin_left = ntf.margin_right = 0
        np_ = ntf.paragraphs[0]; np_.alignment = PP_ALIGN.CENTER
        nr = np_.add_run(); nr.text = nlbl; nr.font.name = CLEAN_FONT; nr.font.size = Pt(10.5); nr.font.bold = True; nr.font.color.rgb = ncol
        set_anim(nd, order=32 + i * 3, duration=0.28, with_prev=True)

    add_kpi_hero(s, 6.88, 1.15, 5.90, 1.72, "NODAL DESIGN (REC LTD.)", "Zero Central Database", "Consent-based data portability", accent=NAVY, fill=CARD_BG, val_size=22, order=55)
    add_kpi_hero(s, 6.88, 3.08, 5.90, 1.72, "DECENTRALISED MARKETS", "P2P Solar + EV Flex", "Prosumers earn directly", accent=PINE, fill=CARD_BG, val_size=22, order=62)
    add_kpi_hero(s, 6.88, 5.01, 5.90, 1.79, "WOMEN'S LIVELIHOODS", "DAY–NRLM Jeevika SHGs", "Access → Energy Agency", accent=SLATE, fill=SURFACE_TINT, val_size=21, order=69)

    # Slide 25: Federalism Clash + Grid Squeeze Pipe Graphic
    s = new_editorial_slide(prs, metas[24], "Central Enforcement Fixed Cash Flow — Not State Tariff Politics", tag="OUR ANALYSIS  |  FISCAL FEDERALISM")
    add_chip_card(
        s, LM, 1.18, 5.95, 2.75,
        "What Drove DISCOM PAT?",
        ["LPS automatic payment coercion", "Conditional RDSS borrowing links", "Farm/household subsidies untouched"],
        accent=BRICK, fill=CARD_BG, title_size=15.5, point_size=13.5, order=20,
    )
    add_chip_card(
        s, LM + 6.20, 1.18, 6.03, 2.75,
        "Electricity (Amendment) Bill 2026",
        ["Retail competition test in states", "Cost-reflective tariff mandate", "₹7.26L cr legacy debt tension"],
        accent=BRASS, fill=CARD_BG, title_size=15.5, point_size=13.5, order=32,
    )
    add_panel(s, LM, 4.12, CW, 2.68, accent=NAVY, fill=CARD_BG, order=44)
    add_picture_fit(s, "chart_grid_squeeze.png", LM + 0.16, 4.25, CW - 0.32, 2.40, order=48, effect="wipe", direction="right", duration=0.60)

    # =========================================================================
    # MEMBER 6 (Slides 26-30)
    # =========================================================================

    # Slide 26: Telecom Shock 4 KPIs + BharatNet Plateau Chart + 4 GW AI Card
    s = new_editorial_slide(prs, metas[25], "Data Crashed 97% (₹8.27/GB) — As AI Data Centres Target 4 GW")
    kpis26 = [
        ("DATA COST / GB", "₹269 → ₹8.27", "-97% shock since 2014", PINE),
        ("MONTHLY USAGE", "25.24 GB", "409× consumption surge", NAVY),
        ("5G & BROADBAND", "99.9% Districts", "99.6 Cr broadband links", SLATE),
        ("ROW, PLI & CYBER", "451 → 40 Days", "₹1L cr PLI  •  ₹660 cr saved", BRASS),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis26):
        add_kpi_hero(s, LM + i * 3.10, 1.15, 2.93, 1.65, kl, kv, ks, accent=kc, val_size=21, order=20 + i * 5)

    add_vertical_bars_panel(
        s, LM, 3.00, 6.20, 3.80,
        "BharatNet Plateau: GPs (Lakh) & OFC (Lakh km)",
        [
            (0.0, 2.09, "2.09L", "GP Dec23", HIST_SLATE),
            (0.0, 2.14, "2.14L", "GP Dec24", NAVY),
            (0.0, 2.15, "2.15L", "GP Dec25", PINE),
            (0.0, 6.77, "6.77L", "OFC 23", HIST_SLATE),
            (0.0, 6.93, "6.93L", "OFC 24", NAVY),
            (0.0, 6.95, "6.95L", "OFC 25", PINE),
        ],
        max_val=8.1, start_order=44,
    )
    add_kpi_hero(s, 7.00, 3.00, 5.78, 1.80, "AI & CLOUD DATA CENTRES", "1,280 MW → 4 GW", "3× load surge by 2030 (179 DCs)", accent=BRASS, fill=CARD_BG, val_size=25, order=72)
    add_chip_card(s, 7.00, 4.98, 5.78, 1.82, "Grid Collision & Cloud", ["26 MeghRaj Cloud CSPs  •  4 GW tests regional grids"], accent=BRICK, fill=SURFACE_TINT, title_size=14, point_size=12, order=78)

    # Slide 27: Illustrated Icon Columns (Water Drop, Heritage Arch, Rocket)
    s = new_editorial_slide(prs, metas[26], "Water (>81% Taps), Tourism & Commercial Space Milestones")
    cols27 = [
        (LM, "icon_water.png", "Water & Rivers", "15.76 Cr Homes", ["JJM extended to 2028 (₹67k cr)", "Namami Gange: 6,327 dolphins", "C-Flood & 145 River Cities"], NAVY),
        (LM + 4.19, "icon_tourism.png", "Tourism Upgrades", "145 Destinations", ["Swadesh Darshan 2.0 (53 proj.)", "CBDD (38)  •  PRASHAD (54)", "₹4,634 cr utility modernisation"], BRASS),
        (LM + 8.39, "icon_space.png", "Space Frontier", "56 Satellites", ["SpaDeX docking • NISAR • 100th GSLV", "300+ startups (₹1k cr IN-SPACe VC)", "2035 Station  •  2040 Lunar"], PINE),
    ]
    for i, (cx, ic, cttl, chero, cpts, cc) in enumerate(cols27):
        add_panel(s, cx, 1.18, 3.84, 5.60, accent=cc, fill=CARD_BG, order=20 + i * 10)
        add_picture_fit(s, ic, cx + 0.92, 1.32, 2.00, 1.55, order=23 + i * 10, effect="zoom", duration=0.45)

        tb = s.shapes.add_textbox(Inches(cx + 0.20), Inches(2.96), Inches(3.44), Inches(3.65))
        tf = tb.text_frame; tf.word_wrap = True
        p0 = tf.paragraphs[0]; p0.alignment = PP_ALIGN.CENTER; p0.space_after = Pt(4)
        r0 = p0.add_run(); r0.text = cttl; r0.font.name = SERIF_FONT; r0.font.size = Pt(15); r0.font.bold = True; r0.font.color.rgb = INK_CHARCOAL
        p1 = tf.add_paragraph(); p1.alignment = PP_ALIGN.CENTER; p1.space_after = Pt(12)
        r1 = p1.add_run(); r1.text = chero; r1.font.name = CLEAN_FONT; r1.font.size = Pt(22); r1.font.bold = True; r1.font.color.rgb = cc
        for pt in cpts:
            pp = tf.add_paragraph(); pp.space_after = Pt(7)
            rb = pp.add_run(); rb.text = "—  "; rb.font.name = CLEAN_FONT; rb.font.size = Pt(12); rb.font.bold = True; rb.font.color.rgb = cc
            rp = pp.add_run(); rp.text = pt; rp.font.name = CLEAN_FONT; rp.font.size = Pt(12); rp.font.color.rgb = INK_BODY
        set_anim(tb, order=26 + i * 10, duration=0.35, with_prev=True)

    # Slide 28: Minimal 3 vs 3 Strategic Scorecard
    s = new_editorial_slide(prs, metas[27], "Strategic Balance Sheet: Three Wins vs. Three Structural Risks")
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
        add_kpi_hero(s, LM, 1.25 + i * 1.88, 5.95, 1.66, wt, wv, ws, accent=PINE, fill=CARD_BG, val_size=19, order=20 + i * 6)
    for i, (rt, rv, rs) in enumerate(risks):
        add_kpi_hero(s, LM + 6.23, 1.25 + i * 1.88, 6.00, 1.66, rt, rv, rs, accent=BRICK, fill=SURFACE_TINT, val_size=19, order=40 + i * 6)

    # Slide 29: Unmeasured Audit Tiles
    s = new_editorial_slide(prs, metas[28], "Four Outcomes Still Missing From Infrastructure Scorecards", tag="OUR ANALYSIS  |  MEASUREMENT AUDIT")
    gaps29 = [
        (LM, 1.20, "1. HARDWARE VS QUALITY", "Taps ≠ Safe Water", "No potability, aquifer or panchayat O&M metrics", SLATE, CARD_BG),
        (LM + 6.17, 1.20, "2. EXECUTION TRANSPARENCY", "Missing Overruns", "No ministry table of time/cost overrun rates", BRICK, CARD_BG),
        (LM, 3.22, "3. ASSET DURABILITY", "O&M-to-Capex Gap", "Maintenance & utilisation ratios under-reported", BRASS, CARD_BG),
        (LM + 6.17, 3.22, "4. EQUITY & JOBS", "No Regional Audit", "Interstate divergence & job elasticity unknown", NAVY, CARD_BG),
    ]
    for i, (gx, gy, gl, gv, gs, gc, gf) in enumerate(gaps29):
        add_kpi_hero(s, gx, gy, 6.06, 1.82, gl, gv, gs, accent=gc, fill=gf, val_size=23, order=20 + i * 7)
    add_kpi_hero(
        s, LM, 5.26, CW, 1.54,
        "CORE EVALUATION LESSON", "Concrete & Gigawatts Measure Fiscal Effort — Not Developmental Return",
        "Shift tracking from physical inputs to durable service outcomes", accent=NAVY, fill=SURFACE_TINT, val_size=19, order=55,
    )

    # Slide 30: Ascending 2047 Staircase Diagram + Clean Thank You
    s = new_editorial_slide(prs, metas[29], "The Next Frontier: Four Second-Generation Shifts Toward 2047")
    add_panel(s, LM, 1.15, CW, 4.30, accent=None, fill=CARD_BG, order=20)
    add_picture_fit(s, "staircase_2047.png", LM + 0.14, 1.25, CW - 0.28, 4.10, order=25, effect="wipe", direction="right", duration=0.65)
    add_kpi_hero(
        s, LM, 5.62, CW, 1.18,
        "CLOSING DISCUSSION", "Thank You  •  Questions & Analytical Discussion",
        "Q&A Ready: Multipliers  •  NBFC Risk  •  Rail PPPs  •  DISCOM Debt  •  Grid Bottleneck",
        accent=NAVY, fill=SURFACE_TINT, val_size=21, order=45,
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
    print("Saved non-AI institutional editorial PPTX:", PPTX_PATH)
    apply_powerpoint_animations_and_transitions(PPTX_PATH, metas)


if __name__ == "__main__":
    main()
