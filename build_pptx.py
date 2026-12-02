"""Generate an animated, editable 30-slide 16:9 widescreen PowerPoint deck
(India_Infrastructure_2047_Presentation.pptx) matching the 20-minute 6-member script,
with native PowerPoint transitions, staggered build animations, charts, and presenter notes.
"""

from __future__ import annotations

import pathlib
import re
import tempfile
import win32com.client
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LEGEND_POSITION
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT_DIR = pathlib.Path(__file__).resolve().parent
MD_PATH = ROOT_DIR / "Presentation_Script_6_Members.md"
PPTX_PATH = ROOT_DIR / "India_Infrastructure_2047_Presentation.pptx"

# Warm ruled-notebook color palette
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

# PowerPoint COM enums verified via EnsureDispatch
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
            # Clean markdown bold/italic for clear Presenter View reading
            spoken_clean = re.sub(r"\*\*\*\[Our Analysis\]\*\*\*", "[OUR ANALYSIS]", spoken_raw)
            spoken_clean = re.sub(r"\*\*([^*]+)\*\*", r"\1", spoken_clean)
            spoken_clean = re.sub(r"\*([^*]+)\*", r"\1", spoken_clean)
            spoken_clean = re.sub(r"`([^`]+)`", r"\1", spoken_clean)
            spoken_clean = re.sub(r"\n\s+", "\n\n", spoken_clean)
            m_dur = re.search(r"(\d+)s", dur_raw)
            dur_s = int(m_dur.group(1)) if m_dur else 40
            # Parse "MM:SS — Slide K: Title"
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
    duration: float = 0.45,
    delay: float = 0.0,
    with_prev: bool = False,
):
    """Tag shape with deterministic PowerPoint COM animation metadata."""
    mode = "with" if with_prev else "after"
    shape.name = f"anim|{order:04d}|{effect}|{direction}|{duration:.2f}|{delay:.2f}|{mode}"
    return shape


def new_notebook_slide(prs: Presentation, meta: dict, slide_heading: str) -> tuple:
    """Create a blank 16:9 slide pre-populated with static ruled notebook chrome & footer."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    sp_idx = meta["speaker"] - 1
    sp_col = SPEAKER_COLORS[sp_idx]
    sp_fill = SPEAKER_FILLS[sp_idx]
    sl_num = meta["slide_num"]

    # Paper fill
    bg = slide.background
    bg.fill.solid()
    bg.fill.fore_color.rgb = PAPER_BG

    # Ruled horizontal notebook lines
    y = 1.25
    while y <= 6.80:
        ln = slide.shapes.add_connector(1, Inches(0.0), Inches(y), Inches(13.333), Inches(y))
        ln.line.color.rgb = RULE_LINE
        ln.line.width = Pt(0.75)
        y += 0.56

    # Left pink margin rule
    m_line = slide.shapes.add_connector(1, Inches(0.56), Inches(0.0), Inches(0.56), Inches(7.5))
    m_line.line.color.rgb = MARGIN_RULE
    m_line.line.width = Pt(1.25)

    # Eyebrow text
    eye = slide.shapes.add_textbox(Inches(0.74), Inches(0.14), Inches(8.8), Inches(0.28))
    tf = eye.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_top = tf.margin_right = tf.margin_bottom = 0
    r = tf.paragraphs[0].add_run()
    r.text = "INDIA'S INFRASTRUCTURE & INVESTMENT STRATEGY  •  ANALYTICAL BRIEFING"
    r.font.name = CLEAN_FONT
    r.font.size = Pt(9.5)
    r.font.bold = True
    r.font.color.rgb = INK_MUTED

    # Speaker badge pill (top-right)
    badge = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.10), Inches(0.14), Inches(1.88), Inches(0.36)
    )
    badge.adjustments[0] = 0.28
    badge.fill.solid()
    badge.fill.fore_color.rgb = sp_fill
    badge.line.color.rgb = sp_col
    badge.line.width = Pt(1.5)
    btf = badge.text_frame
    btf.margin_left = btf.margin_right = btf.margin_top = btf.margin_bottom = 0
    btf.vertical_anchor = MSO_ANCHOR.MIDDLE
    bp = btf.paragraphs[0]
    bp.alignment = PP_ALIGN.CENTER
    br = bp.add_run()
    br.text = f"Member {meta['speaker']} / 6"
    br.font.name = CLEAN_FONT
    br.font.size = Pt(10.5)
    br.font.bold = True
    br.font.color.rgb = sp_col

    # Section title (Georgia)
    ttl = slide.shapes.add_textbox(Inches(0.74), Inches(0.42), Inches(10.25), Inches(0.46))
    ttf = ttl.text_frame
    ttf.word_wrap = True
    ttf.margin_left = ttf.margin_top = ttf.margin_right = ttf.margin_bottom = 0
    tr = ttf.paragraphs[0].add_run()
    tr.text = slide_heading
    tr.font.name = SERIF_FONT
    tr.font.size = Pt(19.5)
    tr.font.bold = True
    tr.font.color.rgb = INK_NAVY

    # Animated title accent underline
    ul = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(0.92), Inches(7.2), Inches(0.038)
    )
    ul.fill.solid()
    ul.fill.fore_color.rgb = sp_col
    ul.line.fill.background()
    set_anim(ul, order=10, effect="wipe", direction="right", duration=0.45, with_prev=True)

    # Full-width subtle header divider
    div = slide.shapes.add_connector(1, Inches(0.74), Inches(0.97), Inches(12.98), Inches(0.97))
    div.line.color.rgb = CARD_BORDER
    div.line.width = Pt(0.9)

    # Bottom cue & progress bar (clean reference strip)
    foot_bg = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(7.04), Inches(12.24), Inches(0.32)
    )
    foot_bg.fill.solid()
    foot_bg.fill.fore_color.rgb = RGBColor(0xF3, 0xEF, 0xE4)
    foot_bg.line.color.rgb = CARD_BORDER
    foot_bg.line.width = Pt(0.8)

    # Progress fill strip along bottom edge of footer
    prog_w = 12.24 * (sl_num / 30.0)
    prog = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.74), Inches(7.33), Inches(prog_w), Inches(0.05)
    )
    prog.fill.solid()
    prog.fill.fore_color.rgb = sp_col
    prog.line.fill.background()

    ftf = foot_bg.text_frame
    ftf.vertical_anchor = MSO_ANCHOR.MIDDLE
    ftf.margin_left = Inches(0.14)
    ftf.margin_right = Inches(0.14)
    ftf.margin_top = ftf.margin_bottom = 0
    fp = ftf.paragraphs[0]
    fr1 = fp.add_run()
    fr1.text = f"Slide {sl_num} / 30   •   Cue @ {meta['cue_time']} ({meta['dur_s']}s)   •   "
    fr1.font.name = CLEAN_FONT
    fr1.font.size = Pt(9.5)
    fr1.font.bold = True
    fr1.font.color.rgb = sp_col
    fr2 = fp.add_run()
    fr2.text = re.sub(r"^Slide \d+:\s*", "", meta["title"])
    fr2.font.name = CLEAN_FONT
    fr2.font.size = Pt(9.5)
    fr2.font.color.rgb = INK_MUTED

    # Attach exact spoken script in Speaker Notes
    notes_slide = slide.notes_slide
    notes_slide.notes_text_frame.text = meta["notes"]

    return slide


def add_box_card(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    bullets: list[tuple[str, str]],
    accent: RGBColor = PEN_BLUE,
    fill: RGBColor = CARD_BG,
    title_size: float = 14.0,
    body_size: float = 12.0,
    line_gap: float = 4.0,
    order: int = 20,
    effect: str = "fade",
    direction: str = "up",
    delay: float = 0.08,
):
    """Add a clean editable rounded card with titled heading + bold-prefix bullets."""
    card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    card.adjustments[0] = 0.05
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    card.line.color.rgb = accent
    card.line.width = Pt(1.75)

    tf = card.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.TOP
    tf.margin_left = Inches(0.18)
    tf.margin_right = Inches(0.16)
    tf.margin_top = Inches(0.12)
    tf.margin_bottom = Inches(0.10)

    p0 = tf.paragraphs[0]
    p0.space_after = Pt(line_gap + 2)
    r0 = p0.add_run()
    r0.text = title
    r0.font.name = SERIF_FONT
    r0.font.size = Pt(title_size)
    r0.font.bold = True
    r0.font.color.rgb = accent

    for prefix, rest in bullets:
        p = tf.add_paragraph()
        p.space_after = Pt(line_gap)
        if prefix:
            rp = p.add_run()
            rp.text = prefix
            rp.font.name = CLEAN_FONT
            rp.font.size = Pt(body_size)
            rp.font.bold = True
            rp.font.color.rgb = INK_NAVY
        if rest:
            rr = p.add_run()
            rr.text = rest
            rr.font.name = CLEAN_FONT
            rr.font.size = Pt(body_size)
            rr.font.color.rgb = INK_NAVY

    set_anim(card, order=order, effect=effect, direction=direction, duration=0.45, delay=delay)
    return card


def add_kpi_tile(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    label: str,
    value: str,
    sub: str,
    accent: RGBColor = PEN_BLUE,
    val_size: float = 22.0,
    sub_size: float = 10.5,
    order: int = 20,
    delay: float = 0.06,
):
    """Add a compact KPI tile with accent border and centered big number."""
    tile = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    tile.adjustments[0] = 0.08
    tile.fill.solid()
    tile.fill.fore_color.rgb = CARD_BG
    tile.line.color.rgb = accent
    tile.line.width = Pt(1.85)

    tf = tile.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = Inches(0.12)
    tf.margin_right = Inches(0.12)
    tf.margin_top = Inches(0.06)
    tf.margin_bottom = Inches(0.06)

    p1 = tf.paragraphs[0]
    p1.alignment = PP_ALIGN.CENTER
    p1.space_after = Pt(2)
    r1 = p1.add_run()
    r1.text = label
    r1.font.name = CLEAN_FONT
    r1.font.size = Pt(9.2)
    r1.font.bold = True
    r1.font.color.rgb = INK_MUTED

    p2 = tf.add_paragraph()
    p2.alignment = PP_ALIGN.CENTER
    p2.space_after = Pt(2)
    r2 = p2.add_run()
    r2.text = value
    r2.font.name = CLEAN_FONT
    r2.font.size = Pt(val_size)
    r2.font.bold = True
    r2.font.color.rgb = accent

    if sub:
        p3 = tf.add_paragraph()
        p3.alignment = PP_ALIGN.CENTER
        r3 = p3.add_run()
        r3.text = sub
        r3.font.name = CLEAN_FONT
        r3.font.size = Pt(sub_size)
        r3.font.color.rgb = INK_NAVY

    set_anim(tile, order=order, effect="fade", direction="up", duration=0.42, delay=delay)
    return tile


def add_highlight_frame(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    color: RGBColor,
    order: int = 90,
    oval: bool = False,
):
    """Add a clean translucent highlight outline (rounded frame or oval) that zooms in at climax."""
    kind = MSO_SHAPE.OVAL if oval else MSO_SHAPE.ROUNDED_RECTANGLE
    sh = slide.shapes.add_shape(kind, Inches(left), Inches(top), Inches(width), Inches(height))
    if not oval:
        sh.adjustments[0] = 0.06
    sh.fill.background()
    sh.line.color.rgb = color
    sh.line.width = Pt(2.6)
    set_anim(sh, order=order, effect="zoom", direction="up", duration=0.45, delay=0.15)
    return sh


def add_highlight_ring(
    slide, left: float, top: float, width: float, height: float, color: RGBColor, order: int = 90
):
    """Add an oval highlight ring around chart bars."""
    return add_highlight_frame(slide, left, top, width, height, color, order=order, oval=True)


def add_vertical_bars_panel(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    title: str,
    items: list[tuple[float, float, str, str, RGBColor]],
    max_val: float,
    start_order: int = 20,
    connectors: bool = False,
):
    """Draw a vector bar or waterfall chart inside a clean white container card.
    Each item is (low_val, high_val, value_label, x_label, bar_color).
    """
    panel = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height)
    )
    panel.adjustments[0] = 0.04
    panel.fill.solid()
    panel.fill.fore_color.rgb = CARD_BG
    panel.line.color.rgb = CARD_BORDER
    panel.line.width = Pt(1.25)
    set_anim(panel, order=start_order, effect="fade", direction="up", duration=0.35)

    # Title
    tbox = slide.shapes.add_textbox(Inches(left + 0.16), Inches(top + 0.08), Inches(width - 0.32), Inches(0.36))
    ttf = tbox.text_frame
    ttf.margin_left = ttf.margin_top = 0
    tr = ttf.paragraphs[0].add_run()
    tr.text = title
    tr.font.name = SERIF_FONT
    tr.font.size = Pt(13.0)
    tr.font.bold = True
    tr.font.color.rgb = INK_NAVY
    set_anim(tbox, order=start_order + 1, effect="fade", duration=0.30, with_prev=True)

    n = len(items)
    pad_l = left + 0.30
    plot_w = width - 0.60
    base_y = top + height - 0.68
    avail_h = height - 1.38
    slot_w = plot_w / n
    bar_w = min(0.85, slot_w * 0.64)

    base = slide.shapes.add_connector(1, Inches(pad_l - 0.08), Inches(base_y), Inches(pad_l + plot_w + 0.08), Inches(base_y))
    base.line.color.rgb = INK_MUTED
    base.line.width = Pt(1.2)
    set_anim(base, order=start_order + 2, effect="wipe", direction="right", duration=0.30, with_prev=True)

    bars_created = []
    ord_cur = start_order + 5
    for i, (lo, hi, v_str, x_lbl, col) in enumerate(items):
        bx = pad_l + i * slot_w + (slot_w - bar_w) * 0.5
        bh = max(0.08, ((hi - lo) / max_val) * avail_h)
        by = base_y - (hi / max_val) * avail_h

        bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(bx), Inches(by), Inches(bar_w), Inches(bh))
        bar.fill.solid()
        bar.fill.fore_color.rgb = col
        bar.line.color.rgb = INK_NAVY
        bar.line.width = Pt(0.75)
        set_anim(bar, order=ord_cur, effect="wipe", direction="up", duration=0.32)
        bars_created.append((bar, bx, by, bar_w, bh))

        # Value label above bar
        vt = slide.shapes.add_textbox(Inches(bx - 0.22), Inches(by - 0.30), Inches(bar_w + 0.44), Inches(0.28))
        vtf = vt.text_frame
        vtf.margin_left = vtf.margin_right = vtf.margin_top = vtf.margin_bottom = 0
        vp = vtf.paragraphs[0]
        vp.alignment = PP_ALIGN.CENTER
        vr = vp.add_run()
        vr.text = v_str
        vr.font.name = CLEAN_FONT
        vr.font.size = Pt(10.5)
        vr.font.bold = True
        vr.font.color.rgb = col
        set_anim(vt, order=ord_cur + 1, effect="fade", duration=0.25, with_prev=True)

        # X axis label
        xt = slide.shapes.add_textbox(Inches(bx - 0.24), Inches(base_y + 0.05), Inches(bar_w + 0.48), Inches(0.55))
        xtf = xt.text_frame
        xtf.word_wrap = True
        xtf.margin_left = xtf.margin_right = xtf.margin_top = xtf.margin_bottom = 0
        xp = xtf.paragraphs[0]
        xp.alignment = PP_ALIGN.CENTER
        xr = xp.add_run()
        xr.text = x_lbl
        xr.font.name = CLEAN_FONT
        xr.font.size = Pt(10.0)
        xr.font.color.rgb = INK_NAVY
        set_anim(xt, order=ord_cur + 2, effect="fade", duration=0.22, with_prev=True)

        if connectors and 1 <= i <= n - 2:
            cy = base_y - (hi / max_val) * avail_h
            next_bx = pad_l + (i + 1) * slot_w + (slot_w - bar_w) * 0.5
            cn = slide.shapes.add_connector(1, Inches(bx + bar_w), Inches(cy), Inches(next_bx), Inches(cy))
            cn.line.color.rgb = INK_MUTED
            cn.line.width = Pt(1.0)
            cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
            set_anim(cn, order=ord_cur + 3, effect="fade", duration=0.20, with_prev=True)

        ord_cur += 5

    return panel, bars_created


def build_all_slides(prs: Presentation, metas: list[dict]) -> None:
    """Construct all 30 analytical presentation slides matching every cue & spoken beat."""

    # =========================================================================
    # MEMBER 1 (Slides 1-5) — Macro Thesis, Capex Engine & Fiscal Critique
    # =========================================================================

    # Slide 1 (0:00-0:38)
    s = new_notebook_slide(prs, metas[0], "Investment & Infrastructure: Connectivity, Capacity & Competitiveness")
    add_box_card(
        s, 0.74, 1.15, 12.24, 2.05,
        "Core Macroeconomic Thesis: From Asset Silos to System Networks",
        [
            ("Structural Shift: ", "Moving beyond isolated concrete construction toward integrated, multimodal logistics and digital corridors anchored on Viksit Bharat @2047."),
            ("Convergence: ", "Physical transport (highways, DFC rail, landlord ports) now operates on top of Digital Public Infrastructure (GatiShakti, ULIP, 5G, UPI) and clean power."),
            ("Critical Review Lens: ", "Testing fiscal multiplier assumptions, bank-to-NBFC risk migration, modal PPP gaps, and what output metrics leave unmeasured."),
        ],
        accent=PEN_BLUE, fill=CARD_BG, title_size=15.0, body_size=12.5, line_gap=5.0, order=20,
    )
    pill_specs = [
        ("1. Capex & Fiscal", "0:00 – 3:20", PEN_BLUE, FILL_BLUE),
        ("2. Finance & PPPs", "3:20 – 6:40", PEN_PURPLE, FILL_PURPLE),
        ("3. Roads & Rail", "6:40 – 10:00", PEN_GREEN, FILL_GREEN),
        ("4. Air, Ports & Ships", "10:00 – 13:20", PEN_TEAL, FILL_TEAL),
        ("5. Power & Grid Gap", "13:20 – 16:40", PEN_AMBER, FILL_AMBER),
        ("6. DPI & Audit", "16:40 – 20:00", PEN_CRIMSON, FILL_CRIMSON),
    ]
    lbl_rm = s.shapes.add_textbox(Inches(0.74), Inches(3.52), Inches(8.0), Inches(0.35))
    r_rm = lbl_rm.text_frame.paragraphs[0].add_run()
    r_rm.text = "Six-Part Analytical Walkthrough (20 Minutes Total  •  3m 20s Each)"
    r_rm.font.name = SERIF_FONT
    r_rm.font.size = Pt(14.0)
    r_rm.font.bold = True
    r_rm.font.color.rgb = INK_MUTED
    set_anim(lbl_rm, order=30, effect="fade", duration=0.35)

    for idx, (pname, ptime, pcol, pfill) in enumerate(pill_specs):
        col_i = idx % 3
        row_i = idx // 3
        px = 0.74 + col_i * 4.14
        py = 3.98 + row_i * 1.42
        add_box_card(
            s, px, py, 3.96, 1.22,
            pname,
            [("Time Window: ", ptime)],
            accent=pcol, fill=pfill, title_size=14.0, body_size=11.5, order=40 + idx * 5, delay=0.06,
        )

    # Slide 2 (0:38-1:20) — Waterfall
    s = new_notebook_slide(prs, metas[1], "Union Government Capital Outlay Trajectory (₹ Lakh Crore)")
    _, bars2 = add_vertical_bars_panel(
        s, 0.74, 1.15, 7.65, 5.65,
        "Union Capex Waterfall: Rapid Scale-Up & Non-Linear FY25 Slowdown",
        [
            (0.0, 3.07, "₹3.07L", "FY19\nActual", INK_MUTED),
            (0.0, 5.92, "₹5.92L", "FY22\n(+92%)", PEN_BLUE),
            (5.92, 7.40, "+₹1.48L", "FY23\nStep", PEN_GREEN),
            (7.40, 9.49, "+₹2.09L", "FY24\nStep", PEN_GREEN),
            (9.49, 10.18, "+₹0.69L", "FY25\nDip", PEN_AMBER),
            (10.18, 11.21, "+₹1.03L", "FY26\nStep", PEN_GREEN),
            (0.0, 11.21, "₹11.21L", "FY26\n(BE)", PEN_BLUE),
        ],
        max_val=12.6, start_order=20, connectors=True,
    )
    add_kpi_tile(
        s, 8.62, 1.15, 4.36, 1.55,
        "MEDIUM-TERM OUTPUT MULTIPLIER", "2.5x – 3.5x",
        "Empirical GDP gain per ₹1 of public capex", accent=PEN_BLUE, val_size=24, order=60,
    )
    add_kpi_tile(
        s, 8.62, 2.86, 4.36, 1.55,
        "CUMULATIVE CAPEX EXPANSION", "+89% (FY22–26)",
        "+92% earlier (FY19–22: ₹3.07L → ₹5.92L cr)", accent=PEN_GREEN, val_size=21, order=65,
    )
    add_box_card(
        s, 8.62, 4.58, 4.36, 2.22,
        "Analytical Observation",
        [
            ("Non-Linear Growth: ", "Incremental outlay slowed sharply to +₹0.69L cr in FY25 (down from +₹2.09L cr in FY24)."),
            ("Implication: ", "Sustained delivery depends on absorbing stepped-up allocations cleanly."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=13.5, body_size=11.5, order=75,
    )
    fy25_b = bars2[4]
    add_highlight_ring(s, fy25_b[1] - 0.15, fy25_b[2] - 0.40, fy25_b[3] + 0.30, fy25_b[4] + 0.60, PEN_CRIMSON, order=85)

    # Slide 3 (1:20-2:00) — Three-Layer Stack
    s = new_notebook_slide(prs, metas[2], "Three-Layer Institutional & Digital Architecture")
    add_box_card(
        s, 0.74, 1.18, 12.24, 1.68,
        "Layer 1: Multimodal Spatial Planning & Geospatial Democratisation",
        [
            ("PM GatiShakti National Master Plan (2021): ", "Institutionalised cross-ministry GIS corridor planning to end siloed digging & misaligned routes."),
            ("PM GatiShakti Public: ", "Opens regulated national geospatial datasets to private infrastructure developers, consultants & researchers."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.5, body_size=12.0, order=20,
    )
    a1 = s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.62), Inches(2.90), Inches(0.42), Inches(0.32))
    a1.fill.solid(); a1.fill.fore_color.rgb = INK_MUTED; a1.line.fill.background()
    set_anim(a1, order=25, effect="fade", duration=0.25)

    add_box_card(
        s, 0.74, 3.26, 12.24, 1.68,
        "Layer 2: Predictable Logistics Governance & State Benchmarking",
        [
            ("National Logistics Policy + ULIP: ", "Unified Logistics Interface Platform integrates port, rail, customs & highway APIs under a digital single window."),
            ("LEADS Benchmarking: ", "Ranks state-level logistics performance across regulatory ease and infrastructure reliability to lift export competitiveness."),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.5, body_size=12.0, order=35,
    )
    a2 = s.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, Inches(6.62), Inches(4.98), Inches(0.42), Inches(0.32))
    a2.fill.solid(); a2.fill.fore_color.rgb = INK_MUTED; a2.line.fill.background()
    set_anim(a2, order=40, effect="fade", duration=0.25)

    add_box_card(
        s, 0.74, 5.34, 12.24, 1.50,
        "Layer 3: Digital Public Infrastructure (DPI) Force-Multipliers",
        [
            ("Backbone Platforms: ", "BharatNet  •  Nationwide 5G  •  UPI  •  Aadhaar  •  DigiYatra  •  FASTag."),
            ("Economic Mechanism: ", "Cuts transaction friction, toll queues & information asymmetry so public capex and PPPs compound productivity."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.5, body_size=12.0, order=50,
    )

    # Slide 4 (2:00-2:40) — Execution Friction
    s = new_notebook_slide(prs, metas[3], "Why the 2.5x–3.5x Capex Multiplier Is Strictly Conditional")
    add_box_card(
        s, 0.74, 1.18, 5.65, 3.45,
        "What Headline Models Assume",
        [
            ("Massive Capital Outlay: ", "₹11.21 lakh crore central capex injects immediate construction demand."),
            ("Linear Spillovers: ", "Assumes smooth 2.5× to 3.5× medium-term GDP gains across transport, power & logistics."),
            ("Crowding-In Effect: ", "Presumes public trunk infrastructure automatically pulls private industrial capex behind it."),
        ],
        accent=PEN_BLUE, fill=CARD_BG, title_size=15.0, body_size=12.5, line_gap=7.0, order=20,
    )
    arr = s.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, Inches(6.52), Inches(2.68), Inches(0.55), Inches(0.42))
    arr.fill.solid(); arr.fill.fore_color.rgb = PEN_AMBER; arr.line.fill.background()
    set_anim(arr, order=28, effect="wipe", direction="right", duration=0.35)

    add_box_card(
        s, 7.20, 1.18, 5.78, 3.45,
        "Four Upstream Execution Frictions",
        [
            ("1. Weak Feasibility Studies: ", "Demand & traffic forecasts are routinely overly optimistic."),
            ("2. Incomplete DPRs: ", "Flawed Detailed Project Reports force costly mid-construction scope changes."),
            ("3. Rigid Procurement: ", "Lowest-bid (L1) EPC myopia sacrifices engineering quality for low upfront quotes."),
            ("4. Dispute Delays: ", "Prolonged commercial arbitration locks capital in unproductive litigation."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=12.0, line_gap=6.0, order=35,
    )
    add_box_card(
        s, 0.74, 4.86, 12.24, 1.92,
        "Lifecycle Institutional Fixes Needed to Protect Capital Efficiency",
        [
            ("Whole-Life Contracting: ", "Shift from lowest-upfront L1 bidding toward lifecycle-based costing and standardised EPC/PPP contracts."),
            ("System Modernisation: ", "Pair stronger DPR preparation with faster dispute settlement, geospatial drone monitoring & project-management skilling."),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.5, body_size=12.2, line_gap=5.0, order=50,
    )

    # Slide 5 (2:40-3:20) — Fiscal Critique
    s = new_notebook_slide(prs, metas[4], "OUR ANALYSIS: Fiscal Multiplier Limits & Federalism Asymmetry")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.82,
        "1. Dated Multiplier Calibration",
        [
            ("Pre-Boom Empirical Baseline: ", "The popular 2.5×–3.5× benchmark traces back to a 2013 NIPFP paper (Bose & Bhanumurthy) written when central capex was under a third of FY26 levels."),
            ("Diminishing Marginal Returns Risk: ", "Scaling beyond ₹11 lakh crore means marginal project selection quality decides whether multipliers hold or dilute."),
            ("Execution Leakages: ", "Cost overruns & stalled disputes convert capital outlay into inflation rather than productive capacity."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=15.0, body_size=12.2, line_gap=6.5, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.82,
        "2. Fiscal Federalism Asymmetry",
        [
            ("Central Heavy Lifting: ", "Union Budget allocations do almost all incremental capex work while state revenue deficits remain tight."),
            ("Sub-National Capacity Gap: ", "State agencies and Urban Local Bodies hold high execution responsibility yet weaker project-prep capability."),
            ("Sustainability Test: ", "Long-run multipliers require broad state & private participation rather than central borrowing alone."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=15.0, body_size=12.2, line_gap=6.5, order=35,
    )
    add_box_card(
        s, 0.74, 5.20, 12.24, 1.56,
        "Handoff to Member 2: The Financing Crowding-In Test",
        [
            ("Key Empirical Question: ", "Public budgets cannot finance multi-decade growth forever. Has ₹11.21 lakh crore genuinely crowded in private capital — or simply migrated risk across banks, NBFCs & InvITs?"),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.0, body_size=12.5, order=50,
    )

    # =========================================================================
    # MEMBER 2 (Slides 6-10) — Financing Shift, RBI Rules & PPP Reality
    # =========================================================================

    # Slide 6 (3:20-4:00) — Bank Credit vs NBFCs
    s = new_notebook_slide(prs, metas[5], "Infrastructure Financing Pivot: Bank Concentration vs. NBFC Surge")
    # Horizontal bars inside white card on left
    add_box_card(
        s, 0.74, 1.15, 7.55, 5.65,
        "Gross Bank Credit to Infrastructure (Oct 2025: ₹13.91L Cr)",
        [("", "")],
        accent=CARD_BORDER, fill=CARD_BG, title_size=14.0, order=20,
    )
    h_items = [
        ("Total Infra", 13.91, "₹13.91 L Cr", INK_NAVY),
        ("Power", 7.44, "₹7.44 L Cr (53%)", PEN_CRIMSON),
        ("Roads", 3.38, "₹3.38 L Cr (24%)", PEN_BLUE),
        ("Other Infra", 2.00, "₹2.00 L Cr", PEN_TEAL),
        ("Telecom", 1.10, "₹1.10 L Cr", PEN_PURPLE),
    ]
    ord_h = 25
    for idx, (hlbl, hval, hvstr, hcol) in enumerate(h_items):
        ry = 1.82 + idx * 0.90
        lb = s.shapes.add_textbox(Inches(0.95), Inches(ry + 0.05), Inches(1.45), Inches(0.40))
        lrun = lb.text_frame.paragraphs[0].add_run()
        lrun.text = hlbl; lrun.font.name = CLEAN_FONT; lrun.font.size = Pt(11.5); lrun.font.bold = True; lrun.font.color.rgb = INK_NAVY
        set_anim(lb, order=ord_h, effect="fade", duration=0.22, with_prev=True)

        bw = max(0.35, (hval / 15.0) * 4.25)
        hb = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(2.45), Inches(ry + 0.05), Inches(bw), Inches(0.45))
        hb.fill.solid(); hb.fill.fore_color.rgb = hcol; hb.line.color.rgb = INK_NAVY; hb.line.width = Pt(0.7)
        set_anim(hb, order=ord_h + 1, effect="wipe", direction="right", duration=0.35)

        vl = s.shapes.add_textbox(Inches(2.55 + bw), Inches(ry + 0.05), Inches(1.85), Inches(0.40))
        vrun = vl.text_frame.paragraphs[0].add_run()
        vrun.text = hvstr; vrun.font.name = CLEAN_FONT; vrun.font.size = Pt(11.0); vrun.font.bold = True; vrun.font.color.rgb = hcol
        set_anim(vl, order=ord_h + 2, effect="fade", duration=0.25, with_prev=True)
        ord_h += 4

    add_kpi_tile(
        s, 8.55, 1.15, 4.43, 1.65,
        "BANK INFRA CREDIT YOY (OCT 2025)", "+4.6% YoY",
        "Restrained growth (vs. 2.3% YoY in Oct 2024)", accent=PEN_BLUE, val_size=24, order=60,
    )
    add_kpi_tile(
        s, 8.55, 2.98, 4.43, 1.65,
        "NBFC NET CREDIT CAGR (FY20–25)", "43.3% CAGR",
        "Nearly 2× non-food bank credit's 25% CAGR", accent=PEN_GREEN, val_size=24, order=68,
    )
    add_box_card(
        s, 8.55, 4.80, 4.43, 2.00,
        "Sector Concentration Alert",
        [
            ("78% in Two Sectors: ", "Power + Roads = ₹10.82L cr of banks' infra book — driving deliberate shift toward NBFCs & capital markets to prevent 2010s-style ALM NPAs."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=13.5, body_size=11.5, order=76,
    )
    add_highlight_frame(s, 2.34, 2.66, 4.14, 1.56, PEN_AMBER, order=86, oval=False)

    # Slide 7 (4:00-4:40) — REITs & RBI Directions 2025
    s = new_notebook_slide(prs, metas[6], "Asset Recycling (REITs / InvITs) & RBI Project Finance Discipline")
    _, bars7 = add_vertical_bars_panel(
        s, 0.74, 1.15, 5.65, 5.65,
        "REIT & InvIT Mobilisation (₹ Thousand Crore)",
        [
            (0.0, 6.36, "₹6.36k", "FY23", INK_MUTED),
            (0.0, 39.02, "₹39.02k", "FY24", PEN_BLUE),
            (0.0, 31.44, "₹31.44k", "FY25", PEN_TEAL),
            (0.0, 13.89, "₹13.89k", "FY26\n(to Nov)", PEN_AMBER),
        ],
        max_val=44.5, start_order=20,
    )
    add_box_card(
        s, 6.65, 1.15, 6.33, 2.75,
        "SEBI Capital-Market Liquidity Reforms",
        [
            ("SM REIT Threshold Cut 10×: ", "Lowered minimum asset size from ₹500 cr to ₹50 cr across multi-scheme structures for urban regeneration."),
            ("Jan 2026 Equity Status: ", "Mutual Fund & SIF investments in REITs treated as equity-related instruments to expand domestic demand."),
            ("Reality Check: ", "Mobilisation still cooled post-FY24's ₹39,020 cr peak despite supportive rules."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=14.5, body_size=11.8, line_gap=5.0, order=55,
    )
    add_box_card(
        s, 6.65, 4.08, 6.33, 2.72,
        "RBI (Project Finance) Directions 2025 (Eff. Oct 2025)",
        [
            ("Unified Lender Standards: ", "Applies a consistent regulatory framework across banks and NBFCs for long-gestation project loans."),
            ("Strict DCCO Rules: ", "Tightens Date of Commencement of Commercial Operations extensions to curb artificial loan 'evergreening'."),
            ("HML Alignment: ", "Synchronises 'infrastructure' credit definitions with the government's Harmonised Master List."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=14.5, body_size=11.8, line_gap=5.0, order=70,
    )
    add_highlight_frame(s, 3.55, 2.75, 2.52, 3.30, PEN_CRIMSON, order=85, oval=False)

    # Slide 8 (4:40-5:20) — PPPAC & 3-Year Pipeline
    s = new_notebook_slide(prs, metas[7], "PPP Momentum, Viability Gap Funding & 3-Year Pipeline")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 5.65, 5.65,
        "PPPAC Approved Project Cost (₹ Thousand Crore)",
        [
            (0.0, 8.89, "₹8.89k", "FY23\n(6 proj.)", INK_MUTED),
            (0.0, 49.07, "₹49.07k", "FY24\n(9 proj.)", PEN_BLUE),
            (0.0, 69.58, "₹69.58k", "FY25\n(15 proj.)", PEN_TEAL),
            (0.0, 104.69, "₹104.69k", "FY26 Nov\n(28 proj.)", PEN_GREEN),
        ],
        max_val=120.0, start_order=20,
    )
    add_kpi_tile(
        s, 6.65, 1.15, 6.33, 1.55,
        "NATIONAL 3-YEAR PPP PIPELINE", "852 Projects  |  >₹17 Lakh Crore",
        "Spans central ministries & States; India captures >90% of South Asia's PPI inflows",
        accent=PEN_BLUE, val_size=20.0, order=55,
    )
    add_box_card(
        s, 6.65, 2.90, 6.33, 3.90,
        "Institutional Scaffolding Driving Bankability",
        [
            ("PPPAC Track Record: ", "129 cumulative central PPP projects recommended worth ₹5.61 lakh crore."),
            ("Viability Gap Funding (VGF): ", "72 projects approved (₹7,942 cr sanctioned) — up to 40% Capex grant (economic) & 80% Capex + 50% Opex (social)."),
            ("IIPDF Advisory Support: ", "₹150 crore outlay funding specialist transaction advisers for State/central sponsors."),
            ("Standardisation & Readiness: ", "Single-stage Model RfPs + National Infrastructure Enablement Index (NIEI) benchmarking readiness."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.5, body_size=12.0, line_gap=5.5, order=65,
    )

    # Slide 9 (5:20-6:00) — Brownfield vs Greenfield
    s = new_notebook_slide(prs, metas[8], "The Structural Paradox: Brownfield Comfort vs. Greenfield Risk")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.30,
        "Brownfield Assets (De-Risked)",
        [
            ("Eager Long-Term Capital: ", "Pension funds, insurers, AIFs & InvITs readily buy operating tollways and grids."),
            ("Predictable Cash Flows: ", "Revenue history eliminates demand guesswork & execution uncertainty."),
            ("Lower Capital Cost: ", "Attracts institutional refinancing once construction risk clears."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15.0, body_size=12.2, line_gap=6.5, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.30,
        "Greenfield Builds (Bank-Dependent)",
        [
            ("Unpriceable Early Risks: ", "Private firms avoid land acquisition, statutory clearances & utility shifting delays."),
            ("Bank Balance-Sheet Burden: ", "Early construction risk still falls disproportionately back onto banks & NBFCs."),
            ("Pure-Play BOT Lag: ", "Greenfield risk-transfer bids stall unless public sponsors close pre-construction hurdles."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=12.2, line_gap=6.5, order=35,
    )
    add_highlight_frame(s, 6.90, 1.13, 6.13, 3.40, PEN_AMBER, order=45, oval=False)
    add_box_card(
        s, 0.74, 4.68, 12.24, 2.12,
        "Restoring the Third 'P' — Partnership Over Rigid Contracts",
        [
            ("Next-Gen Sectors: ", "Social sectors (health, sanitation), urban transit & green hydrogen break under one-sided concession risk transfer."),
            ("State Risk Closure & Exits: ", "Authorities must resolve land/clearances pre-bid and treat PPPs as evolving financial assets with predictable renegotiation & restructuring pathways."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.5, body_size=12.2, line_gap=5.5, order=55,
    )

    # Slide 10 (6:00-6:40) — Member 2 Critique
    s = new_notebook_slide(prs, metas[9], "OUR ANALYSIS: Financial Risk Migration & Sub-National Gaps")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.85,
        "1. Risk Migration, Not Risk Elimination",
        [
            ("NBFCs Carry Maturity Mismatch: ", "43.3% CAGR credit expansion shifts project duration risk from banks to NBFCs rather than eliminating it."),
            ("Missing Debt Plumbing: ", "Without deep corporate bond markets, partial credit guarantees & take-out finance, balance sheets stay vulnerable."),
            ("Brownfield Caution: ", "InvIT inflows demonstrate yield appetite on safe assets, not greenfield 'animal spirits'."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=15.0, body_size=12.0, line_gap=6.0, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.85,
        "2. State & Urban Local Body Bottlenecks",
        [
            ("EPC vs. PPP Confusion: ", "Many state agencies treat private concessionaires as simple vendors rather than 30–60 yr service partners."),
            ("Weak Municipal Finance: ", "Politically suppressed user charges starve ULBs of cash flow needed to float municipal bonds."),
            ("Perception Hurdles: ", "Local fears of 'asset selling' deter private capital from multi-decade urban concessions."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=15.0, body_size=12.0, line_gap=6.0, order=35,
    )
    add_box_card(
        s, 0.74, 5.22, 12.24, 1.54,
        "Handoff to Member 3: Testing This Across Roads & Railways",
        [
            ("Core Contrast: ", "How does this asymmetric private risk appetite shape physical delivery across India's Highways versus Indian Railways?"),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.0, body_size=12.5, order=50,
    )

    # =========================================================================
    # MEMBER 3 (Slides 11-15) — Roads, Railways & Modal Economics
    # =========================================================================

    # Slide 11 (6:40-7:22) — Highways Scale
    s = new_notebook_slide(prs, metas[10], "Roadways & Highways: Decade Capacity Acceleration & Reform")
    kpis11 = [
        ("NATIONAL HIGHWAYS", "1,46,572 km", "+60% from 91,287 km (FY14)", PEN_BLUE),
        ("HIGH-SPEED CORRIDORS", "5,364 km", "~10× vs 550 km (26k km FY33 goal)", PEN_GREEN),
        ("AVG CONSTRUCTION PACE", "9,704 km/yr", "2.3× pace vs 4,174 (2004–14)", PEN_TEAL),
        ("ROADS CAPEX (FY26 BE)", "₹3.06 L Cr", "5.8× jump from ₹0.53L cr (FY15)", PEN_AMBER),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis11):
        add_kpi_tile(s, 0.74 + i * 3.10, 1.18, 2.94, 1.95, kl, kv, ks, accent=kc, val_size=21, order=20 + i * 5)

    add_box_card(
        s, 0.74, 3.36, 12.24, 3.42,
        "Monetisation Pipeline, Urban Decongestion & Construction Reform",
        [
            ("Asset Monetisation & Public InvIT: ", "₹1.52 lakh crore monetised cumulatively via ToT & private InvITs, clearing the path for India's first Public InvIT (2026) and a ₹8.3L cr 3-year PPP pipeline (13,400 km)."),
            ("Urban Ring Roads (>1L Pop. Cities): ", "Access-controlled urban bypasses using land pooling and land-value capture financing around key economic nodes."),
            ("Engineering & Tech Controls: ", "Fixed-cost bidding, contractor performance ratings, mandatory drone alignment surveys, Automated Intelligent Machine-Aided Construction (AIMC >₹300 cr), and AI crack detection."),
        ],
        accent=PEN_BLUE, fill=CARD_BG, title_size=14.5, body_size=12.0, line_gap=6.5, order=50,
    )

    # Slide 12 (7:22-8:00) — Rural Inclusion vs FY26 Lag
    s = new_notebook_slide(prs, metas[11], "Rural Last-Mile Inclusion vs. FY26 Highway Execution Pace")
    add_box_card(
        s, 0.74, 1.18, 6.20, 5.60,
        "Rural Connectivity Milestones (Inclusive Reach)",
        [
            ("PMGSY Near-Universal Reach: ", ">99.7% of eligible rural habitations connected with all-weather roads."),
            ("PM-JANMAN (PVTGs): ", "Dedicated 8,000 km target for Particularly Vulnerable Tribal Groups (7,324 km + 163 bridges already sanctioned)."),
            ("PMGSY-IV (FY25–29): ", "₹70,125 crore investment targeting 25,000 remaining habitations across 62,500 km using GIS surveys, PM GatiShakti mapping, and convergence with DA-JGUA tribal development."),
            ("Equity Gains: ", "Last-mile agricultural & school access steadily bridges rural market isolation."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15.0, body_size=12.2, line_gap=7.0, order=20,
    )
    # Right panel with execution gauge
    add_box_card(
        s, 7.16, 1.18, 5.82, 3.20,
        "FY26 National Highway Execution Reality Check",
        [
            ("Target vs. Achieved (to Dec 31): ", "4,938 km built against a 10,000 km annual target (49.4% completed in 9 months)."),
        ],
        accent=PEN_CRIMSON, fill=CARD_BG, title_size=14.5, body_size=12.0, order=35,
    )
    track = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.45), Inches(2.58), Inches(5.24), Inches(0.62))
    track.adjustments[0] = 0.25; track.fill.solid(); track.fill.fore_color.rgb = BAR_TRACK; track.line.color.rgb = INK_MUTED
    set_anim(track, order=40, effect="fade", duration=0.30)

    fill_g = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(7.45), Inches(2.58), Inches(5.24 * 0.4938), Inches(0.62))
    fill_g.adjustments[0] = 0.25; fill_g.fill.solid(); fill_g.fill.fore_color.rgb = PEN_AMBER; fill_g.line.fill.background()
    set_anim(fill_g, order=45, effect="wipe", direction="right", duration=0.65)

    g_lbl = s.shapes.add_textbox(Inches(7.45), Inches(3.32), Inches(5.24), Inches(0.85))
    gp = g_lbl.text_frame.paragraphs[0]
    gr = gp.add_run(); gr.text = "49.4% Complete (4,938 / 10,000 km by Q3)"
    gr.font.name = CLEAN_FONT; gr.font.size = Pt(12.5); gr.font.bold = True; gr.font.color.rgb = PEN_CRIMSON
    set_anim(g_lbl, order=48, effect="fade", duration=0.30)

    add_box_card(
        s, 7.16, 4.56, 5.82, 2.22,
        "Analytical Takeaway",
        [
            ("Q4 Execution Bunching: ", "Falling below 50% at 9 months implies heavy Q4 sprint risk."),
            ("Quality Pivot: ", "Priorities are shifting from raw lane-km counts toward high-speed port & IWT freight nodes."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.0, body_size=12.0, order=55,
    )

    # Slide 13 (8:00-8:42) — Railways Modernisation
    s = new_notebook_slide(prs, metas[12], "Indian Railways: Record Capex, Electrification & Freight Corridors")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 3.00, 3.95,
        "Commissioning (km/yr)",
        [
            (0.0, 1499, "1,499", "2004–14", INK_MUTED),
            (0.0, 3118, "3,118", "2014–24", PEN_BLUE),
        ],
        max_val=3650, start_order=20,
    )
    add_vertical_bars_panel(
        s, 3.88, 1.15, 3.00, 3.95,
        "Rail Capex (₹L Cr)",
        [
            (0.0, 0.99, "₹0.99L", "2014–19\nAvg", INK_MUTED),
            (0.0, 2.65, "₹2.65L", "FY26\n(BE)", PEN_GREEN),
        ],
        max_val=3.15, start_order=35,
    )
    add_kpi_tile(
        s, 0.74, 5.26, 6.14, 1.52,
        "NETWORK & ELECTRIFICATION (OCT 2025)", "99.1% Electrified",
        "69,439 Route-km network (+3,500 km FY26 extension target)", accent=PEN_TEAL, val_size=22, order=50,
    )
    add_box_card(
        s, 7.12, 1.15, 5.86, 5.63,
        "Freight Corridors, High-Speed Rail & Safety Tech",
        [
            ("Dedicated Freight Corridors (DFCs): ", "96.4% commissioned (2,741 of 2,843 km) — Eastern DFC 100% done; Western DFC 1,404 / 1,506 km."),
            ("3 Economic Railway Corridors: ", "434 GatiShakti projects worth ₹11.17 lakh crore targeting energy, mineral, cement & port bottlenecks."),
            ("Mumbai–Ahmedabad HSR: ", ">55% physical progress with full land acquisition & civil awards."),
            ("Stations & Track Speed: ", "1,337 Amrit Bharat stations redeveloping; 78%+ tracks upgraded for ≥110 kmph speed."),
            ("Safety Rollout: ", "Kavach Automatic Train Protection, electronic interlocking & automatic block signalling."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.5, body_size=12.0, line_gap=6.0, order=60,
    )

    # Slide 14 (8:42-9:20) — Modal PPP Asymmetry
    s = new_notebook_slide(prs, metas[13], "Modal PPP Asymmetry: Roads vs. Railways Capital Mobilisation")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.85,
        "Roads: Mature Monetisation & Private Risk Appetite",
        [
            ("₹1.52 Lakh Crore Monetised: ", "Proven Toll-Operate-Transfer (ToT) and private InvIT asset recycling."),
            ("2026 Public InvIT Launch: ", "Widening retail and domestic institutional road participation."),
            ("₹8.30 Lakh Crore 3-Yr PPP Pipeline: ", "13,400 km packaged across mature HAM, TOT & BOT toll frameworks."),
            ("Outcome: ", "Standardised contracts absorb commercial traffic risk credibly."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15.0, body_size=12.2, line_gap=6.5, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.85,
        "Railways: Overwhelmingly Budget-Funded",
        [
            ("₹2.65 Lakh Crore FY26 BE Budget: ", "Funded almost entirely out of Union public capital expenditure."),
            ("Minimal Cumulative PPPs: ", "Just 18 completed PPP projects (₹16,636 cr) + 7 ongoing (₹16,334 cr) across the entire network."),
            ("Station Concessions: ", "Only 15 stations slated for PPP mode out of 1,337 Amrit Bharat upgrades."),
            ("Outcome: ", "Integrated state control crowds out commercial concessionaires."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=12.2, line_gap=6.5, order=35,
    )
    add_box_card(
        s, 0.74, 5.22, 12.24, 1.54,
        "Stark Scale Contrast",
        [
            ("12% Benchmark: ", "All cumulative completed + ongoing Rail PPPs (₹32,970 cr) equal barely 12% of a SINGLE year's ₹2.65L cr railway budget."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.0, body_size=12.5, order=45,
    )
    add_highlight_frame(s, 0.69, 5.17, 12.34, 1.64, PEN_CRIMSON, order=55, oval=False)

    # Slide 15 (9:20-10:00) — Member 3 Critique
    s = new_notebook_slide(prs, metas[14], "OUR ANALYSIS: Rail Pricing Distortions, Opportunity Cost & Jobs")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.85,
        "1. Why Rail PPPs Stall: Cross-Subsidy Politics",
        [
            ("Freight Subsidises Passengers: ", "Indian Railways overcharges coal & bulk freight to cross-subsidise politically sticky administered passenger fares."),
            ("Deterring Private Investors: ", "Uncertain commercial fare autonomy + integrated state track allocation make private operator entry unattractive even post-DFC."),
            ("Station Hurdles: ", "Retail real-estate monetisation cannot overcome core operational pricing rigidities."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=12.0, line_gap=6.0, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.85,
        "2. Capital Intensity & Job-Elasticity Trade-Off",
        [
            ("Capital-Heavy Tech Choices: ", "Automated AIMC road equipment (>₹300 cr works) and marquee high-speed bullet rail create fewer jobs per rupee than regional rail or urban transit."),
            ("Opportunity Cost: ", "Mega-corridor capex yields high returns only if linked seamlessly to last-mile ports and waterways."),
            ("Efficiency Lever: ", "Modal shift toward DFCs & coastal/river corridors determines net logistics savings."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=15.0, body_size=12.0, line_gap=6.0, order=35,
    )
    add_box_card(
        s, 0.74, 5.22, 12.24, 1.54,
        "Handoff to Member 4: Skies, Landlord Ports & Rivers",
        [
            ("Comparative Test: ", "How have India's aviation reforms, landlord ports & inland waterways succeeded where Railways struggles to attract private capital?"),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.0, body_size=12.5, order=50,
    )

    # =========================================================================
    # MEMBER 4 (Slides 16-20) — Aviation, Ports, Waterways & Shipbuilding
    # =========================================================================

    # Slide 16 (10:00-10:40) — Aviation
    s = new_notebook_slide(prs, metas[15], "Civil Aviation: World's 3rd Domestic Market vs. Density Gap")
    kpis16 = [
        ("AIRPORTS (2014 → 2025)", "74 → 164", "24 greenfield approvals (13 live incl. Navi Mumbai)", PEN_BLUE),
        ("PASSENGERS (FY25 → FY31P)", "412M → 665M", "Handling capacity raised to ~575M pax/yr", PEN_GREEN),
        ("CARGO & REGIONAL UDAN", "3.72 MMT", "657 UDAN routes live (+120 destinations targeted)", PEN_TEAL),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis16):
        add_kpi_tile(s, 0.74 + i * 4.14, 1.18, 3.96, 1.95, kl, kv, ks, accent=kc, val_size=22, order=20 + i * 6)

    add_box_card(
        s, 0.74, 3.36, 5.95, 3.42,
        "Structural Airport Density Gap (Per Million Pop.)",
        [
            ("India: ", "0.11 operational airports per million people."),
            ("China Benchmark: ", "0.39 airports per million (3.5× India's density)."),
            ("US Mature Benchmark: ", "47.35 airports per million (incl. 15,000+ municipal hubs)."),
            ("Regional Upside: ", "Modified UDAN aims to serve 4 crore more regional passengers over 10 years."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.5, body_size=12.0, line_gap=6.0, order=45,
    )
    add_box_card(
        s, 6.95, 3.36, 6.03, 3.42,
        "Legal, Aircraft Leasing & MRO Competitiveness",
        [
            ("Bharatiya Vayuyan Vidheyak, 2024: ", "Modernises aviation regulation, replacing the colonial-era 1934 Aircraft Act."),
            ("Aircraft Objects Act, 2025: ", "Aligns Cape Town insolvency/repossession rules globally to reduce Indian carriers' high leasing risk premiums."),
            ("Ecosystem Scale: ", "Domestic MRO incentives, DigiYatra digital boarding & drone manufacturing PLI support."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=14.5, body_size=12.0, line_gap=6.0, order=55,
    )

    # Slide 17 (10:40-11:20) — Landlord Ports
    s = new_notebook_slide(prs, metas[16], "Maritime Ports: Landlord PPP Success & Legal Modernisation")
    add_vertical_bars_panel(
        s, 0.74, 1.15, 5.65, 5.65,
        "Major & Non-Major Ports: Cargo & Capacity (MMT)",
        [
            (0.0, 1052, "1,052", "Cargo\nFY15", INK_MUTED),
            (0.0, 1602, "1,602", "Cargo\nFY25", PEN_BLUE),
            (0.0, 1561, "1,561", "Capacity\nFY15", INK_MUTED),
            (0.0, 2771, "2,771", "Capacity\nFY25", PEN_GREEN),
        ],
        max_val=3150, start_order=20,
    )
    add_kpi_tile(
        s, 6.65, 1.15, 6.33, 1.55,
        "AVERAGE CONTAINER VESSEL TURNAROUND", "43.4 → 30.1 Hours  (-31%)",
        "Near global-best speed; 2 Indian ports in World Bank CPPI Top 30 (7 in Top 100)",
        accent=PEN_GREEN, val_size=21, order=55,
    )
    add_box_card(
        s, 6.65, 2.90, 6.33, 3.90,
        "Landlord Model Scale-Up & Five 2025 Maritime Acts",
        [
            ("PPP Surge (+377%): ", "Awards rose from 37 projects (₹16.2k cr) to 87 projects worth ₹61,029 cr, targeting 80% PPP/captive major-port cargo by 2030."),
            ("Mega Greenfield Pipeline: ", "₹76,220 crore Vadhvan Port + 48 PPP projects worth ~₹23,000 crore (FY26–31)."),
            ("2025 Maritime Legal Suite: ", "Merchant Shipping, Coastal Shipping, Indian Ports (Maritime Single Window), Bills of Lading & Carriage of Goods by Sea Acts align India with IMO & Hague-Visby norms."),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.5, body_size=12.0, line_gap=6.0, order=65,
    )

    # Slide 18 (11:20-12:00) — Inland Waterways & Kochi
    s = new_notebook_slide(prs, metas[17], "Inland Waterways Revival & Kochi Water Metro Case Study")
    add_box_card(
        s, 0.74, 1.18, 5.95, 5.60,
        "Inland Water Transport (IWT): 8× Cargo Surge",
        [
            ("32 National Waterways Live: ", "Spanning 5,155 km; IWT cargo surged 8× (18 → 146 MMT) and passengers hit 7.6 crore."),
            ("NW-1 Jal Marg Vikas (₹4,600 cr): ", "+220% cargo growth (Varanasi–Haldia), 5-min QPOM pontoon passage & 53 Arth Ganga community jetties (1.22L daily users)."),
            ("North-East Corridors: ", "NW-2/16 investments, India–Bangladesh Protocol route & Tripura Gumti–Meghna link."),
            ("Digital & Incentives: ", "Jalvahak cargo incentives, One-Nation vessel registry & Naudarshika live depth portal."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=15.0, body_size=12.0, line_gap=6.5, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.88,
        "Kochi Water Metro: Scalable Urban Blue Transit",
        [
            ("SPV Structure & Cost: ", "₹819 cr (Kerala 74% / KMRL 26%, €85M KfW loan) serving 10 islands across 78 km & 15 routes."),
            ("Clean Multimodal Fleet: ", "Air-conditioned 100-pax LTO electric-hybrid ferries integrated via Kochi Metro Rail smart cards (5M+ riders)."),
            ("Replication Watch: ", "Under feasibility study across 21 Indian cities (Varanasi, Goa, Guwahati, Kolkata, Patna, Srinagar)."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15.0, body_size=12.0, line_gap=6.5, order=35,
    )
    add_kpi_tile(
        s, 6.95, 5.22, 6.03, 1.56,
        "URBAN CAPEX COST ADVANTAGE", "~1/10th Cost of Elevated Rail Metro",
        "Leverages natural rivers & islands with minimal land acquisition for 75 km networks",
        accent=PEN_AMBER, val_size=19.5, sub_size=11.5, order=50,
    )

    # Slide 19 (12:00-12:40) — Shipbuilding Package
    s = new_notebook_slide(prs, metas[18], "₹69,725 Crore ($8.3B) Four-Pillar Shipbuilding Revival Package")
    pillars19 = [
        (0.74, 1.18, "1. SBFAS INCENTIVES (TO 2036)", "₹24,736 Cr", "Direct shipyard support + ₹4,001 cr green shipbreaking credit note", PEN_BLUE),
        (6.92, 1.18, "2. MARITIME DEVELOPMENT FUND", "₹25,000 Cr", "₹20k cr equity (49% GoI stake) + ₹5k cr interest subvention", PEN_GREEN),
        (0.74, 3.12, "3. SHIPBUILDING DEV SCHEME (SbDS)", "₹19,989 Cr", "4.5M GT/yr target, mega shipyard clusters & Ship Tech Centre", PEN_TEAL),
        (6.92, 3.12, "4. INFRASTRUCTURE CLASSIFICATION", "HML Inclusion", "Large vessels added to Harmonised Master List → long-term debt", PEN_PURPLE),
    ]
    for idx, (px, py, pl, pv, ps, pc) in enumerate(pillars19):
        add_kpi_tile(s, px, py, 6.06, 1.72, pl, pv, ps, accent=pc, val_size=24, sub_size=11.5, order=20 + idx * 8)

    add_box_card(
        s, 0.74, 5.06, 12.24, 1.72,
        "Maritime Amrit Kaal Modal Shift Targets (2030 → 2047)",
        [
            ("IWT Modal Share: ", "Double inland waterways share from 2% to 5% by raising domestic fleet capacity and lowering interest costs."),
            ("Freight Volume Targets: ", "Scale inland waterway cargo from 146 MMT today to 200+ MMT by 2030 and 500 MMT by 2047."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.5, body_size=12.2, line_gap=5.0, order=60,
    )

    # Slide 20 (12:40-13:20) — Member 4 Critique
    s = new_notebook_slide(prs, metas[19], "OUR ANALYSIS: Why Ports Crowd In PPPs & Boundary Limits")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.85,
        "Port Governance Lesson: Knowing When to Deregulate",
        [
            ("Clean Risk Separation: ", "Landlord Port Authorities retained public land ownership & marine channels while bidding out terminal operations."),
            ("Withdrawing TAMP Tariffs: ", "Crucially, once inter-port competition matured, tariff micromanagement (TAMP) was withdrawn—letting dynamic commercial pricing attract +377% PPP growth."),
            ("Contrast With Rail: ", "Unlike ports, rail still couples track control with cross-subsidised passenger fares."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.8, body_size=12.0, line_gap=6.0, order=20,
    )
    add_highlight_frame(s, 0.69, 1.13, 6.05, 3.95, PEN_TEAL, order=30, oval=False)
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.85,
        "Sectoral Constraints in Skies & Urban Rivers",
        [
            ("Aviation Cost Sensitivity: ", "Even with 2025 Aircraft Objects leasing law, domestic carriers stay vulnerable to global aircraft lease rates, jet fuel & FX swings."),
            ("Hydrology Limits Water Metros: ", "Kochi's 21-city water-metro replication is strictly bounded by year-round Least Available Depth (LAD) and coordinated federal–state SPVs."),
            ("Dredging Capex: ", "Siltation maintenance requires predictable multi-year O&M budgets."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.8, body_size=12.0, line_gap=6.0, order=40,
    )
    add_box_card(
        s, 0.74, 5.22, 12.24, 1.54,
        "Handoff to Member 5: Turning to Energy & Grid Bottlenecks",
        [
            ("Next Critical Frontier: ", "Moving from physical transport into India's Power sector—where rural access converged, yet DISCOM debt and clean grid lags collide."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.0, body_size=12.5, order=55,
    )

    # =========================================================================
    # MEMBER 5 (Slides 21-25) — Power, DISCOMs, Renewables & IES
    # =========================================================================

    # Slide 21 (13:20-14:00) — Power Capacity & Rural Supply
    s = new_notebook_slide(prs, metas[20], "Power Capacity Expansion & Rural–Urban Supply Convergence")
    _, bars21 = add_vertical_bars_panel(
        s, 0.74, 1.15, 5.65, 5.65,
        "Daily Average Power Supply (Hours / Day)",
        [
            (0.0, 12.5, "12.5 h", "Rural\nFY14", INK_MUTED),
            (0.0, 22.6, "22.6 h", "Rural\nFY25", PEN_GREEN),
            (0.0, 22.1, "22.1 h", "Urban\nFY14", INK_MUTED),
            (0.0, 23.4, "23.4 h", "Urban\nFY25", PEN_BLUE),
        ],
        max_val=26.5, start_order=20,
    )
    add_highlight_frame(s, 1.25, 2.38, 2.26, 3.68, PEN_GREEN, order=50, oval=False)
    add_kpi_tile(
        s, 6.65, 1.15, 6.33, 1.70,
        "INSTALLED GENERATION CAPACITY (NOV 2025)", "509.74 GW  (+11.6% YoY)",
        "National energy demand–supply deficit narrowed from 4.2% (FY14) to Nil",
        accent=PEN_BLUE, val_size=24, order=58,
    )
    add_box_card(
        s, 6.65, 3.05, 6.33, 3.75,
        "Fiscal Engine Behind Last-Mile Reliability",
        [
            ("DDUGJY / IPDS / SAUBHAGYA (₹1.85L Cr): ", "Electrified 18,374 unelectrified villages & connected 2.86 crore rural households since 2014."),
            ("Revamped Distribution Sector Scheme (RDSS): ", "₹3.03 lakh crore total outlay (₹2.8 lakh crore approved) conditional on DISCOM loss reduction & prepaid smart metering."),
            ("Social Payoff: ", "Rural reliability jumped +10.1 hours/day, closing nearly the entire urban-rural electricity gap."),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.5, body_size=12.0, line_gap=6.5, order=68,
    )

    # Slide 22 (14:00-14:40) — DISCOM Flow vs Stock
    s = new_notebook_slide(prs, metas[21], "DISCOM Turnaround: Historic Flow Surplus vs. Legacy Debt Stock")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.55,
        "Annual Flow Improvements (FY14 → FY25)",
        [
            ("Historic +₹2,701 Cr PAT (FY25): ", "First aggregate profit after tax, reversing −₹67,962 crore losses in FY14."),
            ("AT&C Losses Slashed: ", "Fell sharply from 22.62% to 15.04% alongside smart metering rollout."),
            ("ACS–ARR Cash Gap Closed: ", "Revenue-cost gap shrunk from ₹0.78 to ₹0.06 per kWh."),
            ("LPS Payment Discipline: ", "Generator arrears dropped 96%: ₹1.4 lakh cr (Jun 22) → ₹4,927 cr (Jan 26)."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.8, body_size=12.0, line_gap=6.0, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.55,
        "CRITICAL CATCH: Legacy Stock Burden",
        [
            ("Accumulated Losses Keep Rising: ", "Still grew from ₹5.50L cr (FY21) to ₹6.47 lakh crore by FY25."),
            ("₹7.26 Lakh Crore Outstanding Debt: ", "Massive balance-sheet overhang weighs on utility borrowing costs."),
            ("Stock-to-Flow Ratio: ", "A +₹2,701 cr annual PAT equals barely 0.37% of ₹7.26 lakh cr debt!"),
            ("Structural Driver: ", "Delayed state subsidies & below-cost farm/domestic tariffs keep compounding debt."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=14.8, body_size=12.0, line_gap=6.0, order=35,
    )
    add_highlight_frame(s, 6.90, 1.13, 6.13, 3.65, PEN_AMBER, order=48, oval=False)
    add_box_card(
        s, 0.74, 4.92, 12.24, 1.85,
        "Regulatory Mandate: Cost-Reflective Tariffs & Prudential Discipline",
        [
            ("Automatic Fuel Pass-Through & 3% Cap: ", "New annual tariff-revenue gaps capped at 3% and cleared over 3 instalments; legacy pre-2024 gaps amortised over 7 instalments."),
            ("Borrowing Links: ", "Concessional central utility financing explicitly conditioned on timely state subsidy release & loss-reduction trajectories."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.2, body_size=12.0, line_gap=5.5, order=60,
    )

    # Slide 23 (14:40-15:20) — RE Mix & -29% Transmission Drop
    s = new_notebook_slide(prs, metas[22], "Clean Energy Surge (49.83%) vs. Transmission Contraction (-29%)")
    add_box_card(
        s, 0.74, 1.15, 5.65, 5.65,
        "Renewable Capacity Mix (Nov 2025: 253.96 GW)",
        [("Global Rank: ", "3rd overall RE & solar  |  4th wind  |  +34.56 GW added Apr–Nov FY26")],
        accent=CARD_BORDER, fill=CARD_BG, title_size=13.8, body_size=10.8, order=20,
    )
    cdata = CategoryChartData()
    cdata.categories = ["Solar 52%", "Wind 21%", "Large Hydro 20%", "Bio 5%", "Small Hydro 2%"]
    cdata.add_series("Share", (52, 21, 20, 5, 2))
    cf = s.shapes.add_chart(
        XL_CHART_TYPE.DOUGHNUT, Inches(1.10), Inches(2.05), Inches(4.90), Inches(4.55), cdata
    )
    ch = cf.chart
    ch.has_title = False
    ch.has_legend = True
    ch.legend.position = XL_LEGEND_POSITION.BOTTOM
    ch.legend.font.size = Pt(10.0)
    ch.legend.font.name = CLEAN_FONT
    donut_cols = [PEN_AMBER, PEN_BLUE, PEN_TEAL, PEN_GREEN, PEN_PURPLE]
    for idx_p, pt in enumerate(ch.series[0].points):
        pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = donut_cols[idx_p]
    set_anim(cf, order=30, effect="zoom", duration=0.55)

    # Center overlay KPI inside doughnut hole
    c_lbl = s.shapes.add_textbox(Inches(2.55), Inches(3.55), Inches(2.00), Inches(0.85))
    ctf = c_lbl.text_frame; ctf.vertical_anchor = MSO_ANCHOR.MIDDLE; ctf.margin_left = ctf.margin_right = 0
    cp1 = ctf.paragraphs[0]; cp1.alignment = PP_ALIGN.CENTER
    cr1 = cp1.add_run(); cr1.text = "253.96 GW"
    cr1.font.name = CLEAN_FONT; cr1.font.size = Pt(15.0); cr1.font.bold = True; cr1.font.color.rgb = INK_NAVY
    cp2 = ctf.add_paragraph(); cp2.alignment = PP_ALIGN.CENTER
    cr2 = cp2.add_run(); cr2.text = "49.83% RE"
    cr2.font.name = CLEAN_FONT; cr2.font.size = Pt(12.5); cr2.font.bold = True; cr2.font.color.rgb = PEN_GREEN
    set_anim(c_lbl, order=35, effect="fade", duration=0.35, with_prev=True)

    # Right 3 stacked KPIs matching Apr-Nov FY25 -> FY26 mismatch
    add_kpi_tile(
        s, 6.65, 1.15, 6.33, 1.72,
        "GENERATION ADDITION (APR–NOV FY25 → FY26)", "15,008 → 40,939 MW  (+173%)",
        "Historic non-fossil buildout dominated by 27.20 GW solar", accent=PEN_GREEN, val_size=21, order=45,
    )
    add_kpi_tile(
        s, 6.65, 3.05, 6.33, 1.72,
        "SUBSTATION TRANSFORMATION (APR–NOV)", "38,805 → 60,260 MVA  (+55%)",
        "Substation capacity expanded to step down higher grid loads", accent=PEN_BLUE, val_size=21, order=55,
    )
    add_kpi_tile(
        s, 6.65, 4.95, 6.33, 1.85,
        "TRANSMISSION LINES ADDED (BOTTLENECK!)", "5,117 → 3,641 ckm  (-29%)",
        "Grid evacuation contracted 29% — curtailment risk until BESS & PSP scale",
        accent=PEN_CRIMSON, val_size=21, order=65,
    )
    add_highlight_frame(s, 6.59, 4.89, 6.45, 1.97, PEN_CRIMSON, order=78, oval=False)

    # Slide 24 (15:20-16:00) — India Energy Stack Hub & Spoke
    s = new_notebook_slide(prs, metas[23], "India Energy Stack (IES): From Energy Access to Energy Agency")
    add_box_card(
        s, 0.74, 1.15, 6.10, 5.65,
        "Open Federated DPI Architecture (Non-Centralised)",
        [("", "")], accent=CARD_BORDER, fill=CARD_BG, title_size=13.5, order=20,
    )
    cx, cy = 3.79, 4.18
    nodes_spec = [
        ("DISCOMs & Utilities", 1.10, 2.25, PEN_BLUE),
        ("Grid Operators", 4.35, 2.25, PEN_TEAL),
        ("Startups & AI Agents", 4.55, 4.15, PEN_PURPLE),
        ("Prosumers / SHGs", 2.71, 5.88, PEN_AMBER),
        ("Regulators (Code)", 0.95, 4.15, PEN_CRIMSON),
    ]
    # Add connector lines FIRST so they sit strictly BEHIND the hub and satellite pills
    for idx_n, (_, nx, ny, _) in enumerate(nodes_spec):
        cn = s.shapes.add_connector(1, Inches(cx), Inches(cy), Inches(nx + 1.075), Inches(ny + 0.27))
        cn.line.color.rgb = INK_MUTED; cn.line.width = Pt(1.4); cn.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        set_anim(cn, order=31 + idx_n * 3, effect="fade", duration=0.22)

    # Hub circle
    hub = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(cx - 0.85), Inches(cy - 0.85), Inches(1.70), Inches(1.70))
    hub.fill.solid(); hub.fill.fore_color.rgb = FILL_GREEN; hub.line.color.rgb = PEN_GREEN; hub.line.width = Pt(3.0)
    htf = hub.text_frame; htf.vertical_anchor = MSO_ANCHOR.MIDDLE
    hp = htf.paragraphs[0]; hp.alignment = PP_ALIGN.CENTER
    hr = hp.add_run(); hr.text = "INDIA\nENERGY\nSTACK\n(Open DPI)"
    hr.font.name = CLEAN_FONT; hr.font.size = Pt(11.0); hr.font.bold = True; hr.font.color.rgb = PEN_GREEN
    set_anim(hub, order=25, effect="zoom", duration=0.45)

    for idx_n, (nlbl, nx, ny, ncol) in enumerate(nodes_spec):
        nd = s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(nx), Inches(ny), Inches(2.15), Inches(0.54))
        nd.adjustments[0] = 0.25; nd.fill.solid(); nd.fill.fore_color.rgb = CARD_BG; nd.line.color.rgb = ncol; nd.line.width = Pt(1.8)
        ntf = nd.text_frame; ntf.vertical_anchor = MSO_ANCHOR.MIDDLE; ntf.margin_left = ntf.margin_right = 0
        np_ = ntf.paragraphs[0]; np_.alignment = PP_ALIGN.CENTER
        nr = np_.add_run(); nr.text = nlbl; nr.font.name = CLEAN_FONT; nr.font.size = Pt(10.5); nr.font.bold = True; nr.font.color.rgb = ncol
        set_anim(nd, order=32 + idx_n * 3, effect="fade", duration=0.30, with_prev=True)

    add_box_card(
        s, 7.08, 1.15, 5.90, 5.65,
        "How IES Unlocks Decentralised Power Markets",
        [
            ("REC Limited Nodal Role: ", "Builds common digital rails for identity, metering, verification & settlement without storing a central database."),
            ("Consent-Based Portability: ", "Eliminates utility/vendor lock-in so households & MSMEs trade surplus energy selectively."),
            ("Peer-to-Peer (P2P) Solar & EVs: ", "Turns rooftop solar, batteries & off-peak EV charging into monetisable market assets."),
            ("Rural Women's Livelihoods: ", "Integrates DAY–NRLM Jeevika SHGs to own community solar and earn from electricity & cold chains."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=14.8, body_size=12.0, line_gap=7.0, order=55,
    )

    # Slide 25 (16:00-16:40) — Member 5 Critique
    s = new_notebook_slide(prs, metas[24], "OUR ANALYSIS: Fiscal-Federalism Test & Clean Grid Pressure")
    add_box_card(
        s, 0.74, 1.18, 5.95, 3.85,
        "1. Central Enforcement vs. State Tariff Politics",
        [
            ("Why PAT Turned Positive: ", "Gains relied heavily on central fiscal coercion—LPS disconnection rules, conditional RDSS cash & borrowing links."),
            ("Unresolved Political Subsidies: ", "State-level agricultural & domestic cross-subsidies still distort industrial power competitiveness."),
            ("Electricity (Amendment) Bill 2026: ", "Pushing retail distribution competition & cost-reflective pricing sets up a major fiscal-federalism test."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=14.8, body_size=12.0, line_gap=6.0, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 3.85,
        "2. Clean Generation Outrunning Evacuation Grids",
        [
            ("High RE Land & Capital Costs: ", "Land delays & tighter project finance keep solar/wind costs elevated despite 50% capacity milestone."),
            ("Curtailment Trajectory: ", "Adding +173% generation while transmission falls -29% creates structural curtailment unless BESS & Pumped Storage scale rapidly."),
            ("System Stress: ", "Peak evening ramps demand grid flexibility alongside raw GW capacity."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.8, body_size=12.0, line_gap=6.0, order=35,
    )
    add_box_card(
        s, 0.74, 5.22, 12.24, 1.54,
        "Handoff to Member 6: AI Data Centres Meet the Grid Bottleneck",
        [
            ("Energy–Digital Collision: ", "Over in Digital Infrastructure, booming AI data centres targeting 4 GW by 2030 collide straight into this transmission gap."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.0, body_size=12.5, order=50,
    )

    # =========================================================================
    # MEMBER 6 (Slides 26-30) — Digital, Water, Space, Audit & Verdict
    # =========================================================================

    # Slide 26 (16:40-17:20) — Telecom & AI Data Centres
    s = new_notebook_slide(prs, metas[25], "Digital Infrastructure: Data Shock, BharatNet Plateau & 4 GW AI Load")
    kpis26 = [
        ("DATA COST / GB", "₹269 → ₹8.27", "-97% drop (2014 vs Sep 2025)", PEN_GREEN),
        ("MONTHLY USAGE", "0.06 → 25.24 GB", "409× surge per subscriber", PEN_BLUE),
        ("MASS ACCESS", "99.6 Cr Broadband", "86.76% tele-density | 99.9% 5G dist.", PEN_TEAL),
        ("ROW, PLI & CYBER", "451 → 40 Days", "PLI ₹1L cr sales | Sanchar ₹660 cr saved", PEN_PURPLE),
    ]
    for i, (kl, kv, ks, kc) in enumerate(kpis26):
        add_kpi_tile(s, 0.74 + i * 3.10, 1.15, 2.94, 1.65, kl, kv, ks, accent=kc, val_size=19, order=20 + i * 5)

    add_vertical_bars_panel(
        s, 0.74, 3.00, 5.95, 3.80,
        "BharatNet Plateau: GPs Connected (Lakh) & OFC (Lakh km)",
        [
            (0.0, 2.09, "2.09L", "GP\nDec 23", INK_MUTED),
            (0.0, 2.14, "2.14L", "GP\nDec 24", PEN_BLUE),
            (0.0, 2.15, "2.15L", "GP\nDec 25", PEN_TEAL),
            (0.0, 6.77, "6.77L", "OFC\nDec 23", INK_MUTED),
            (0.0, 6.93, "6.93L", "OFC\nDec 24", PEN_BLUE),
            (0.0, 6.95, "6.95L", "OFC\nDec 25", PEN_TEAL),
        ],
        max_val=8.1, start_order=45,
    )
    add_box_card(
        s, 6.95, 3.00, 6.03, 3.80,
        "AI & Cloud Data Centres Collide With Grid Capacity",
        [
            ("Installed Capacity (Jun 2025): ", "1,280 MW across ~130 private & 49 government data centres."),
            ("4 GW Target by 2030: ", "3× power-demand surge driven by AI compute, 5G & cloud localisation."),
            ("MeghRaj GI Cloud: ", "26 empanelled Cloud Service Providers power e-Governance & consent rails."),
            ("Infrastructure Link: ", "Last-mile BharatNet fibre needs revival while 4 GW data-centre demand tests regional grid firming."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.5, body_size=11.8, line_gap=6.0, order=75,
    )

    # Slide 27 (17:20-18:00) — Water, Tourism & Space
    s = new_notebook_slide(prs, metas[26], "Social & Emerging Infrastructure: Water, Tourism & Commercial Space")
    add_box_card(
        s, 0.74, 1.18, 4.00, 5.60,
        "Water & Resilience",
        [
            ("Jal Jeevan Mission: ", "Rural household tap access surged from 3.23 to 15.76 cr homes (>81%); extended to 2028 (₹67,000 cr)."),
            ("Namami Gange: ", "Performance-linked HAM-PPP STPs & 'One City One Operator'; Gangetic dolphins rose ~3,500 → 6,327."),
            ("Basin Tools: ", "M-CADWM SCADA irrigation, C-Flood 2-day village alerts, 6,628-dam register & 145-city River Cities Alliance."),
        ],
        accent=PEN_TEAL, fill=FILL_TEAL, title_size=14.5, body_size=11.5, line_gap=6.5, order=20,
    )
    add_box_card(
        s, 4.94, 1.18, 3.74, 5.60,
        "Tourism Destinations",
        [
            ("Swadesh Darshan 2.0: ", "53 sustainable tourism projects sanctioned (₹2,209 cr) across States/UTs."),
            ("CBDD Sub-Scheme: ", "38 Challenge-Based Destination projects (₹698 cr) across 24 States/UTs."),
            ("PRASHAD Mission: ", "54 pilgrimage & heritage utility upgrades (₹1,727 cr) across 28 States/UTs covering roads, sanitation & visitor centres."),
        ],
        accent=PEN_AMBER, fill=FILL_AMBER, title_size=14.5, body_size=11.5, line_gap=6.5, order=35,
    )
    add_box_card(
        s, 8.88, 1.18, 4.10, 5.60,
        "Space & Urban GIS",
        [
            ("56 Active Space Assets: ", "SpaDeX autonomous docking (4th globally), 100th GSLV launch, NASA–ISRO NISAR & BlueBird Block-2."),
            ("Private Space Surge: ", "300+ startups via IN-SPACe, ₹1,000 cr VC fund, 100% automatic FDI bands & Kulasekarapattinam pad."),
            ("Bhuvan & UWIS GIS: ", "Web-GIS planning across 300+ cities toward 2035 Space Station & 2040 Lunar Mission."),
        ],
        accent=PEN_PURPLE, fill=FILL_PURPLE, title_size=14.5, body_size=11.5, line_gap=6.5, order=50,
    )

    # Slide 28 (18:00-18:40) — Holistic Scorecard
    s = new_notebook_slide(prs, metas[27], "Strategic Scorecard: Three Durable Strengths vs. Three Risks")
    add_box_card(
        s, 0.74, 1.18, 5.95, 5.60,
        "Three Institutional Strengths",
        [
            ("1. System-Level Integration: ", "PM GatiShakti GIS, ULIP APIs & Economic Rail Corridors replace siloed ministry engineering."),
            ("2. Regulatory Maturation: ", "RBI DCCO discipline stops loan evergreening, SM REITs deepen liquidity, 5 Maritime Acts modernise trade, and Ports withdrew TAMP tariff controls once competition matured."),
            ("3. Broadened Infrastructure Lens: ", "Infrastructure now integrates DPI, clean power, India Energy Stack, water governance & private spaceflight."),
        ],
        accent=PEN_GREEN, fill=FILL_GREEN, title_size=15.0, body_size=12.0, line_gap=8.0, order=20,
    )
    add_box_card(
        s, 6.95, 1.18, 6.03, 5.60,
        "Three Persistent Structural Risks",
        [
            ("1. Output-Heavy Tracking Bias: ", "Policy evaluation prizes kilometres paved, taps installed & GW built over lifecycle efficiency & maintenance."),
            ("2. Greenfield Private Risk Aversion: ", "Central capex carries ₹11.21L cr lifting while private capital stays clustered inside de-risked brownfield InvITs."),
            ("3. Grid & Sub-National Execution Lag: ", "-29% transmission buildout trails 50% renewables, while states & ULBs struggle with pricing & bankable PPPs."),
        ],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=12.0, line_gap=8.0, order=40,
    )

    # Slide 29 (18:40-19:20) — Unmeasured Audit
    s = new_notebook_slide(prs, metas[28], "OUR ANALYSIS: Four Critical Blind Spots Left Unmeasured")
    gaps29 = [
        (0.74, 1.18, "1. QUALITY VS. COUNTS", "Taps ≠ Safe Water", "Tap installation metrics track hardware, not potability, aquifer recharge or panchayat O&M budgets", PEN_TEAL),
        (6.92, 1.18, "2. EXECUTION TRANSPARENCY", "Missing Overruns", "Despite DPR & dispute friction, ministries publish no consolidated table of cost/time overrun rates", PEN_CRIMSON),
        (0.74, 3.12, "3. LIFECYCLE DURABILITY", "O&M-to-Capex?", "Sparse reporting on maintenance-to-capex budgets & actual asset utilisation rates", PEN_AMBER),
        (6.92, 3.12, "4. EQUITY & EMPLOYMENT", "Regional Divergence", "No audit of interstate divergence or job elasticity per rupee across mega high-speed corridors", PEN_PURPLE),
    ]
    for idx, (gx, gy, gl, gv, gs, gc) in enumerate(gaps29):
        add_kpi_tile(s, gx, gy, 6.06, 1.74, gl, gv, gs, accent=gc, val_size=22, sub_size=11.5, order=20 + idx * 8)

    add_box_card(
        s, 0.74, 5.08, 12.24, 1.70,
        "Analytical Principle",
        [
            ("Effort vs. Return: ", "Counting concrete poured, kilometres laid, and gigawatts commissioned measures public fiscal effort — not durable developmental or productivity return."),
        ],
        accent=PEN_BLUE, fill=FILL_BLUE, title_size=14.5, body_size=12.5, order=60,
    )

    # Slide 30 (19:20-20:00) — Closing Verdict
    s = new_notebook_slide(prs, metas[29], "Final Analytical Verdict: The Next Frontier Toward Viksit Bharat @2047")
    add_box_card(
        s, 0.74, 1.22, 12.24, 4.35,
        "Four Second-Generation Transitions That Decide Long-Run Competitiveness",
        [
            ("Baseline Solved: ", "India has largely solved central capital mobilisation (₹11.21 lakh crore) and baseline continental connectivity. Sustaining productivity now depends less on pouring fresh concrete—and decisively on:"),
            ("1. Absorbing Early-Stage Risk Fairly: ", "Pre-cleared land/utilities + partial guarantees & renegotiation rules so private capital enters greenfield PPPs."),
            ("2. Closing State & Municipal Gaps: ", "Viable user charges, credible ULB bonds & professionalised PPP cells across sub-national agencies."),
            ("3. Synchronising Grids & Storage: ", "Reversing the -29% transmission drop and scaling BESS/PSP alongside 50% clean power & 4 GW AI demand."),
            ("4. Grading by Lifecycle Outcomes: ", "Shifting accountability from physical construction counts to service quality, O&M durability & regional equity."),
        ],
        accent=PEN_BLUE, fill=CARD_BG, title_size=15.5, body_size=12.2, line_gap=7.0, order=20,
    )
    qa_banner = add_box_card(
        s, 0.74, 5.74, 12.24, 1.06,
        "Thank You  •  Questions & Analytical Discussion",
        [("Team Discussion Ready: ", "Refer to our Q&A Defense Cheat Sheet on multipliers, NBFC risk, Rail PPPs, DISCOM debt & grid gaps.")],
        accent=PEN_CRIMSON, fill=FILL_CRIMSON, title_size=15.0, body_size=11.5, line_gap=2.0, order=45,
    )


def apply_powerpoint_animations_and_transitions(pptx_path: pathlib.Path, metas: list[dict]) -> None:
    """Attach native Microsoft PowerPoint slide transitions & staggered build animations via COM."""
    ppt = win32com.client.gencache.EnsureDispatch("PowerPoint.Application")
    pres = ppt.Presentations.Open(str(pptx_path), False, False, False)
    try:
        handoff_slides = {1, 6, 11, 16, 21, 26}
        total_effects = 0
        for sl_idx in range(1, pres.Slides.Count + 1):
            sl = pres.Slides(sl_idx)
            dur_s = metas[sl_idx - 1]["dur_s"]

            # Smooth transitions: PushLeft at speaker handoffs, Fade within same speaker
            trans = sl.SlideShowTransition
            trans.EntryEffect = PP_EFFECT_PUSH_LEFT if sl_idx in handoff_slides else PP_EFFECT_FADE
            trans.Duration = 0.65 if sl_idx in handoff_slides else 0.50
            trans.AdvanceOnClick = -1  # msoTrue
            trans.AdvanceOnTime = 0    # msoFalse (safe in live presentation; timing stored in AdvanceTime)
            trans.AdvanceTime = float(dur_s)

            # Collect shapes tagged with anim|...
            tagged: list[tuple[int, object, str, str, float, float, str]] = []
            for sh_idx in range(1, sl.Shapes.Count + 1):
                sh = sl.Shapes(sh_idx)
                nm = sh.Name or ""
                if nm.startswith("anim|"):
                    _, ord_s, eff, dir_s, sdur_s, sdel_s, mode = nm.split("|")
                    tagged.append((int(ord_s), sh, eff, dir_s, float(sdur_s), float(sdel_s), mode))

            tagged.sort(key=lambda t: t[0])
            seq = sl.TimeLine.MainSequence
            eff_map = {
                "fade": MSO_EFFECT_FADE,
                "wipe": MSO_EFFECT_WIPE,
                "zoom": MSO_EFFECT_ZOOM,
                "fly": MSO_EFFECT_FLY,
                "appear": MSO_EFFECT_APPEAR,
            }
            dir_map = {
                "up": MSO_DIR_UP,
                "right": MSO_DIR_RIGHT,
                "down": MSO_DIR_DOWN,
                "left": MSO_DIR_LEFT,
            }

            for k, (_, sh, eff_k, dir_k, sdur, sdel, mode) in enumerate(tagged):
                trig = 2 if (k == 0 or mode == "with") else 3  # WithPrevious=2, AfterPrevious=3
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
    print("Saved base shapes PPTX:", PPTX_PATH)

    apply_powerpoint_animations_and_transitions(PPTX_PATH, metas)


if __name__ == "__main__":
    main()
