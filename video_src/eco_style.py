"""Shared visual theme, animated chart primitives, and strict timing engine
for Economic Survey 2025-26 Chapter 09 Analytical Review (15:00 Silent BG Video).
"""

from manim import *
import numpy as np

# Warm ruled-notebook palette (matches DATA302 ISL talklets)
PAPER_BG = "#FAF7F0"
RULE_LINE = "#E7E0D0"
MARGIN_RULE = "#E6B8B3"
CARD_BG = "#F3EFE4"
CARD_BORDER = "#CFC6B4"

INK_NAVY = "#1B263B"
INK_MUTED = "#5A6577"
PEN_BLUE = "#1E5BB8"
PEN_CRIMSON = "#C23B35"
PEN_GREEN = "#1E7B4C"
PEN_AMBER = "#C97A00"
PEN_PURPLE = "#6D3FA8"
PEN_TEAL = "#0E7490"

HAND_FONT = "Ink Free"
CLEAN_FONT = "Segoe UI"
SERIF_FONT = "Georgia"
MONO_FONT = "Consolas"


def _ascii_safe(text: str) -> str:
    """Convert common Unicode punctuation to pure ASCII for Ink Free font safety."""
    replacements = {
        "\u20b9": "Rs.",
        "\u2192": "->",
        "\u2190": "<-",
        "\u2014": "--",
        "\u2013": "-",
        "\u2022": "*",
        "\u00d7": "x",
        "\u2265": ">=",
        "\u2264": "<=",
        "\u2018": "'",
        "\u2019": "'",
        "\u201c": '"',
        "\u201d": '"',
        "\u2026": "...",
        "\u00b7": "-",
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    return "".join(ch if 32 <= ord(ch) <= 126 or ch == "\n" else " " for ch in text)


def hand_text(
    text: str,
    size: int = 24,
    color: str = INK_NAVY,
    weight: str = NORMAL,
) -> Text:
    """Render handwritten-style pure ASCII text using Windows Ink Free."""
    return Text(_ascii_safe(text), font=HAND_FONT, font_size=size, color=color, weight=weight)


def clean_text(
    text: str,
    size: int = 20,
    color: str = INK_NAVY,
    weight: str = NORMAL,
    line_spacing: float = 1.15,
) -> Text:
    """Render crisp data labels, Rupee symbols, and analytical bullets via Segoe UI."""
    return Text(
        text,
        font=CLEAN_FONT,
        font_size=size,
        color=color,
        weight=weight,
        line_spacing=line_spacing,
    )


def serif_text(
    text: str,
    size: int = 22,
    color: str = INK_NAVY,
    slant: str = NORMAL,
    weight: str = NORMAL,
) -> Text:
    """Render editorial / thesis callouts via Georgia."""
    return Text(
        text,
        font=SERIF_FONT,
        font_size=size,
        color=color,
        slant=slant,
        weight=weight,
    )


def make_notebook_background() -> VGroup:
    """Create ruled notebook paper lines and left pink margin rule."""
    lines = VGroup()
    y = -3.10
    while y <= 3.45:
        line = Line(
            LEFT * 7.2 + UP * y,
            RIGHT * 7.2 + UP * y,
            stroke_color=RULE_LINE,
            stroke_width=1.0,
            stroke_opacity=0.60,
        )
        lines.add(line)
        y += 0.62
    margin = Line(
        LEFT * 6.55 + DOWN * 4.0,
        LEFT * 6.55 + UP * 4.0,
        stroke_color=MARGIN_RULE,
        stroke_width=1.5,
        stroke_opacity=0.60,
    )
    lines.add(margin)
    return lines


def hand_underline(mobj: Mobject, color: str = PEN_BLUE, buff: float = 0.06) -> VMobject:
    """Draw an organic pen underline beneath a mobject."""
    left = mobj.get_left()[0] - 0.06
    right = mobj.get_right()[0] + 0.06
    y = mobj.get_bottom()[1] - buff
    pts = [
        [left, y, 0],
        [left + 0.30 * (right - left), y - 0.025, 0],
        [left + 0.68 * (right - left), y + 0.020, 0],
        [right, y - 0.010, 0],
    ]
    curve = VMobject(color=color, stroke_width=2.8)
    curve.set_points_smoothly(pts)
    return curve


def hand_circle(mobj: Mobject, color: str = PEN_AMBER, buff: float = 0.13) -> Ellipse:
    """Draw a highlighter pen loop around a key figure or term."""
    return Ellipse(
        width=mobj.width + 2 * buff,
        height=mobj.height + 2 * buff,
        color=color,
        stroke_width=2.8,
    ).move_to(mobj.get_center())


def note_card(
    width: float,
    height: float,
    border_color: str = CARD_BORDER,
    fill_color: str = CARD_BG,
    fill_opacity: float = 0.92,
) -> RoundedRectangle:
    """Draw a clean rounded paper card with fixed dimensions."""
    return RoundedRectangle(
        corner_radius=0.14,
        width=width,
        height=height,
        stroke_color=border_color,
        stroke_width=1.8,
        fill_color=fill_color,
        fill_opacity=fill_opacity,
    )


def build_box_card(
    title_str: str,
    body_lines: list[str],
    width: float = 5.8,
    accent: str = PEN_BLUE,
    fill: str = CARD_BG,
    title_size: int = 19,
    body_size: int = 16,
    hand_title: bool = True,
) -> VGroup:
    """Build a crisp titled card containing bulleted or paragraph text."""
    title_m = (
        hand_text(title_str, size=title_size + 2, color=accent, weight=BOLD)
        if hand_title
        else clean_text(title_str, size=title_size, color=accent, weight=BOLD)
    )
    items = [title_m]
    for ln in body_lines:
        items.append(clean_text(ln, size=body_size, color=INK_NAVY))
    content = VGroup(*items).arrange(DOWN, aligned_edge=LEFT, buff=0.12)
    if content.width > width - 0.38:
        content.scale_to_fit_width(width - 0.38)
    box_w = width
    box_h = content.height + 0.36
    bg = note_card(box_w, box_h, border_color=accent, fill_color=fill, fill_opacity=0.94)
    content.move_to(bg.get_center())
    content.align_to(bg, LEFT).shift(RIGHT * 0.19)
    return VGroup(bg, content)


def make_kpi_tile(
    label: str,
    value: str,
    sub: str = "",
    width: float = 2.9,
    height: float = 1.45,
    accent: str = PEN_BLUE,
) -> VGroup:
    """Build a compact KPI card with big metric number and sublabel."""
    bg = note_card(width, height, border_color=accent, fill_color="#FFFFFF", fill_opacity=0.88)
    top_strip = Line(
        bg.get_corner(UL) + RIGHT * 0.14 + DOWN * 0.04,
        bg.get_corner(UR) + LEFT * 0.14 + DOWN * 0.04,
        stroke_color=accent,
        stroke_width=3.5,
    )
    lbl_m = clean_text(label, size=14, color=INK_MUTED, weight=BOLD)
    val_m = clean_text(value, size=25, color=accent, weight=BOLD)
    parts = [lbl_m, val_m]
    if sub:
        parts.append(clean_text(sub, size=13, color=INK_NAVY))
    stack = VGroup(*parts).arrange(DOWN, buff=0.09)
    if stack.width > width - 0.28:
        stack.scale_to_fit_width(width - 0.28)
    if stack.height > height - 0.24:
        stack.scale_to_fit_height(height - 0.24)
    stack.move_to(bg.get_center())
    return VGroup(bg, top_strip, stack)


class StylusPointer(VGroup):
    """Animated presenter stylus cursor (core dot + soft halo ring)."""

    def __init__(self, color: str = PEN_CRIMSON, **kwargs):
        super().__init__(**kwargs)
        self.core = Dot(radius=0.075, color=color, fill_opacity=0.96)
        self.halo = Circle(
            radius=0.17,
            color=color,
            stroke_width=2.1,
            stroke_opacity=0.55,
            fill_color=color,
            fill_opacity=0.14,
        )
        self.add(self.halo, self.core)
        self.set_z_index(40)

    def glide_to(self, target, run_time: float = 0.85, offset: np.ndarray = ORIGIN) -> Animation:
        pt = target.get_center() if isinstance(target, Mobject) else np.array(target)
        return self.animate(run_time=run_time, rate_func=smooth).move_to(pt + offset)

    def tap_pulse(self, run_time: float = 0.6) -> Animation:
        return Indicate(self.halo, scale_factor=1.65, color=self.core.get_color(), run_time=run_time)


def make_header(speaker_num: int, speaker_role: str, section_title: str) -> VGroup:
    """Top banner for each speaker scene."""
    left_tag = clean_text(
        f"Economic Survey 2025-26  •  Ch. 09: Infrastructure",
        size=15,
        color=INK_MUTED,
    ).to_corner(UL, buff=0.22).shift(RIGHT * 0.45)

    badge_txt = clean_text(
        f"Member {speaker_num} / 6",
        size=15,
        color=PEN_BLUE,
        weight=BOLD,
    )
    badge_bg = note_card(
        badge_txt.width + 0.34,
        badge_txt.height + 0.18,
        border_color=PEN_BLUE,
        fill_color="#EAF1FB",
        fill_opacity=0.95,
    )
    badge = VGroup(badge_bg, badge_txt.move_to(badge_bg)).to_corner(UR, buff=0.20)

    title_m = hand_text(section_title, size=24, color=INK_NAVY, weight=BOLD)
    title_m.move_to(UP * 3.23 + RIGHT * 0.1)

    divider = Line(
        LEFT * 6.35 + UP * 2.90,
        RIGHT * 6.75 + UP * 2.90,
        stroke_color=CARD_BORDER,
        stroke_width=1.5,
    )
    return VGroup(left_tag, badge, title_m, divider)


def build_vertical_bars(
    labels: list[str],
    values: list[float],
    colors: list[str],
    width: float = 5.6,
    max_height: float = 2.8,
    max_val: float | None = None,
    unit_fmt: str = "{:.1f}",
    title: str = "",
    val_size: int = 15,
    lbl_size: int = 14,
) -> tuple[VGroup, VGroup, list[Rectangle], list[Text]]:
    """Create vertical bars aligned on a baseline, returning (group, chrome, bars, value_labels)."""
    if max_val is None:
        max_val = max(values) * 1.15
    n = len(labels)
    slot_w = width / max(n, 1)
    bar_w = min(0.75, slot_w * 0.58)
    baseline = Line(LEFT * (width / 2), RIGHT * (width / 2), stroke_color=INK_MUTED, stroke_width=1.8)

    bars = []
    v_labels = []
    x_labels = []
    for i, (lbl, val, col) in enumerate(zip(labels, values, colors)):
        x = -width / 2 + slot_w * (i + 0.5)
        h = max(0.08, (val / max_val) * max_height)
        bar = Rectangle(
            width=bar_w,
            height=h,
            fill_color=col,
            fill_opacity=0.88,
            stroke_color=col,
            stroke_width=1.2,
        )
        bar.move_to(np.array([x, h / 2.0, 0.0]))
        v_txt = clean_text(unit_fmt.format(val), size=val_size, color=col, weight=BOLD)
        v_txt.next_to(bar, UP, buff=0.07)
        x_txt = clean_text(lbl, size=lbl_size, color=INK_NAVY)
        x_txt.next_to(np.array([x, 0.0, 0.0]), DOWN, buff=0.12)
        bars.append(bar)
        v_labels.append(v_txt)
        x_labels.append(x_txt)

    chrome = VGroup(baseline, *x_labels)
    if title:
        t_m = clean_text(title, size=17, color=INK_NAVY, weight=BOLD)
        t_m.next_to(VGroup(baseline, *bars, *v_labels), UP, buff=0.22)
        chrome.add(t_m)
    grp = VGroup(chrome, *bars, *v_labels)
    return grp, chrome, bars, v_labels


def build_horizontal_bars(
    labels: list[str],
    values: list[float],
    colors: list[str],
    max_bar_len: float = 3.8,
    max_val: float | None = None,
    unit_fmt: str = "{:.2f}",
    row_buff: float = 0.52,
    lbl_size: int = 16,
    val_size: int = 15,
) -> tuple[VGroup, VGroup, list[Rectangle], list[Text]]:
    """Create clean horizontal bars returning (group, chrome, bars, value_labels)."""
    if max_val is None:
        max_val = max(values) * 1.12
    bars = []
    v_labels = []
    l_labels = []
    for i, (lbl, val, col) in enumerate(zip(labels, values, colors)):
        y = -i * row_buff
        l_txt = clean_text(lbl, size=lbl_size, color=INK_NAVY, weight=BOLD)
        l_txt.move_to(np.array([-1.65, y, 0.0]), aligned_edge=RIGHT)
        w = max(0.10, (val / max_val) * max_bar_len)
        bar = Rectangle(
            width=w,
            height=0.30,
            fill_color=col,
            fill_opacity=0.88,
            stroke_color=col,
            stroke_width=1.0,
        )
        bar.move_to(np.array([-1.40 + w / 2.0, y, 0.0]))
        v_txt = clean_text(unit_fmt.format(val), size=val_size, color=col, weight=BOLD)
        v_txt.next_to(bar, RIGHT, buff=0.12)
        l_labels.append(l_txt)
        bars.append(bar)
        v_labels.append(v_txt)
    axis_line = Line(
        np.array([-1.40, 0.25, 0.0]),
        np.array([-1.40, -(len(labels) - 1) * row_buff - 0.25, 0.0]),
        stroke_color=INK_MUTED,
        stroke_width=1.6,
    )
    chrome = VGroup(axis_line, *l_labels)
    rows = VGroup(chrome, *bars, *v_labels)
    return rows, chrome, bars, v_labels


class TimedSpeakerScene(Scene):
    """Base Scene enforcing exact 200.00-second speaker alignment & beat progress bar."""

    SPEAKER_NUM = 1
    SPEAKER_ROLE = ""
    SECTION_TITLE = ""
    TARGET_DURATION = 200.0
    TOTAL_BEATS = 30  # 5 beats x 6 speakers across 20:00

    def setup_notebook(self):
        self.camera.background_color = PAPER_BG
        self.t_elapsed = 0.0
        self.paper = make_notebook_background()
        self.add(self.paper)

        self.header = make_header(self.SPEAKER_NUM, self.SPEAKER_ROLE, self.SECTION_TITLE)
        self.add(self.header)

        self.stylus = StylusPointer(color=PEN_CRIMSON)
        self.stylus.move_to(RIGHT * 5.8 + DOWN * 2.5)
        self._stylus_visible = False

        # Bottom persistent timeline footer
        self.footer_line = Line(
            LEFT * 6.35 + DOWN * 3.22,
            RIGHT * 6.75 + DOWN * 3.22,
            stroke_color=CARD_BORDER,
            stroke_width=1.2,
        )
        self.track_bg = RoundedRectangle(
            corner_radius=0.05,
            width=12.9,
            height=0.11,
            fill_color="#E4DDD0",
            fill_opacity=1.0,
            stroke_width=0,
        ).move_to(DOWN * 3.72 + RIGHT * 0.20)

        init_global_beat = (self.SPEAKER_NUM - 1) * 5
        init_w = max(0.15, 12.9 * (init_global_beat / self.TOTAL_BEATS))
        self.track_fill = RoundedRectangle(
            corner_radius=0.05,
            width=init_w,
            height=0.11,
            fill_color=PEN_BLUE,
            fill_opacity=0.92,
            stroke_width=0,
        )
        self.track_fill.align_to(self.track_bg, LEFT).set_y(self.track_bg.get_y())

        self.footer_left = clean_text(
            f"Member {self.SPEAKER_NUM}/6: {self.SPEAKER_ROLE}",
            size=14,
            color=INK_NAVY,
            weight=BOLD,
        ).move_to(DOWN * 3.45 + LEFT * 6.25, aligned_edge=LEFT)

        self.footer_right = clean_text(
            "Cue Ready",
            size=14,
            color=PEN_BLUE,
            weight=BOLD,
        ).move_to(DOWN * 3.45 + RIGHT * 6.65, aligned_edge=RIGHT)

        self.add(self.footer_line, self.track_bg, self.track_fill, self.footer_left, self.footer_right)
        self.stage = VGroup()  # Current beat's removable objects

    def t_play(self, *anims, run_time: float = 1.0, **kwargs):
        self.play(*anims, run_time=run_time, **kwargs)
        self.t_elapsed += run_time

    def t_wait(self, duration: float):
        if duration > 0.001:
            self.wait(duration)
            self.t_elapsed += duration

    def sync_to(self, target_sec: float):
        rem = target_sec - self.t_elapsed
        if rem < -0.05:
            print(f"[TIMING WARNING] Member {self.SPEAKER_NUM}: overran {target_sec:.2f}s (at {self.t_elapsed:.2f}s)")
        elif rem > 0.01:
            self.t_wait(rem)

    def clear_stage(self, run_time: float = 0.65):
        if len(self.stage) > 0:
            self.t_play(FadeOut(self.stage, shift=UP * 0.1), run_time=run_time)
            self.remove(self.stage)
            self.stage = VGroup()

    def set_beat_banner(self, local_beat: int, beat_title: str, cue_window: str):
        """Update bottom beat text & progress bar cleanly."""
        global_beat = (self.SPEAKER_NUM - 1) * 5 + local_beat
        target_w = max(0.25, 12.9 * (global_beat / self.TOTAL_BEATS))
        new_fill = RoundedRectangle(
            corner_radius=0.05,
            width=target_w,
            height=0.11,
            fill_color=PEN_BLUE,
            fill_opacity=0.92,
            stroke_width=0,
        )
        new_fill.align_to(self.track_bg, LEFT).set_y(self.track_bg.get_y())

        new_right = clean_text(
            f"Beat {self.SPEAKER_NUM}.{local_beat}  •  {beat_title}  [{cue_window}]",
            size=14,
            color=PEN_BLUE,
            weight=BOLD,
        ).move_to(DOWN * 3.45 + RIGHT * 6.65, aligned_edge=RIGHT)

        self.t_play(
            Transform(self.track_fill, new_fill),
            FadeOut(self.footer_right, shift=UP * 0.08),
            FadeIn(new_right, shift=UP * 0.08),
            run_time=0.50,
        )
        self.remove(self.footer_right)
        self.footer_right = new_right

    def show_stylus(self, target=None):
        if target is not None:
            pt = target.get_center() if isinstance(target, Mobject) else np.array(target)
            self.stylus.move_to(pt + DOWN * 0.4 + RIGHT * 0.3)
        if not self._stylus_visible:
            self._stylus_visible = True
            self.t_play(FadeIn(self.stylus), run_time=0.35)

    def finish_scene(self):
        self.sync_to(self.TARGET_DURATION)
