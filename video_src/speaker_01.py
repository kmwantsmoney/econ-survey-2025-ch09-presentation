"""Member 1 (0:00 - 3:20 | 200.0s): Macro Thesis, Public Capex Engine & Fiscal Critique."""

from manim import *
import numpy as np

from eco_style import (
    INK_MUTED,
    INK_NAVY,
    PEN_AMBER,
    PEN_BLUE,
    PEN_CRIMSON,
    PEN_GREEN,
    PEN_PURPLE,
    PEN_TEAL,
    TimedSpeakerScene,
    build_box_card,
    clean_text,
    hand_circle,
    hand_text,
    hand_underline,
    make_kpi_tile,
    note_card,
    serif_text,
)


class Speaker01Scene(TimedSpeakerScene):
    SPEAKER_NUM = 1
    SPEAKER_ROLE = "Macro Capex & Planning"
    SECTION_TITLE = "Public Capex Engine & Planning Architecture"

    def construct(self):
        self.setup_notebook()

        # Beat 1.1 (0:00 - 0:38)
        self.beat_1_title_and_roadmap()
        # Beat 1.2 (0:38 - 1:20)
        self.beat_2_capex_waterfall()
        # Beat 1.3 (1:20 - 2:00)
        self.beat_3_planning_stack()
        # Beat 1.4 (2:00 - 2:40)
        self.beat_4_execution_critique()
        # Beat 1.5 (2:40 - 3:20)
        self.beat_5_fiscal_critique()

        self.finish_scene()

    def beat_1_title_and_roadmap(self):
        self.set_beat_banner(1, "Analytical Framing", "0:00-0:38")

        eyebrow = clean_text(
            "ECONOMIC SURVEY 2025-26  •  CHAPTER 09  •  20-MIN ANALYTICAL REVIEW",
            size=16,
            color=PEN_BLUE,
            weight=BOLD,
        ).move_to(UP * 2.35 + RIGHT * 0.2)

        main_title = serif_text(
            "Investment & Infrastructure: Connectivity, Capacity & Competitiveness",
            size=24,
            color=INK_NAVY,
            weight=BOLD,
        ).next_to(eyebrow, DOWN, buff=0.22)
        title_ul = hand_underline(main_title, color=PEN_AMBER, buff=0.08)

        thesis_card = build_box_card(
            "Core Chapter Thesis (Paras 9.1 - 9.2)",
            [
                "Shift from isolated asset creation  ->  system-level multimodal integration (Viksit Bharat @2047)",
                "Our Review Lens: Testing fiscal assumptions, financing mechanics, execution & unmeasured gaps",
            ],
            width=11.6,
            accent=PEN_BLUE,
            fill="#FFFFFF",
            title_size=18,
            body_size=16,
        ).move_to(UP * 0.72 + RIGHT * 0.2)

        arc_items = [
            ("1. Capex & Fiscal", PEN_BLUE),
            ("2. Finance & PPPs", PEN_PURPLE),
            ("3. Roads & Rail", PEN_GREEN),
            ("4. Air, Ports & Ships", PEN_TEAL),
            ("5. Power & Grid Gap", PEN_AMBER),
            ("6. DPI & Audit", PEN_CRIMSON),
        ]
        pills = VGroup()
        for label, col in arc_items:
            t = clean_text(label, size=14, color=col, weight=BOLD)
            bg = note_card(t.width + 0.32, 0.56, border_color=col, fill_color="#FFFFFF", fill_opacity=0.92)
            pills.add(VGroup(bg, t.move_to(bg)))
        pills.arrange(RIGHT, buff=0.16).move_to(DOWN * 1.15 + RIGHT * 0.2)

        arc_lbl = hand_text(
            "Six-part analytical walkthrough (20:00 total | 3:20 each):",
            size=20,
            color=INK_MUTED,
        ).next_to(pills, UP, buff=0.20)

        self.stage.add(eyebrow, main_title, title_ul, thesis_card, arc_lbl, pills)

        self.t_play(FadeIn(eyebrow, shift=DOWN * 0.1), Write(main_title), run_time=1.8)
        self.t_play(Create(title_ul), FadeIn(thesis_card, shift=UP * 0.12), run_time=1.5)
        self.t_wait(7.5)

        self.t_play(Write(arc_lbl), run_time=1.0)
        self.t_play(LaggedStart(*[FadeIn(p, shift=UP * 0.1) for p in pills], lag_ratio=0.18), run_time=2.4)
        self.show_stylus(pills[0])
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(4.5)
        self.t_play(self.stylus.glide_to(thesis_card, offset=DOWN * 0.35 + RIGHT * 3.8, run_time=1.0))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(36.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(38.0)

    def beat_2_capex_waterfall(self):
        self.set_beat_banner(2, "Chart IX.1: Capex Surge & FY25 Dip", "0:38-1:20")

        sec_h = hand_text(
            "Chart IX.1: Union Government Capital Outlay (Rs. Lakh Crore)",
            size=23,
            color=INK_NAVY,
            weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 1.55)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        base_y = -2.10
        scale = 0.34
        labels = ["FY19", "FY22", "FY23\nGrowth", "FY24\nGrowth", "FY25\nGrowth", "FY26\nGrowth", "FY26\n(BE)"]
        x_positions = [-5.4, -4.15, -2.90, -1.65, -0.40, 0.85, 2.10]
        specs = [
            (0.0, 3.07, "3.07", INK_MUTED),
            (0.0, 5.92, "5.92", PEN_BLUE),
            (5.92, 7.40, "+1.48", PEN_GREEN),
            (7.40, 9.49, "+2.09", PEN_GREEN),
            (9.49, 10.18, "+0.69", PEN_AMBER),
            (10.18, 11.21, "+1.03", PEN_GREEN),
            (0.0, 11.21, "11.21", PEN_AMBER),
        ]
        baseline = Line(np.array([-6.05, base_y, 0.0]), np.array([2.75, base_y, 0.0]), stroke_color=INK_MUTED, stroke_width=1.8)

        bars, v_txts, x_txts, connectors = [], [], [], []
        for i, ((lo, hi, v_str, col), lbl, xp) in enumerate(zip(specs, labels, x_positions)):
            h = max(0.08, (hi - lo) * scale)
            cy = base_y + (lo + hi) * 0.5 * scale
            b = Rectangle(width=0.76, height=h, fill_color=col, fill_opacity=0.88, stroke_color=INK_NAVY, stroke_width=1.0).move_to(np.array([xp, cy, 0.0]))
            vt = clean_text(v_str, size=14, color=col if col != PEN_AMBER else "#9E5B00", weight=BOLD).next_to(b, UP, buff=0.06)
            xt = clean_text(lbl, size=13, color=INK_NAVY).move_to(np.array([xp, base_y - 0.34, 0.0]))
            bars.append(b)
            v_txts.append(vt)
            x_txts.append(xt)
            if 1 <= i <= 5:
                conn_y = base_y + hi * scale
                connectors.append(DashedLine(np.array([xp + 0.38, conn_y, 0.0]), np.array([x_positions[i + 1] - 0.38, conn_y, 0.0]), dash_length=0.07, color=INK_MUTED, stroke_width=1.2))

        mult_tile = make_kpi_tile(
            "CLAIMED GDP MULTIPLIER (PARA 9.4)",
            "2.5x - 3.5x",
            "Medium-term GDP return per ₹1 capex",
            width=3.65,
            height=1.45,
            accent=PEN_BLUE,
        ).move_to(np.array([4.75, 1.35, 0.0]))

        jump_tile = make_kpi_tile(
            "CUMULATIVE EXPANSION",
            "+89% (FY22-26)",
            "+92% earlier (FY19-22: ₹3.07L -> ₹5.92L cr)",
            width=3.65,
            height=1.35,
            accent=PEN_GREEN,
        ).move_to(np.array([4.75, -0.25, 0.0]))

        dip_note = build_box_card(
            "Analytical Observation",
            [
                "Capex increments aren't linear:",
                "FY25 growth dipped to +₹0.69L cr",
                "(down from +₹2.09L cr in FY24).",
            ],
            width=3.65,
            accent=PEN_AMBER,
            fill="#FFF8EB",
            title_size=16,
            body_size=14,
        ).move_to(np.array([4.75, -1.90, 0.0]))

        fy25_ring = hand_circle(VGroup(bars[4], v_txts[4]), color=PEN_CRIMSON, buff=0.14)

        self.stage.add(sec_h, sec_ul, baseline, *bars, *v_txts, *x_txts, *connectors, mult_tile, jump_tile, dip_note, fy25_ring)

        self.t_play(Write(sec_h), Create(sec_ul), Create(baseline), run_time=1.3)
        self.t_play(
            LaggedStart(*[FadeIn(xt) for xt in x_txts], lag_ratio=0.08),
            LaggedStart(*[GrowFromEdge(b, DOWN) for b in bars[:2]], lag_ratio=0.35),
            FadeIn(v_txts[0]), FadeIn(v_txts[1]),
            run_time=2.2,
        )
        self.t_play(
            LaggedStart(*[GrowFromEdge(b, DOWN) for b in bars[2:]], lag_ratio=0.22),
            LaggedStart(*[FadeIn(vt) for vt in v_txts[2:]], lag_ratio=0.22),
            LaggedStart(*[Create(c) for c in connectors], lag_ratio=0.18),
            run_time=3.2,
        )
        self.t_wait(5.0)
        self.t_play(FadeIn(mult_tile, shift=LEFT * 0.2), FadeIn(jump_tile, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(mult_tile, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.0)
        self.t_play(self.stylus.glide_to(bars[4], run_time=1.0))
        self.t_play(Create(fy25_ring), FadeIn(dip_note, shift=UP * 0.15), run_time=1.4)
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_planning_stack(self):
        self.set_beat_banner(3, "GatiShakti, NLP & DPI Stack", "1:20-2:00")

        sec_h = hand_text(
            "Three-Layer Institutional & Digital Architecture (Paras 9.5 - 9.7)",
            size=23,
            color=INK_NAVY,
            weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.8)
        sec_ul = hand_underline(sec_h, color=PEN_TEAL)

        l1 = build_box_card(
            "Layer 1: Multimodal Spatial Planning",
            [
                "• PM GatiShakti National Master Plan (2021): GIS-enabled cross-ministry coordination",
                "• PM GatiShakti Public: democratises geospatial data access for private developers & investors",
            ],
            width=11.4, accent=PEN_BLUE, fill="#EEF4FC", title_size=18, body_size=16,
        ).move_to(UP * 1.18 + RIGHT * 0.2)

        l2 = build_box_card(
            "Layer 2: Predictable Logistics Governance",
            [
                "• National Logistics Policy (NLP) + ULIP (Unified Logistics Interface Platform)",
                "• LEADS framework benchmarks state-level logistics ease -> boosts manufacturing competitiveness",
            ],
            width=11.4, accent=PEN_TEAL, fill="#ECF7FA", title_size=18, body_size=16,
        ).move_to(DOWN * 0.48 + RIGHT * 0.2)

        l3 = build_box_card(
            "Layer 3: Digital Public Infrastructure (DPI) Force-Multipliers",
            [
                "• Connectivity & Transactions: BharatNet  |  5G Networks  |  UPI  |  Aadhaar  |  DigiYatra  |  FASTag",
                "• Goal: Reduce transaction costs, execution delays & information asymmetry across physical networks",
            ],
            width=11.4, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=16,
        ).move_to(DOWN * 2.14 + RIGHT * 0.2)

        arr1 = Arrow(l1.get_bottom(), l2.get_top(), buff=0.04, color=INK_MUTED, stroke_width=3.0, max_tip_length_to_length_ratio=0.25)
        arr2 = Arrow(l2.get_bottom(), l3.get_top(), buff=0.04, color=INK_MUTED, stroke_width=3.0, max_tip_length_to_length_ratio=0.25)

        self.stage.add(sec_h, sec_ul, l1, l2, l3, arr1, arr2)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(l1, shift=RIGHT * 0.25), run_time=1.3)
        self.t_play(self.stylus.glide_to(l1, offset=RIGHT * 4.5, run_time=0.8))
        self.t_wait(6.5)
        self.t_play(GrowArrow(arr1), FadeIn(l2, shift=RIGHT * 0.25), run_time=1.4)
        self.t_play(self.stylus.glide_to(l2, offset=RIGHT * 4.5, run_time=0.8))
        self.t_wait(7.0)
        self.t_play(GrowArrow(arr2), FadeIn(l3, shift=RIGHT * 0.25), run_time=1.4)
        self.t_play(self.stylus.glide_to(l3, offset=RIGHT * 4.5, run_time=0.8))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(118.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(120.0)

    def beat_4_execution_critique(self):
        self.set_beat_banner(4, "Para 9.9: Execution Friction Caveat", "2:00-2:40")

        sec_h = hand_text(
            "Why the 2.5x - 3.5x Capex Multiplier Is Conditional (Para 9.9)",
            size=23,
            color=PEN_CRIMSON,
            weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.7)
        sec_ul = hand_underline(sec_h, color=PEN_CRIMSON)

        left_card = build_box_card(
            "What Theory Assumes",
            [
                "• ₹11.21L cr central capital outlay",
                "• Smooth 2.5x-3.5x GDP spillovers",
                "• Timely private investment crowding-in",
                "  across highways, rail, power & ports",
            ],
            width=5.4, accent=PEN_BLUE, fill="#FFFFFF", title_size=19, body_size=16,
        ).move_to(LEFT * 3.15 + UP * 0.45)

        right_card = build_box_card(
            "Upstream Friction Conceded in Para 9.9",
            [
                "• Weak upstream feasibility assessments",
                "• Incomplete Detailed Project Reports (DPRs)",
                "• Rigid procurement & contracting norms",
                "• Prolonged dispute resolution delays",
            ],
            width=5.8, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=19, body_size=16,
        ).move_to(RIGHT * 3.15 + UP * 0.45)

        vs_arrow = Arrow(left_card.get_right(), right_card.get_left(), buff=0.14, color=PEN_AMBER, stroke_width=4.0)

        remedy = build_box_card(
            "Institutional Fixes Required Across Project Lifecycle (Para 9.9)",
            [
                "• Lifecycle-based costing (not lowest-bid EPC myopia)  |  Standardised PPP & EPC contracts",
                "• Faster dispute resolution + geospatial/digital monitoring + technical skill building",
            ],
            width=11.7, accent=PEN_TEAL, fill="#ECF7FA", title_size=17, body_size=15,
        ).move_to(DOWN * 1.90 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, left_card, right_card, vs_arrow, remedy)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(left_card, shift=RIGHT * 0.2), run_time=1.2)
        self.t_wait(4.5)
        self.t_play(GrowArrow(vs_arrow), FadeIn(right_card, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(right_card, offset=RIGHT * 2.2, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.5)
        self.t_play(FadeIn(remedy, shift=UP * 0.15), run_time=1.3)
        self.t_play(self.stylus.glide_to(remedy, offset=RIGHT * 4.0, run_time=0.9))

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_fiscal_critique(self):
        self.set_beat_banner(5, "Our Analysis: Fiscal Multiplier Limits", "2:40-3:20")

        sec_h = hand_text(
            "Independent Fiscal Critique: Beyond Headline Capex Scale",
            size=23,
            color=PEN_PURPLE,
            weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.9)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        c1 = build_box_card(
            "1. Dated Multiplier Benchmark",
            [
                "• Survey relies on 2013 NIPFP paper",
                "  (Bose & Bhanumurthy) + 2021 note",
                "• Written before central capex tripled",
                "  past ₹11L cr -> diminishing marginal",
                "  returns risk if selection weakens",
            ],
            width=5.75, accent=PEN_PURPLE, fill="#F6F1FC", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.55)

        c2 = build_box_card(
            "2. Fiscal Federalism Asymmetry",
            [
                "• Central Budget carries heavy capex",
                "  lifting while states face tight deficits",
                "• Sustaining 2.5x-3.5x gains requires",
                "  state/ULB capex quality, not just",
                "  central transfers or marquee projects",
            ],
            width=5.75, accent=PEN_AMBER, fill="#FFF8EB", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.55)

        bridge = build_box_card(
            "Key Empirical Test -> Over to Member 2 (Financing & PPPs)",
            [
                "Public capex cannot stay the sole engine forever. Does ₹11.21L cr genuinely crowd-in",
                "long-term private capital — or simply shift risks across banks, NBFCs & InvITs?",
            ],
            width=11.8, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
        ).move_to(DOWN * 1.92 + RIGHT * 0.2)

        ring = hand_circle(c1[1][3], color=PEN_CRIMSON, buff=0.07)

        self.stage.add(sec_h, sec_ul, c1, c2, bridge, ring)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(c1, shift=RIGHT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(c1[1][3], run_time=0.9))
        self.t_play(Create(ring), self.stylus.tap_pulse(), run_time=0.9)
        self.t_wait(7.5)

        self.t_play(FadeIn(c2, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(c2, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.5)

        self.t_play(FadeIn(bridge, shift=UP * 0.15), run_time=1.3)
        self.t_play(self.stylus.glide_to(bridge, offset=RIGHT * 4.2, run_time=0.9))

        self.sync_to(198.5)
        self.clear_stage(run_time=0.6)
        self.sync_to(200.0)
