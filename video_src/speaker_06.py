"""Member 6 (16:40 - 20:00 | 200.0s): Digital, Social & Space Infra + Holistic Verdict & Audit."""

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
    build_vertical_bars,
    clean_text,
    hand_circle,
    hand_text,
    hand_underline,
    make_kpi_tile,
    serif_text,
)


class Speaker06Scene(TimedSpeakerScene):
    SPEAKER_NUM = 6
    SPEAKER_ROLE = "Digital, Social & Final Verdict"
    SECTION_TITLE = "Digital, Water, Space & Critical Synthesis"

    def construct(self):
        self.setup_notebook()

        # Beat 6.1 (0:00 - 0:40 local -> 16:40 - 17:20 global)
        self.beat_1_telecom_and_datacenters()
        # Beat 6.2 (0:40 - 1:20 local -> 17:20 - 18:00 global)
        self.beat_2_water_tourism_space()
        # Beat 6.3 (1:20 - 2:00 local -> 18:00 - 18:40 global)
        self.beat_3_analytical_scorecard()
        # Beat 6.4 (2:00 - 2:40 local -> 18:40 - 19:20 global)
        self.beat_4_unmeasured_outcomes_audit()
        # Beat 6.5 (2:40 - 3:20 local -> 19:20 - 20:00 global)
        self.beat_5_closing_verdict()

        self.finish_scene()

    def beat_1_telecom_and_datacenters(self):
        self.set_beat_banner(1, "Charts IX.19-IX.22: Telecom & Data Centres", "16:40-17:20")

        sec_h = hand_text(
            "Digital Infrastructure: Data Affordability Shock & Last-Mile Nuances",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.65)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        k1 = make_kpi_tile("DATA COST / GB (IX.21)", "₹269 -> ₹8.27", "-97% drop (2014 vs Sep 2025)", width=2.85, height=1.35, accent=PEN_GREEN)
        k2 = make_kpi_tile("MONTHLY USAGE (IX.21)", "0.06 -> 25.24 GB", "409x jump per wireless subscriber", width=2.95, height=1.35, accent=PEN_BLUE)
        k3 = make_kpi_tile("BROADBAND (IX.20)", "6.1 -> 99.6 Cr", "Telecom 1.23B | 5G in 99.9% districts", width=2.95, height=1.35, accent=PEN_TEAL)
        k4 = make_kpi_tile("ROW, PLI & CYBER (BOX 12)", "451 -> 40 Days", "PLI ₹1L cr sales | Sanchar Saathi ₹660 cr", width=2.95, height=1.35, accent=PEN_PURPLE)
        top_row = VGroup(k1, k2, k3, k4).arrange(RIGHT, buff=0.20).move_to(UP * 1.15 + RIGHT * 0.2)

        bn_grp, bn_chrome, bn_bars, bn_v = build_vertical_bars(
            labels=["GP Dec23", "GP Dec24", "GP Dec25", "OFC Dec23", "OFC Dec24", "OFC Dec25"],
            values=[2.09, 2.14, 2.15, 6.77, 6.93, 6.95],
            colors=[INK_MUTED, PEN_BLUE, PEN_TEAL, INK_MUTED, PEN_BLUE, PEN_TEAL],
            width=5.8, max_height=2.0, max_val=8.0, unit_fmt="{:.2f}",
            title="Chart IX.22: BharatNet GPs (L) & OFC (L km) Plateau", val_size=12, lbl_size=11,
        )
        bn_grp.move_to(LEFT * 3.05 + DOWN * 1.38)

        dc_card = build_box_card(
            "AI & Cloud Data Centre Boom (Paras 9.47-9.48)",
            [
                "• Installed DC capacity: 1,280 MW (130 private + 49 govt)",
                "• Projected surge: ~4 GW by 2030 (3x+ expansion!)",
                "• MeghRaj GI Cloud: 26 Cloud Service Providers empanelled",
                "• Analytical Link: 4 GW DC load collides with grid bottleneck",
            ],
            width=5.85, accent=PEN_AMBER, fill="#FFF8EB", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.25 + DOWN * 1.38)

        self.stage.add(sec_h, sec_ul, top_row, bn_grp, dc_card)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(LaggedStart(*[FadeIn(k, shift=UP * 0.14) for k in top_row], lag_ratio=0.18), run_time=2.3)
        self.t_wait(6.0)
        self.t_play(FadeIn(bn_chrome), LaggedStart(*[GrowFromEdge(b, DOWN) for b in bn_bars], lag_ratio=0.12), LaggedStart(*[FadeIn(vt) for vt in bn_v], lag_ratio=0.12), run_time=2.2)
        self.show_stylus(bn_bars[2])
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(5.0)
        self.t_play(FadeIn(dc_card, shift=LEFT * 0.2), run_time=1.3)
        self.t_play(self.stylus.glide_to(dc_card, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(38.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(40.0)

    def beat_2_water_tourism_space(self):
        self.set_beat_banner(2, "Water, Tourism & Space Frontier", "17:20-18:00")

        sec_h = hand_text(
            "Social & Emerging Infrastructure: Water, Heritage & Space",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.95)
        sec_ul = hand_underline(sec_h, color=PEN_TEAL)

        water_card = build_box_card(
            "Water & Resilience (IX.23 & Box 13)",
            [
                "• JJM: 3.23 -> 15.76 cr rural homes (>81%)",
                "  Extended to 2028 (₹67,000 cr outlay)",
                "• Namami Gange: HAM-PPP STPs,",
                "  Dolphins ~3,500 -> 6,327",
                "• M-CADWM SCADA/IoT irrigation",
                "• C-Flood 2-day alerts | RCA 145 cities",
            ],
            width=4.05, accent=PEN_TEAL, fill="#ECF7FA", title_size=16, body_size=13,
        ).move_to(LEFT * 4.15 + DOWN * 0.15)

        tour_card = build_box_card(
            "Tourism Infra (Paras 9.54-55)",
            [
                "• Swadesh Darshan 2.0:",
                "  53 projects (₹2,209 cr)",
                "• CBDD: 38 projects (₹698 cr)",
                "• PRASHAD Pilgrimage:",
                "  54 projects (₹1,727 cr)",
                "  across 28 States/UTs",
            ],
            width=3.65, accent=PEN_AMBER, fill="#FFF8EB", title_size=16, body_size=13,
        ).move_to(RIGHT * 0.05 + DOWN * 0.15)

        space_card = build_box_card(
            "Space & Urban GIS (Box 14)",
            [
                "• 56 active space assets",
                "• SpaDeX docking, 100th GSLV,",
                "  NISAR, BlueBird Block-2",
                "• 300+ startups | IN-SPACe VC",
                "• Bhuvan/UWIS GIS: 300+ cities",
                "• Vision 2047: Station 2035,",
                "  Manned Lunar 2040",
            ],
            width=3.95, accent=PEN_PURPLE, fill="#F6F1FC", title_size=16, body_size=13,
        ).move_to(RIGHT * 4.20 + DOWN * 0.15)

        self.stage.add(sec_h, sec_ul, water_card, tour_card, space_card)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(water_card, shift=UP * 0.15), run_time=1.2)
        self.t_play(self.stylus.glide_to(water_card, offset=RIGHT * 1.4, run_time=0.8))
        self.t_wait(5.5)
        self.t_play(FadeIn(tour_card, shift=UP * 0.15), run_time=1.1)
        self.t_wait(5.0)
        self.t_play(FadeIn(space_card, shift=UP * 0.15), run_time=1.2)
        self.t_play(self.stylus.glide_to(space_card, offset=RIGHT * 1.4, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_analytical_scorecard(self):
        self.set_beat_banner(3, "Analytical Scorecard: Strengths vs. Risks", "18:00-18:40")

        sec_h = hand_text(
            "Holistic Critical Evaluation of Chapter 09",
            size=24, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 1.4)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        strengths = build_box_card(
            "3 Structural Strengths",
            [
                "1. System Integration:",
                "   PM GatiShakti + NLP + ULIP link modalities",
                "   beyond isolated asset silos.",
                "2. Regulatory Maturation:",
                "   RBI DCCO rules, SM REITs, 5 Maritime Acts,",
                "   and TAMP tariff exit as markets deepen.",
                "3. Widened Infrastructure Lens:",
                "   Clean power, IES DPI, water security & space.",
            ],
            width=5.80, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=14,
        ).move_to(LEFT * 3.10 + DOWN * 0.12)

        gaps = build_box_card(
            "3 Persistent Structural Risks",
            [
                "1. Output-Heavy Reporting:",
                "   Focuses on km/taps/GW over lifecycle",
                "   efficiency & distributional outcomes.",
                "2. Greenfield Risk Aversion:",
                "   Centre carries ₹11.21L cr capex while private",
                "   funds favour de-risked brownfield assets.",
                "3. Grid & Sub-National Lag:",
                "   Transmission (-29%) trails 50% RE; states lag.",
            ],
            width=5.95, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=14,
        ).move_to(RIGHT * 3.25 + DOWN * 0.12)

        self.stage.add(sec_h, sec_ul, strengths, gaps)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(strengths, shift=RIGHT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(strengths, offset=RIGHT * 2.1, run_time=0.9))
        self.t_wait(8.0)
        self.t_play(FadeIn(gaps, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(gaps, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(118.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(120.0)

    def beat_4_unmeasured_outcomes_audit(self):
        self.set_beat_banner(4, "Our Analysis: What Ch. 9 Leaves Unmeasured", "18:40-19:20")

        sec_h = hand_text(
            "Independent Audit: 4 Measurement Gaps Across Chapter 09",
            size=22, color=PEN_CRIMSON, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.7)
        sec_ul = hand_underline(sec_h, color=PEN_CRIMSON)

        g1 = make_kpi_tile("1. QUALITY VS. COUNTS", "Taps != Water", "JJM tracks FHTC counts; sparse water quality / O&M data", width=5.65, height=1.38, accent=PEN_TEAL)
        g2 = make_kpi_tile("2. EXECUTION TRANSPARENCY", "Missing Overruns", "No consolidated table of project cost/time overrun rates", width=5.65, height=1.38, accent=PEN_CRIMSON)
        g3 = make_kpi_tile("3. LIFECYCLE DURABILITY", "O&M-to-Capex?", "Minimal data on asset utilisation & maintenance budgets", width=5.65, height=1.38, accent=PEN_AMBER)
        g4 = make_kpi_tile("4. EQUITY & EMPLOYMENT", "Regional Divergence", "No audit of interstate equity or job elasticity per crore", width=5.65, height=1.38, accent=PEN_PURPLE)

        grid = VGroup(VGroup(g1, g2).arrange(RIGHT, buff=0.35), VGroup(g3, g4).arrange(RIGHT, buff=0.35)).arrange(DOWN, buff=0.28).move_to(UP * 0.35 + RIGHT * 0.2)

        note = build_box_card(
            "Analytical Implication",
            [
                "Counting concrete, kilometres & gigawatts measures fiscal effort — not developmental return.",
            ],
            width=11.7, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
        ).move_to(DOWN * 2.05 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, grid, note)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(LaggedStart(*[FadeIn(g, shift=UP * 0.14) for g in [g1, g2, g3, g4]], lag_ratio=0.28), run_time=3.0)
        self.t_play(self.stylus.glide_to(g2, offset=RIGHT * 2.0, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.5)
        self.t_play(self.stylus.glide_to(g4, offset=RIGHT * 2.0, run_time=0.9))
        self.t_play(FadeIn(note, shift=UP * 0.14), run_time=1.3)

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_closing_verdict(self):
        self.set_beat_banner(5, "Final Verdict & Discussion", "19:20-20:00")

        verdict_title = hand_text(
            "Final Analytical Verdict: Viksit Bharat @2047",
            size=26, color=PEN_BLUE, weight=BOLD,
        ).move_to(UP * 2.15 + RIGHT * 0.2)
        verdict_ul = hand_underline(verdict_title, color=PEN_AMBER)

        quote_card = build_box_card(
            "The Next Infrastructure Frontier",
            [
                "India has largely solved how to mobilise central capex and expand baseline connectivity.",
                "Sustaining competitiveness now depends LESS on pouring concrete — and MORE on:",
                "   1) Absorbing & pricing early-stage greenfield risk fairly",
                "   2) Closing state & urban local body (ULB) institutional capacity gaps",
                "   3) Synchronising grids & storage (BESS/PSP) with 50% RE & 4 GW data centres",
                "   4) Shifting metrics from physical outputs to durable lifecycle outcomes.",
            ],
            width=11.6, accent=PEN_BLUE, fill="#FFFFFF", title_size=19, body_size=16,
        ).move_to(UP * 0.20 + RIGHT * 0.2)

        qa_txt = serif_text(
            "Thank You  •  Questions & Analytical Discussion",
            size=23, color=INK_NAVY, weight=BOLD,
        ).move_to(DOWN * 2.25 + RIGHT * 0.2)

        self.stage.add(verdict_title, verdict_ul, quote_card, qa_txt)

        self.t_play(Write(verdict_title), Create(verdict_ul), run_time=1.5)
        self.t_play(FadeIn(quote_card, shift=UP * 0.15), run_time=1.6)
        self.t_play(self.stylus.glide_to(quote_card, offset=RIGHT * 4.5 + DOWN * 0.4, run_time=1.0))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(10.0)
        self.t_play(FadeIn(qa_txt, shift=UP * 0.12), run_time=1.4)
        self.t_play(self.stylus.glide_to(qa_txt, offset=RIGHT * 4.2, run_time=1.0))

        self.sync_to(200.0)
