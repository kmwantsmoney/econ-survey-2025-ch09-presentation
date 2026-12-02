"""Member 3 (6:40 - 10:00 | 200.0s): Core Surface Transport — Roads, Railways & Modal Economics."""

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
)


class Speaker03Scene(TimedSpeakerScene):
    SPEAKER_NUM = 3
    SPEAKER_ROLE = "Surface Transport & Rail"
    SECTION_TITLE = "Roads, Railways & Multimodal Asymmetry"

    def construct(self):
        self.setup_notebook()

        # Beat 3.1 (0:00 - 0:42 local -> 6:40 - 7:22 global)
        self.beat_1_roads_scale()
        # Beat 3.2 (0:42 - 1:20 local -> 7:22 - 8:00 global)
        self.beat_2_rural_and_lag()
        # Beat 3.3 (1:20 - 2:02 local -> 8:00 - 8:42 global)
        self.beat_3_railways_surge()
        # Beat 3.4 (2:02 - 2:40 local -> 8:42 - 9:20 global)
        self.beat_4_modal_ppp_asymmetry()
        # Beat 3.5 (2:40 - 3:20 local -> 9:20 - 10:00 global)
        self.beat_5_cross_subsidy_critique()

        self.finish_scene()

    def beat_1_roads_scale(self):
        self.set_beat_banner(1, "Charts IX.5-IX.8: Roads & Highways Scale", "6:40-7:22")

        sec_h = hand_text(
            "Roadways & Highways: Decade Capacity Acceleration (Charts IX.5 - IX.8)",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.7)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        t1 = make_kpi_tile("NATIONAL HIGHWAYS (CHART IX.5)", "1,46,572 km", "+60% from 91,287 km (FY14)", width=2.95, height=1.50, accent=PEN_BLUE)
        t2 = make_kpi_tile("HIGH-SPEED CORRIDORS (IX.6)", "5,364 km", "~10x vs 550 km (26k km FY33 target)", width=2.95, height=1.50, accent=PEN_GREEN)
        t3 = make_kpi_tile("AVG CONSTRUCTION (IX.7)", "9,704 km/yr", "2.3x pace vs 4,174 km/yr (2004-14)", width=2.95, height=1.50, accent=PEN_TEAL)
        t4 = make_kpi_tile("ROADS CAPEX FY26 BE (IX.8)", "₹3.06 L Cr", "5.8x jump from ₹0.53L cr (FY15)", width=2.95, height=1.50, accent=PEN_AMBER)
        tiles = VGroup(t1, t2, t3, t4).arrange(RIGHT, buff=0.22).move_to(UP * 0.95 + RIGHT * 0.2)

        box3 = build_box_card(
            "Box IX.3: Monetisation Pipeline, Urban Bypasses & Tech",
            [
                "• Asset Monetisation: ₹1.52L cr via ToT & private InvITs  |  First Public InvIT planned (2026)",
                "• Dedicated PPP Pipeline: 13,400 km over 3 years (est. ₹8.3 lakh crore)",
                "• Urban Decongestion (>1L pop. cities): access-controlled ring roads via land pooling & value capture",
                "• Quality & Tech: Fixed-cost bidding, mandatory drone surveys, AIMC & AI pothole detection",
            ],
            width=12.0, accent=PEN_BLUE, fill="#FFFFFF", title_size=17, body_size=15,
        ).move_to(DOWN * 1.45 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, tiles, box3)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(LaggedStart(*[FadeIn(t, shift=UP * 0.15) for t in tiles], lag_ratio=0.22), run_time=2.5)
        self.show_stylus(t2)
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.5)
        self.t_play(FadeIn(box3, shift=UP * 0.15), run_time=1.4)
        self.t_play(self.stylus.glide_to(box3, offset=RIGHT * 4.5, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(40.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(42.0)

    def beat_2_rural_and_lag(self):
        self.set_beat_banner(2, "Rural Inclusion & FY26 Execution Check", "7:22-8:00")

        sec_h = hand_text(
            "Last-Mile Rural Integration vs. FY26 Highway Execution Pace",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.85)
        sec_ul = hand_underline(sec_h, color=PEN_GREEN)

        rural_card = build_box_card(
            "Rural Connectivity Milestones (Paras 9.21 - 9.22)",
            [
                "• PMGSY: >99.7% eligible habitations connected (Dec 2025)",
                "• PM-JANMAN: 8,000 km target for PVTGs (7,324 km sanctioned)",
                "• PMGSY-IV (FY25-29): 25,000 habitations | 62,500 km | ₹70,125 cr",
                "  Uses international standards, GIS surveys & PM GatiShakti",
            ],
            width=6.1, accent=PEN_GREEN, fill="#EDF7F1", title_size=17, body_size=15,
        ).move_to(LEFT * 3.05 + UP * 0.15)

        gauge_title = clean_text("Para 9.20 Check: FY26 NH Construction (km)", size=17, color=PEN_CRIMSON, weight=BOLD).move_to(RIGHT * 3.45 + UP * 1.45)
        bar_bg = RoundedRectangle(corner_radius=0.08, width=5.0, height=0.65, fill_color="#EAE4D7", fill_opacity=1.0, stroke_color=INK_MUTED, stroke_width=1.4).next_to(gauge_title, DOWN, buff=0.30)
        bar_done = RoundedRectangle(corner_radius=0.08, width=5.0 * 0.4938, height=0.65, fill_color=PEN_AMBER, fill_opacity=0.90, stroke_width=0).align_to(bar_bg, LEFT).set_y(bar_bg.get_y())
        lbl_done = clean_text("4,938 km done by Dec 31 (49.4%)", size=15, color=INK_NAVY, weight=BOLD).next_to(bar_bg, DOWN, buff=0.18)
        lbl_tgt = clean_text("FY26 Full Target: 10,000 km", size=14, color=INK_MUTED).next_to(lbl_done, DOWN, buff=0.10)

        lag_note = build_box_card(
            "Analytical Takeaway",
            [
                "<50% target reached in 9 months -> Q4",
                "execution bunching & focus shifting from",
                "pure lane-km to port-node logistics quality.",
            ],
            width=5.4, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=16, body_size=14,
        ).move_to(RIGHT * 3.45 + DOWN * 1.45)

        self.stage.add(sec_h, sec_ul, rural_card, gauge_title, bar_bg, bar_done, lbl_done, lbl_tgt, lag_note)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(rural_card, shift=RIGHT * 0.2), run_time=1.4)
        self.t_wait(7.5)
        self.t_play(FadeIn(gauge_title), FadeIn(bar_bg), GrowFromEdge(bar_done, LEFT), FadeIn(lbl_done), FadeIn(lbl_tgt), run_time=1.8)
        self.t_play(self.stylus.glide_to(bar_done, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_play(FadeIn(lag_note, shift=UP * 0.15), run_time=1.2)

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_railways_surge(self):
        self.set_beat_banner(3, "Charts IX.9-IX.10: Railways Modernisation", "8:00-8:42")

        sec_h = hand_text(
            "Indian Railways: Record Capex, Electrification & Freight Corridors",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.7)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        c9_grp, c9_chrome, c9_bars, c9_v = build_vertical_bars(
            labels=["2004-14", "2014-24"], values=[1499, 3118], colors=[INK_MUTED, PEN_BLUE],
            width=2.6, max_height=2.15, max_val=3600, unit_fmt="{:.0f} km/yr", title="IX.9: Avg Commissioning", val_size=13, lbl_size=13,
        )
        c9_grp.move_to(LEFT * 4.55 + UP * 0.35)

        c10_grp, c10_chrome, c10_bars, c10_v = build_vertical_bars(
            labels=["2014-19 Avg", "FY26 (BE)"], values=[0.99, 2.65], colors=[INK_MUTED, PEN_GREEN],
            width=2.6, max_height=2.15, max_val=3.1, unit_fmt="₹{:.2f}L cr", title="IX.10: Rail Capex", val_size=13, lbl_size=13,
        )
        c10_grp.move_to(LEFT * 1.45 + UP * 0.35)

        elec_pill = make_kpi_tile("NETWORK & ELECTRIFICATION", "99.1% Electrified", "69,439 Rkm network (Oct 2025) | +3,500 km FY26 target", width=5.65, height=1.18, accent=PEN_TEAL).move_to(LEFT * 3.0 + DOWN * 2.05)

        box4 = build_box_card(
            "Box IX.4: Corridors, High-Speed & Safety",
            [
                "• DFCs: 96.4% commissioned (2,741 / 2,843 km)",
                "  Eastern DFC 100% done; Western 1,404 / 1,506 km",
                "• 3 Economic Rail Corridors: 434 projects (₹11.17L cr)",
                "• Mumbai-Ahmedabad HSR: >55% physical progress",
                "• 1,337 Amrit Bharat stations  |  78%+ tracks >=110 kmph",
                "• Safety: Kavach ATP & electronic interlocking rollout",
            ],
            width=5.85, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.35 + DOWN * 0.15)

        self.stage.add(sec_h, sec_ul, c9_grp, c10_grp, elec_pill, box4)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(c9_chrome), FadeIn(c10_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, DOWN) for b in (c9_bars + c10_bars)], lag_ratio=0.18), LaggedStart(*[FadeIn(vt) for vt in (c9_v + c10_v)], lag_ratio=0.18), run_time=2.2)
        self.t_play(FadeIn(elec_pill, shift=UP * 0.12), run_time=1.1)
        self.t_wait(6.0)
        self.t_play(FadeIn(box4, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(box4, offset=RIGHT * 2.1 + UP * 0.8, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(120.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(122.0)

    def beat_4_modal_ppp_asymmetry(self):
        self.set_beat_banner(4, "Modal PPP Asymmetry: Roads vs. Rail", "8:42-9:20")

        sec_h = hand_text(
            "Roads vs. Railways: Who Actually Crowds In Private Capital?",
            size=23, color=PEN_CRIMSON, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.75)
        sec_ul = hand_underline(sec_h, color=PEN_CRIMSON)

        roads_card = build_box_card(
            "Roads: Active Monetisation & PPP Scale",
            [
                "• ₹1.52 Lakh Crore already monetised (ToT / InvITs)",
                "• First Public InvIT launching in 2026",
                "• ₹8.30 Lakh Crore 3-yr PPP pipeline (13,400 km)",
                "• Mature HAM / TOT / BOT toll frameworks",
            ],
            width=5.7, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.35)

        rail_card = build_box_card(
            "Railways: Overwhelmingly Budget-Funded",
            [
                "• FY26 BE Public Capex: ₹2.65 Lakh Crore (1 yr)",
                "• Completed Rail PPPs: 18 projects = ₹16,636 cr",
                "• Ongoing Rail PPPs: 7 projects = ₹16,334 cr",
                "• Only 15 stations on PPP (out of 1,337 Amrit Bharat)",
            ],
            width=5.7, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.25 + UP * 0.35)

        rail_ring = hand_circle(rail_card, color=PEN_AMBER, buff=0.10)

        ratio_note = build_box_card(
            "Scale Contrast",
            [
                "Total Rail PPPs (₹33k cr completed+ongoing) equal barely 12% of a SINGLE year's ₹2.65L cr rail budget.",
            ],
            width=11.75, accent=PEN_AMBER, fill="#FFF8EB", title_size=17, body_size=15,
        ).move_to(DOWN * 1.90 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, roads_card, rail_card, rail_ring, ratio_note)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(roads_card, shift=RIGHT * 0.2), FadeIn(rail_card, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(rail_card, offset=RIGHT * 2.0, run_time=0.9))
        self.t_play(Create(rail_ring), self.stylus.tap_pulse(), run_time=1.0)
        self.t_wait(7.5)
        self.t_play(FadeIn(ratio_note, shift=UP * 0.14), run_time=1.3)

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_cross_subsidy_critique(self):
        self.set_beat_banner(5, "Our Analysis: Rail Pricing & Jobs", "9:20-10:00")

        sec_h = hand_text(
            "Independent Critique: Cross-Subsidies, Opportunity Cost & Jobs",
            size=22, color=PEN_PURPLE, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.65)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        c1 = build_box_card(
            "1. Why Rail PPPs Stall (Pricing Distortion)",
            [
                "• Freight revenues cross-subsidise",
                "  administered passenger fares",
                "• Politically sticky pricing + integrated",
                "  state track control deter private",
                "  concessionaires despite DFC gains",
            ],
            width=5.75, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.55)

        c2 = build_box_card(
            "2. Capital Intensity & Opportunity Cost",
            [
                "• Automated AIMC highways & marquee",
                "  bullet rail (MAHSR) are capital-heavy",
                "• Lower direct employment elasticity",
                "  per crore vs. rural/urban transit",
                "• Return depends on port/waterway links",
            ],
            width=5.75, accent=PEN_PURPLE, fill="#F6F1FC", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.55)

        handoff = build_box_card(
            "Bridge to Member 4 (Aviation, Maritime Ports & Waterways)",
            [
                "Can India's skies, landlord ports, and inland rivers succeed where Railways struggles on PPPs?",
            ],
            width=11.8, accent=PEN_TEAL, fill="#ECF7FA", title_size=17, body_size=15,
        ).move_to(DOWN * 2.02 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, c1, c2, handoff)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(c1, shift=RIGHT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(c1, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.5)
        self.t_play(FadeIn(c2, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(c2, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.5)
        self.t_play(FadeIn(handoff, shift=UP * 0.14), run_time=1.2)
        self.t_play(self.stylus.glide_to(handoff, offset=RIGHT * 4.2, run_time=0.9))

        self.sync_to(198.5)
        self.clear_stage(run_time=0.6)
        self.sync_to(200.0)
