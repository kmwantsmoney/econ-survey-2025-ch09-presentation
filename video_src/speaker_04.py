"""Member 4 (10:00 - 13:20 | 200.0s): Civil Aviation, Maritime Ports, Inland Waterways & Shipbuilding."""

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
    hand_circle,
    hand_text,
    hand_underline,
    make_kpi_tile,
)


class Speaker04Scene(TimedSpeakerScene):
    SPEAKER_NUM = 4
    SPEAKER_ROLE = "Aviation, Maritime & Waterways"
    SECTION_TITLE = "Aviation, Landlord Ports, IWT & Shipbuilding"

    def construct(self):
        self.setup_notebook()

        # Beat 4.1 (0:00 - 0:40 local -> 10:00 - 10:40 global)
        self.beat_1_aviation()
        # Beat 4.2 (0:40 - 1:20 local -> 10:40 - 11:20 global)
        self.beat_2_ports_landlord()
        # Beat 4.3 (1:20 - 2:00 local -> 11:20 - 12:00 global)
        self.beat_3_waterways_and_kochi()
        # Beat 4.4 (2:00 - 2:40 local -> 12:00 - 12:40 global)
        self.beat_4_shipbuilding_package()
        # Beat 4.5 (2:40 - 3:20 local -> 12:40 - 13:20 global)
        self.beat_5_comparative_lesson()

        self.finish_scene()

    def beat_1_aviation(self):
        self.set_beat_banner(1, "Civil Aviation Growth & Density Gap", "10:00-10:40")

        sec_h = hand_text(
            "Civil Aviation: 3rd Largest Domestic Market vs. Airport Density",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.75)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        t1 = make_kpi_tile("AIRPORTS (2014 -> 2025)", "74 -> 164", "24 Greenfield approvals (13 live)", width=2.85, height=1.35, accent=PEN_BLUE)
        t2 = make_kpi_tile("PASSENGERS (FY25 -> FY31P)", "412M -> 665M", "Capacity raised to ~575M/yr", width=2.95, height=1.35, accent=PEN_GREEN)
        t3 = make_kpi_tile("AIR CARGO (FY15 -> FY25)", "2.53 -> 3.72 MMT", "RCS-UDAN: 657 routes, 93 airports", width=2.95, height=1.35, accent=PEN_TEAL)
        top_row = VGroup(t1, t2, t3).arrange(RIGHT, buff=0.22).move_to(UP * 1.15 + RIGHT * 0.2)

        density_card = build_box_card(
            "Structural Headroom (Airports / Million Pop.)",
            [
                "• India:  0.11 airports per million",
                "• China:  0.39 airports per million (3.5x India)",
                "• USA:   47.35 airports per million (incl. municipal)",
                "• Modified UDAN: +120 new regional destinations",
            ],
            width=5.8, accent=PEN_AMBER, fill="#FFF8EB", title_size=17, body_size=14,
        ).move_to(LEFT * 3.05 + DOWN * 1.35)

        laws_card = build_box_card(
            "Box IX.5: Legal, Leasing & MRO Reforms",
            [
                "• Bharatiya Vayuyan Vidheyak, 2024 (replaces 1934 Act)",
                "• Protection of Interests in Aircraft Objects Act, 2025",
                "  Aligns leasing laws globally -> cuts carrier lease costs",
                "• Domestic MRO + DigiYatra + Drone PLI expansion",
            ],
            width=5.8, accent=PEN_PURPLE, fill="#F6F1FC", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.25 + DOWN * 1.35)

        self.stage.add(sec_h, sec_ul, top_row, density_card, laws_card)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(LaggedStart(*[FadeIn(t, shift=UP * 0.14) for t in top_row], lag_ratio=0.22), run_time=2.2)
        self.t_wait(6.0)
        self.t_play(FadeIn(density_card, shift=RIGHT * 0.2), run_time=1.3)
        self.show_stylus(density_card)
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.0)
        self.t_play(FadeIn(laws_card, shift=LEFT * 0.2), run_time=1.3)
        self.t_play(self.stylus.glide_to(laws_card, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(38.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(40.0)

    def beat_2_ports_landlord(self):
        self.set_beat_banner(2, "Charts IX.13-IX.14: Landlord Ports", "10:40-11:20")

        sec_h = hand_text(
            "Ports & Shipping: Landlord PPP Success & Legal Overhaul",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.75)
        sec_ul = hand_underline(sec_h, color=PEN_TEAL)

        port_grp, p_chrome, p_bars, p_v = build_vertical_bars(
            labels=["Cargo\nFY15", "Cargo\nFY25", "Capacity\nFY15", "Capacity\nFY25"],
            values=[1052, 1602, 1561, 2771],
            colors=[INK_MUTED, PEN_BLUE, INK_MUTED, PEN_GREEN],
            width=5.1, max_height=2.65, max_val=3100, unit_fmt="{:.0f}",
            title="Chart IX.13: Ports Cargo & Capacity (MMT)", val_size=14, lbl_size=13,
        )
        port_grp.move_to(LEFT * 3.30 + DOWN * 0.22)

        turn_tile = make_kpi_tile(
            "CONTAINER TURNAROUND (IX.14)",
            "43.4 -> 30.1 hrs",
            "-31% cut | 2 ports in WB CPPI Top 30 (7 in Top 100)",
            width=5.8, height=1.22, accent=PEN_GREEN,
        ).move_to(RIGHT * 3.25 + UP * 1.48)

        ppp_card = build_box_card(
            "Landlord Model & 2025 Legal Overhaul (Box IX.6)",
            [
                "• PPP projects rose 37 -> 87 (₹16.2k -> ₹61.0k cr, +377%)",
                "• Target: 80% major-port cargo via PPP/captive by 2030",
                "• Vadhvan Port (₹76,220 cr) + 48 PPP projects (₹23k cr)",
                "• 5 Maritime Acts (2025): Merchant, Coastal, Indian Ports,",
                "  Bills of Lading, Carriage of Goods by Sea",
            ],
            width=5.8, accent=PEN_TEAL, fill="#ECF7FA", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.25 + DOWN * 0.80)

        self.stage.add(sec_h, sec_ul, port_grp, turn_tile, ppp_card)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(p_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, DOWN) for b in p_bars], lag_ratio=0.20), LaggedStart(*[FadeIn(vt) for vt in p_v], lag_ratio=0.20), run_time=2.4)
        self.t_wait(5.5)
        self.t_play(FadeIn(turn_tile, shift=LEFT * 0.2), run_time=1.2)
        self.t_play(self.stylus.glide_to(turn_tile, run_time=0.8))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.0)
        self.t_play(FadeIn(ppp_card, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(ppp_card, offset=RIGHT * 2.2, run_time=0.9))

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_waterways_and_kochi(self):
        self.set_beat_banner(3, "Boxes IX.7-IX.8: IWT & Kochi Water Metro", "11:20-12:00")

        sec_h = hand_text(
            "Inland Waterways, North-East Links & Kochi Water Metro",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.85)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        iwt_card = build_box_card(
            "Inland Water Transport Surge (Box IX.7)",
            [
                "• 32 National Waterways operational (5,155 km)",
                "• Cargo surged 8x: 18 MMT -> 146 MMT (2024-25)",
                "• NW-1 JMVP (+220%) | Arth Ganga: 1.22L daily users",
                "• North-East: NW-2/16, IBP route & Tripura-Meghna link",
                "• Digital: QPOM (5-min pass), Jalvahak, Naudarshika",
            ],
            width=5.75, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=14,
        ).move_to(LEFT * 3.10 + UP * 0.15)

        kwm_card = build_box_card(
            "Box IX.8 Case Study: Kochi Water Metro",
            [
                "• ₹819 cr | 78 km | 15 routes | 10 islands | 5M+ riders",
                "• Electric-hybrid LTO battery ferries (100 pax each)",
                "• Unified smart-card ticketing with Kochi Metro Rail",
                "• ~1/10th the cost of an elevated rail metro!",
                "• Replicating across 21 Indian cities (Varanasi, Goa, etc.)",
            ],
            width=5.85, accent=PEN_GREEN, fill="#EDF7F1", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.20 + UP * 0.15)

        cost_ring = hand_circle(kwm_card[1][4], color=PEN_AMBER, buff=0.08)

        self.stage.add(sec_h, sec_ul, iwt_card, kwm_card, cost_ring)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(iwt_card, shift=RIGHT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(iwt_card, offset=RIGHT * 2.1, run_time=0.8))
        self.t_wait(6.5)
        self.t_play(FadeIn(kwm_card, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(kwm_card[1][4], run_time=0.9))
        self.t_play(Create(cost_ring), self.stylus.tap_pulse(), run_time=0.9)

        self.sync_to(118.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(120.0)

    def beat_4_shipbuilding_package(self):
        self.set_beat_banner(4, "Box IX.9: ₹69,725 Cr Shipbuilding Revival", "12:00-12:40")

        sec_h = hand_text(
            "Four-Pillar Shipbuilding Package (Sept 2025: Rs.69,725 Cr / $8.3B)",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.65)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        p1 = make_kpi_tile("1. SBFAS (TO 2036)", "₹24,736 Cr", "Direct incentives + ₹4,001 cr green shipbreaking", width=5.65, height=1.38, accent=PEN_BLUE)
        p2 = make_kpi_tile("2. MARITIME DEV FUND", "₹25,000 Cr", "₹20k cr Equity (49% GoI) + ₹5k cr Interest subvention", width=5.65, height=1.38, accent=PEN_GREEN)
        p3 = make_kpi_tile("3. SHIPBUILDING DEV (SbDS)", "₹19,989 Cr", "4.5M GT/yr target + Mega clusters + Ship Tech Centre", width=5.65, height=1.38, accent=PEN_TEAL)
        p4 = make_kpi_tile("4. INFRA CLASSIFICATION", "HML Inclusion", "Large ships added to HML -> unlocks long-term finance", width=5.65, height=1.38, accent=PEN_PURPLE)
        grid = VGroup(VGroup(p1, p2).arrange(RIGHT, buff=0.35), VGroup(p3, p4).arrange(RIGHT, buff=0.35)).arrange(DOWN, buff=0.28).move_to(UP * 0.45 + RIGHT * 0.2)

        outlook = build_box_card(
            "Maritime Amrit Kaal Modal Targets (Para 9.35)",
            [
                "• IWT modal share target: 2% -> 5%  |  Cargo: 200+ MMT (2030) -> 500 MMT (2047)",
            ],
            width=11.7, accent=PEN_AMBER, fill="#FFF8EB", title_size=17, body_size=15,
        ).move_to(DOWN * 2.00 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, grid, outlook)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(LaggedStart(*[FadeIn(p, shift=UP * 0.14) for p in [p1, p2, p3, p4]], lag_ratio=0.25), run_time=2.8)
        self.t_play(self.stylus.glide_to(p4, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(8.0)
        self.t_play(FadeIn(outlook, shift=UP * 0.15), run_time=1.3)
        self.t_play(self.stylus.glide_to(outlook, offset=RIGHT * 4.2, run_time=0.9))

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_comparative_lesson(self):
        self.set_beat_banner(5, "Our Analysis: Regulatory Exit Lesson", "12:40-13:20")

        sec_h = hand_text(
            "Comparative Lesson: Why Ports Succeeded Where Railways Lagged",
            size=22, color=PEN_PURPLE, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.65)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        c1 = build_box_card(
            "Maritime Ports: Regulatory Maturity",
            [
                "• Landlord model: State kept land &",
                "  core assets, ceded terminal ops to PPPs",
                "• Box IX.2 highlight: TAMP tariff",
                "  controls were WITHDRAWN once",
                "  competition matured -> +377% PPP surge",
            ],
            width=5.75, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.55)

        c2 = build_box_card(
            "Limits in Aviation & Water Metros",
            [
                "• Aviation remains cyclical & vulnerable",
                "  to global lease/fuel shocks despite Acts",
                "• Box IX.8 warns Kochi Water Metro's",
                "  21-city replication strictly hinges on",
                "  year-round hydrological depth",
            ],
            width=5.75, accent=PEN_AMBER, fill="#FFF8EB", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.55)

        handoff = build_box_card(
            "Bridge to Member 5 (Power, DISCOMs & Clean Energy)",
            [
                "Moving from physical transport to the Power sector — where grid bottlenecks & legacy debt loom large.",
            ],
            width=11.8, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
        ).move_to(DOWN * 2.02 + RIGHT * 0.2)

        tamp_ring = hand_circle(c1[1][4], color=PEN_GREEN, buff=0.07)

        self.stage.add(sec_h, sec_ul, c1, c2, handoff, tamp_ring)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(c1, shift=RIGHT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(c1[1][4], run_time=0.9))
        self.t_play(Create(tamp_ring), self.stylus.tap_pulse(), run_time=0.9)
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
