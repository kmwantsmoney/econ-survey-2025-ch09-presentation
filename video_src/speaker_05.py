"""Member 5 (13:20 - 16:40 | 200.0s): Power Access, DISCOM Debt vs. PAT, Renewables & Grid Gap."""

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
    note_card,
)


class Speaker05Scene(TimedSpeakerScene):
    SPEAKER_NUM = 5
    SPEAKER_ROLE = "Power, DISCOMs & Clean Grid"
    SECTION_TITLE = "Power Turnaround, Grid Gap & India Energy Stack"

    def construct(self):
        self.setup_notebook()

        # Beat 5.1 (0:00 - 0:40 local -> 13:20 - 14:00 global)
        self.beat_1_power_and_rural()
        # Beat 5.2 (0:40 - 1:20 local -> 14:00 - 14:40 global)
        self.beat_2_discom_paradox()
        # Beat 5.3 (1:20 - 2:00 local -> 14:40 - 15:20 global)
        self.beat_3_re_vs_transmission()
        # Beat 5.4 (2:00 - 2:40 local -> 15:20 - 16:00 global)
        self.beat_4_india_energy_stack()
        # Beat 5.5 (2:40 - 3:20 local -> 16:00 - 16:40 global)
        self.beat_5_federalism_critique()

        self.finish_scene()

    def beat_1_power_and_rural(self):
        self.set_beat_banner(1, "Chart IX.16: Power Capacity & Reliability", "13:20-14:00")

        sec_h = hand_text(
            "Power Generation Surge & Rural-Urban Supply Convergence",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 1.0)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        supply_grp, s_chrome, bars, v_txts = build_vertical_bars(
            labels=["Rural\nFY14", "Rural\nFY25", "Urban\nFY14", "Urban\nFY25"],
            values=[12.5, 22.6, 22.1, 23.4],
            colors=[INK_MUTED, PEN_GREEN, INK_MUTED, PEN_BLUE],
            width=5.2, max_height=2.85, max_val=26.5, unit_fmt="{:.1f} hrs",
            title="Chart IX.16: Daily Average Power Supply (Hours)", val_size=14, lbl_size=13,
        )
        supply_grp.move_to(LEFT * 3.25 + DOWN * 0.22)
        rural_ring = hand_circle(VGroup(bars[0], bars[1], v_txts[1]), color=PEN_GREEN, buff=0.14)

        k1 = make_kpi_tile("INSTALLED CAPACITY (NOV 2025)", "509.74 GW", "+11.6% YoY | Energy deficit: 4.2% (FY14) -> Nil", width=5.65, height=1.32, accent=PEN_BLUE).move_to(RIGHT * 3.30 + UP * 1.38)
        schemes = build_box_card(
            "Distribution Capital Push (Para 9.38)",
            [
                "• DDUGJY / IPDS / SAUBHAGYA: ₹1.85 Lakh Crore invested",
                "  18,374 villages electrified; 2.86 cr households connected",
                "• RDSS (2021): ₹3.03 Lakh Crore outlay (₹2.8L cr approved)",
                "  Focus on distribution strengthening & smart meters",
            ],
            width=5.65, accent=PEN_TEAL, fill="#ECF7FA", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.30 + DOWN * 0.85)

        self.stage.add(sec_h, sec_ul, supply_grp, rural_ring, k1, schemes)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(s_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, DOWN) for b in bars], lag_ratio=0.20), LaggedStart(*[FadeIn(vt) for vt in v_txts], lag_ratio=0.20), run_time=2.3)
        self.show_stylus(bars[1])
        self.t_play(Create(rural_ring), self.stylus.tap_pulse(), run_time=1.0)
        self.t_wait(5.5)
        self.t_play(FadeIn(k1, shift=LEFT * 0.2), FadeIn(schemes, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(k1, offset=RIGHT * 2.0, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(38.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(40.0)

    def beat_2_discom_paradox(self):
        self.set_beat_banner(2, "Box IX.10: DISCOM Flow PAT vs. Debt Stock", "14:00-14:40")

        sec_h = hand_text(
            "DISCOM Turnaround vs. Legacy Debt Burden (Box IX.10)",
            size=22, color=PEN_CRIMSON, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.85)
        sec_ul = hand_underline(sec_h, color=PEN_CRIMSON)

        flow_card = build_box_card(
            "Flow Improvements (FY14 -> FY25)",
            [
                "• Historic Profit After Tax: -₹67,962 cr -> +₹2,701 cr",
                "• AT&C Losses cut: 22.62% -> 15.04%",
                "• ACS-ARR Revenue Gap: ₹0.78 -> ₹0.06 / kWh",
                "• LPS Rules: Generator dues slashed ₹1.4L cr -> ₹4,927 cr",
            ],
            width=5.75, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.55)

        stock_card = build_box_card(
            "CRIMSON CATCH: Legacy Stock Burden",
            [
                "• Accumulated Losses STILL rose (FY21 -> FY25):",
                "  ₹5.50 Lakh Crore  ->  ₹6.47 Lakh Crore",
                "• Outstanding DISCOM Debt: ₹7.26 Lakh Crore",
                "• +₹2,701 cr annual PAT = 0.37% of legacy debt!",
            ],
            width=5.85, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.55)

        debt_ring = hand_circle(stock_card[1][2], color=PEN_AMBER, buff=0.09)

        note = build_box_card(
            "Prudential Norms & Cost-Reflective Mandate (Box IX.10)",
            [
                "• Tariff-revenue gaps capped at 3%  |  State-utility borrowing linked to DISCOM performance norms",
            ],
            width=11.8, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
        ).move_to(DOWN * 1.90 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, flow_card, stock_card, debt_ring, note)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(flow_card, shift=RIGHT * 0.2), run_time=1.3)
        self.t_wait(6.5)
        self.t_play(FadeIn(stock_card, shift=LEFT * 0.2), run_time=1.3)
        self.t_play(self.stylus.glide_to(stock_card[1][2], run_time=0.9))
        self.t_play(Create(debt_ring), self.stylus.tap_pulse(), run_time=0.9)
        self.t_wait(6.5)
        self.t_play(FadeIn(note, shift=UP * 0.14), run_time=1.3)

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_re_vs_transmission(self):
        self.set_beat_banner(3, "Charts IX.18 & IX.15: The Grid Mismatch", "14:40-15:20")

        sec_h = hand_text(
            "Renewable Surge (49.83%) vs. Transmission Slowdown (-29%)",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.7)
        sec_ul = hand_underline(sec_h, color=PEN_AMBER)

        slices_spec = [
            ("Solar 52%", 0.52, PEN_AMBER),
            ("Wind 21%", 0.21, PEN_BLUE),
            ("Large Hydro 20%", 0.20, PEN_TEAL),
            ("Bio 5%", 0.05, PEN_GREEN),
            ("Small Hydro 2%", 0.02, PEN_PURPLE),
        ]
        donut_center = LEFT * 3.85 + UP * 0.10
        sectors = VGroup()
        start_a = PI / 2
        for _, frac, col in slices_spec:
            ang = -TAU * frac
            sectors.add(AnnularSector(inner_radius=0.82, outer_radius=1.55, angle=ang, start_angle=start_a, arc_center=donut_center, color=col, fill_opacity=0.90, stroke_width=1.5, stroke_color="#FAF7F0"))
            start_a += ang

        center_lbl = VGroup(clean_text("253.96 GW", size=18, color=INK_NAVY, weight=BOLD), clean_text("49.83% RE", size=14, color=PEN_GREEN, weight=BOLD)).arrange(DOWN, buff=0.04).move_to(donut_center)
        donut_title = clean_text("Chart IX.18: RE Mix (Nov 2025)", size=16, color=INK_NAVY, weight=BOLD).next_to(sectors, UP, buff=0.22)
        legend_items = VGroup(*[VGroup(Dot(radius=0.07, color=col), clean_text(txt, size=13, color=INK_NAVY)).arrange(RIGHT, buff=0.08) for txt, _, col in slices_spec]).arrange_in_grid(rows=2, cols=3, buff=(0.22, 0.10), cell_alignment=LEFT).next_to(sectors, DOWN, buff=0.26)

        c15_title = clean_text("Chart IX.15: Apr-Nov FY25 -> FY26 Capacity Additions", size=16, color=PEN_CRIMSON, weight=BOLD).move_to(RIGHT * 3.15 + UP * 1.65)
        r1 = make_kpi_tile("GENERATION ADDITION (MW)", "15,008 -> 40,939", "+173% surge (incl. 34.56 GW non-fossil)", width=5.65, height=1.18, accent=PEN_GREEN)
        r2 = make_kpi_tile("TRANSFORMATION (MVA)", "38,805 -> 60,260", "+55% substation transformation capacity", width=5.65, height=1.18, accent=PEN_BLUE)
        r3 = make_kpi_tile("TRANSMISSION LINES (CKMS)  [DROP!]", "5,117 -> 3,641", "-29% contraction while RE nears 50% -> BESS/PSP urgent!", width=5.65, height=1.28, accent=PEN_CRIMSON)
        c15_stack = VGroup(r1, r2, r3).arrange(DOWN, buff=0.20).next_to(c15_title, DOWN, buff=0.22)
        trans_ring = hand_circle(r3, color=PEN_CRIMSON, buff=0.09)

        self.stage.add(sec_h, sec_ul, donut_title, sectors, center_lbl, legend_items, c15_title, c15_stack, trans_ring)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(donut_title), LaggedStart(*[Create(s) for s in sectors], lag_ratio=0.18), FadeIn(center_lbl), FadeIn(legend_items), run_time=2.8)
        self.t_wait(5.0)
        self.t_play(FadeIn(c15_title), LaggedStart(*[FadeIn(r, shift=LEFT * 0.2) for r in [r1, r2, r3]], lag_ratio=0.28), run_time=2.4)
        self.t_play(self.stylus.glide_to(r3, offset=RIGHT * 2.0, run_time=0.9))
        self.t_play(Create(trans_ring), self.stylus.tap_pulse(), run_time=0.9)

        self.sync_to(118.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(120.0)

    def beat_4_india_energy_stack(self):
        self.set_beat_banner(4, "Box IX.11: India Energy Stack (IES)", "15:20-16:00")

        sec_h = hand_text(
            "India Energy Stack (Chart IX.17): From Energy Access to Agency",
            size=22, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.65)
        sec_ul = hand_underline(sec_h, color=PEN_GREEN)

        hub_c = LEFT * 2.60 + UP * 0.10
        hub_ring = Circle(radius=1.02, color=PEN_GREEN, stroke_width=4.0, fill_color="#EDF7F1", fill_opacity=0.95).move_to(hub_c)
        hub_txt = clean_text("INDIA\nENERGY\nSTACK\n(Open DPI)", size=15, color=PEN_GREEN, weight=BOLD).move_to(hub_c)

        spokes_spec = [
            ("DISCOMs & Utilities", np.array([-2.3, 1.45, 0.0]), PEN_BLUE),
            ("Grid Operators", np.array([2.3, 1.45, 0.0]), PEN_TEAL),
            ("Startups & AI", np.array([2.5, -0.35, 0.0]), PEN_PURPLE),
            ("Prosumers / SHGs", np.array([0.0, -1.95, 0.0]), PEN_AMBER),
            ("Regulators", np.array([-2.5, -0.35, 0.0]), PEN_CRIMSON),
        ]
        nodes, connectors = VGroup(), VGroup()
        for lbl, rel, col in spokes_spec:
            pos = hub_c + rel
            t = clean_text(lbl, size=13, color=col, weight=BOLD)
            bg = note_card(t.width + 0.30, 0.50, border_color=col, fill_color="#FFFFFF", fill_opacity=0.95).move_to(pos)
            t.move_to(bg)
            nodes.add(VGroup(bg, t))
            line = DashedLine(hub_ring.get_center(), bg.get_center(), dash_length=0.08, color=INK_MUTED, stroke_width=1.6)
            line.set_z_index(-1)
            connectors.add(line)

        ies_card = build_box_card(
            "Box IX.11: How IES Transforms Power Markets",
            [
                "• Nodal Agency: REC Ltd (Ministry of Power Taskforce)",
                "• Not a central database: consent-based open protocols",
                "• Enables Peer-to-Peer (P2P) solar trading & EV flexibility",
                "• Empowers MSMEs & women SHGs (DAY-NRLM Jeevika)",
                "• Transition: 'Energy Access -> Energy Agency'",
            ],
            width=5.45, accent=PEN_GREEN, fill="#FFFFFF", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.65 + UP * 0.10)

        self.stage.add(sec_h, sec_ul, connectors, hub_ring, hub_txt, nodes, ies_card)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(Create(hub_ring), FadeIn(hub_txt), run_time=1.2)
        self.t_play(LaggedStart(*[Create(c) for c in connectors], lag_ratio=0.14), LaggedStart(*[FadeIn(n, scale=0.92) for n in nodes], lag_ratio=0.14), run_time=2.3)
        self.t_wait(5.5)
        self.t_play(FadeIn(ies_card, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(ies_card, offset=DOWN * 1.6, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_federalism_critique(self):
        self.set_beat_banner(5, "Our Analysis: DISCOM Federalism Test", "16:00-16:40")

        sec_h = hand_text(
            "Independent Critique: Central Enforcement vs. State Tariff Politics",
            size=22, color=PEN_PURPLE, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.45)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        c1 = build_box_card(
            "1. What Actually Drove the FY25 PAT",
            [
                "• Turnaround relied heavily on central",
                "  coercion (LPS rules & borrowing caps)",
                "• Underlying state-level agricultural &",
                "  household cross-subsidies persist",
                "• Electricity (Amendment) Bill 2026 faces",
                "  a real fiscal-federalism adoption test",
            ],
            width=5.75, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.50)

        c2 = build_box_card(
            "2. Clean Grid Execution Pressures",
            [
                "• Para 9.43 concedes high capital costs",
                "  & land delays threaten RE momentum",
                "• 50% RE + -29% transmission lines =",
                "  curtailment risk unless BESS & Pumped",
                "  Storage (PSP) scale rapidly",
            ],
            width=5.75, accent=PEN_AMBER, fill="#FFF8EB", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.50)

        handoff = build_box_card(
            "Bridge to Member 6 (Digital, Water, Space & Holistic Verdict)",
            [
                "Now AI data centres targeting 4 GW by 2030 collide directly with this grid constraint.",
            ],
            width=11.8, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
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
