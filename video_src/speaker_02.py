"""Member 2 (3:20 - 6:40 | 200.0s): Financing Transition, RBI Rules & PPP Critique."""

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
    build_horizontal_bars,
    build_vertical_bars,
    clean_text,
    hand_circle,
    hand_text,
    hand_underline,
    make_kpi_tile,
)


class Speaker02Scene(TimedSpeakerScene):
    SPEAKER_NUM = 2
    SPEAKER_ROLE = "Financing & PPP Architecture"
    SECTION_TITLE = "Financing Shift, RBI Norms & PPP Reality Check"

    def construct(self):
        self.setup_notebook()

        # Beat 2.1 (0:00 - 0:40 local -> 3:20 - 4:00 global)
        self.beat_1_credit_shift()
        # Beat 2.2 (0:40 - 1:20 local -> 4:00 - 4:40 global)
        self.beat_2_reits_and_rbi()
        # Beat 2.3 (1:20 - 2:00 local -> 4:40 - 5:20 global)
        self.beat_3_ppp_engine()
        # Beat 2.4 (2:00 - 2:40 local -> 5:20 - 6:00 global)
        self.beat_4_brownfield_greenfield_paradox()
        # Beat 2.5 (2:40 - 3:20 local -> 6:00 - 6:40 global)
        self.beat_5_subnational_and_risk_critique()

        self.finish_scene()

    def beat_1_credit_shift(self):
        self.set_beat_banner(1, "Chart IX.2: Credit Shift Away from Banks", "3:20-4:00")

        sec_h = hand_text(
            "Chart IX.2: Gross Bank Credit to Infrastructure (Oct 2025)",
            size=23, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 1.4)
        sec_ul = hand_underline(sec_h, color=PEN_BLUE)

        hbar_grp, h_chrome, bars, v_txts = build_horizontal_bars(
            labels=["Total Infra", "Power", "Roads", "Others", "Telecom"],
            values=[13.91, 7.44, 3.38, 2.00, 1.10],
            colors=[INK_NAVY, PEN_CRIMSON, PEN_BLUE, PEN_TEAL, PEN_PURPLE],
            max_bar_len=4.1, max_val=15.0, unit_fmt="₹{:.2f} L Cr", row_buff=0.62, lbl_size=16, val_size=15,
        )
        hbar_grp.move_to(LEFT * 2.35 + DOWN * 0.15)
        conc_ring = hand_circle(VGroup(bars[1], bars[2], v_txts[1], v_txts[2]), color=PEN_AMBER, buff=0.14)

        k1 = make_kpi_tile("BANK INFRA CREDIT YOY (OCT 25)", "+4.6%", "Slow growth (up from 2.3% in Oct 24)", width=4.05, height=1.35, accent=PEN_BLUE).move_to(RIGHT * 4.35 + UP * 1.15)
        k2 = make_kpi_tile("NBFC NET CREDIT CAGR (FY20-25)", "43.3%", "Nearly 2x non-food bank credit (25% CAGR)", width=4.05, height=1.35, accent=PEN_GREEN).move_to(RIGHT * 4.35 + DOWN * 0.40)
        note = build_box_card(
            "Concentration & Risk Migration",
            [
                "Power + Roads = ₹10.82L cr (78% of bank",
                "infra book) -> push toward NBFCs & bonds.",
            ],
            width=4.05, accent=PEN_AMBER, fill="#FFF8EB", title_size=16, body_size=14,
        ).move_to(RIGHT * 4.35 + DOWN * 1.98)

        self.stage.add(sec_h, sec_ul, hbar_grp, conc_ring, k1, k2, note)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(h_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, LEFT) for b in bars], lag_ratio=0.18), LaggedStart(*[FadeIn(vt) for vt in v_txts], lag_ratio=0.18), run_time=2.5)
        self.t_wait(5.0)
        self.t_play(FadeIn(k1, shift=LEFT * 0.2), FadeIn(k2, shift=LEFT * 0.2), run_time=1.5)
        self.show_stylus(k2)
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.0)
        self.t_play(self.stylus.glide_to(bars[1], run_time=0.9))
        self.t_play(Create(conc_ring), FadeIn(note, shift=UP * 0.12), run_time=1.3)
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(38.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(40.0)

    def beat_2_reits_and_rbi(self):
        self.set_beat_banner(2, "Chart IX.3: REITs, InvITs & RBI DCCO Norms", "4:00-4:40")

        sec_h = hand_text(
            "Capital-Market Recycling & Project Finance Discipline",
            size=23, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 1.45)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        vbar_grp, v_chrome, bars, v_txts = build_vertical_bars(
            labels=["FY23", "FY24", "FY25", "FY26\n(to Nov)"],
            values=[6.36, 39.02, 31.44, 13.89],
            colors=[INK_MUTED, PEN_BLUE, PEN_TEAL, PEN_AMBER],
            width=4.9, max_height=2.9, max_val=44.0, unit_fmt="₹{:.2f}k cr",
            title="Chart IX.3: REIT & InvIT Mobilisation (₹'000 cr)", val_size=14, lbl_size=14,
        )
        vbar_grp.move_to(LEFT * 3.35 + DOWN * 0.22)
        dip_ring = hand_circle(VGroup(bars[1], bars[2], bars[3], v_txts[1], v_txts[3]), color=PEN_CRIMSON, buff=0.14)

        sebi_card = build_box_card(
            "SEBI Asset-Recycling Reforms (Paras 9.14-9.15)",
            [
                "• SM REITs: minimum asset pool cut 10x (₹500 cr -> ₹50 cr)",
                "• Jan 2026: MF & SIF REIT holdings treated as equity-related",
                "• Analytical flag: inflows cooled post-FY24 peak (₹39k cr)",
            ],
            width=5.8, accent=PEN_PURPLE, fill="#F6F1FC", title_size=17, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.95)

        rbi_card = build_box_card(
            "RBI Project Finance Directions 2025 (Effective Oct 2025)",
            [
                "• Unified project lending rules across all financial institutions",
                "• Stricter DCCO extension rules -> stops artificial 'evergreening'",
                "• Aligns definition with Harmonised Master List (HML) of infra",
            ],
            width=5.8, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=17, body_size=15,
        ).move_to(RIGHT * 3.20 + DOWN * 1.25)

        self.stage.add(sec_h, sec_ul, vbar_grp, dip_ring, sebi_card, rbi_card)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(v_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, DOWN) for b in bars], lag_ratio=0.22), LaggedStart(*[FadeIn(vt) for vt in v_txts], lag_ratio=0.22), run_time=2.5)
        self.t_play(FadeIn(sebi_card, shift=LEFT * 0.2), run_time=1.3)
        self.t_wait(6.5)
        self.t_play(self.stylus.glide_to(bars[2], run_time=0.9))
        self.t_play(Create(dip_ring), run_time=0.9)
        self.t_wait(5.5)
        self.t_play(FadeIn(rbi_card, shift=LEFT * 0.2), run_time=1.3)
        self.t_play(self.stylus.glide_to(rbi_card, offset=RIGHT * 2.3, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(78.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(80.0)

    def beat_3_ppp_engine(self):
        self.set_beat_banner(3, "Chart IX.4 & Box IX.1: PPP Pipeline Surge", "4:40-5:20")

        sec_h = hand_text(
            "PPPAC Approvals & Institutional Support (Chart IX.4 & Box IX.1)",
            size=23, color=INK_NAVY, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.9)
        sec_ul = hand_underline(sec_h, color=PEN_GREEN)

        pppac_grp, p_chrome, bars, v_txts = build_vertical_bars(
            labels=["FY23\n(6 proj.)", "FY24\n(9 proj.)", "FY25\n(15 proj.)", "FY26 Nov\n(28 proj.)"],
            values=[8.89, 49.07, 69.58, 104.69],
            colors=[INK_MUTED, PEN_BLUE, PEN_TEAL, PEN_GREEN],
            width=5.4, max_height=2.95, max_val=118.0, unit_fmt="₹{:.1f}k cr",
            title="Chart IX.4: PPPAC Approved Project Cost (₹'000 cr)", val_size=14, lbl_size=13,
        )
        pppac_grp.move_to(LEFT * 3.15 + DOWN * 0.25)

        t1 = make_kpi_tile("3-YEAR PPP PIPELINE (BUDGET 25-26)", "852 Projects", "Combined project cost > ₹17 Lakh Crore", width=5.6, height=1.22, accent=PEN_BLUE).move_to(RIGHT * 3.35 + UP * 1.45)
        t2 = build_box_card(
            "Institutional Scaffolding (Box IX.1)",
            [
                "• PPPAC Cumulative: 129 projects recommended (₹5.61L cr)",
                "• VGF Scheme: 72 projects approved (₹7,942 cr sanctioned)",
                "  Up to 40% Capex grant (economic) | 80% Capex + 50% Opex (social)",
                "• IIPDF (₹150 cr) funds transaction advisers + NIEI readiness index",
            ],
            width=5.6, accent=PEN_GREEN, fill="#EDF7F1", title_size=17, body_size=14,
        ).move_to(RIGHT * 3.35 + DOWN * 0.85)

        self.stage.add(sec_h, sec_ul, pppac_grp, t1, t2)

        self.t_play(Write(sec_h), Create(sec_ul), FadeIn(p_chrome), run_time=1.3)
        self.t_play(LaggedStart(*[GrowFromEdge(b, DOWN) for b in bars], lag_ratio=0.22), LaggedStart(*[FadeIn(vt) for vt in v_txts], lag_ratio=0.22), run_time=2.6)
        self.t_play(self.stylus.glide_to(bars[3], run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.5)
        self.t_play(FadeIn(t1, shift=LEFT * 0.2), run_time=1.2)
        self.t_wait(5.0)
        self.t_play(FadeIn(t2, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(t2, offset=RIGHT * 2.2, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)

        self.sync_to(118.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(120.0)

    def beat_4_brownfield_greenfield_paradox(self):
        self.set_beat_banner(4, "Box IX.2: Brownfield vs. Greenfield", "5:20-6:00")

        sec_h = hand_text(
            "Box IX.2 Self-Critique: Brownfield Comfort vs. Greenfield Risk",
            size=23, color=PEN_CRIMSON, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.6)
        sec_ul = hand_underline(sec_h, color=PEN_CRIMSON)

        bf_card = build_box_card(
            "Brownfield Assets (De-Risked)",
            [
                "• Pension funds, insurers & InvITs eagerly invest",
                "• Predictable operational toll/tariff cash flows",
                "• Lower cost of capital after construction risk clears",
            ],
            width=5.65, accent=PEN_GREEN, fill="#EDF7F1", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.85)

        gf_card = build_box_card(
            "Greenfield Projects (Still Bank-Dependent)",
            [
                "• Private capital avoids unpriceable early-stage risks:",
                "  land acquisition, clearances, utility shifting",
                "• Pure-play BOT appetite lags without State risk closure",
            ],
            width=5.85, accent=PEN_CRIMSON, fill="#FDF2F2", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.85)

        third_p = build_box_card(
            "Restoring the Third 'P' — Partnership (Box IX.2)",
            [
                "• Social & green-transition PPPs (health, sanitation, green hydrogen) fail under rigid risk transfer",
                "• Need State pre-construction risk absorption + predictable exit/renegotiation for stressed projects",
            ],
            width=11.75, accent=PEN_BLUE, fill="#EEF4FC", title_size=17, body_size=15,
        ).move_to(DOWN * 1.48 + RIGHT * 0.2)

        gf_ring = hand_circle(gf_card[1][1], color=PEN_AMBER, buff=0.07)

        self.stage.add(sec_h, sec_ul, bf_card, gf_card, third_p, gf_ring)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(bf_card, shift=RIGHT * 0.2), FadeIn(gf_card, shift=LEFT * 0.2), run_time=1.5)
        self.t_play(self.stylus.glide_to(gf_card[1][1], run_time=0.9))
        self.t_play(Create(gf_ring), self.stylus.tap_pulse(), run_time=0.9)
        self.t_wait(8.0)
        self.t_play(FadeIn(third_p, shift=UP * 0.16), run_time=1.3)
        self.t_play(self.stylus.glide_to(third_p, offset=RIGHT * 4.2, run_time=0.9))

        self.sync_to(158.5)
        self.clear_stage(run_time=0.7)
        self.sync_to(160.0)

    def beat_5_subnational_and_risk_critique(self):
        self.set_beat_banner(5, "Our Analysis: Risk Migration & ULBs", "6:00-6:40")

        sec_h = hand_text(
            "Independent Analysis: Financial Risk Migration & Sub-National Gaps",
            size=22, color=PEN_PURPLE, weight=BOLD,
        ).move_to(UP * 2.38 + LEFT * 0.5)
        sec_ul = hand_underline(sec_h, color=PEN_PURPLE)

        left_a = build_box_card(
            "1. Risk Migration, Not Elimination",
            [
                "• Moving credit to NBFCs (43.3% CAGR)",
                "  shifts rather than removes maturity risk",
                "• Requires deeper take-out financing &",
                "  partial credit guarantees",
                "• Brownfield InvITs show risk aversion,",
                "  not yet greenfield 'animal spirits'",
            ],
            width=5.75, accent=PEN_PURPLE, fill="#F6F1FC", title_size=18, body_size=15,
        ).move_to(LEFT * 3.10 + UP * 0.45)

        right_a = build_box_card(
            "2. Sub-National & Pricing Bottleneck",
            [
                "• Para 9.19 stresses viable user charges",
                "  & municipal bonds for ULBs",
                "• States confuse vendor EPC vs. PPP",
                "  partnerships; weak local PPP cells",
                "• Public fear of 'asset selling' stalls",
                "  long 30-60 yr concessions",
            ],
            width=5.75, accent=PEN_AMBER, fill="#FFF8EB", title_size=18, body_size=15,
        ).move_to(RIGHT * 3.20 + UP * 0.45)

        handoff = build_box_card(
            "Bridge to Member 3 (Surface Transport)",
            [
                "How do these financing rules translate into physical delivery across India's Roads & Railways?",
            ],
            width=11.75, accent=PEN_GREEN, fill="#EDF7F1", title_size=17, body_size=15,
        ).move_to(DOWN * 2.05 + RIGHT * 0.2)

        self.stage.add(sec_h, sec_ul, left_a, right_a, handoff)

        self.t_play(Write(sec_h), Create(sec_ul), run_time=1.3)
        self.t_play(FadeIn(left_a, shift=RIGHT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(left_a, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(7.5)
        self.t_play(FadeIn(right_a, shift=LEFT * 0.2), run_time=1.4)
        self.t_play(self.stylus.glide_to(right_a, offset=RIGHT * 2.1, run_time=0.9))
        self.t_play(self.stylus.tap_pulse(), run_time=0.6)
        self.t_wait(6.5)
        self.t_play(FadeIn(handoff, shift=UP * 0.14), run_time=1.2)
        self.t_play(self.stylus.glide_to(handoff, offset=RIGHT * 4.2, run_time=0.9))

        self.sync_to(198.5)
        self.clear_stage(run_time=0.6)
        self.sync_to(200.0)
