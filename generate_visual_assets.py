"""Generate crisp, 300-DPI transparent Economist/FT-style vector charts & diagrams
for the 30-slide animated PowerPoint deck (non-AI institutional editorial palette).
"""

from __future__ import annotations

import pathlib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Rectangle, Polygon, FancyArrowPatch
import numpy as np

ASSETS_DIR = pathlib.Path(__file__).resolve().parent / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)

# Institutional Economist / Financial Times semantic palette
CHARCOAL = "#141C24"
MUTED = "#5A6572"
SLATE = "#8792A2"
HAIRLINE = "#D5DCE4"
CARD_WHITE = "#FFFFFF"
SURFACE_TINT = "#F3F5F8"

NAVY = "#1A365D"      # Primary authority / capital
PINE = "#1F6E58"      # Reform / positive expansion
BRICK = "#B23A2D"     # Risk / deficit / lag / erosion
BRASS = "#A86A14"     # Caution / secondary contrast

plt.rcParams["font.sans-serif"] = "Calibri"
plt.rcParams["axes.edgecolor"] = HAIRLINE
plt.rcParams["axes.linewidth"] = 0.9


def _draw_flat_box(ax, x, y, w, h, stripe_color, facecolor=CARD_WHITE, top_bar=True):
    """Draw a sharp-cornered flat card with hairline neutral outline & thin accent stripe."""
    box = Rectangle((x, y), w, h, facecolor=facecolor, edgecolor=HAIRLINE, linewidth=1.0, zorder=2)
    ax.add_patch(box)
    if top_bar:
        bar = Rectangle((x, y + h - 0.075), w, 0.075, facecolor=stripe_color, edgecolor="none", zorder=3)
    else:
        bar = Rectangle((x, y), 0.085, h, facecolor=stripe_color, edgecolor="none", zorder=3)
    ax.add_patch(bar)
    return box


def save_friction_funnel():
    """Slide 4: Execution leaks eroding ₹11.21L cr capex into lower output + Lifecycle fix."""
    fig, ax = plt.subplots(figsize=(11.5, 3.85), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 11.5)
    ax.set_ylim(0, 3.95)
    ax.axis("off")

    # Left input block
    _draw_flat_box(ax, 0.20, 1.38, 2.30, 1.40, NAVY, facecolor=CARD_WHITE, top_bar=True)
    ax.text(1.35, 2.25, "₹11.21L Cr", ha="center", va="center", fontsize=17.5, fontweight="bold", color=NAVY, zorder=4)
    ax.text(1.35, 1.72, "Union Outlay", ha="center", va="center", fontsize=10.5, fontweight="bold", color=CHARCOAL, zorder=4)

    # Central tapering pipeline track (sharp geometry, restrained slate)
    pipe = Polygon([[2.62, 2.52], [7.82, 2.28], [7.82, 1.88], [2.62, 1.64]], closed=True,
                   facecolor="#EAECEF", edgecolor=SLATE, linewidth=1.1, zorder=2)
    ax.add_patch(pipe)
    ax.text(5.22, 2.08, "2.5x – 3.5x Potential Erosion", ha="center", va="center", fontsize=11, fontweight="bold", color=CHARCOAL, zorder=4)

    leaks = [
        (3.22, "Weak\nFeasibility"),
        (4.52, "Flawed\nDPRs"),
        (5.82, "Rigid L1\nBids"),
        (7.12, "Arbitration\nDelays"),
    ]
    for lx, ltxt in leaks:
        ax.annotate("", xy=(lx, 0.78), xytext=(lx, 1.66),
                    arrowprops=dict(arrowstyle="-|>", color=BRICK, lw=1.8, mutation_scale=12))
        _draw_flat_box(ax, lx - 0.56, 0.12, 1.12, 0.64, BRICK, facecolor=CARD_WHITE, top_bar=True)
        ax.text(lx, 0.41, ltxt, ha="center", va="center", fontsize=8.8, fontweight="bold", color=BRICK, zorder=4)

    # Top fix callout bar
    _draw_flat_box(ax, 2.95, 3.05, 4.70, 0.68, PINE, facecolor=SURFACE_TINT, top_bar=False)
    ax.text(5.32, 3.39, "FIX: Lifecycle Costing  |  Standard Contracts  |  Fast Disputes",
            ha="center", va="center", fontsize=9.8, fontweight="bold", color=PINE, zorder=4)

    # Right output block
    _draw_flat_box(ax, 8.15, 1.38, 3.10, 1.40, PINE, facecolor=CARD_WHITE, top_bar=True)
    ax.text(9.70, 2.25, "On-Time Capacity", ha="center", va="center", fontsize=14.5, fontweight="bold", color=PINE, zorder=4)
    ax.text(9.70, 1.72, "Only if friction seals hold", ha="center", va="center", fontsize=10, color=MUTED, zorder=4)

    ax.annotate("", xy=(8.10, 2.08), xytext=(7.84, 2.08),
                arrowprops=dict(arrowstyle="-|>", color=PINE, lw=2.4, mutation_scale=14))

    plt.tight_layout(pad=0.08)
    plt.savefig(ASSETS_DIR / "friction_funnel.png", transparent=True)
    plt.close()


def save_diminishing_returns_curve():
    """Slide 5: Diminishing marginal returns of public capex scaling."""
    fig, ax = plt.subplots(figsize=(5.8, 3.5), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    x = np.linspace(0.5, 12.2, 200)
    y = 3.6 * np.log1p(x * 0.65)
    ax.plot(x, y, color=NAVY, linewidth=3.2, zorder=3)
    ax.fill_between(x, 0, y, color=NAVY, alpha=0.07, zorder=2)

    x1, y1 = 2.8, 3.6 * np.log1p(2.8 * 0.65)
    x2, y2 = 11.21, 3.6 * np.log1p(11.21 * 0.65)
    ax.scatter([x1], [y1], s=110, color=PINE, zorder=5, edgecolors=CARD_WHITE, linewidths=1.8)
    ax.scatter([x2], [y2], s=110, color=BRICK, zorder=5, edgecolors=CARD_WHITE, linewidths=1.8)

    ax.annotate("2013 NIPFP Study\n(~₹3L Cr)\nSteep Slope", xy=(x1, y1), xytext=(0.95, y1 + 1.9),
                fontsize=9.5, fontweight="bold", color=PINE,
                arrowprops=dict(arrowstyle="-|>", color=PINE, lw=1.6, mutation_scale=11))
    ax.annotate("FY26 Scale\n(₹11.21L Cr)\nScreening Decisive!", xy=(x2, y2), xytext=(7.45, y2 - 3.15),
                fontsize=9.5, fontweight="bold", color=BRICK,
                arrowprops=dict(arrowstyle="-|>", color=BRICK, lw=1.6, mutation_scale=11))

    ax.set_xlabel("Central Capex Scale (₹ Lakh Crore)", fontsize=10, fontweight="bold", color=CHARCOAL)
    ax.set_ylabel("Marginal GDP Gain", fontsize=10, fontweight="bold", color=CHARCOAL)
    ax.set_xticks([3, 6, 9, 11.2])
    ax.set_xticklabels(["₹3L", "₹6L", "₹9L", "₹11.2L"], fontsize=9.5, color=CHARCOAL)
    ax.set_yticks([])
    ax.grid(axis="x", color=HAIRLINE, linestyle=":", linewidth=0.8, alpha=0.7)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_diminishing_returns.png", transparent=True)
    plt.close()


def save_federalism_balance():
    """Slide 5: Central heavy lifting vs State fiscal capacity."""
    fig, ax = plt.subplots(figsize=(5.6, 3.3), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    cats = ["Union Budget\nCapex Surge", "State & ULB\nFiscal Room", "Local Delivery\nLoad"]
    vals = [11.21, 3.6, 9.2]
    cols = [NAVY, BRASS, BRICK]
    bars = ax.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.46, edgecolor="none", zorder=3)
    lbls = ["High Mandate", "Tight Deficits", "₹11.21L Cr Load"]
    for b, t, c in zip(bars, lbls, cols[::-1]):
        ax.text(b.get_width() + 0.35, b.get_y() + b.get_height()/2, t,
                va="center", fontsize=10, fontweight="bold", color=c)
    ax.set_xlim(0, 17.5)
    ax.set_xticks([])
    ax.tick_params(axis="y", labelsize=10, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "bottom"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_federalism_gap.png", transparent=True)
    plt.close()


def save_risk_migration_pipe():
    """Slide 10: Clean flat diagram of Banks -> NBFC duration shift + missing buffers."""
    fig, ax = plt.subplots(figsize=(5.8, 3.6), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 5.8)
    ax.set_ylim(0, 3.6)
    ax.axis("off")

    _draw_flat_box(ax, 0.15, 1.45, 2.05, 1.55, NAVY, facecolor=SURFACE_TINT, top_bar=True)
    ax.text(1.175, 2.48, "Banks", ha="center", va="center", fontsize=13.5, fontweight="bold", color=NAVY, zorder=4)
    ax.text(1.175, 1.92, "+4.6% YoY", ha="center", va="center", fontsize=13, fontweight="bold", color=CHARCOAL, zorder=4)

    ax.annotate("", xy=(3.52, 2.22), xytext=(2.28, 2.22),
                arrowprops=dict(arrowstyle="-|>", color=BRICK, lw=2.5, mutation_scale=15))
    ax.text(2.90, 2.68, "Duration Risk\nShifted!", ha="center", va="center", fontsize=10, fontweight="bold", color=BRICK)

    _draw_flat_box(ax, 3.60, 1.45, 2.05, 1.55, BRICK, facecolor=SURFACE_TINT, top_bar=True)
    ax.text(4.625, 2.48, "NBFCs", ha="center", va="center", fontsize=13.5, fontweight="bold", color=BRICK, zorder=4)
    ax.text(4.625, 1.92, "43.3% CAGR", ha="center", va="center", fontsize=13, fontweight="bold", color=CHARCOAL, zorder=4)

    _draw_flat_box(ax, 0.25, 0.25, 5.30, 0.86, BRICK, facecolor=CARD_WHITE, top_bar=False)
    ax.text(2.90, 0.68, "Missing Buffer: Take-Out Finance  |  Bond Depth  |  PCGs",
            ha="center", va="center", fontsize=10.2, fontweight="bold", color=BRICK, zorder=4)

    plt.tight_layout(pad=0.05)
    plt.savefig(ASSETS_DIR / "risk_migration_pipe.png", transparent=True)
    plt.close()


def save_modal_ppp_scale():
    """Slide 14: Exact proportional comparison of Road vs Rail PPPs (₹ Lakh Crore)."""
    fig, ax = plt.subplots(figsize=(11.2, 3.9), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    labels = [
        "All Rail PPPs\n(18 Done + 7 Live)",
        "Roads Monetised\n(ToT / InvITs)",
        "Rail Annual Budget\n(FY26 BE)",
        "Roads 3-Yr\nPPP Pipeline",
    ]
    vals = [0.33, 1.52, 2.65, 8.30]
    cols = [BRICK, SLATE, NAVY, PINE]
    bars = ax.barh(labels, vals, height=0.50, color=cols, edgecolor="none", zorder=3)
    notes = [
        "₹0.33L Cr  (Barely 12% of 1-Yr Rail Budget!)",
        "₹1.52L Cr  (+ 2026 Public InvIT)",
        "₹2.65L Cr / Yr  (Taxpayer-Funded)",
        "₹8.30L Cr  (13,400 km HAM / TOT / BOT)",
    ]
    for b, n, c in zip(bars, notes, cols):
        ax.text(b.get_width() + 0.16, b.get_y() + b.get_height()/2, n,
                va="center", fontsize=10.5, fontweight="bold", color=c)
    ax.set_xlim(0, 12.6)
    ax.set_xticks([])
    ax.tick_params(axis="y", labelsize=10.8, colors=CHARCOAL, length=0)
    ax.grid(axis="x", color=HAIRLINE, linestyle=":", linewidth=0.8, alpha=0.6)
    for sp in ["top", "right", "bottom"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "modal_ppp_scale.png", transparent=True)
    plt.close()


def save_rail_cross_subsidy():
    """Slide 15: Freight overcharging vs passenger fare subsidy visual flow."""
    fig, ax = plt.subplots(figsize=(5.6, 3.5), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    labels = ["Bulk Freight", "Passenger Fares", "Private PPPs"]
    scores = [8.5, 2.8, 1.4]
    cols = [BRASS, NAVY, BRICK]
    bars = ax.bar(labels, scores, width=0.44, color=cols, edgecolor="none", zorder=3)
    tags = ["Overcharged\n(Coal/Cement)", "Sticky\nSubsidy", "Crowded Out\n(12% Ratio)"]
    for b, t, c in zip(bars, tags, cols):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.35, t,
                ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=c)
    ax.annotate("", xy=(1, 4.3), xytext=(0, 8.2),
                arrowprops=dict(arrowstyle="-|>", connectionstyle="arc3,rad=-0.28", color=BRICK, lw=2.0, mutation_scale=12))
    ax.text(0.88, 7.95, "Cross-Subsidy", fontsize=9.8, fontweight="bold", color=BRICK, ha="center")
    ax.set_ylim(0, 11.4)
    ax.set_yticks([])
    ax.tick_params(axis="x", labelsize=10, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "left"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_rail_subsidy.png", transparent=True)
    plt.close()


def save_airport_density():
    """Slide 16: Airports per million population visual scale contrast."""
    fig, ax = plt.subplots(figsize=(6.0, 3.2), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    countries = ["India", "China", "USA"]
    vis_vals = [1.2, 2.8, 9.5]
    cols = [BRICK, SLATE, NAVY]
    bars = ax.barh(countries[::-1], vis_vals[::-1], color=cols[::-1], height=0.48, edgecolor="none", zorder=3)
    true_txt = ["47.35 / M (Mature Hubs)", "0.39 / M  (3.5× India)", "0.11 / M  (Huge Headroom)"]
    for b, txt, c in zip(bars, true_txt, cols[::-1]):
        ax.text(b.get_width() + 0.25, b.get_y() + b.get_height()/2, txt,
                va="center", fontsize=10, fontweight="bold", color=c)
    ax.set_xlim(0, 15.2)
    ax.set_xticks([])
    ax.tick_params(axis="y", labelsize=11, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "bottom"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_airport_density.png", transparent=True)
    plt.close()


def save_waterway_and_kochi():
    """Slide 18: 8x IWT surge bars + 1/10th Kochi cost comparison."""
    fig, ax = plt.subplots(figsize=(5.4, 3.3), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0)
    bars = ax.bar(["2013–14", "2024–25"], [18, 146], width=0.42, color=[SLATE, NAVY], edgecolor="none", zorder=3)
    for b, lbl, col in zip(bars, ["18 MMT", "146 MMT (8×!)"], [MUTED, NAVY]):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 5, lbl, ha="center", fontsize=11, fontweight="bold", color=col)
    ax.set_ylim(0, 180); ax.set_yticks([]); ax.tick_params(axis="x", labelsize=11, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_iwt_surge.png", transparent=True)
    plt.close()

    fig, ax = plt.subplots(figsize=(5.4, 3.3), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0)
    bars = ax.bar(["Elevated Rail\nMetro", "Kochi Water\nMetro (78 km)"], [10.0, 1.0], width=0.42, color=[BRICK, PINE], edgecolor="none", zorder=3)
    for b, lbl, col in zip(bars, ["10× Capex", "~1/10th Cost (₹819 Cr)"], [BRICK, PINE]):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, lbl, ha="center", fontsize=10.5, fontweight="bold", color=col)
    ax.set_ylim(0, 12.2); ax.set_yticks([]); ax.tick_params(axis="x", labelsize=10.5, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_kochi_cost.png", transparent=True)
    plt.close()


def save_discom_stock_vs_flow():
    """Slide 22: DISCOM +₹2,701 cr annual PAT sliver vs ₹7.26L cr Debt & ₹6.47L cr Losses."""
    fig, ax = plt.subplots(figsize=(6.2, 3.8), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    cats = ["FY25 Profit\n(Annual Flow)", "Accumulated\nLosses (Stock)", "Outstanding\nDISCOM Debt"]
    vals = [0.10, 6.47, 7.26]
    cols = [PINE, SLATE, BRICK]
    bars = ax.bar(cats, vals, width=0.46, color=cols, edgecolor="none", zorder=3)
    labels = ["+₹2,701 Cr\n(Just 0.37% of Debt!)", "₹6.47 Lakh Cr", "₹7.26 Lakh Cr"]
    for b, lbl, c in zip(bars, labels, cols):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, lbl,
                ha="center", va="bottom", fontsize=10.5, fontweight="bold", color=c)
    ax.set_ylim(0, 8.9)
    ax.set_yticks([])
    ax.grid(axis="y", color=HAIRLINE, linestyle=":", linewidth=0.8, alpha=0.6)
    ax.tick_params(axis="x", labelsize=10.5, colors=CHARCOAL, length=0)
    for sp in ["top", "right", "left"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_discom_debt_gap.png", transparent=True)
    plt.close()


def save_grid_squeeze():
    """Slide 25: Clean generation +173% & 4 GW AI squeezing through -29% grid pipe."""
    fig, ax = plt.subplots(figsize=(11.4, 2.2), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 11.4); ax.set_ylim(0, 2.2); ax.axis("off")

    _draw_flat_box(ax, 0.20, 0.35, 3.30, 1.50, PINE, facecolor=CARD_WHITE, top_bar=True)
    ax.text(1.85, 1.28, "+173% Clean Gen", ha="center", fontsize=13.5, fontweight="bold", color=PINE, zorder=4)
    ax.text(1.85, 0.76, "50% RE Capacity Milestone", ha="center", fontsize=10, color=CHARCOAL, zorder=4)

    ax.annotate("", xy=(4.15, 1.1), xytext=(3.58, 1.1), arrowprops=dict(arrowstyle="-|>", color=CHARCOAL, lw=2.2, mutation_scale=13))

    _draw_flat_box(ax, 4.20, 0.50, 3.00, 1.20, BRICK, facecolor=SURFACE_TINT, top_bar=True)
    ax.text(5.70, 1.24, "-29% Grid Lines!", ha="center", fontsize=13.5, fontweight="bold", color=BRICK, zorder=4)
    ax.text(5.70, 0.78, "Transmission Pinch (BESS Urgent)", ha="center", fontsize=9.5, fontweight="bold", color=BRICK, zorder=4)

    ax.annotate("", xy=(7.85, 1.1), xytext=(7.28, 1.1), arrowprops=dict(arrowstyle="-|>", color=CHARCOAL, lw=2.2, mutation_scale=13))

    _draw_flat_box(ax, 7.90, 0.35, 3.30, 1.50, NAVY, facecolor=CARD_WHITE, top_bar=True)
    ax.text(9.55, 1.28, "4 GW AI Load (2030)", ha="center", fontsize=13.5, fontweight="bold", color=NAVY, zorder=4)
    ax.text(9.55, 0.76, "3× Data Centre Surge", ha="center", fontsize=10, color=CHARCOAL, zorder=4)

    plt.tight_layout(pad=0.05)
    plt.savefig(ASSETS_DIR / "chart_grid_squeeze.png", transparent=True)
    plt.close()


def save_staircase_2047():
    """Slide 30: Clean flat architectural 4-step ascending shifts + baseline resolved bar."""
    fig, ax = plt.subplots(figsize=(11.8, 3.95), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 11.8)
    ax.set_ylim(0, 4.0)
    ax.axis("off")

    steps = [
        (0.20, 0.32, "1. De-Risk Greenfield", "Land + Clearances First", NAVY),
        (3.05, 1.02, "2. Empower ULBs", "User Charges & Muni Bonds", PINE),
        (5.90, 1.72, "3. Fix -29% Grid", "BESS + Storage + 4 GW AI", BRASS),
        (8.75, 2.42, "4. Measure Outcomes", "Water Quality & O&M ROI", BRICK),
    ]
    w, h = 2.45, 1.15
    for idx, (sx, sy, ttl, sub, col) in enumerate(steps):
        _draw_flat_box(ax, sx, sy, w, h, col, facecolor=CARD_WHITE, top_bar=True)
        ax.text(sx + w / 2, sy + 0.70, ttl, ha="center", va="center", fontsize=11.5, fontweight="bold", color=col, zorder=4)
        ax.text(sx + w / 2, sy + 0.34, sub, ha="center", va="center", fontsize=9.4, fontweight="bold", color=CHARCOAL, zorder=4)
        if idx < len(steps) - 1:
            nx, ny = steps[idx + 1][0], steps[idx + 1][1]
            ax.annotate("", xy=(nx - 0.05, ny + 0.56), xytext=(sx + w + 0.05, sy + 0.56),
                        arrowprops=dict(arrowstyle="-|>", color=MUTED, lw=1.8, mutation_scale=12))

    # Baseline solved foundation bar
    _draw_flat_box(ax, 5.90, 0.32, 5.30, 0.68, SLATE, facecolor=SURFACE_TINT, top_bar=False)
    ax.text(8.55, 0.66, "Baseline Solved: ₹11.21L Cr Capex + Digital Reach",
            ha="center", va="center", fontsize=10.2, fontweight="bold", color=CHARCOAL, zorder=4)

    plt.tight_layout(pad=0.05)
    plt.savefig(ASSETS_DIR / "staircase_2047.png", transparent=True)
    plt.close()


if __name__ == "__main__":
    save_friction_funnel()
    save_diminishing_returns_curve()
    save_federalism_balance()
    save_risk_migration_pipe()
    save_modal_ppp_scale()
    save_rail_cross_subsidy()
    save_airport_density()
    save_waterway_and_kochi()
    save_discom_stock_vs_flow()
    save_grid_squeeze()
    save_staircase_2047()
    print("Generated all non-AI institutional charts cleanly in", ASSETS_DIR)
