"""Generate crisp, 300-DPI transparent vector editorial graphics & proportional charts
for the minimal-word 30-slide animated PowerPoint deck.
"""

from __future__ import annotations

import pathlib
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch, Circle, Polygon, FancyArrowPatch, Wedge
import numpy as np

ASSETS_DIR = pathlib.Path(__file__).resolve().parent / "assets"
ASSETS_DIR.mkdir(parents=True, exist_ok=True)

NAVY = "#1B263B"
MUTED = "#5A6577"
BLUE = "#1E5BB8"
CRIMSON = "#C23B35"
GREEN = "#1E7B4C"
AMBER = "#C97A00"
PURPLE = "#6D3FA8"
TEAL = "#0E7490"
PAPER = "#FAF7F0"

plt.rcParams["font.sans-serif"] = "Segoe UI"
plt.rcParams["axes.edgecolor"] = "#B8B0A0"


def save_hero_network():
    """Slide 1: Clean multimodal hub-and-network vector illustration connecting 6 themes."""
    fig, ax = plt.subplots(figsize=(6.4, 4.6), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(-3.2, 3.2)
    ax.set_ylim(-2.3, 2.3)
    ax.axis("off")

    # Outer soft orbit ring
    orb = Circle((0, 0), 1.62, fill=False, edgecolor="#CFC6B4", linewidth=2.0, linestyle="--")
    ax.add_patch(orb)

    # Center Viksit Bharat 2047 medallion
    core = Circle((0, 0), 0.72, facecolor="#FFFFFF", edgecolor=BLUE, linewidth=3.2, zorder=5)
    ax.add_patch(core)
    ax.text(0, 0.14, "INDIA", ha="center", va="center", fontsize=11, fontweight="bold", color=MUTED, zorder=6)
    ax.text(0, -0.14, "2047", ha="center", va="center", fontsize=19, fontweight="bold", color=BLUE, zorder=6)

    nodes = [
        (90, "₹ Capex", BLUE),
        (30, "Private\nCapital", PURPLE),
        (-30, "Roads\n& Rail", GREEN),
        (-90, "Ports &\nAviation", TEAL),
        (-150, "Power &\nClean Grid", AMBER),
        (150, "DPI &\nSpace", CRIMSON),
    ]
    for deg, lbl, col in nodes:
        rad = np.deg2rad(deg)
        nx, ny = 1.65 * np.cos(rad), 1.45 * np.sin(rad)
        ax.plot([0, nx], [0, ny], color="#9AA5B4", linewidth=2.0, zorder=2)
        badge = FancyBboxPatch(
            (nx - 0.56, ny - 0.34), 1.12, 0.68,
            boxstyle="round,pad=0.05,rounding_size=0.14",
            facecolor="#FFFFFF", edgecolor=col, linewidth=2.4, zorder=4
        )
        ax.add_patch(badge)
        ax.text(nx, ny, lbl, ha="center", va="center", fontsize=9.5, fontweight="bold", color=col, zorder=6)

    plt.tight_layout(pad=0.1)
    plt.savefig(ASSETS_DIR / "hero_network.png", transparent=True)
    plt.close()


def save_friction_funnel():
    """Slide 4: Execution leaks eroding ₹11.21L cr capex into lower output + Lifecycle fix."""
    fig, ax = plt.subplots(figsize=(11.5, 3.9), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 11.5)
    ax.set_ylim(0, 4.0)
    ax.axis("off")

    # Left input block
    inp = FancyBboxPatch((0.2, 1.35), 2.3, 1.45, boxstyle="round,pad=0.06,rounding_size=0.18",
                         facecolor="#EEF4FC", edgecolor=BLUE, linewidth=2.5)
    ax.add_patch(inp)
    ax.text(1.35, 2.25, "₹11.21L Cr", ha="center", va="center", fontsize=17, fontweight="bold", color=BLUE)
    ax.text(1.35, 1.72, "Union Outlay", ha="center", va="center", fontsize=10.5, fontweight="bold", color=NAVY)

    # Central pipeline track narrowing due to leaks
    pipe = Polygon([[2.6, 2.55], [7.8, 2.30], [7.8, 1.85], [2.6, 1.60]], closed=True,
                   facecolor="#EAE4D7", edgecolor=NAVY, linewidth=1.8)
    ax.add_patch(pipe)
    ax.text(5.2, 2.08, "2.5x – 3.5x Potential Erosion", ha="center", va="center", fontsize=11, fontweight="bold", color=NAVY)

    leaks = [
        (3.2, "Weak\nFeasibility"),
        (4.5, "Flawed\nDPRs"),
        (5.8, "Rigid L1\nBids"),
        (7.1, "Arbitration\nDelays"),
    ]
    for lx, ltxt in leaks:
        ax.annotate("", xy=(lx, 0.72), xytext=(lx, 1.62),
                    arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=2.8))
        pill = FancyBboxPatch((lx - 0.56, 0.12), 1.12, 0.60, boxstyle="round,pad=0.04,rounding_size=0.12",
                              facecolor="#FDF2F2", edgecolor=CRIMSON, linewidth=1.8)
        ax.add_patch(pill)
        ax.text(lx, 0.42, ltxt, ha="center", va="center", fontsize=8.8, fontweight="bold", color=CRIMSON)

    # Top fix banner pointing to sealing the leaks
    fix = FancyBboxPatch((3.1, 3.05), 4.4, 0.72, boxstyle="round,pad=0.05,rounding_size=0.15",
                         facecolor="#ECF7FA", edgecolor=TEAL, linewidth=2.2)
    ax.add_patch(fix)
    ax.text(5.3, 3.41, "FIX: Lifecycle Costing  •  Standard Contracts  •  Fast Disputes",
            ha="center", va="center", fontsize=9.8, fontweight="bold", color=TEAL)

    # Right actual output block
    out = FancyBboxPatch((8.1, 1.35), 3.1, 1.45, boxstyle="round,pad=0.06,rounding_size=0.18",
                         facecolor="#EDF7F1", edgecolor=GREEN, linewidth=2.5)
    ax.add_patch(out)
    ax.text(9.65, 2.25, "On-Time Capacity", ha="center", va="center", fontsize=14, fontweight="bold", color=GREEN)
    ax.text(9.65, 1.72, "Only if friction seals hold", ha="center", va="center", fontsize=10, color=NAVY)

    ax.annotate("", xy=(8.05, 2.08), xytext=(7.80, 2.08),
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=3.0))

    plt.tight_layout(pad=0.1)
    plt.savefig(ASSETS_DIR / "friction_funnel.png", transparent=True)
    plt.close()


def save_diminishing_returns_curve():
    """Slide 5: Diminishing marginal returns of public capex scaling."""
    fig, ax = plt.subplots(figsize=(5.8, 3.5), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    x = np.linspace(0.5, 12.2, 200)
    y = 3.6 * np.log1p(x * 0.65)
    ax.plot(x, y, color=PURPLE, linewidth=3.8)
    ax.fill_between(x, 0, y, color=PURPLE, alpha=0.11)

    x1, y1 = 2.8, 3.6 * np.log1p(2.8 * 0.65)
    x2, y2 = 11.21, 3.6 * np.log1p(11.21 * 0.65)
    ax.scatter([x1], [y1], s=140, color=GREEN, zorder=5, edgecolors=NAVY, linewidths=1.6)
    ax.scatter([x2], [y2], s=140, color=CRIMSON, zorder=5, edgecolors=NAVY, linewidths=1.6)

    ax.annotate("2013 NIPFP Study\n(~₹3L Cr)\nSteep Slope", xy=(x1, y1), xytext=(1.0, y1 + 1.9),
                fontsize=9.5, fontweight="bold", color=GREEN,
                arrowprops=dict(arrowstyle="->", color=GREEN, lw=1.8))
    ax.annotate("FY26 Scale\n(₹11.21L Cr)\nScreening Decisive!", xy=(x2, y2), xytext=(7.55, y2 - 3.15),
                fontsize=9.5, fontweight="bold", color=CRIMSON,
                arrowprops=dict(arrowstyle="->", color=CRIMSON, lw=1.8))

    ax.set_xlabel("Central Capex Scale (₹ Lakh Crore)", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_ylabel("Marginal GDP Gain", fontsize=10, fontweight="bold", color=NAVY)
    ax.set_xticks([3, 6, 9, 11.2])
    ax.set_xticklabels(["₹3L", "₹6L", "₹9L", "₹11.2L"], fontsize=9.5, color=NAVY)
    ax.set_yticks([])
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
    cols = [BLUE, AMBER, CRIMSON]
    bars = ax.barh(cats[::-1], vals[::-1], color=cols[::-1], height=0.50, edgecolor=NAVY, linewidth=1.2)
    lbls = ["High Mandate", "Tight Deficits", "₹11.21L Cr Load"]
    for b, t, c in zip(bars, lbls, cols[::-1]):
        ax.text(b.get_width() + 0.3, b.get_y() + b.get_height()/2, t,
                va="center", fontsize=10, fontweight="bold", color=c)
    ax.set_xlim(0, 17.5)
    ax.set_xticks([])
    ax.tick_params(axis="y", labelsize=10, colors=NAVY)
    for sp in ["top", "right", "bottom"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_federalism_gap.png", transparent=True)
    plt.close()


def save_bridge_paradox():
    """Slide 9: Greenfield unfinished gap vs Brownfield smooth expressway."""
    fig, ax = plt.subplots(figsize=(11.6, 3.6), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)
    ax.set_xlim(0, 11.6)
    ax.set_ylim(0, 3.6)
    ax.axis("off")

    # Left: Greenfield Gap
    lbox = FancyBboxPatch((0.2, 0.2), 5.3, 3.2, boxstyle="round,pad=0.05,rounding_size=0.16",
                          facecolor="#FDF2F2", edgecolor=CRIMSON, linewidth=2.2)
    ax.add_patch(lbox)
    ax.text(2.85, 3.05, "GREENFIELD: UNBUILT RISK GAP", ha="center", fontsize=12, fontweight="bold", color=CRIMSON)
    # Broken bridge piers
    for px in [0.9, 2.3, 3.8]:
        ax.add_patch(FancyBboxPatch((px, 0.85), 0.55, 1.25, boxstyle="round,pad=0.02,rounding_size=0.04",
                                    facecolor="#8C96A4", edgecolor=NAVY, linewidth=1.3))
    ax.plot([0.55, 2.1], [2.15, 2.15], color=NAVY, linewidth=6)
    ax.plot([3.5, 4.95], [2.15, 2.15], color=NAVY, linewidth=6)
    ax.text(2.8, 2.35, "X  Risk Gap", ha="center", fontsize=11, fontweight="bold", color=CRIMSON)
    ax.text(2.85, 0.50, "Land  •  Clearances  •  Utilities  →  Stuck on Banks",
            ha="center", fontsize=9.8, fontweight="bold", color=CRIMSON)

    # Right: Brownfield Express Bridge
    rbox = FancyBboxPatch((6.1, 0.2), 5.3, 3.2, boxstyle="round,pad=0.05,rounding_size=0.16",
                          facecolor="#EDF7F1", edgecolor=GREEN, linewidth=2.2)
    ax.add_patch(rbox)
    ax.text(8.75, 3.05, "BROWNFIELD: OPERATIONAL & DE-RISKED", ha="center", fontsize=12, fontweight="bold", color=GREEN)
    # Complete viaduct
    for px in [6.9, 8.5, 10.1]:
        ax.add_patch(FancyBboxPatch((px, 0.90), 0.45, 1.20, boxstyle="round,pad=0.02,rounding_size=0.04",
                                    facecolor=TEAL, edgecolor=NAVY, linewidth=1.3))
    ax.plot([6.45, 11.05], [2.15, 2.15], color=GREEN, linewidth=8)
    ax.text(8.75, 2.48, "Steady Cash Flows", ha="center", fontsize=11, fontweight="bold", color=GREEN)
    ax.text(8.75, 0.50, "Pensions  •  Insurers  •  InvITs Flood In",
            ha="center", fontsize=9.8, fontweight="bold", color=GREEN)

    plt.tight_layout(pad=0.05)
    plt.savefig(ASSETS_DIR / "bridge_paradox.png", transparent=True)
    plt.close()


def save_modal_ppp_scale():
    """Slide 14: Exact proportional comparison of Road vs Rail PPPs (₹ Lakh Crore)."""
    fig, ax = plt.subplots(figsize=(11.2, 4.0), dpi=300)
    fig.patch.set_alpha(0.0)
    ax.patch.set_alpha(0.0)

    labels = [
        "All Rail PPPs\n(18 Done + 7 Live)",
        "Roads Monetised\n(ToT / InvITs)",
        "Rail Annual Budget\n(FY26 BE)",
        "Roads 3-Yr\nPPP Pipeline",
    ]
    vals = [0.33, 1.52, 2.65, 8.30]
    cols = [CRIMSON, TEAL, AMBER, GREEN]
    bars = ax.barh(labels, vals, height=0.54, color=cols, edgecolor=NAVY, linewidth=1.3)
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
    ax.tick_params(axis="y", labelsize=10.8, colors=NAVY)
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
    cols = [AMBER, BLUE, CRIMSON]
    bars = ax.bar(labels, scores, width=0.46, color=cols, edgecolor=NAVY, linewidth=1.2)
    tags = ["Overcharged\n(Coal/Cement)", "Sticky\nSubsidy", "Crowded Out\n(12% Ratio)"]
    for b, t, c in zip(bars, tags, cols):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.35, t,
                ha="center", va="bottom", fontsize=9.5, fontweight="bold", color=c)
    ax.annotate("", xy=(1, 4.3), xytext=(0, 8.2),
                arrowprops=dict(arrowstyle="->", connectionstyle="arc3,rad=-0.28", color=CRIMSON, lw=2.5))
    ax.text(0.88, 7.95, "Cross-Subsidy", fontsize=9.8, fontweight="bold", color=CRIMSON, ha="center")
    ax.set_ylim(0, 11.4)
    ax.set_yticks([])
    ax.tick_params(axis="x", labelsize=10, colors=NAVY)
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
    cols = [AMBER, TEAL, NAVY]
    bars = ax.barh(countries[::-1], vis_vals[::-1], color=cols[::-1], height=0.52, edgecolor=NAVY, linewidth=1.1)
    true_txt = ["47.35 / M (Mature Hubs)", "0.39 / M  (3.5× India)", "0.11 / M  (Huge Headroom)"]
    for b, txt, c in zip(bars, true_txt, cols[::-1]):
        ax.text(b.get_width() + 0.25, b.get_y() + b.get_height()/2, txt,
                va="center", fontsize=10, fontweight="bold", color=c)
    ax.set_xlim(0, 15.2)
    ax.set_xticks([])
    ax.tick_params(axis="y", labelsize=11, colors=NAVY)
    for sp in ["top", "right", "bottom"]:
        ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_airport_density.png", transparent=True)
    plt.close()


def save_waterway_and_kochi():
    """Slide 18: 8x IWT surge bars + 1/10th Kochi cost comparison."""
    # Left: IWT 8x
    fig, ax = plt.subplots(figsize=(5.4, 3.3), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0)
    bars = ax.bar(["2013–14", "2024–25"], [18, 146], width=0.45, color=["#64748B", BLUE], edgecolor=NAVY, linewidth=1.3)
    for b, lbl in zip(bars, ["18 MMT", "146 MMT (8×!)"]):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 5, lbl, ha="center", fontsize=11, fontweight="bold", color=NAVY)
    ax.set_ylim(0, 180); ax.set_yticks([]); ax.tick_params(axis="x", labelsize=11, colors=NAVY)
    for sp in ["top", "right", "left"]: ax.spines[sp].set_visible(False)
    plt.tight_layout()
    plt.savefig(ASSETS_DIR / "chart_iwt_surge.png", transparent=True)
    plt.close()

    # Right: 10x Elevated Rail vs 1x Kochi Water Metro
    fig, ax = plt.subplots(figsize=(5.4, 3.3), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0)
    bars = ax.bar(["Elevated Rail\nMetro", "Kochi Water\nMetro (78 km)"], [10.0, 1.0], width=0.45, color=[CRIMSON, GREEN], edgecolor=NAVY, linewidth=1.3)
    for b, lbl, col in zip(bars, ["10× Capex", "~1/10th Cost (₹819 Cr)"], [CRIMSON, GREEN]):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.4, lbl, ha="center", fontsize=10.5, fontweight="bold", color=col)
    ax.set_ylim(0, 12.2); ax.set_yticks([]); ax.tick_params(axis="x", labelsize=10.5, colors=NAVY)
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
    cols = [GREEN, AMBER, CRIMSON]
    bars = ax.bar(cats, vals, width=0.50, color=cols, edgecolor=NAVY, linewidth=1.3)
    labels = ["+₹2,701 Cr\n(Just 0.37% of Debt!)", "₹6.47 Lakh Cr", "₹7.26 Lakh Cr"]
    for b, lbl, c in zip(bars, labels, cols):
        ax.text(b.get_x() + b.get_width()/2, b.get_height() + 0.25, lbl,
                ha="center", va="bottom", fontsize=10.5, fontweight="bold", color=c)
    ax.set_ylim(0, 8.9)
    ax.set_yticks([])
    ax.tick_params(axis="x", labelsize=10.5, colors=NAVY)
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

    b1 = FancyBboxPatch((0.2, 0.35), 3.3, 1.50, boxstyle="round,pad=0.05,rounding_size=0.16",
                        facecolor="#EDF7F1", edgecolor=GREEN, linewidth=2.2)
    ax.add_patch(b1)
    ax.text(1.85, 1.32, "+173% Clean Gen", ha="center", fontsize=13.5, fontweight="bold", color=GREEN)
    ax.text(1.85, 0.78, "50% RE Capacity Milestone", ha="center", fontsize=10, color=NAVY)

    ax.annotate("", xy=(4.15, 1.1), xytext=(3.60, 1.1), arrowprops=dict(arrowstyle="->", color=NAVY, lw=3))

    b2 = FancyBboxPatch((4.20, 0.55), 3.0, 1.10, boxstyle="round,pad=0.05,rounding_size=0.14",
                        facecolor="#FDF2F2", edgecolor=CRIMSON, linewidth=2.5)
    ax.add_patch(b2)
    ax.text(5.70, 1.24, "-29% Grid Lines!", ha="center", fontsize=13.5, fontweight="bold", color=CRIMSON)
    ax.text(5.70, 0.80, "Transmission Pinch (BESS Urgent)", ha="center", fontsize=9.5, fontweight="bold", color=CRIMSON)

    ax.annotate("", xy=(7.85, 1.1), xytext=(7.30, 1.1), arrowprops=dict(arrowstyle="->", color=NAVY, lw=3))

    b3 = FancyBboxPatch((7.90, 0.35), 3.3, 1.50, boxstyle="round,pad=0.05,rounding_size=0.16",
                        facecolor="#FFF8EB", edgecolor=AMBER, linewidth=2.2)
    ax.add_patch(b3)
    ax.text(9.55, 1.32, "4 GW AI Load (2030)", ha="center", fontsize=13.5, fontweight="bold", color=AMBER)
    ax.text(9.55, 0.78, "3× Data Centre Surge", ha="center", fontsize=10, color=NAVY)

    plt.tight_layout(pad=0.05)
    plt.savefig(ASSETS_DIR / "chart_grid_squeeze.png", transparent=True)
    plt.close()


def save_sector_icons():
    """Slide 27: Minimal geometric flat icons for Water, Tourism & Space."""
    # Water droplet
    fig, ax = plt.subplots(figsize=(2.2, 1.8), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0); ax.set_xlim(-1.2, 1.2); ax.set_ylim(-1.1, 1.1); ax.axis("off")
    t = np.linspace(0, 2*np.pi, 200)
    # Teardrop curve
    x = 0.62 * np.sin(t) * (np.sin(t/2)**1.2) * 1.4
    y = -0.68 * np.cos(t)
    ax.fill(x, y + 0.1, color=TEAL, alpha=0.88, edgecolor=NAVY, linewidth=2)
    ax.plot([-0.9, -0.45, 0.0, 0.45, 0.9], [-0.82, -0.74, -0.82, -0.74, -0.82], color=BLUE, linewidth=2.8)
    plt.savefig(ASSETS_DIR / "icon_water.png", transparent=True); plt.close()

    # Heritage arch
    fig, ax = plt.subplots(figsize=(2.2, 1.8), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0); ax.set_xlim(-1.2, 1.2); ax.set_ylim(-1.1, 1.1); ax.axis("off")
    dome = Wedge((0, 0.0), 0.75, 0, 180, facecolor=AMBER, edgecolor=NAVY, linewidth=2)
    ax.add_patch(dome)
    ax.add_patch(mpatches.Rectangle((-0.82, -0.85), 1.64, 0.85, facecolor="#FFF8EB", edgecolor=NAVY, linewidth=2))
    arch = Wedge((0, -0.85), 0.42, 0, 180, facecolor=AMBER, edgecolor=NAVY, linewidth=1.8)
    ax.add_patch(arch)
    ax.plot([0, 0], [0.75, 1.02], color=NAVY, linewidth=2.5)
    plt.savefig(ASSETS_DIR / "icon_tourism.png", transparent=True); plt.close()

    # Orbital rocket
    fig, ax = plt.subplots(figsize=(2.2, 1.8), dpi=300)
    fig.patch.set_alpha(0.0); ax.patch.set_alpha(0.0); ax.set_xlim(-1.2, 1.2); ax.set_ylim(-1.1, 1.1); ax.axis("off")
    orbit = Circle((0, -0.1), 0.85, fill=False, edgecolor=PURPLE, linewidth=2.0, linestyle="--")
    ax.add_patch(orbit)
    body = Polygon([[0, 0.92], [0.28, 0.15], [0.22, -0.60], [-0.22, -0.60], [-0.28, 0.15]],
                   closed=True, facecolor=PURPLE, edgecolor=NAVY, linewidth=2)
    ax.add_patch(body)
    win = Circle((0, 0.12), 0.12, facecolor="#FFFFFF", edgecolor=NAVY, linewidth=1.5)
    ax.add_patch(win)
    flame = Polygon([[-0.15, -0.60], [0, -0.96], [0.15, -0.60]], closed=True, facecolor=AMBER, edgecolor=CRIMSON, linewidth=1.4)
    ax.add_patch(flame)
    plt.savefig(ASSETS_DIR / "icon_space.png", transparent=True); plt.close()


if __name__ == "__main__":
    save_hero_network()
    save_friction_funnel()
    save_diminishing_returns_curve()
    save_federalism_balance()
    save_bridge_paradox()
    save_modal_ppp_scale()
    save_rail_cross_subsidy()
    save_airport_density()
    save_waterway_and_kochi()
    save_discom_stock_vs_flow()
    save_grid_squeeze()
    # Keep bespoke transparent triptych icons if already present in assets/
    if not all((ASSETS_DIR / f).exists() for f in ("icon_water.png", "icon_tourism.png", "icon_space.png")):
        save_sector_icons()
    print("Generated all minimal visual graphics cleanly in", ASSETS_DIR)
