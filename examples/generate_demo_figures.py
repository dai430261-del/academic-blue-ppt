# -*- coding: utf-8 -*-
"""
Generate clean, publication-grade scientific figures for the TONIC / SpaceCat
academic PPT replica example.
"""

from pathlib import Path
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches

plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = Path(__file__).resolve().parent / "assets"
OUT_DIR.mkdir(parents=True, exist_ok=True)


def make_fig_1e():
    rng = np.random.default_rng(42)
    fig = plt.figure(figsize=(12.2, 3.85), dpi=240, facecolor="white")
    gs = fig.add_gridspec(1, 5, width_ratios=[1.0, 1.0, 1.0, 1.0, 1.25], wspace=0.06, left=0.02, right=0.98, top=0.88, bottom=0.06)

    n = 950
    x = rng.uniform(0, 1, n)
    y = rng.uniform(0, 1, n)
    # Create spatial cancer core vs stroma pattern
    tumor_mask = ((x - 0.52) ** 2 + (y - 0.48) ** 2) < 0.14
    border_mask = (((x - 0.52) ** 2 + (y - 0.48) ** 2) >= 0.11) & (((x - 0.52) ** 2 + (y - 0.48) ** 2) < 0.18)

    lineage_colors = np.where(tumor_mask, "#D92B2B", "#3A86FF")
    sub_idx = rng.random(n)
    lineage_colors = np.where((~tumor_mask) & (sub_idx < 0.25), "#F4A261", lineage_colors)
    lineage_colors = np.where((~tumor_mask) & (sub_idx >= 0.25) & (sub_idx < 0.45), "#9B5DE5", lineage_colors)
    lineage_colors = np.where((~tumor_mask) & (sub_idx >= 0.45) & (sub_idx < 0.60), "#90BE6D", lineage_colors)

    titles = ["Full FOV", "Color overlay", "Cell lineage", "Compartment"]
    for idx, ttl in enumerate(titles):
        ax = fig.add_subplot(gs[0, idx])
        ax.set_title(ttl, fontsize=11, fontweight="bold", color="#1A2436", pad=6)
        ax.set_xticks([])
        ax.set_yticks([])
        for sp in ax.spines.values():
            sp.set_edgecolor("#CBD5E1")
            sp.set_linewidth(0.8)

        if idx == 0:
            ax.set_facecolor("#0A0E17")
            ax.scatter(x, y, s=5, c=rng.choice(["#E2E8F0", "#64748B", "#CBD5E1"], n), alpha=0.85, linewidths=0)
            ax.text(0.05, 0.92, "Nuc", color="white", fontsize=8.5, fontweight="bold")
        elif idx == 1:
            ax.set_facecolor("#0B1020")
            c_ov = np.where(tumor_mask, "#E63946", "#38BDF8")
            c_ov = np.where(border_mask, "#FACC15", c_ov)
            ax.scatter(x, y, s=5.5, c=c_ov, alpha=0.88, linewidths=0)
            ax.text(0.04, 0.92, "Ki67  PanCK  CD45  SMA", color="#F8FAFC", fontsize=7.5, fontweight="bold")
        elif idx == 2:
            ax.set_facecolor("#F8FAFC")
            ax.scatter(x, y, s=6.5, c=lineage_colors, alpha=0.92, linewidths=0)
        elif idx == 3:
            ax.set_facecolor("#F8FAFC")
            comp_c = np.where(tumor_mask, "#7B2CBF", "#4CC9F0")
            comp_c = np.where(border_mask & (~tumor_mask), "#F72585", comp_c)
            comp_c = np.where(border_mask & tumor_mask, "#4361EE", comp_c)
            ax.scatter(x, y, s=6.5, c=comp_c, alpha=0.92, linewidths=0)

    ax_leg = fig.add_subplot(gs[0, 4])
    ax_leg.axis("off")
    lineages = [
        ("B", "#90BE6D"), ("Cancer", "#D92B2B"), ("Granulocyte", "#F4A261"),
        ("Mono Mac", "#9B5DE5"), ("NK", "#F77F00"), ("Other", "#94A3B8"),
        ("Stroma", "#E2E8F0"), ("T", "#3A86FF"),
    ]
    comps = [
        ("Stroma core", "#4CC9F0"), ("Stroma border", "#F72585"),
        ("Cancer border", "#4361EE"), ("Cancer core", "#7B2CBF"),
    ]
    yy = 0.95
    for lbl, col in lineages:
        ax_leg.add_patch(patches.Rectangle((0.04, yy - 0.04), 0.09, 0.055, facecolor=col, edgecolor="#94A3B8", linewidth=0.4))
        ax_leg.text(0.16, yy - 0.012, lbl, fontsize=8.5, va="center", color="#1E293B")
        yy -= 0.11

    yy = 0.56
    for lbl, col in comps:
        ax_leg.add_patch(patches.Rectangle((0.52, yy - 0.04), 0.09, 0.055, facecolor=col, edgecolor="#94A3B8", linewidth=0.4))
        ax_leg.text(0.64, yy - 0.012, lbl, fontsize=8.5, va="center", color="#1E293B")
        yy -= 0.11

    fig.savefig(OUT_DIR / "fig_1e_regions.png", dpi=240)
    plt.close(fig)


def make_fig_1ac():
    fig, ax = plt.subplots(figsize=(7.6, 5.6), dpi=240, facecolor="white")
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 7.6)
    ax.axis("off")

    # Top label a
    ax.text(0.15, 7.25, "a", fontsize=13, fontweight="bold", color="#0F274A")
    ax.text(4.8, 7.15, "TONIC trial", fontsize=11.5, fontweight="bold", color="#0F274A", ha="center")

    def box(x, y, w, h, title, body, fc="#F8FAFC", ec="#94A3B8", tc="#0F274A"):
        p = patches.FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.06,rounding_size=0.12", facecolor=fc, edgecolor=ec, linewidth=1.1)
        ax.add_patch(p)
        ax.text(x + w / 2, y + h - 0.14, title, ha="center", va="top", fontsize=9.0, fontweight="bold", color=tc)
        ax.text(x + w / 2, y + h * 0.34, body, ha="center", va="center", fontsize=7.8, color="#334155", linespacing=1.30)

    # Primary -> Metastatic -> Baseline -> Pre-nivo -> On-nivo
    box(0.4, 5.05, 1.35, 1.15, "Primary", "MIBI (n = 59)", fc="#EEF2F6")
    box(2.5, 5.25, 1.85, 1.45, "Baseline", "MIBI (n = 79)\nRNA (n = 78)\nDNA (n = 75)", fc="#E0F2FE", ec="#38BDF8")
    box(4.8, 5.25, 1.85, 1.45, "Pre-nivo", "MIBI (n = 70)\nRNA (n = 68)\nDNA (n = 75)", fc="#E0F2FE", ec="#38BDF8")
    box(7.3, 5.25, 1.95, 1.45, "On-nivo", "MIBI (n = 62)\nRNA (n = 53)\nDNA (n = 69)", fc="#FEF3C7", ec="#F59E0B")

    # Arrows
    ax.annotate("", xy=(2.45, 5.95), xytext=(1.82, 5.65), arrowprops=dict(arrowstyle="->", lw=1.4, color="#475569"))
    ax.text(2.12, 6.22, "Metastatic", fontsize=7.5, color="#475569", ha="center")
    ax.annotate("", xy=(4.75, 5.95), xytext=(4.42, 5.95), arrowprops=dict(arrowstyle="->", lw=1.4, color="#475569"))
    ax.annotate("", xy=(7.25, 5.95), xytext=(6.72, 5.95), arrowprops=dict(arrowstyle="->", lw=1.4, color="#475569"))

    # Timeline axis
    ax.plot([2.5, 9.25], [4.55, 4.55], color="#334155", lw=1.3)
    for xp, lbl in [(3.4, "0 weeks"), (5.7, "2 weeks\n(Induction)"), (8.25, "6 weeks\n(3 cycles anti-PD-1)")]:
        ax.plot([xp, xp], [4.47, 4.63], color="#334155", lw=1.3)
        ax.text(xp, 4.18, lbl, ha="center", va="top", fontsize=7.8, color="#334155")

    # Divider
    ax.plot([0.2, 9.8], [3.50, 3.50], color="#E2E8F0", lw=1.0)
    ax.text(0.15, 3.20, "c", fontsize=13, fontweight="bold", color="#0F274A")

    box(0.4, 1.05, 2.0, 1.75, "103 patients", "4 longitudinal\ntime points\n(270 samples)", fc="#F8FAFC", ec="#94A3B8")
    box(3.1, 1.25, 2.1, 1.35, "620 FOVs", "Multiplexed MIBI\n40+ protein markers", fc="#EFF6FF", ec="#60A5FA")
    box(5.9, 2.18, 3.65, 0.86, "903 SpaceCat TME features", "Cell density, ratio, functional, spatial", fc="#DBEAFE", ec="#2563EB", tc="#1E3A8A")
    box(5.9, 1.13, 3.65, 0.86, "152 RNA signatures", "Transcriptomic immune pathways", fc="#F1F5F9", ec="#94A3B8")
    box(5.9, 0.08, 3.65, 0.86, "290 genomic alterations", "WES mutation & CNA profiling", fc="#F1F5F9", ec="#94A3B8")

    ax.annotate("", xy=(3.05, 1.92), xytext=(2.48, 1.92), arrowprops=dict(arrowstyle="->", lw=1.5, color="#1E5CC6"))
    for yy in (2.61, 1.56, 0.51):
        ax.annotate("", xy=(5.84, yy), xytext=(5.26, 1.92), arrowprops=dict(arrowstyle="->", lw=1.3, color="#475569"))

    fig.savefig(OUT_DIR / "fig_1ac_tonic.png", dpi=240)
    plt.close(fig)


def make_fig_2a():
    rng = np.random.default_rng(7)
    fig = plt.figure(figsize=(8.2, 5.8), dpi=240, facecolor="white")
    gs = fig.add_gridspec(3, 4, hspace=0.22, wspace=0.10, left=0.04, right=0.98, top=0.90, bottom=0.05)

    col_titles = ["Cell abundance", "Functional marker\npositivity", "Cell-cell\ninteractions", "Compartment\ndiversity"]
    cmaps = [
        ["#E63946", "#3A86FF", "#9B5DE5"],
        ["#06D6A0", "#EF476F", "#FFD166"],
        ["#118AB2", "#F77F00", "#8338EC"],
        ["#4CC9F0", "#F72585", "#7B2CBF"],
    ]
    for r in range(3):
        for c in range(4):
            ax = fig.add_subplot(gs[r, c])
            if r == 0:
                ax.set_title(col_titles[c], fontsize=9.5, fontweight="bold", color="#0F274A", pad=6)
            ax.set_xticks([])
            ax.set_yticks([])
            for sp in ax.spines.values():
                sp.set_edgecolor("#CBD5E1")
                sp.set_linewidth(0.8)

            n = 260
            x = rng.uniform(0, 1, n)
            y = rng.uniform(0, 1, n)
            if r == 0:
                ax.set_facecolor("#0F172A")
                cols = rng.choice([cmaps[c][0], cmaps[c][1], "#E2E8F0"], n, p=[0.35, 0.35, 0.30])
                ax.scatter(x, y, s=6, c=cols, alpha=0.9, linewidths=0)
            elif r == 1:
                ax.set_facecolor("#F8FAFC")
                mask = ((x - 0.5) ** 2 + (y - 0.5) ** 2) < 0.12
                cols = np.where(mask, cmaps[c][0], cmaps[c][1])
                ax.scatter(x, y, s=7, c=cols, alpha=0.88, linewidths=0)
            else:
                ax.set_facecolor("#F8FAFC")
                # Bar summary mini-plot
                bars = rng.uniform(0.3, 0.95, 4)
                ax.bar([0.2, 0.4, 0.6, 0.8], bars, width=0.14, color=[cmaps[c][0], cmaps[c][1], cmaps[c][2], "#64748B"])
                ax.set_xlim(0.05, 0.95)
                ax.set_ylim(0, 1.1)

    fig.savefig(OUT_DIR / "fig_2a_spacecat.png", dpi=240)
    plt.close(fig)


def make_fig_ext2e():
    fig, ax = plt.subplots(figsize=(6.2, 3.85), dpi=240, facecolor="white")
    tps = ["Primary", "Baseline", "Pre-nivo", "On-nivo"]
    x = np.arange(len(tps))
    series = [
        ("Total cells", [2800, 2650, 2720, 2600], "#0F172A", 2.0),
        ("Cancer", [1350, 1280, 1300, 1180], "#D92B2B", 1.7),
        ("Stroma", [620, 580, 610, 590], "#64748B", 1.5),
        ("T", [280, 220, 260, 340], "#1E5CC6", 1.9),
        ("Mono Mac", [210, 200, 220, 235], "#9B5DE5", 1.5),
        ("Other", [110, 95, 105, 100], "#94A3B8", 1.3),
        ("Granulocyte", [35, 32, 38, 41], "#F4A261", 1.3),
        ("B", [24, 18, 22, 26], "#90BE6D", 1.3),
        ("NK", [12, 10, 11, 13], "#F77F00", 1.3),
    ]
    for name, vals, col, lw in series:
        ax.plot(x, vals, marker="o", markersize=4.5, lw=lw, color=col, label=name)
    ax.set_yscale("log")
    ax.set_ylim(5, 5000)
    ax.set_xticks(x)
    ax.set_xticklabels(tps, fontsize=9.5, fontweight="bold", color="#1E293B")
    ax.set_ylabel("Mean cell count per FOV (log)", fontsize=9.5, color="#334155")
    ax.set_title("Cell counts over time", fontsize=11, fontweight="bold", color="#0F274A", pad=8)
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.legend(loc="center left", bbox_to_anchor=(1.01, 0.5), frameon=False, fontsize=8.0)
    fig.tight_layout()
    fig.savefig(OUT_DIR / "fig_ext2e_counts.png", dpi=240)
    plt.close(fig)


def make_fig_ext5bd():
    rng = np.random.default_rng(19)
    fig, axes = plt.subplots(1, 3, figsize=(6.8, 3.85), dpi=240, facecolor="white")
    panels = [
        ("T / Cancer ratio\nstroma border", [0.42, 0.78], "p = 0.008", (0, 1.5)),
        ("CD45RO+ proportion\n(stroma border)", [0.51, 0.55], "n.s.", (0.1, 0.9)),
        ("Mac Other\nneighbors diversity", [0.62, 0.64], "n.s.", (0.2, 1.0)),
    ]
    for ax, (ttl, means, ptxt, ylim) in zip(axes, panels):
        b_vals = rng.normal(means[0], 0.14, 38)
        o_vals = rng.normal(means[1], 0.16, 34)
        bp = ax.boxplot([b_vals, o_vals], positions=[0, 1], widths=0.45, patch_artist=True,
                        medianprops=dict(color="#0F274A", lw=1.6), boxprops=dict(lw=1.0, edgecolor="#334155"),
                        whiskerprops=dict(color="#475569"), capprops=dict(color="#475569"), showfliers=False)
        bp["boxes"][0].set_facecolor("#CBD5E1")
        bp["boxes"][1].set_facecolor("#60A5FA")
        ax.scatter(rng.normal(0, 0.06, len(b_vals)), b_vals, s=8, color="#475569", alpha=0.55)
        ax.scatter(rng.normal(1, 0.06, len(o_vals)), o_vals, s=8, color="#1D4ED8", alpha=0.6)
        ax.set_xticks([0, 1])
        ax.set_xticklabels(["Baseline", "On-nivo"], fontsize=8.5, color="#1E293B")
        ax.set_ylim(*ylim)
        ax.set_title(ttl, fontsize=9.0, fontweight="bold", color="#0F274A", pad=8)
        ax.text(0.5, ylim[1] * 0.92, ptxt, ha="center", fontsize=8.5, fontweight="bold",
                color="#1E5CC6" if "p" in ptxt else "#64748B")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)
        ax.grid(axis="y", linestyle="--", alpha=0.35)
    fig.tight_layout()
    fig.savefig(OUT_DIR / "fig_ext5bd_ratios.png", dpi=240)
    plt.close(fig)


def make_fig_3b():
    fig, ax = plt.subplots(figsize=(5.8, 3.85), dpi=240, facecolor="white")
    pairs = [
        ("T / Cancer ratio", 0.99, 0.71, "#1E5CC6"),
        ("T / MonoMac ratio", 0.96, 0.69, "#2563EB"),
        ("NK / Cancer ratio", 0.89, 0.58, "#60A5FA"),
        ("B / Cancer ratio", 0.82, 0.52, "#93C5FD"),
        ("T / Granulocyte ratio", 0.74, 0.44, "#94A3B8"),
    ]
    for lbl, y0, y1, col in pairs:
        ax.plot([0, 1], [y0, y1], marker="o", markersize=6, lw=2.0, color=col)
    ax.text(0.05, 0.99, "0.99 (T/Cancer)", fontsize=8.2, fontweight="bold", color="#1E5CC6", va="center")
    ax.text(0.95, 0.71, "0.71 (T density)", fontsize=8.2, fontweight="bold", color="#0F274A", ha="right", va="bottom")
    ax.text(0.95, 0.66, "0.69 (Cancer)", fontsize=8.2, fontweight="bold", color="#0F274A", ha="right", va="top")

    ax.set_xlim(-0.25, 1.25)
    ax.set_ylim(0.30, 1.08)
    ax.set_xticks([0, 1])
    ax.set_xticklabels(["Cell ratios", "Cell densities"], fontsize=10, fontweight="bold", color="#0F274A")
    ax.set_ylabel("Importance score", fontsize=9.5, color="#334155")
    ax.set_title("Abundance metric comparison", fontsize=11, fontweight="bold", color="#0F274A", pad=8)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.grid(axis="y", linestyle="--", alpha=0.4)
    fig.tight_layout()
    fig.savefig(OUT_DIR / "fig_3b_slope.png", dpi=240)
    plt.close(fig)


def make_fig_3cd():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(6.8, 3.85), dpi=240, facecolor="white", gridspec_kw={"width_ratios": [1.35, 1.0]})
    comps = ["Cancer\nborder", "Stroma\nborder", "Stroma\ncore", "Cancer\ncore"]
    vals1 = [2.4, 2.0, -0.5, -1.6]
    cols1 = ["#1E5CC6", "#60A5FA", "#64748B", "#0F274A"]
    ax1.bar(comps, vals1, color=cols1, width=0.58)
    ax1.axhline(0, color="#334155", lw=0.9)
    ax1.set_ylim(-2.2, 3.0)
    ax1.set_ylabel("Feature enrichment score", fontsize=8.8, color="#334155")
    ax1.set_title("Predictive features defined\nin image compartments", fontsize=9.5, fontweight="bold", color="#0F274A", pad=8)
    ax1.tick_params(axis="x", labelsize=8.0)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)

    cats2 = ["Spatial", "Nonspatial"]
    vals2 = [1.55, -1.55]
    cols2 = ["#1E5CC6", "#64748B"]
    ax2.bar(cats2, vals2, color=cols2, width=0.48)
    ax2.axhline(0, color="#334155", lw=0.9)
    ax2.set_ylim(-2.2, 2.4)
    ax2.set_title("Predictive features\n(spatial vs nonspatial)", fontsize=9.5, fontweight="bold", color="#0F274A", pad=8)
    ax2.tick_params(axis="x", labelsize=9.0)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.grid(axis="y", linestyle="--", alpha=0.35)

    fig.tight_layout()
    fig.savefig(OUT_DIR / "fig_3cd_bars.png", dpi=240)
    plt.close(fig)


if __name__ == "__main__":
    make_fig_1e()
    make_fig_1ac()
    make_fig_2a()
    make_fig_ext2e()
    make_fig_ext5bd()
    make_fig_3b()
    make_fig_3cd()
    print(f"Generated 7 demo figures in {OUT_DIR}")
