"""Generate standalone 600 DPI Figure 2 (Probability Calibration) and Figure 5 (Blind-Test Ablations).

Matches manuscript_ZH.docx Table 2 & Section 3.2/5.1:
- Split into two separate, title-free standalone figures for full-width Word/AIC legibility
- Unified English Times New Roman typography at enlarged print-ready font sizes
- Clean single Percentage (%) Y-axis and symmetric Before/After Probability Calibration panels (Fig 4a)
- Clean Auto-Acceptance Accuracy (%) vs. Error Interception Rate (%) scatter + baseline bar chart (Fig 4b)
- Updated post-rerun ablation metrics (B2 = 58.54%, A2 = 88.08% / 73.35%, A4 = 91.12% / 82.08%)
- Consistent manuscript numbering (A1-A4, B1-B3, S1) without legacy routing/triage jargon

Usage: python plot_fig2_fig5_calibration_and_ablations.py [--output-dir DIRECTORY]
Dependencies: matplotlib, numpy
"""

from argparse import ArgumentParser
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
from matplotlib.legend_handler import HandlerTuple
import numpy as np


SERIF_FONTS = ["Times New Roman", "Liberation Serif", "DejaVu Serif"]


def plot_fig4a(output: Path) -> None:
    raw_labels = ["[0, 0.9)", "[0.9, 0.99)", "[0.99, 0.999)", "[0.999, 0.9999)", "[0.9999, 0.99999)", "[0.99999, 1]"]
    raw_share = [5.2, 4.9, 5.8, 19.2, 47.3, 17.6]
    raw_acc = [35.6, 43.3, 51.4, 70.7, 82.7, 92.1]

    cal_labels = ["[0.00, 0.50)", "[0.50, 0.65)", "[0.65, 0.75)", "[0.75, 0.80)", "[0.80, 0.85)", "[0.85, 0.92)"]
    cal_share = [5.86, 5.95, 9.23, 15.69, 32.01, 31.26]
    cal_acc = [34.17, 45.86, 60.44, 75.39, 79.86, 90.01]
    nom_lo = [0.0, 50.0, 65.0, 75.0, 80.0, 85.0]
    nom_hi = [50.0, 65.0, 75.0, 80.0, 85.0, 92.0]

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.0}):
        fig = plt.figure(figsize=(9.2, 6.9), facecolor="white")
        ax1 = fig.add_axes([1.06 / 9.2, 4.18 / 6.9, 7.88 / 9.2, 2.26 / 6.9])
        ax2 = fig.add_axes([1.06 / 9.2, 0.96 / 6.9, 7.88 / 9.2, 2.26 / 6.9])

        x = np.arange(6)
        # Top panel: Before Probability Calibration
        ax1.set_facecolor("white")
        ax1.set_xlim(-0.5, 5.5)
        ax1.set_ylim(0, 108)
        ax1.set_yticks([0, 25, 50, 75, 100])
        ax1.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=12.4)
        ax1.set_xticks(x)
        ax1.set_xticklabels(raw_labels, fontsize=12.4)
        ax1.set_xlabel("Raw Top-1 \u2212 Top-2 Probability Margin", fontsize=13.8, fontweight="bold", labelpad=6)
        ax1.set_ylabel("Percentage (%)", fontsize=13.8, fontweight="bold")
        ax1.grid(axis="y", color="#E5E7EB", linewidth=0.8)
        ax1.set_title("Before Probability Calibration", loc="left", fontsize=14.0, fontweight="bold", color="#B45309", pad=8)

        bar_colors = ["#FED7AA"] * 3 + ["#FDBA74"] * 3
        ax1.bar(x, raw_share, width=0.48, color=bar_colors, edgecolor="#D55E00", linewidth=1.0, zorder=2)
        ax1.plot(x, raw_acc, color="#D55E00", linewidth=2.3, marker="o", markersize=8.5, markeredgecolor="white", markeredgewidth=1.5, zorder=4)
        for xi, sh, ac in zip(x, raw_share, raw_acc):
            ax1.text(xi, sh - 6 if sh > 15 else sh + 3.5, f"{sh:.1f}%", ha="center", va="center", fontsize=11.8, color="#7C2D12", zorder=5)
            ax1.text(xi, ac + 8, f"{ac:.1f}%", ha="center", va="center", fontsize=12.4, fontweight="bold", color="#9A3412", zorder=5)

        # Bottom panel: After Probability Calibration
        ax2.set_facecolor("white")
        ax2.set_xlim(-0.5, 5.5)
        ax2.set_ylim(0, 108)
        ax2.set_yticks([0, 25, 50, 75, 100])
        ax2.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=12.4)
        ax2.set_xticks(x)
        ax2.set_xticklabels(cal_labels, fontsize=12.4)
        ax2.set_xlabel("Calibrated Top-1 Probability", fontsize=13.8, fontweight="bold", labelpad=6)
        ax2.set_ylabel("Percentage (%)", fontsize=13.8, fontweight="bold")
        ax2.grid(axis="y", color="#E5E7EB", linewidth=0.8)
        ax2.set_title("After Probability Calibration", loc="left", fontsize=14.0, fontweight="bold", color="#0369A1", pad=8)

        for xi, lo, hi in zip(x, nom_lo, nom_hi):
            rect = mpatches.Rectangle((xi - 0.33, lo), 0.66, hi - lo, facecolor="#CBD5E1", alpha=0.37, edgecolor="#64748B", linestyle="--", linewidth=0.9, zorder=1)
            ax2.add_patch(rect)
        ax2.bar(x, cal_share, width=0.48, color="#BAE6FD", edgecolor="#0072B2", linewidth=1.0, zorder=2)
        ax2.plot(x, cal_acc, color="#0072B2", linewidth=2.3, marker="o", markersize=8.5, markeredgecolor="white", markeredgewidth=1.5, zorder=4)
        for xi, sh, ac, hi in zip(x, cal_share, cal_acc, nom_hi):
            ax2.text(xi, sh - 6 if sh > 15 else sh + 3.5, f"{sh:.1f}%", ha="center", va="center", fontsize=11.8, color="#0C4A6E", zorder=5)
            if xi in (1, 2):
                ly = ac - 9.5
            elif xi >= 3:
                ly = max(ac + 8, hi + 6)
            else:
                ly = ac + 8
            ax2.text(xi, ly, f"{ac:.1f}%", ha="center", va="center", fontsize=12.4, fontweight="bold", color="#004E7C", zorder=5)

        h_share = (
            mpatches.Patch(facecolor="#FDBA74", edgecolor="#D55E00"),
            mpatches.Patch(facecolor="#BAE6FD", edgecolor="#0072B2"),
        )
        h_acc = (
            plt.Line2D([0], [0], color="#D55E00", lw=2.1, marker="o", ms=7.0, markeredgecolor="white"),
            plt.Line2D([0], [0], color="#0072B2", lw=2.1, marker="o", ms=7.0, markeredgecolor="white"),
        )
        h_nom = mpatches.Patch(facecolor="#CBD5E1", alpha=0.45, edgecolor="#64748B", linestyle="--")
        fig.legend(
            handles=[h_share, h_acc, h_nom],
            labels=["Sample Proportion (%)", "Empirical OOF Accuracy (%)", "Calibrated Probability Interval"],
            handler_map={tuple: HandlerTuple(ndivide=None, pad=0.4)},
            loc="lower center",
            ncol=3,
            frameon=False,
            fontsize=12.2,
            bbox_to_anchor=(0.54, 0.012),
        )
        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def plot_fig4b(output: Path) -> None:
    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.05}):
        fig = plt.figure(figsize=(9.2, 7.0), facecolor="white")
        ax_top = fig.add_axes([1.04 / 9.2, 2.80 / 7.0, 7.90 / 9.2, 3.98 / 7.0])
        ax_bot = fig.add_axes([3.70 / 9.2, 0.60 / 7.0, 5.24 / 9.2, 1.52 / 7.0])

        # Top scatter plot
        ax_top.set_facecolor("#FAFAFC")
        ax_top.set_xlim(71.5, 86.8)
        ax_top.set_ylim(87.0, 93.0)
        ax_top.set_xticks(range(72, 87, 2))
        ax_top.set_xticklabels([f"{v}%" for v in range(72, 87, 2)], fontsize=12.4)
        ax_top.set_yticks(range(87, 94))
        ax_top.set_yticklabels([f"{v}%" for v in range(87, 94)], fontsize=12.4)
        ax_top.grid(True, color="#E5E7EB", linewidth=0.85)
        ax_top.set_xlabel("Error Interception Rate (%)", fontsize=14.0, fontweight="bold", labelpad=8)
        ax_top.set_ylabel("Auto-Acceptance Accuracy (%)", fontsize=14.0, fontweight="bold", labelpad=8)

        ax_top.plot([83.46, 84.23], [91.81, 92.02], color="#0369A1", linestyle="--", linewidth=1.8, zorder=2)

        # Markers & labels (verified Table 2 values)
        ax_top.scatter([75.96], [87.84], s=115, color="#475569", edgecolor="white", linewidth=1.5, zorder=4)
        ax_top.text(76.25, 87.90, "B3 (Same-Coverage Probability Threshold)", fontsize=12.2, fontweight="bold", color="#1F2937", ha="left", va="center")
        ax_top.text(76.25, 87.60, "87.84% | 75.96%", fontsize=11.4, color="#475569", ha="left", va="center")

        ax_top.scatter([73.35], [88.08], s=145, marker="^", color="#D55E00", edgecolor="white", linewidth=1.3, zorder=4)
        ax_top.text(72.70, 87.73, "A2 (w/o Codebook)", fontsize=12.2, fontweight="bold", color="#1F2937", ha="left", va="center")
        ax_top.text(72.70, 87.43, "88.08% | 73.35%", fontsize=11.4, color="#475569", ha="left", va="center")

        ax_top.scatter([74.73], [89.07], s=145, marker="^", color="#B91C1C", edgecolor="white", linewidth=1.3, zorder=4)
        ax_top.text(75.02, 89.22, "A1 (w/o Probability Calibration)", fontsize=12.2, fontweight="bold", color="#1F2937", ha="left", va="center")
        ax_top.text(75.02, 88.92, "89.07% | 74.73%", fontsize=11.4, color="#475569", ha="left", va="center")

        ax_top.scatter([80.40], [90.70], s=115, marker="s", color="#E69F00", edgecolor="white", linewidth=1.3, zorder=4)
        ax_top.text(80.10, 90.80, "A3 (w/o Historical Confusion)", fontsize=12.2, fontweight="bold", color="#1F2937", ha="right", va="center")
        ax_top.text(80.10, 90.50, "90.70% | 80.40%", fontsize=11.4, color="#475569", ha="right", va="center")

        ax_top.scatter([82.08], [91.12], s=115, marker="s", color="#CC79A7", edgecolor="white", linewidth=1.3, zorder=4)
        ax_top.text(82.38, 91.00, "A4 (w/o Top-5 Similar Cases)", fontsize=12.2, fontweight="bold", color="#1F2937", ha="left", va="center")
        ax_top.text(82.38, 90.70, "91.12% | 82.08%", fontsize=11.4, color="#475569", ha="left", va="center")

        ax_top.scatter([83.46], [91.81], s=135, marker="D", color="#56B4E9", edgecolor="#0C4A6E", linewidth=1.3, zorder=4)
        ax_top.annotate(
            "S1 (\u03C4 = 10.0%)\n91.81% | 83.46%",
            xy=(83.22, 91.81),
            xytext=(82.70, 91.78),
            ha="right",
            va="center",
            fontsize=11.8,
            color="#0369A1",
            fontweight="bold",
            arrowprops=dict(arrowstyle="-", color="#0369A1", lw=0.95),
        )

        ax_top.scatter([84.23], [92.02], s=265, color="#0072B2", edgecolor="white", linewidth=2.0, zorder=5)
        ax_top.scatter([84.23], [92.02], s=42, color="white", zorder=6)
        ax_top.annotate(
            "Multi-Agent System (\u03C4 = 7.5%)\n92.02% | 84.23%",
            xy=(84.08, 92.20),
            xytext=(83.62, 92.54),
            ha="right",
            va="center",
            fontsize=12.0,
            color="#004E7C",
            fontweight="bold",
            arrowprops=dict(arrowstyle="-", color="#005A8D", lw=1.0),
        )

        # Bottom horizontal bar chart
        bar_names = [
            "B2: Direct LLM Coding",
            "B1: Fine-tuned PLM",
            "B3: Same-Coverage Probability Threshold",
            "Multi-Agent System (Auto-Accepted)",
        ]
        bar_vals = [58.54, 77.04, 87.84, 92.02]
        bar_cols = ["#94A3B8", "#64748B", "#475569", "#0072B2"]

        ax_bot.set_facecolor("#FAFAFC")
        y_pos = np.arange(4)
        ax_bot.barh(y_pos, bar_vals, height=0.56, color=bar_cols, zorder=3)
        ax_bot.invert_yaxis()
        ax_bot.set_xlim(0, 108)
        ax_bot.set_xticks(range(0, 101, 20))
        ax_bot.set_xticklabels([f"{v}%" for v in range(0, 101, 20)], fontsize=12.4)
        ax_bot.set_yticks(y_pos)
        ax_bot.set_yticklabels(bar_names, fontsize=12.4, fontweight="bold")
        ax_bot.grid(axis="x", color="#E5E7EB", linewidth=0.8)
        ax_bot.set_xlabel("Accuracy (%)", fontsize=14.0, fontweight="bold", labelpad=6)
        for yi, val in zip(y_pos, bar_vals):
            ax_bot.text(val + 1.5, yi, f"{val:.2f}%", va="center", ha="left", fontsize=12.4, fontweight="bold", color="#0072B2" if yi == 3 else "#334155")

        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig4a(args.output_dir / "fig2_calibration.png")
    plot_fig4b(args.output_dir / "fig5_ablations.png")


if __name__ == "__main__":
    main()
