"""Generate standalone 600 DPI Figure 8 (Inter-Expert Agreement, Length-Time Correlation, and Automation-Bias Test).

Matches manuscript_ZH.docx Section 5.2.3, Section 5.2.4, and Table 6:
- Unifies the former fragmented vertical stack into one cohesive 3-panel horizontal figure
  with identical bar widths, aligned 0-100% / 0.00-1.00 gridlines, and one shared top legend
- Preserves strict metric rigor (separate Y-axes for Cohen's Kappa %, Pearson r, and Accuracy %)
- Removes all legacy 'EXP01/EXP03', 'Route G', 'G-Hit/G-Miss', Greek kappa, floating text box,
  and bottom gray footnote
- Unified English Times New Roman typography and Okabe-Ito color palette consistent with Figs 4-6

Usage: python plot_fig8_agreement_correlation_bias.py [--output-dir DIRECTORY]
Dependencies: matplotlib, numpy
"""

from argparse import ArgumentParser
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
import numpy as np


SERIF_FONTS = ["Times New Roman", "Liberation Serif", "DejaVu Serif"]


def draw_bracket(ax, x1: float, x2: float, y_top: float, tick_h: float, color: str = "#047857", lw: float = 1.1) -> None:
    ax.plot([x1, x1, x2, x2], [y_top - tick_h, y_top, y_top, y_top - tick_h], color=color, linewidth=lw, zorder=5)


def plot_fig7(output: Path) -> None:
    pair_names = ["Experts 1 & 3", "Experts 2 & 4"]
    kappa_man = [74.38, 71.63]
    kappa_col = [89.43, 86.95]
    kappa_diff = ["+15.05 pp", "+15.32 pp"]

    corr_man = 0.700
    corr_col = 0.324

    cov_names = ["Candidate Hit", "Candidate Miss"]
    cov_subs = ["(n = 292)", "(n = 28)"]
    acc_man = [88.01, 60.71]
    acc_col = [99.66, 78.57]
    acc_diff = ["+11.64 pp", "+17.86 pp"]

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.05}):
        fig = plt.figure(figsize=(10.9, 4.55), facecolor="white")

        ax_a = fig.add_axes([0.96 / 10.9, 0.81 / 4.55, 2.88 / 10.9, 2.86 / 4.55])
        ax_b = fig.add_axes([4.82 / 10.9, 0.81 / 4.55, 1.92 / 10.9, 2.86 / 4.55])
        ax_c = fig.add_axes([7.74 / 10.9, 0.81 / 4.55, 2.88 / 10.9, 2.86 / 4.55])

        handles = [
            mpatches.Patch(facecolor="#D55E00", label="Manual Coding"),
            mpatches.Patch(facecolor="#0072B2", label="Human\u2013AI Collaboration"),
        ]
        fig.legend(
            handles=handles,
            loc="upper center",
            ncol=2,
            frameon=False,
            prop={"family": "Times New Roman", "weight": "bold", "size": 12.8},
            bbox_to_anchor=(0.52, 0.985),
            columnspacing=2.4,
        )

        # Panel (a): Inter-Expert Agreement
        x2 = np.arange(2)
        bw_a = 0.292
        gap_a = 0.076
        xl_a = x2 - gap_a / 2 - bw_a / 2
        xr_a = x2 + gap_a / 2 + bw_a / 2

        ax_a.set_facecolor("#FAFAFC")
        ax_a.set_xlim(-0.5, 1.5)
        ax_a.set_ylim(0, 128)
        ax_a.set_yticks([0, 25, 50, 75, 100])
        ax_a.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=11.6)
        ax_a.set_xticks(x2)
        ax_a.set_xticklabels(pair_names, fontsize=12.0, fontweight="bold")
        ax_a.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
        ax_a.set_title("(a) Inter-Expert Agreement", loc="left", fontsize=13.0, fontweight="bold", pad=8)
        ax_a.set_ylabel("Cohen's Kappa (%)", fontsize=12.6, fontweight="bold", labelpad=6)
        ax_a.text(0.5, -24.5, "Expert Pair", ha="center", va="top", fontsize=12.6, fontweight="bold", clip_on=False)

        ax_a.bar(xl_a, kappa_man, width=bw_a, color="#D55E00", zorder=3)
        ax_a.bar(xr_a, kappa_col, width=bw_a, color="#0072B2", zorder=3)
        for i in range(2):
            ax_a.text(xl_a[i], kappa_man[i] + 3.2, f"{kappa_man[i]:.2f}%", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#9A3412")
            ax_a.text(xr_a[i], kappa_col[i] + 3.2, f"{kappa_col[i]:.2f}%", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#004E7C")
            y_b = max(kappa_man[i], kappa_col[i]) + 13.5
            draw_bracket(ax_a, xl_a[i], xr_a[i], y_b, 3.0)
            ax_a.text(x2[i], y_b + 2.8, kappa_diff[i], ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#047857")

        # Panel (b): Length-Time Correlation (identical physical bar width)
        bw_b = 0.292 * (2.88 / 1.92) / 2.0
        gap_b = 0.076 * (2.88 / 1.92) / 2.0
        xl_b = -gap_b / 2 - bw_b / 2
        xr_b = gap_b / 2 + bw_b / 2

        ax_b.set_facecolor("#FAFAFC")
        ax_b.set_xlim(-0.5, 0.5)
        ax_b.set_ylim(0, 1.28)
        ax_b.set_yticks([0.00, 0.25, 0.50, 0.75, 1.00])
        ax_b.set_yticklabels(["0.00", "0.25", "0.50", "0.75", "1.00"], fontsize=11.6)
        ax_b.set_xticks([0.0])
        ax_b.set_xticklabels(["Word Count vs. Time"], fontsize=12.0, fontweight="bold")
        ax_b.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
        ax_b.set_title("(b) Length\u2013Time Correlation", loc="left", fontsize=13.0, fontweight="bold", pad=8)
        ax_b.set_ylabel("Pearson Correlation (r)", fontsize=12.6, fontweight="bold", labelpad=6)

        ax_b.bar([xl_b], [corr_man], width=bw_b, color="#D55E00", zorder=3)
        ax_b.bar([xr_b], [corr_col], width=bw_b, color="#0072B2", zorder=3)
        ax_b.text(xl_b, corr_man + 0.032, f"{corr_man:.3f}", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#9A3412")
        ax_b.text(xr_b, corr_col + 0.032, f"{corr_col:.3f}", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#004E7C")
        y_b = max(corr_man, corr_col) + 0.135
        draw_bracket(ax_b, xl_b, xr_b, y_b, 0.03)
        ax_b.text(0.0, y_b + 0.028, "\u22120.376", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#047857")

        # Panel (c): Automation-Bias Test
        ax_c.set_facecolor("#FAFAFC")
        ax_c.set_xlim(-0.5, 1.5)
        ax_c.set_ylim(0, 128)
        ax_c.set_yticks([0, 25, 50, 75, 100])
        ax_c.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=11.6)
        ax_c.set_xticks(x2)
        ax_c.set_xticklabels([""] * 2)
        ax_c.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
        ax_c.set_title("(c) Automation-Bias Test", loc="left", fontsize=13.0, fontweight="bold", pad=8)
        ax_c.set_ylabel("Accuracy (%)", fontsize=12.6, fontweight="bold", labelpad=6)

        ax_c.bar(xl_a, acc_man, width=bw_a, color="#D55E00", zorder=3)
        ax_c.bar(xr_a, acc_col, width=bw_a, color="#0072B2", zorder=3)
        for i in range(2):
            ax_c.text(xl_a[i], acc_man[i] + 3.2, f"{acc_man[i]:.2f}%", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#9A3412")
            ax_c.text(xr_a[i], acc_col[i] + 3.2, f"{acc_col[i]:.2f}%", ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#004E7C")
            y_b = max(acc_man[i], acc_col[i]) + 13.5
            draw_bracket(ax_c, xl_a[i], xr_a[i], y_b, 3.0)
            ax_c.text(x2[i], y_b + 2.8, acc_diff[i], ha="center", va="bottom", fontsize=11.4, fontweight="bold", color="#047857")
            ax_c.text(x2[i], -6.0, cov_names[i], ha="center", va="top", fontsize=12.0, fontweight="bold", clip_on=False)
            ax_c.text(x2[i], -14.5, cov_subs[i], ha="center", va="top", fontsize=10.8, color="#475569", clip_on=False)
        ax_c.text(0.5, -24.5, "Candidate Coverage", ha="center", va="top", fontsize=12.6, fontweight="bold", clip_on=False)

        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig7(args.output_dir / "fig8_agreement_correlation_bias.png")


if __name__ == "__main__":
    main()
