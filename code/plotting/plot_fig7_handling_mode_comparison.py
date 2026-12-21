"""Generate standalone 600 DPI Figure 7 (Accuracy and Mean Coding Time by Handling Category).

Matches manuscript_ZH.docx Table 5 & Section 5.2.3:
- Standalone title-free figure in enlarged English Times New Roman typography
- Removes all legacy 'Route' and 'A/G/H' labels in favor of exact manuscript terms:
  - Auto-Acceptance, Assisted Expert Review, Independent Expert Coding
- Unified 3-item top legend (Manual Coding, Human-AI Collaboration, System Auto-Accepted)
- Consistent Okabe-Ito color palette across both panels and with Figures 4a, 4b, and 5
- Full 0-100% untruncated Accuracy Y-axis and 2-decimal precision matching Table 5
- Removes low-contrast embedded footnote (statistical legend belongs in the Word caption)

Usage: python plot_fig7_handling_mode_comparison.py [--output-dir DIRECTORY]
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


def draw_bracket(ax, x1: float, x2: float, y_top: float, tick_h: float, color: str, lw: float = 1.1) -> None:
    ax.plot([x1, x1, x2, x2], [y_top - tick_h, y_top, y_top, y_top - tick_h], color=color, linewidth=lw, zorder=5)


def plot_fig6(output: Path) -> None:
    group_names = [
        "Auto-Acceptance",
        "Assisted Expert Review",
        "Independent Expert Coding",
    ]
    group_subs = [
        "(n = 120 manual; N = 1,291 auto)",
        "(n = 320 per mode)",
        "(n = 80 per mode)",
    ]

    acc_manual = [97.50, 85.63, 72.50]
    acc_collab = [92.02, 97.81, 76.25]

    time_manual = [35.47, 42.43, 39.23]
    time_manual_sd = [12.00, 12.18, 9.01]
    time_collab = [0.00, 31.41, 37.18]
    time_collab_sd = [0.00, 6.11, 8.52]

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.05}):
        fig = plt.figure(figsize=(8.6, 6.9), facecolor="white")
        ax1 = fig.add_axes([1.06 / 8.6, 3.68 / 6.9, 7.28 / 8.6, 2.58 / 6.9])
        ax2 = fig.add_axes([1.06 / 8.6, 0.94 / 6.9, 7.28 / 8.6, 2.44 / 6.9])

        x = np.arange(3)
        bar_w = 0.28
        gap = 0.06
        x_l = x - gap / 2 - bar_w / 2
        x_r = x + gap / 2 + bar_w / 2

        # Top 3-item legend
        handles = [
            mpatches.Patch(facecolor="#D55E00", label="Manual Coding"),
            mpatches.Patch(facecolor="#0072B2", label="Human\u2013AI Collaboration"),
            mpatches.Patch(facecolor="#56B4E9", edgecolor="#0284C7", linewidth=1.0, label="System Auto-Accepted"),
        ]
        fig.legend(
            handles=handles,
            loc="upper center",
            ncol=3,
            frameon=False,
            fontsize=12.6,
            prop={"family": "Times New Roman", "weight": "bold", "size": 12.6},
            bbox_to_anchor=(0.545, 0.985),
            columnspacing=1.8,
        )

        # Top panel: Accuracy (%)
        ax1.set_facecolor("#FAFAFC")
        ax1.set_xlim(-0.5, 2.5)
        ax1.set_ylim(0, 128)
        ax1.set_yticks([0, 25, 50, 75, 100])
        ax1.set_yticklabels(["0%", "25%", "50%", "75%", "100%"], fontsize=12.2)
        ax1.set_xticks([])
        ax1.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
        ax1.set_ylabel("Accuracy (%)", fontsize=13.8, fontweight="bold", labelpad=8)

        ax1.bar(x_l, acc_manual, width=bar_w, color="#D55E00", zorder=3)
        ax1.bar([x_r[0]], [acc_collab[0]], width=bar_w, color="#56B4E9", edgecolor="#0284C7", linewidth=1.1, zorder=3)
        ax1.bar(x_r[1:], acc_collab[1:], width=bar_w, color="#0072B2", zorder=3)

        for i in range(3):
            ax1.text(x_l[i], acc_manual[i] + 3.5, f"{acc_manual[i]:.2f}%", ha="center", va="bottom", fontsize=12.0, fontweight="bold", color="#9A3412")
            col_txt = "#0369A1" if i == 0 else "#004E7C"
            ax1.text(x_r[i], acc_collab[i] + 3.5, f"{acc_collab[i]:.2f}%", ha="center", va="bottom", fontsize=12.0, fontweight="bold", color=col_txt)

        draw_bracket(ax1, x_l[1], x_r[1], 113.5, 3.5, "#047857", lw=1.1)
        ax1.text(x[1], 116.5, "+12.19 pp***", ha="center", va="bottom", fontsize=11.8, fontweight="bold", color="#047857")

        draw_bracket(ax1, x_l[2], x_r[2], 92.0, 3.5, "#64748B", lw=1.0)
        ax1.text(x[2], 95.0, "+3.75 pp (n.s.)", ha="center", va="bottom", fontsize=11.8, fontweight="bold", color="#475569")

        # Bottom panel: Mean Time per Sentence (s)
        ax2.set_facecolor("#FAFAFC")
        ax2.set_xlim(-0.5, 2.5)
        ax2.set_ylim(0, 68)
        ax2.set_yticks([0, 20, 40, 60])
        ax2.set_yticklabels(["0", "20", "40", "60"], fontsize=12.2)
        ax2.set_xticks(x)
        ax2.set_xticklabels([""] * 3)
        ax2.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
        ax2.set_ylabel("Mean Time per Sentence (s)", fontsize=13.8, fontweight="bold", labelpad=8)

        ax2.bar(x_l, time_manual, width=bar_w, color="#D55E00", zorder=3)
        ax2.errorbar(x_l, time_manual, yerr=time_manual_sd, fmt="none", ecolor="#1E293B", elinewidth=1.5, capsize=5.5, capthick=1.5, zorder=5)
        for i in range(3):
            ax2.text(x_l[i], time_manual[i] + time_manual_sd[i] + 2.2, f"{time_manual[i]:.2f} s", ha="center", va="bottom", fontsize=12.0, fontweight="bold", color="#9A3412")

        # System Auto-Accepted: 0.00 s
        ax2.plot([x_r[0] - bar_w / 2, x_r[0] + bar_w / 2], [0.4, 0.4], color="#0284C7", linewidth=2.4, zorder=4)
        ax2.text(x_r[0], 2.8, "0.00 s", ha="center", va="bottom", fontsize=12.0, fontweight="bold", color="#0369A1")

        # Human-AI Collaboration time bars
        ax2.bar(x_r[1:], time_collab[1:], width=bar_w, color="#0072B2", zorder=3)
        ax2.errorbar(x_r[1:], time_collab[1:], yerr=time_collab_sd[1:], fmt="none", ecolor="#1E293B", elinewidth=1.5, capsize=5.5, capthick=1.5, zorder=5)
        for i, delta, dcol in [(1, "\u221225.98%***", "#047857"), (2, "\u22125.23% (n.s.)", "#475569")]:
            y_top = time_collab[i] + time_collab_sd[i]
            ax2.text(x_r[i], y_top + 2.2, f"{time_collab[i]:.2f} s", ha="center", va="bottom", fontsize=12.0, fontweight="bold", color="#004E7C")
            ax2.text(x_r[i], y_top + 7.5, delta, ha="center", va="bottom", fontsize=11.8, fontweight="bold", color=dcol)

        for i in range(3):
            ax2.text(x[i], -5.2, group_names[i], ha="center", va="top", fontsize=12.8, fontweight="bold", color="#111827", clip_on=False)
            ax2.text(x[i], -10.8, group_subs[i], ha="center", va="top", fontsize=11.0, color="#475569", clip_on=False)
        ax2.text(1.0, -17.8, "Handling Category", ha="center", va="top", fontsize=13.8, fontweight="bold", color="#111827", clip_on=False)

        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig6(args.output_dir / "fig7_handling_mode_comparison.png")


if __name__ == "__main__":
    main()
