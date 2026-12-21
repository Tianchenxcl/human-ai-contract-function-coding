"""Generate standalone 600 DPI Figure 10 (Section-Level Profiles for Case 1 and Case 3).

Matches manuscript_ZH.docx Section 5.3.3 & agent3_statistics.json for Case 1 and Case 3:
- Enlarged English Times New Roman typography for clear full-width Word legibility
- Clean 2-row top legend without Python 0-10 index prefixes:
  - Row 1 (stacked bars): Coordination, Control, Adaptation (Okabe-Ito palette matching Figs 4-8)
  - Row 2 (dual-axis): Control Increase (+pp), Control Decrease (-pp), Particular Conditions Modification Rate (%)
- Concise manuscript-aligned sub-panel headings aligned with manuscript anonymized case labels and terminology
- Unabbreviated axes: Proportion (%), Control Shift (pp), Modification Rate (%), FIDIC 1999 Contract Section (S1-S20)
- Removes 6 cluttered bordered callout boxes for clean data presentation

Usage: python plot_fig10_section_profiles_case1_case3.py [--output-dir DIRECTORY]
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


def plot_fig9(output: Path) -> None:
    cases = [
        {
            "heading": "(a) Case 1: Qatar Port (FIDIC 1999 Red Book / DBB)",
            "coord": np.array([70.45, 61.90, 60.98, 38.58, 60.00, 48.65, 43.24, 51.22, 56.25, 72.00, 36.84, 57.14, 39.02, 69.66, 19.05, 27.27, 19.23, 28.33, 31.82, 39.13]),
            "ctrl": np.array([27.84, 38.10, 34.15, 60.91, 40.00, 48.65, 54.05, 43.90, 43.75, 28.00, 63.16, 0.00, 19.51, 29.21, 80.95, 72.73, 80.77, 71.67, 13.64, 37.68]),
            "adapt": np.array([1.70, 0.00, 4.88, 0.51, 0.00, 2.70, 2.70, 4.88, 0.00, 0.00, 0.00, 42.86, 41.46, 1.12, 0.00, 0.00, 0.00, 0.00, 54.55, 23.19]),
            "d_ctrl": np.array([13.56, 8.10, 5.11, 26.07, 10.00, 0.65, 4.05, -2.04, -12.50, 0.00, 6.91, -13.64, 10.74, 2.78, 0.00, -18.18, 1.60, 19.04, 8.37, 0.76]),
            "mod": np.array([39.77, 23.81, 29.27, 53.30, 0.00, 32.43, 13.51, 26.83, 0.00, 0.00, 26.32, 28.57, 43.90, 28.09, 4.76, 0.00, 19.23, 38.33, 27.27, 78.26]),
            "top_y": 6.69 / 9.55,
            "bot_y": 4.85 / 9.55,
            "head_y": 8.49 / 9.55,
        },
        {
            "heading": "(b) Case 3: Power Plant (FIDIC 1999 Silver Book / EPC)",
            "coord": np.array([81.12, 64.29, 70.83, 58.25, 62.64, 52.00, 67.35, 50.00, 36.23, 84.62, 38.30, 70.00, 41.18, 52.56, 22.73, 27.27, 26.09, 30.00, 33.33, 77.27]),
            "ctrl": np.array([18.88, 35.71, 25.00, 40.21, 36.21, 48.00, 31.63, 47.73, 63.77, 15.38, 59.57, 30.00, 11.76, 46.15, 77.27, 72.73, 73.91, 70.00, 11.11, 22.73]),
            "adapt": np.array([0.00, 0.00, 4.17, 1.55, 1.15, 0.00, 1.02, 2.27, 0.00, 0.00, 2.13, 0.00, 47.06, 1.28, 0.00, 0.00, 0.00, 0.00, 55.56, 0.00]),
            "d_ctrl": np.array([0.88, -4.29, -9.78, -0.87, -7.04, 0.00, -19.98, 0.51, 18.31, -20.98, -10.12, -10.00, -4.36, 9.53, -3.68, -9.09, -3.36, 15.95, 5.85, -13.78]),
            "mod": np.array([40.56, 28.57, 4.17, 44.85, 79.89, 0.00, 68.37, 25.00, 85.51, 57.69, 29.79, 0.00, 8.82, 29.49, 9.09, 0.00, 13.04, 58.89, 16.67, 13.64]),
            "top_y": 2.53 / 9.55,
            "bot_y": 0.69 / 9.55,
            "head_y": 4.33 / 9.55,
        },
    ]

    x = np.arange(20)
    sec_labels = [f"S{i}" for i in range(1, 21)]

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.05}):
        fig = plt.figure(figsize=(13.6, 9.55), facecolor="white")

        # Clean 2-row top legend
        h_row1 = [
            mpatches.Patch(facecolor="#0072B2", label="Coordination"),
            mpatches.Patch(facecolor="#D55E00", label="Control"),
            mpatches.Patch(facecolor="#009E73", label="Adaptation"),
        ]
        h_row2 = [
            mpatches.Patch(facecolor="#C94A3F", alpha=0.88, label="Control Increase (+pp)"),
            mpatches.Patch(facecolor="#3B82C4", alpha=0.88, label="Control Decrease (\u2212pp)"),
            plt.Line2D([0], [0], color="#475569", lw=1.55, marker="o", ms=6.2, markerfacecolor="#334155", markeredgecolor="white", label="Particular Conditions Modification Rate (%)"),
        ]
        leg1 = fig.legend(handles=h_row1, loc="upper center", ncol=3, frameon=False,
                          prop={"family": "Times New Roman", "weight": "bold", "size": 14.0},
                          bbox_to_anchor=(0.497, 0.992), columnspacing=2.2)
        fig.add_artist(leg1)
        fig.legend(handles=h_row2, loc="upper center", ncol=3, frameon=False,
                   prop={"family": "Times New Roman", "weight": "bold", "size": 14.0},
                   bbox_to_anchor=(0.497, 0.955), columnspacing=1.8)

        for cd in cases:
            fig.text(1.06 / 13.6, cd["head_y"], cd["heading"], fontsize=15.6, fontweight="bold", ha="left", va="center", color="#111827")

            # Stacked functional proportion panel
            ax_t = fig.add_axes([1.06 / 13.6, cd["top_y"], 11.40 / 13.6, 1.52 / 9.55])
            ax_t.set_facecolor("#FAFAFC")
            tot = cd["coord"] + cd["ctrl"] + cd["adapt"]
            p_coord = cd["coord"] / tot * 100.0
            p_ctrl = cd["ctrl"] / tot * 100.0
            p_adapt = cd["adapt"] / tot * 100.0

            ax_t.bar(x, p_coord, width=0.62, color="#0072B2", zorder=3)
            ax_t.bar(x, p_ctrl, width=0.62, bottom=p_coord, color="#D55E00", zorder=3)
            ax_t.bar(x, p_adapt, width=0.62, bottom=p_coord + p_ctrl, color="#009E73", zorder=3)
            ax_t.set_xlim(-0.5, 19.5)
            ax_t.set_ylim(0, 100)
            ax_t.set_yticks([0, 50, 100])
            ax_t.set_yticklabels(["0%", "50%", "100%"], fontsize=12.8)
            ax_t.set_xticks([])
            ax_t.grid(axis="y", color="#E5E7EB", linewidth=0.8, zorder=0)
            ax_t.set_ylabel("Proportion (%)", fontsize=13.6, fontweight="bold", labelpad=8)

            # Dual-axis shift & modification rate panel
            ax_b = fig.add_axes([1.06 / 13.6, cd["bot_y"], 11.40 / 13.6, 1.68 / 9.55])
            ax_b.set_facecolor("#FAFAFC")
            bar_cols = ["#C94A3F" if v >= 0 else "#3B82C4" for v in cd["d_ctrl"]]
            ax_b.bar(x, cd["d_ctrl"], width=0.48, color=bar_cols, alpha=0.88, zorder=3)
            ax_b.axhline(0.0, color="#334155", linewidth=1.3, zorder=2)
            ax_b.set_xlim(-0.5, 19.5)
            ax_b.set_ylim(-25, 30)
            ax_b.set_yticks([-20, 0, 20])
            ax_b.set_yticklabels(["\u221220", "0", "+20"], fontsize=12.8, color="#7F1D1D")
            ax_b.set_xticks(x)
            ax_b.set_xticklabels(sec_labels, fontsize=12.6, fontweight="bold")
            ax_b.grid(axis="y", color="#E5E7EB", linewidth=0.85, zorder=0)
            ax_b.set_ylabel("Control Shift (pp)", fontsize=13.6, fontweight="bold", color="#991B1B", labelpad=8)

            ax_r = ax_b.twinx()
            ax_r.plot(x, cd["mod"], color="#475569", linewidth=1.55, marker="o", markersize=6.4,
                      markerfacecolor="#334155", markeredgecolor="white", markeredgewidth=1.1, zorder=5)
            ax_r.set_ylim(-6, 108)
            ax_r.set_yticks([0, 50, 100])
            ax_r.set_yticklabels(["0%", "50%", "100%"], fontsize=12.8, color="#334155")
            ax_r.set_ylabel("Modification Rate (%)", fontsize=13.6, fontweight="bold", color="#334155", labelpad=10)

        fig.text(6.76 / 13.6, 0.27 / 9.55, "FIDIC 1999 Contract Section (S1\u2013S20)",
                 fontsize=14.8, fontweight="bold", ha="center", va="center", color="#111827")
        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig9(args.output_dir / "fig10_section_profiles_case1_case3.png")


if __name__ == "__main__":
    main()
