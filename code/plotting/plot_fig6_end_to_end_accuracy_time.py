"""Generate standalone 600 DPI Figure 6 (End-to-End Accuracy vs. Total Expert Time).

Matches manuscript_ZH.docx Table 4 & Section 5.2.2 (N = 2,844 blind test sentences):
- Standalone title-free figure in enlarged English Times New Roman typography
- Aligned with manuscript & ML/HCI terminology:
  - Fine-tuned PLM (instead of DeBERTa Auto)
  - Human-AI Collaboration (instead of Multi-Agent HITL)
  - Manual Coding (Single Expert) (instead of Pure Manual)
  - Full term Cohen's Kappa with 2-decimal precision matching Table 4
  - Clean unboxed directional delta annotations (+17.66 pp Accuracy; +3.98 pp Accuracy, -55.92% Time)

Usage: python plot_fig6_end_to_end_accuracy_time.py [--output-dir DIRECTORY]
Dependencies: matplotlib
"""

from argparse import ArgumentParser
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt


SERIF_FONTS = ["Times New Roman", "Liberation Serif", "DejaVu Serif"]


def plot_fig5(output: Path) -> None:
    plm_x, plm_y = 0.00, 77.04
    man_x, man_y = 30.97, 90.72
    col_x, col_y = 13.65, 94.70

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.05}):
        fig = plt.figure(figsize=(7.6, 5.3), facecolor="white")
        ax = fig.add_axes([0.98 / 7.6, 0.82 / 5.3, 6.34 / 7.6, 4.24 / 5.3])

        ax.set_facecolor("#FAFAFC")
        ax.set_xlim(-2.2, 36.2)
        ax.set_ylim(73.5, 101.2)
        ax.set_xticks(range(0, 36, 5))
        ax.set_xticklabels([str(v) for v in range(0, 36, 5)], fontsize=12.2)
        ax.set_yticks(range(75, 101, 5))
        ax.set_yticklabels([f"{v}%" for v in range(75, 101, 5)], fontsize=12.2)
        ax.grid(True, color="#E5E7EB", linewidth=0.85, zorder=0)
        ax.set_xlabel("Total Expert Time (h)", fontsize=13.8, fontweight="bold", labelpad=8)
        ax.set_ylabel("End-to-End Accuracy (%)", fontsize=13.8, fontweight="bold", labelpad=8)

        # Directional dashed comparison arrows
        ax.annotate(
            "",
            xy=(col_x, col_y),
            xytext=(plm_x, plm_y),
            arrowprops=dict(
                arrowstyle="-|>,head_width=0.35,head_length=0.65",
                color="#0072B2",
                lw=1.75,
                linestyle=(0, (4.5, 3.0)),
                shrinkA=10,
                shrinkB=13,
            ),
            zorder=2,
        )
        ax.text(7.9, 85.2, "+17.66 pp Accuracy", fontsize=11.8, fontweight="bold", color="#005A8D", ha="left", va="center")

        ax.annotate(
            "",
            xy=(col_x, col_y),
            xytext=(man_x, man_y),
            arrowprops=dict(
                arrowstyle="-|>,head_width=0.35,head_length=0.65",
                color="#009E73",
                lw=1.75,
                linestyle=(0, (4.5, 3.0)),
                shrinkA=11,
                shrinkB=13,
            ),
            zorder=2,
        )
        ax.text(24.8, 95.95, "+3.98 pp Accuracy", fontsize=11.8, fontweight="bold", color="#047857", ha="center", va="center")
        ax.text(24.8, 94.45, "\u221255.92% Time", fontsize=11.8, fontweight="bold", color="#047857", ha="center", va="center")

        # Markers
        ax.scatter([plm_x], [plm_y], s=130, marker="s", color="#64748B", edgecolor="white", linewidth=1.6, zorder=4)
        ax.text(1.2, 77.9, "Fine-tuned PLM", fontsize=12.8, fontweight="bold", color="#1F2937", ha="left", va="center")
        ax.text(1.2, 76.5, "77.04%  |  0.00 h", fontsize=11.6, color="#475569", ha="left", va="center")
        ax.text(1.2, 75.2, "Cohen's Kappa = 72.34%", fontsize=11.6, color="#475569", ha="left", va="center")

        ax.scatter([man_x], [man_y], s=165, marker="^", color="#D55E00", edgecolor="white", linewidth=1.6, zorder=4)
        ax.text(32.1, 88.8, "Manual Coding (Single Expert)", fontsize=12.8, fontweight="bold", color="#9A3412", ha="right", va="center")
        ax.text(32.1, 87.4, "90.72%  |  30.97 h", fontsize=11.6, color="#7C2D12", ha="right", va="center")
        ax.text(32.1, 86.1, "Cohen's Kappa = 88.86%", fontsize=11.6, color="#7C2D12", ha="right", va="center")

        ax.scatter([col_x], [col_y], s=275, color="#0072B2", edgecolor="white", linewidth=2.0, zorder=5)
        ax.scatter([col_x], [col_y], s=42, color="white", zorder=6)
        ax.text(col_x, 99.2, "Human\u2013AI Collaboration", fontsize=12.8, fontweight="bold", color="#004E7C", ha="center", va="center")
        ax.text(col_x, 97.8, "94.70%  |  13.65 h", fontsize=11.6, color="#0072B2", ha="center", va="center")
        ax.text(col_x, 96.5, "Cohen's Kappa = 93.62%", fontsize=11.6, color="#0072B2", ha="center", va="center")

        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig5(args.output_dir / "fig6_end_to_end_accuracy_time.png")


if __name__ == "__main__":
    main()
