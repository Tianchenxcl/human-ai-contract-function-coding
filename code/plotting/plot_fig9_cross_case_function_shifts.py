"""Generate standalone 600 DPI Figure 9 (Cross-Case Contract Function and Sub-Function Shifts).

Matches manuscript_ZH.docx Table 7, Table 9, and Section 5.3.3:
- Enlarged print-ready English Times New Roman typography across all elements for full-width Word legibility
- Panel (a): Okabe-Ito palette consistent with Figs 4-7 (#0072B2 Coordination, #D55E00 Control, #009E73 Adaptation)
- Panel (b): Preserves the exact diverging steel-blue to brick-red heatmap palette (#005B96 -> #F8FAFC -> #B92D1C)
- Aligned terminology across manuscript & Figure 2:
  - Case 3 renamed from 'BOT Power' (absent in manuscript) to 'Power Plant'
  - Exact Figure 2 11 sub-function names without Python 0-10 index prefixes
  - Full un-abbreviated vertical group labels (Coordination, Control, Adaptation)
  - Clean colorbar ticks with explicit axis title; removes both bottom gray summary footnotes

Usage: python plot_fig9_cross_case_function_shifts.py [--output-dir DIRECTORY]
Dependencies: matplotlib, numpy
"""

from argparse import ArgumentParser
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.patches as mpatches
import matplotlib.pyplot as plt
from matplotlib.colors import LinearSegmentedColormap
import numpy as np


SERIF_FONTS = ["Times New Roman", "Liberation Serif", "DejaVu Serif"]


def signed_str(val: float) -> str:
    if val < 0:
        return f"\u2212{abs(val):.2f}"
    if val > 0:
        return f"+{val:.2f}"
    return "0.00"


def plot_fig8(output: Path) -> None:
    case_id = ["Case 1", "Case 2", "Case 3", "Case 4"]
    case_loc = ["Qatar", "Sri Lanka", "Power Plant", "Peru"]
    case_sub = ["1999 Red (DBB)", "1999 Yellow (DB)", "1999 Silver (EPC)", "2017 Red (DBB)"]

    macro_shifts = np.array([
        [-8.84, 10.51, -1.67],
        [-2.86,  6.74, -3.88],
        [ 2.11, -0.30, -1.81],
        [-4.54,  5.32, -0.78],
    ])

    sub_names = [
        "Interpretations",
        "Task descriptions",
        "Communication",
        "Positional power",
        "Rights entitlement",
        "Obligations",
        "Penalties",
        "Behavior restrictions",
        "Adjudication",
        "Environmental changes",
        "Task changes",
    ]
    sub_shifts = np.array([
        [-7.32, -9.06, -6.70, -2.75],
        [-5.19, -0.15,  2.13, -1.14],
        [ 4.26,  6.08,  5.74, -0.02],
        [-0.60,  0.27,  0.93, -0.64],
        [ 0.49, -0.62, -4.47,  0.28],
        [ 8.65,  2.92,  4.47,  6.55],
        [ 1.14,  0.83,  1.63, -1.79],
        [ 0.68,  1.57, -1.24,  0.37],
        [-0.44,  2.05, -0.69, -0.09],
        [-2.89, -4.25, -1.89, -2.68],
        [ 1.22,  0.37,  0.09,  1.90],
    ])

    leg_txt = ["Coordination", "Control", "Adaptation"]
    leg_cols = ["#0072B2", "#D55E00", "#009E73"]

    div_cmap = LinearSegmentedColormap.from_list("fidic_div", ["#005B96", "#F8FAFC", "#B92D1C"])

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.1}):
        fig = plt.figure(figsize=(15.8, 7.05), facecolor="white")

        # Panel (a): Grouped Bar Chart
        ax_a = fig.add_axes([1.08 / 15.8, 1.27 / 7.05, 5.84 / 15.8, 4.62 / 7.05])
        fig.text(0.22 / 15.8, 6.77 / 7.05, "(a) Contractual Function Shifts", fontsize=17.5, fontweight="bold", va="center", ha="left")

        handles = [mpatches.Patch(facecolor=c, label=t) for c, t in zip(leg_cols, leg_txt)]
        ax_a.legend(handles=handles, loc="upper center", bbox_to_anchor=(0.5, 1.11), ncol=3, frameon=False,
                    prop={"family": "Times New Roman", "weight": "bold", "size": 15.2}, columnspacing=1.5)

        ax_a.set_facecolor("#FAFAFC")
        ax_a.set_xlim(-0.5, 3.5)
        ax_a.set_ylim(-11.4, 12.6)
        yticks = [-10.0, -7.5, -5.0, -2.5, 0.0, 2.5, 5.0, 7.5, 10.0]
        ax_a.set_yticks(yticks)
        ax_a.set_yticklabels([f"\u2212{abs(v):.1f}" if v < 0 else (f"+{v:.1f}" if v > 0 else "0.0") for v in yticks], fontsize=14.2)
        ax_a.grid(axis="y", color="#E5E7EB", linewidth=0.9, zorder=0)
        ax_a.axhline(0.0, color="#334155", linewidth=1.45, zorder=2)
        ax_a.set_ylabel("Proportion Shift vs. FIDIC Standard Contract (pp)", fontsize=15.4, fontweight="bold", labelpad=8)

        x = np.arange(4)
        bw = 0.255
        sp = 0.03
        for k in range(3):
            xk = x + (k - 1) * (bw + sp)
            vals = macro_shifts[:, k]
            ax_a.bar(xk, vals, width=bw, color=leg_cols[k], zorder=3)
            for xi, v in zip(xk, vals):
                va = "bottom" if v >= 0 else "top"
                offset = 0.35 if v >= 0 else -0.35
                ax_a.text(xi, v + offset, signed_str(v), ha="center", va=va, fontsize=13.0, fontweight="bold", color="#111827")

        ax_a.set_xticks(x)
        ax_a.set_xticklabels([""] * 4)
        for c in range(4):
            ax_a.text(c, -12.2, case_id[c], ha="center", va="top", fontsize=13.2, fontweight="bold", color="#111827", clip_on=False)
            ax_a.text(c, -13.4, case_loc[c], ha="center", va="top", fontsize=12.6, fontweight="bold", color="#1F2937", clip_on=False)
            ax_a.text(c, -14.5, case_sub[c], ha="center", va="top", fontsize=11.4, color="#475569", clip_on=False)

        # Panel (b): Sub-Function Shift Heatmap
        ax_b = fig.add_axes([9.94 / 15.8, 1.27 / 7.05, 5.60 / 15.8, 4.62 / 7.05])
        fig.text(7.42 / 15.8, 6.77 / 7.05, "(b) Functional Subclass Shifts", fontsize=17.5, fontweight="bold", va="center", ha="left")

        im = ax_b.imshow(sub_shifts, cmap=div_cmap, vmin=-9.2, vmax=9.2, aspect="auto", interpolation="nearest")
        ax_b.set_xticks(np.arange(4))
        ax_b.set_xticklabels([""] * 4)
        ax_b.tick_params(axis="x", bottom=False, top=False)
        for c in range(4):
            ax_b.text(c, -1.55, case_id[c], ha="center", va="bottom", fontsize=13.2, fontweight="bold", color="#111827", clip_on=False)
            ax_b.text(c, -1.08, case_loc[c], ha="center", va="bottom", fontsize=12.6, fontweight="bold", color="#1F2937", clip_on=False)
            ax_b.text(c, -0.62, case_sub[c], ha="center", va="bottom", fontsize=11.4, color="#475569", clip_on=False)

        ax_b.set_yticks(np.arange(11))
        ax_b.set_yticklabels(sub_names, fontsize=14.0, fontweight="bold", color="#1F2937")
        ax_b.tick_params(axis="y", length=0, pad=8)

        for r in range(11):
            for c in range(4):
                v = sub_shifts[r, c]
                rgba = div_cmap((np.clip(v, -9.2, 9.2) + 9.2) / 18.4)
                lum = 0.2126 * rgba[0] + 0.7152 * rgba[1] + 0.0722 * rgba[2]
                txt_col = "white" if lum < 0.34 else "#111827"
                fw = "bold" if abs(v) >= 2.5 else "normal"
                ax_b.text(c, r, signed_str(v), ha="center", va="center", fontsize=14.4 if fw == "bold" else 14.0, fontweight=fw, color=txt_col)

        for r in range(1, 11):
            lw = 1.7 if r in (4, 9) else 1.6
            col = "#1E293B" if r in (4, 9) else "white"
            ax_b.axhline(r - 0.5, color=col, linewidth=lw)
        for c in range(1, 4):
            ax_b.axvline(c - 0.5, color="white", linewidth=1.6)

        # Vertical group bars & labels for the three contractual functions
        y_top_ax = (1.27 + 4.62) / 7.05
        row_h = (4.62 / 7.05) / 11.0
        for g_name, r_start, r_end, g_col in [
            ("Coordination", 0, 4, "#0072B2"),
            ("Control", 4, 9, "#D55E00"),
            ("Adaptation", 9, 11, "#009E73"),
        ]:
            y_hi = y_top_ax - r_start * row_h - 0.006
            y_lo = y_top_ax - r_end * row_h + 0.006
            y_mid = 0.5 * (y_hi + y_lo)
            fig.add_artist(plt.Line2D([7.76 / 15.8, 7.76 / 15.8], [y_lo, y_hi], color=g_col, lw=3.6, solid_capstyle="butt"))
            fig.text(7.55 / 15.8, y_mid, g_name, rotation=90, ha="center", va="center", fontsize=13.4, fontweight="bold", color=g_col)

        # Subtle vertical divider between Panel (a) and Panel (b)
        fig.add_artist(plt.Line2D([7.18 / 15.8, 7.18 / 15.8], [0.45 / 7.05, 6.85 / 7.05], color="#CBD5E1", lw=1.0))

        cax = fig.add_axes([10.59 / 15.8, 0.80 / 7.05, 4.30 / 15.8, 0.21 / 7.05])
        cb = fig.colorbar(im, cax=cax, orientation="horizontal", ticks=[-9.0, -4.5, 0.0, 4.5, 9.0])
        cb.set_ticklabels(["\u22129.0", "\u22124.5", "0.0", "+4.5", "+9.0"])
        cb.ax.tick_params(labelsize=14.2)
        cb.set_label("Proportion Shift vs. FIDIC Standard Contract (pp)", fontsize=14.4, fontweight="bold", labelpad=8)

        fig.savefig(output, dpi=600, facecolor="white")
        plt.close(fig)


def main() -> None:
    parser = ArgumentParser()
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()
    args.output_dir.mkdir(parents=True, exist_ok=True)
    plot_fig8(args.output_dir / "fig9_cross_case_function_shifts.png")


if __name__ == "__main__":
    main()
