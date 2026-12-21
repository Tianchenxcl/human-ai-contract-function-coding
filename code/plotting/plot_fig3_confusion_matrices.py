"""Plot the count and row-percentage heatmaps from a confusion matrix workbook.

Updated for high legibility in Word / Automation in Construction layout:
- Unified Times New Roman typography across all elements (including colorbar ticks)
- Enlarged cell values, axis ticks, axis titles, figure titles, and colorbar labels
- Preserved original coral power-scale colormap (gamma = 0.34) and exact data values

Usage: python plot_fig3_confusion_matrices.py WORKBOOK.xlsx [--output-dir DIRECTORY]
Dependencies: matplotlib, numpy, openpyxl
"""

from argparse import ArgumentParser
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
from matplotlib.colors import LinearSegmentedColormap, PowerNorm
from matplotlib.ticker import FuncFormatter, MaxNLocator, StrMethodFormatter
from openpyxl import load_workbook


FIGURE_SIZE = (14.64, 11.58)
HEATMAP_RECT = (3.36 / 14.64, 2.60 / 11.58, 9.13 / 14.64, 8.14 / 11.58)
COLORBAR_RECT = ((3.36 + 9.13 + 0.24) / 14.64, 2.60 / 11.58, 0.35 / 14.64, 8.14 / 11.58)
SERIF_FONTS = ["Times New Roman", "Liberation Serif", "DejaVu Serif"]
COLOR_EXPONENT = 0.34

# Colors sampled along the reference colorbar, starting at the first tinted region.
REFERENCE_STOPS = [
    (0.10, "#FCD8D8"),
    (0.20, "#F7BFBE"),
    (0.30, "#F2A5AA"),
    (0.45, "#E48188"),
    (0.55, "#DA6D72"),
    (0.65, "#CC5861"),
    (0.75, "#BD454F"),
    (0.85, "#A83944"),
    (1.00, "#882A38"),
]
REFERENCE_CMAP = LinearSegmentedColormap.from_list(
    "Reference coral",
    [((position - 0.10) / 0.90, color) for position, color in REFERENCE_STOPS],
)


def read_counts(path: Path) -> tuple[list[str], np.ndarray]:
    """Read predicted rows and true columns in the workbook's class order."""
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        sheet = workbook["历史混淆矩阵"]
        table = list(
            sheet.iter_rows(
                min_row=7, max_row=19, min_col=1, max_col=13, values_only=True
            )
        )
    finally:
        workbook.close()

    true_pairs = [tuple(label.split("\n", maxsplit=1)) for label in table[0][1:-1]]
    predicted_pairs = [tuple(row[0].split(maxsplit=1)) for row in table[1:-1]]
    true_ids = {class_id for class_id, _ in true_pairs}
    if predicted_pairs != true_pairs or len(true_ids) != len(true_pairs):
        raise ValueError("Predicted and true class IDs and names must match in both axes.")
    class_names = [name for _, name in true_pairs]

    count_rows = [row[1:-1] for row in table[1:-1]]
    if any(not isinstance(value, int) or value < 0 for row in count_rows for value in row):
        raise ValueError("The count matrix must contain nonnegative integers.")
    counts = np.array(count_rows, dtype=np.int64)
    if not np.array_equal(counts.sum(axis=1), [row[-1] for row in table[1:-1]]):
        raise ValueError("The count matrix does not reconcile to the predicted totals.")
    if not np.array_equal(counts.sum(axis=0), table[-1][1:-1]):
        raise ValueError("The count matrix does not reconcile to the true totals.")
    if counts.sum() != table[-1][-1]:
        raise ValueError("The count matrix does not reconcile to the grand total.")
    return class_names, counts


def annotation_color(color: tuple[float, ...]) -> str:
    """Use the dark or light text with greater contrast against the cell."""
    rgb = np.asarray(color[:3])
    linear_rgb = np.where(rgb <= 0.04045, rgb / 12.92, ((rgb + 0.055) / 1.055) ** 2.4)
    luminance = float(linear_rgb @ np.array([0.2126, 0.7152, 0.0722]))
    return "white" if luminance < 0.179 else "black"


def plot_matrix(
    matrix: np.ndarray, class_names: list[str], output: Path, *, percentages: bool
) -> None:
    if percentages:
        ticks = [0, 0.005, 0.02, 0.05, 0.10, 0.20, 0.50, 1.0]
        tick_formatter = FuncFormatter(lambda value, _: f"{100 * value:g}%")
        colorbar_label = "Row percentage (power scale)"
        title = "Confusion Matrix (Row Percentages)"
        number_format = ".2%"
        cell_fontsize = 16.5
    else:
        ceiling = MaxNLocator(nbins=7, integer=True).tick_values(0, matrix.max())[-1]
        inner_ticks = [v for v in (10, 50, 100, 300, 1000, 2000) if v < ceiling]
        ticks = [0, *inner_ticks, ceiling]
        tick_formatter = StrMethodFormatter("{x:,.0f}")
        colorbar_label = "Count (power scale)"
        title = "Confusion Matrix (Counts)"
        number_format = ",d"
        cell_fontsize = 21.0

    with plt.rc_context({"font.family": "serif", "font.serif": SERIF_FONTS, "axes.linewidth": 1.1}):
        figure = plt.figure(figsize=FIGURE_SIZE, facecolor="white")
        axes = figure.add_axes(HEATMAP_RECT)
        cbar_axes = figure.add_axes(COLORBAR_RECT)

        heatmap = axes.imshow(
            matrix,
            cmap=REFERENCE_CMAP,
            norm=PowerNorm(gamma=COLOR_EXPONENT, vmin=0, vmax=ticks[-1]),
            origin="upper",
            aspect="auto",
            interpolation="nearest",
        )

        positions = np.arange(len(class_names))
        axes.set_xticks(
            positions, class_names, rotation=42, ha="right", rotation_mode="anchor", fontsize=19
        )
        axes.set_yticks(positions, class_names, fontsize=19)
        axes.set_xlabel("True class", fontsize=23.5, fontweight="bold", labelpad=10)
        axes.set_ylabel("Predicted class", fontsize=23.5, fontweight="bold", labelpad=12)
        axes.set_title(title, fontsize=27, fontweight="bold", pad=16)
        axes.tick_params(length=5.0, width=1.1, pad=6.0)

        cell_edges = np.arange(len(class_names) + 1) - 0.5
        axes.set_xticks(cell_edges, minor=True)
        axes.set_yticks(cell_edges, minor=True)
        axes.grid(which="minor", color="white", linewidth=1.0)
        axes.tick_params(which="minor", bottom=False, left=False)

        for (row, column), value in np.ndenumerate(matrix):
            axes.text(
                column,
                row,
                format(value, number_format),
                ha="center",
                va="center",
                color=annotation_color(heatmap.cmap(heatmap.norm(value))),
                fontsize=cell_fontsize,
                fontweight="bold",
            )

        colorbar = figure.colorbar(heatmap, cax=cbar_axes, ticks=ticks, format=tick_formatter)
        colorbar.set_label(colorbar_label, fontsize=20, fontweight="bold", labelpad=12)
        colorbar.ax.tick_params(labelsize=17, length=5.0, width=1.1, pad=4.5)
        for label in colorbar.ax.get_yticklabels():
            label.set_fontfamily("Times New Roman")

        figure.savefig(output, dpi=600, facecolor="white")
        plt.close(figure)


def main() -> None:
    parser = ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("workbook", type=Path, help="Excel workbook with the count matrix")
    parser.add_argument("--output-dir", type=Path, default=Path(__file__).resolve().parent)
    args = parser.parse_args()

    class_names, counts = read_counts(args.workbook)
    row_totals = counts.sum(axis=1, keepdims=True)
    if (row_totals == 0).any():
        raise ValueError("A predicted class has zero observations. Its row percentage is undefined.")
    percentages = counts / row_totals
    args.output_dir.mkdir(parents=True, exist_ok=True)

    plot_matrix(
        counts, class_names, args.output_dir / "fig3a_confusion_matrix_counts.png", percentages=False
    )
    plot_matrix(
        percentages, class_names, args.output_dir / "fig3b_confusion_matrix_percentages.png", percentages=True
    )


if __name__ == "__main__":
    main()
