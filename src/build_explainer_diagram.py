"""
Generates outputs/pipeline_diagram.png - a plain-English explainer of how
the pipeline works, end to end. Doesn't call the API, so it can be
regenerated any time independently of the other scripts.
"""

from pathlib import Path

import matplotlib.pyplot as plt

OUTPUTS_DIR = Path(__file__).resolve().parent.parent / "outputs"

TEAL = "#087c7f"
CORAL = "#ff6f61"
TEAL_DARK = "#05363d"
LEMON = "#f4c95d"

STEPS = [
    ("Pull", "10 series: BoE, ONS,\nFRED, Yahoo Finance -\n2016 to present", TEAL_DARK,
     "No API keys needed -\nall 4 sources are free,\npublic endpoints."),
    ("Model", "Excel: real policy rate\n& rebased equity index,\nas live formulas", CORAL,
     "=IF(OR(...),\"\",B-C) style\nformulas, not values\npasted from Python."),
    ("Chart", "5 UK vs US line charts\nbuilt inside the\nworkbook itself", TEAL,
     "Rates, inflation,\nunemployment, yields,\nrebased equities."),
    ("Summarise", "Summary sheet: latest,\n12-month change, min/\nmax/average per series", LEMON,
     "Formulas that find the\nlast PUBLISHED value,\nnot just the last row."),
    ("Explain", "Gemini reads the Summary\nsheet's own numbers,\nwrites the commentary", TEAL_DARK,
     "Written back into the\nworkbook - not a\nseparate file."),
]


def main() -> None:
    fig, ax = plt.subplots(figsize=(15, 4.8))
    ax.set_xlim(0, 15.2)
    ax.set_ylim(0, 4.8)
    ax.axis("off")

    box_w, box_h = 2.5, 1.3
    y_box = 2.7
    xs = [0.25 + i * 2.9 for i in range(len(STEPS))]

    ax.text(7.6, 4.5, "How the Global Markets & Macro Dashboard works", fontsize=15, fontweight="bold", color=TEAL_DARK, ha="center")

    for x, (label, example, color, note) in zip(xs, STEPS):
        ax.add_patch(plt.Rectangle((x, y_box), box_w, box_h, facecolor=color, edgecolor="white", linewidth=1.5, zorder=2))
        ax.text(x + box_w / 2, y_box + box_h - 0.28, label, ha="center", va="center", fontsize=12, fontweight="bold", color="white", zorder=3)
        ax.text(x + box_w / 2, y_box + 0.45, example, ha="center", va="center", fontsize=7.5, color="white", zorder=3)
        ax.text(x + box_w / 2, y_box - 0.15, note, ha="center", va="top", fontsize=7.3, color="#5a6c70", zorder=3)

    for x1 in xs[:-1]:
        ax.annotate(
            "", xy=(x1 + box_w + 0.4, y_box + box_h / 2), xytext=(x1 + box_w, y_box + box_h / 2),
            arrowprops=dict(arrowstyle="-|>", color=TEAL_DARK, linewidth=1.6), zorder=1,
        )

    ax.text(
        7.6, 0.35,
        "Excel does the modelling and charting (the actual deliverable) - GenAI's only job is to read\n"
        "the workbook's own computed numbers and write the commentary a research note would open with.",
        ha="center", va="center", fontsize=9.5, color="#5a6c70", style="italic",
    )

    fig.tight_layout()
    fig.savefig(OUTPUTS_DIR / "pipeline_diagram.png", dpi=150)
    plt.close(fig)
    print(f"Wrote {OUTPUTS_DIR / 'pipeline_diagram.png'}")


if __name__ == "__main__":
    main()
