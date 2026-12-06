"""Render a single Mathtext expression from a UTF-8 source file to a transparent PNG."""
import argparse
from pathlib import Path

import matplotlib as mpl
from matplotlib.backends.backend_agg import FigureCanvasAgg
from matplotlib.figure import Figure


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path, help="UTF-8 file containing one expression")
    parser.add_argument("output", type=Path, help="destination PNG")
    parser.add_argument("--size", type=float, default=20, help="math font size in points")
    parser.add_argument("--color", default="#1E293B", help="theme text color")
    args = parser.parse_args()
    source = args.source.read_text(encoding="utf-8-sig").strip()
    if source.startswith("$") and source.endswith("$"):
        source = source[1:-1].strip()
    if not source or "$" in source or args.size <= 0:
        parser.error("Supply one mathematical expression and a positive font size.")
    with mpl.rc_context({"text.usetex": False, "mathtext.fontset": "stix"}):
        fig = Figure(figsize=(1, 1), dpi=300)
        FigureCanvasAgg(fig)
        fig.text(0, 0, f"${source}$", fontsize=args.size, color=args.color)
        fig.savefig(args.output, format="png", dpi=300, transparent=True,
                    bbox_inches="tight", pad_inches=0.04)


if __name__ == "__main__":
    main()
