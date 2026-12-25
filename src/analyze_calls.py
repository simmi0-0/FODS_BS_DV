"""Summarize Austin's recent 911 dispatch categories separately from crime reports."""

from __future__ import annotations

import argparse
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--data", type=Path, default=Path("data/austin_911_calls.csv"))
    parser.add_argument("--output-dir", type=Path, default=Path("outputs"))
    args = parser.parse_args()

    data = pd.read_csv(args.data)
    required = {"year", "initial_problem_category", "calls", "complete"}
    missing = required.difference(data.columns)
    if missing:
        raise ValueError(f"CSV is missing required columns: {', '.join(sorted(missing))}")
    data["year"] = pd.to_numeric(data["year"], errors="raise").astype(int)
    data["calls"] = pd.to_numeric(data["calls"], errors="raise").astype(int)
    data["complete"] = data["complete"].astype(str).str.strip().str.lower().map(
        {"true": True, "false": False}
    )
    if data["complete"].isna().any() or (data["calls"] < 0).any():
        raise ValueError("Call counts must be non-negative and complete flags must be true/false.")

    args.output_dir.mkdir(parents=True, exist_ok=True)
    output_path = args.output_dir / "austin_911_category_summary.csv"
    data.to_csv(output_path, index=False)

    fig, axis = plt.subplots(figsize=(10, 5.5))
    for category, rows in data.groupby("initial_problem_category", sort=True):
        complete = rows[rows["complete"]]
        partial = rows[~rows["complete"]]
        axis.plot(complete["year"], complete["calls"], marker="o", label=category)
        if not partial.empty:
            axis.scatter(partial["year"], partial["calls"], marker="x", color="black", zorder=3)
    axis.set(
        title="Austin APD 911 dispatch calls by initial problem category",
        xlabel="Calendar year",
        ylabel="Dispatch incidents",
    )
    axis.text(
        0.01,
        0.02,
        "2026 is partial. Categories are not IPV-specific and are not confirmed abuse cases.",
        transform=axis.transAxes,
        fontsize=8,
    )
    axis.grid(alpha=0.2)
    axis.legend()
    fig.tight_layout()
    fig.savefig(args.output_dir / "austin_911_category_counts.png", dpi=160)
    plt.close(fig)
    print(f"Saved separate 911-call summary: {output_path}")
    print("911 dispatch categories are not domestic-abuse case counts.")


if __name__ == "__main__":
    main()
