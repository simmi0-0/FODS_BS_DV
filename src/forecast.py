"""City-specific forecasts of police-recorded domestic/family-violence incidents."""

from __future__ import annotations

import argparse
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
from scipy import stats


WORLD_CUP_YEARS = {2002, 2006, 2010, 2014, 2018, 2022, 2026, 2030, 2034}
OBSERVED_WORLD_CUP_YEARS = {2002, 2006, 2010, 2014, 2018, 2022, 2026}
MINIMUM_OBSERVATIONS = 6


def load_city_data(path: Path) -> pd.DataFrame:
    """Load city/year counts and flag whether each annual count is complete."""
    data = pd.read_csv(path)
    required = {"city", "year", "reported_incidents", "complete"}
    missing = required.difference(data.columns)
    if missing:
        raise ValueError(f"CSV is missing required columns: {', '.join(sorted(missing))}")
    if data.empty:
        raise ValueError("CSV has no observations.")

    data = data.loc[:, ["city", "year", "reported_incidents", "complete"]].copy()
    data["city"] = data["city"].astype("string").str.strip()
    data["year"] = pd.to_numeric(data["year"], errors="coerce")
    data["reported_incidents"] = pd.to_numeric(data["reported_incidents"], errors="coerce")
    data["complete"] = (
        data["complete"].astype("string").str.strip().str.lower().map({"true": True, "false": False})
    )
    if data.isna().any().any() or (data["city"] == "").any():
        raise ValueError("City, year, count, and complete flag must be present and valid.")
    if (data["year"] % 1 != 0).any():
        raise ValueError("year must contain whole years.")
    if (data["reported_incidents"] < 0).any() or (
        data["reported_incidents"] % 1 != 0
    ).any():
        raise ValueError("reported_incidents must be non-negative whole-number counts.")

    data["year"] = data["year"].astype(int)
    data["reported_incidents"] = data["reported_incidents"].astype(int)
    if data.duplicated(["city", "year"]).any():
        raise ValueError("Each city/year pair must appear only once.")
    data = data.sort_values(["city", "year"]).reset_index(drop=True)

    for city, city_rows in data.groupby("city"):
        complete_years = city_rows.loc[city_rows["complete"], "year"].to_numpy()
        if len(complete_years) < MINIMUM_OBSERVATIONS:
            raise ValueError(
                f"{city} has fewer than {MINIMUM_OBSERVATIONS} complete annual observations."
            )
        if len(complete_years) > 1 and not np.all(np.diff(complete_years) == 1):
            raise ValueError(
                f"{city} has gaps in complete years; do not silently interpolate missing counts."
            )
        if (city_rows.loc[~city_rows["complete"], "year"] <= complete_years.max()).any():
            raise ValueError(f"{city} has an incomplete year within its complete history.")
    return data


def fit_trend(years: np.ndarray, counts: np.ndarray) -> tuple[float, float]:
    """Fit a linear trend with the first observed year as the time origin."""
    x = np.asarray(years, dtype=float)
    y = np.asarray(counts, dtype=float)
    design = np.column_stack((np.ones(len(x)), x - x[0]))
    coefficients, _, _, _ = np.linalg.lstsq(design, y, rcond=None)
    return float(coefficients[0]), float(coefficients[1])


def walk_forward_mae(
    years: np.ndarray, counts: np.ndarray, minimum_train: int = 5
) -> tuple[float, float]:
    """Compare expanding-window trend and last-value forecasts on held-out years."""
    errors_trend: list[float] = []
    errors_last: list[float] = []
    for split in range(minimum_train, len(years)):
        intercept, slope = fit_trend(years[:split], counts[:split])
        predicted = intercept + slope * (years[split] - years[0])
        errors_trend.append(abs(float(counts[split]) - predicted))
        errors_last.append(abs(float(counts[split]) - float(counts[split - 1])))
    if not errors_trend:
        raise ValueError("Not enough observations for walk-forward validation.")
    return float(np.mean(errors_trend)), float(np.mean(errors_last))


def compare_world_cup_years(data: pd.DataFrame) -> pd.DataFrame:
    """Compare complete World Cup and non-World Cup years within each city."""
    historical = data.loc[
        data["complete"] & data["year"].between(2002, 2026)
    ].copy()
    historical["is_world_cup_year"] = historical["year"].isin(
        OBSERVED_WORLD_CUP_YEARS
    )
    results: list[dict[str, float | int | str]] = []
    for city, city_rows in historical.groupby("city", sort=True):
        cup = city_rows.loc[
            city_rows["is_world_cup_year"], "reported_incidents"
        ].to_numpy(dtype=float)
        other = city_rows.loc[
            ~city_rows["is_world_cup_year"], "reported_incidents"
        ].to_numpy(dtype=float)
        if len(cup) < 2 or len(other) < 2:
            raise ValueError(f"{city} needs at least two complete years in each comparison group.")

        cup_mean = float(cup.mean())
        other_mean = float(other.mean())
        difference = cup_mean - other_mean
        cup_variance = float(cup.var(ddof=1))
        other_variance = float(other.var(ddof=1))
        standard_error = float(np.sqrt(cup_variance / len(cup) + other_variance / len(other)))
        degrees_freedom = (cup_variance / len(cup) + other_variance / len(other)) ** 2 / (
            (cup_variance / len(cup)) ** 2 / (len(cup) - 1)
            + (other_variance / len(other)) ** 2 / (len(other) - 1)
        )
        test = stats.ttest_ind(cup, other, equal_var=False)
        critical = stats.t.ppf(0.975, degrees_freedom)
        results.append(
            {
                "city": city,
                "n_world_cup": len(cup),
                "mean_world_cup": cup_mean,
                "sd_world_cup": float(cup.std(ddof=1)),
                "n_non_world_cup": len(other),
                "mean_non_world_cup": other_mean,
                "sd_non_world_cup": float(other.std(ddof=1)),
                "mean_difference": difference,
                "percent_difference": difference / other_mean * 100,
                "ci_95_lower": difference - critical * standard_error,
                "ci_95_upper": difference + critical * standard_error,
                "welch_t": float(test.statistic),
                "welch_df": float(degrees_freedom),
                "p_value": float(test.pvalue),
            }
        )
    return pd.DataFrame(results)


def forecast_cases(
    years: np.ndarray,
    counts: np.ndarray,
    forecast_years: np.ndarray,
    *,
    model: str = "linear_trend",
    bootstrap_samples: int = 2000,
    seed: int = 42,
) -> pd.DataFrame:
    """Forecast with a linear trend or last-observation random-walk baseline."""
    years = np.asarray(years, dtype=float)
    counts = np.asarray(counts, dtype=float)
    forecast_years = np.asarray(forecast_years, dtype=float)
    if len(years) < MINIMUM_OBSERVATIONS or len(years) != len(counts):
        raise ValueError("Provide matching arrays with at least six observed years.")
    if bootstrap_samples < 100:
        raise ValueError("bootstrap_samples must be at least 100.")
    if len(forecast_years) == 0 or np.any(forecast_years <= years.max()):
        raise ValueError("Forecast years must be later than all observed years.")

    rng = np.random.default_rng(seed)
    draws = np.empty((bootstrap_samples, len(forecast_years)), dtype=float)
    if model == "linear_trend":
        origin = years[0]
        design = np.column_stack((np.ones(len(years)), years - origin))
        coefficients, _, _, _ = np.linalg.lstsq(design, counts, rcond=None)
        fitted = design @ coefficients
        residuals = counts - fitted
        residuals -= residuals.mean()
        future_design = np.column_stack((np.ones(len(forecast_years)), forecast_years - origin))
        point_estimate = future_design @ coefficients
        for index in range(bootstrap_samples):
            resampled = residuals[rng.integers(0, len(residuals), size=len(residuals))]
            bootstrap_coefficients, _, _, _ = np.linalg.lstsq(
                design, fitted + resampled, rcond=None
            )
            future_error = residuals[
                rng.integers(0, len(residuals), size=len(forecast_years))
            ]
            draws[index] = future_design @ bootstrap_coefficients + future_error
    elif model == "last_observation":
        innovations = np.diff(counts)
        innovations = innovations - innovations.mean()
        max_steps = int(np.max(forecast_years - years[-1]))
        sampled_changes = innovations[
            rng.integers(0, len(innovations), size=(bootstrap_samples, max_steps))
        ]
        paths = counts[-1] + np.cumsum(sampled_changes, axis=1)
        point_estimate = np.full(len(forecast_years), counts[-1], dtype=float)
        for index, forecast_year in enumerate(forecast_years):
            draws[:, index] = paths[:, int(forecast_year - years[-1]) - 1]
    else:
        raise ValueError(f"Unknown forecast model: {model}")

    lower, upper = np.percentile(draws, [2.5, 97.5], axis=0)
    result = pd.DataFrame(
        {
            "year": forecast_years.astype(int),
            "forecast_incidents": np.rint(np.maximum(point_estimate, 0)).astype(int),
            "lower_95": np.rint(np.maximum(lower, 0)).astype(int),
            "upper_95": np.rint(np.maximum(upper, 0)).astype(int),
            "model": model,
        }
    )
    result["world_cup_year"] = result["year"].isin(WORLD_CUP_YEARS)
    return result


def create_forecasts(
    data: pd.DataFrame, forecast_years: np.ndarray
) -> tuple[pd.DataFrame, dict[str, tuple[float, float]]]:
    """Fit each city separately; never pool city-specific classifications."""
    forecasts: list[pd.DataFrame] = []
    metrics: dict[str, tuple[float, float]] = {}
    for city, city_rows in data.groupby("city", sort=True):
        history = city_rows.loc[city_rows["complete"]].sort_values("year")
        years = history["year"].to_numpy()
        counts = history["reported_incidents"].to_numpy()
        trend_mae, last_value_mae = walk_forward_mae(years, counts)
        model = "linear_trend" if trend_mae < last_value_mae else "last_observation"
        city_forecast = forecast_cases(years, counts, forecast_years, model=model)
        city_forecast.insert(0, "city", city)
        forecasts.append(city_forecast)
        metrics[city] = (trend_mae, last_value_mae)
    return pd.concat(forecasts, ignore_index=True), metrics


def save_plot(
    data: pd.DataFrame, forecasts: pd.DataFrame, path: Path
) -> None:
    """Plot each city's actual count and forecast on its own scale."""
    cities = sorted(data["city"].unique())
    fig, axes = plt.subplots(len(cities), 1, figsize=(10, 4.5 * len(cities)), squeeze=False)
    for axis, city in zip(axes[:, 0], cities):
        city_data = data[data["city"] == city]
        complete = city_data[city_data["complete"]]
        partial = city_data[~city_data["complete"]]
        city_forecast = forecasts[forecasts["city"] == city]
        axis.plot(
            complete["year"],
            complete["reported_incidents"],
            marker="o",
            label="Complete recorded reports",
        )
        if not partial.empty:
            axis.scatter(
                partial["year"],
                partial["reported_incidents"],
                marker="x",
                color="black",
                label="Partial year (not used to fit)",
                zorder=3,
            )
        axis.plot(
            city_forecast["year"],
            city_forecast["forecast_incidents"],
            marker="o",
            linestyle="--",
            label="Selected forecast model",
        )
        axis.fill_between(
            city_forecast["year"],
            city_forecast["lower_95"],
            city_forecast["upper_95"],
            alpha=0.2,
            label="95% bootstrap prediction interval",
        )
        visible_years = set(city_data["year"].astype(int)) | set(
            city_forecast["year"].astype(int)
        )
        for year in sorted(visible_years.intersection(WORLD_CUP_YEARS)):
            axis.axvline(year, color="tab:red", alpha=0.25, linestyle=":")
        axis.set(title=city, xlabel="Calendar year", ylabel="Recorded incidents")
        axis.grid(alpha=0.2)
        axis.legend()
    fig.suptitle("City-specific domestic/family-violence report trends", y=1.0)
    fig.tight_layout()
    path.parent.mkdir(parents=True, exist_ok=True)
    fig.savefig(path, dpi=160, bbox_inches="tight")
    plt.close(fig)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--data",
        type=Path,
        default=Path("data/city_domestic_violence_reports.csv"),
    )
    parser.add_argument("--start-year", type=int, default=2027)
    parser.add_argument("--end-year", type=int, default=2032)
    parser.add_argument("--output-dir", type=Path, default=Path("outputs"))
    args = parser.parse_args()
    if args.start_year > args.end_year:
        parser.error("--start-year must be no later than --end-year")

    data = load_city_data(args.data)
    forecast_years = np.arange(args.start_year, args.end_year + 1)
    forecasts, metrics = create_forecasts(data, forecast_years)
    comparison = compare_world_cup_years(data)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    forecast_path = args.output_dir / "city_forecasts_2027_2032.csv"
    comparison_path = args.output_dir / "world_cup_year_comparison.csv"
    forecasts.to_csv(forecast_path, index=False)
    comparison.to_csv(comparison_path, index=False)
    save_plot(data, forecasts, args.output_dir / "city_forecasts.png")

    for city, (trend_mae, last_value_mae) in metrics.items():
        selected = forecasts.loc[forecasts["city"] == city, "model"].iloc[0]
        print(
            f"{city}: walk-forward MAE trend={trend_mae:,.0f}; "
            f"last-value baseline={last_value_mae:,.0f}; selected={selected}"
        )
    print(f"Saved city-specific forecasts: {forecast_path}")
    print(forecasts.to_string(index=False))
    print(f"Saved World Cup-year comparison: {comparison_path}")
    print(comparison.to_string(index=False))
    print("Forecasts are selected-model baselines, not estimates of a causal World Cup effect.")


if __name__ == "__main__":
    main()
