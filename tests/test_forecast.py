import tempfile
import unittest
from pathlib import Path

import numpy as np
import pandas as pd

from src.forecast import (
    compare_world_cup_years,
    create_forecasts,
    forecast_cases,
    load_city_data,
    walk_forward_mae,
)


class ForecastTests(unittest.TestCase):
    def test_forecast_marks_world_cup_year(self):
        years = np.arange(2016, 2024)
        counts = np.array([100, 103, 105, 108, 111, 113, 116, 119])
        result = forecast_cases(years, counts, np.array([2029, 2030, 2031]), seed=7)

        self.assertEqual(result["world_cup_year"].tolist(), [False, True, False])
        self.assertTrue((result["lower_95"] <= result["forecast_incidents"]).all())
        self.assertTrue((result["forecast_incidents"] <= result["upper_95"]).all())

    def test_load_city_data_rejects_missing_years(self):
        content = (
            "city,year,reported_incidents,complete\n"
            "Test,2016,100,true\nTest,2017,105,true\nTest,2019,110,true\n"
            "Test,2020,115,true\nTest,2021,120,true\nTest,2022,125,true\n"
        )
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "cases.csv"
            path.write_text(content, encoding="utf-8")
            with self.assertRaisesRegex(ValueError, "gaps"):
                load_city_data(path)

    def test_forecasts_are_fit_separately_and_ignore_partial_year(self):
        data = load_city_data(Path("data/city_domestic_violence_reports.csv"))
        forecasts, metrics = create_forecasts(data, np.arange(2027, 2033))

        self.assertEqual(set(forecasts["city"]), {"Austin", "Chicago"})
        self.assertEqual(len(forecasts), 12)
        self.assertEqual(set(metrics), {"Austin", "Chicago"})
        self.assertTrue((forecasts["year"] == 2030).any())

    def test_world_cup_comparison_excludes_partial_2026(self):
        data = load_city_data(Path("data/city_domestic_violence_reports.csv"))
        comparison = compare_world_cup_years(data).set_index("city")

        self.assertEqual(comparison.loc["Austin", "n_world_cup"], 5)
        self.assertEqual(comparison.loc["Chicago", "n_world_cup"], 6)
        self.assertEqual(comparison.loc["Austin", "n_non_world_cup"], 18)
        self.assertEqual(comparison.loc["Chicago", "n_non_world_cup"], 18)
        self.assertAlmostEqual(comparison.loc["Austin", "mean_world_cup"], 7265.8)
        self.assertAlmostEqual(comparison.loc["Chicago", "mean_world_cup"], 59637.6666667)

    def test_walk_forward_trend_on_linear_data(self):
        years = np.arange(2010, 2018)
        counts = 100 + 5 * (years - years[0])
        trend_mae, last_value_mae = walk_forward_mae(years, counts)

        self.assertAlmostEqual(trend_mae, 0.0)
        self.assertGreater(last_value_mae, trend_mae)


if __name__ == "__main__":
    unittest.main()
