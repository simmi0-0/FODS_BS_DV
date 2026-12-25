# Domestic/family-violence reports across U.S. cities

This project compares city-specific police-recorded domestic/family-violence incident counts for **Austin, Texas** and **Chicago, Illinois**. These two cities have open records with a relevant flag and long annual histories. They are not the complete list of 2026 FIFA host cities; they were selected for usable data coverage, not because they are host cities.

The analysis includes World Cup years from 2002 through 2026 and forecasts 2027–2032. The model forecasts each city's own series separately; it never pools the city counts as if the definitions were identical.

## What is counted

- **Austin:** APD crime-report records with `Family Violence = Y`, grouped by the incident's occurred year. APD says this source contains incidents where a report was written and shows only the highest-level offense in an incident.
- **Chicago:** CPD reported crime records with `Domestic = true`, grouped by incident date. The city notes that preliminary classifications can change and warns against using the data for comparison purposes over time.

These are not perfectly equivalent legal or administrative definitions. Absolute counts should not be read as a ranking of city safety or prevalence. A report count is not the true amount of abuse and does not include incidents never reported to police.

**2026 is partial** in both source snapshots and is shown for context, not used to fit the annual forecast. Austin's source runs from 2003, so there is no Austin 2002 value. The complete histories used for forecasting end in 2025.

Austin also has a recent 911 calls-for-service series, included separately as `data/austin_911_calls.csv`. Its initial dispatch categories are broad; `Disturbance`, `Assault`, and `Child Abuse/Neglect` are not IPV-specific. It starts in 2023 and is not mixed into the crime-report model. No compatible multi-city 911 series was identified.

## Sources and data

- [Austin APD Crime Reports](https://data.austintexas.gov/Public-Safety/Crime-Reports/fdj4-gpfu)
- [Austin APD 911 Calls for Service, 2023–2026](https://data.austintexas.gov/Public-Safety/APD-911-Calls-for-Service-2023-2026/e687-fx2y)
- [Chicago Crimes — 2001 to Present](https://data.cityofchicago.org/Public-Safety/Crimes-2001-to-Present/ijzp-q8t2)

The aggregated snapshot and filters are documented in `data/README.md`. These open datasets are updated, and refreshed results may differ from the committed snapshot.

## Run

```powershell
python -m pip install -r requirements.txt
python src\forecast.py
python src\analyze_calls.py
python -m src.generate_reports
```

The model creates `outputs\city_forecasts_2027_2032.csv` and `outputs\city_forecasts.png`. For each city it compares an ordinary least-squares trend with a last-observation baseline using expanding-window walk-forward MAE, then forecasts with the better backtest model. Prediction intervals are bootstrap-based. The World Cup years are marked for context but are **not** a predictor: with only a few tournaments, annual records cannot support a reliable causal estimate of tournament impact.

The call analysis writes a separate chart and excludes partial 2026 when summarizing complete-year comparisons. For a match-day study, use reviewed date-level data and specific fixture dates; annual totals cannot isolate match periods.

The forecast script also writes `outputs\world_cup_year_comparison.csv`. The report generator reads the current forecast and comparison outputs and creates `word\statistics_report.docx` and `word\fundamentals_of_data_science_report.docx`. Rerun the forecast and report commands after changing input data or analysis code to keep the reports synchronized.
