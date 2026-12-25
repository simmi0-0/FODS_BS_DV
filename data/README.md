## City report counts

`city_domestic_violence_reports.csv` is an aggregated snapshot queried on 24 December 2026 from:

- Austin APD [Crime Reports](https://data.austintexas.gov/resource/fdj4-gpfu.json), grouped by `date_extract_y(occ_date)`, filtered to `family_violence = 'Y'`. APD describes the data as report-written incidents and says only the highest-level offense is represented. Available from 2003; the 2026 count is partial through 19 December.
- Chicago Police Department [Crimes - 2001 to Present](https://data.cityofchicago.org/resource/ijzp-q8t2.json), grouped by `date_extract_y(date)`, filtered to `domestic = true`. The 2026 count is partial because the source omits the latest seven days.

The CSV columns are `city,year,reported_incidents,complete`. `complete=false` means the year is partial and is excluded from fitting. Do not interpolate Austin's missing 2002 count or use either partial 2026 count as a full-year total.

The Austin crime-report series and Chicago crime series use different police classification systems and are not directly comparable in level. Models are fit separately.

## Austin 911 calls

`austin_911_calls.csv` is the annual count of APD dispatch incidents in the APD 911 Calls for Service view, grouped by response year and `initial_problem_category`. It starts in 2023, excludes duplicate/cancelled calls as described by APD, and 2026 is partial through November. The categories are not a dedicated domestic-violence indicator; keep each category separate and describe them as dispatch calls, not confirmed abuse cases.
