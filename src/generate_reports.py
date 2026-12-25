"""Generate the Statistics and Fundamentals of Data Science project reports."""

from __future__ import annotations

from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src.forecast import load_city_data, walk_forward_mae


ROOT = Path(__file__).resolve().parents[1]
DATA_DIR = ROOT / "data"
OUTPUT_DIR = ROOT / "outputs"
WORD_DIR = ROOT / "word"


STATISTICS_REFERENCES = [
    "Brimicombe, A. J., & Cafe, R. (2012). Beware, win or lose: Domestic violence and the World Cup. Journal of Public Health, 34(1), 1–3. https://doi.org/10.1093/pubmed/fdr110",
    "Centers for Disease Control and Prevention. (2024). About intimate partner violence. https://www.cdc.gov/intimate-partner-violence/about/index.html",
    "Centers for Disease Control and Prevention. (2022). The National Intimate Partner and Sexual Violence Survey: 2016/2017 report on intimate partner violence. https://www.cdc.gov/nisvs/documentation/nisvsReportonIPV_2022.pdf",
    "City of Austin. (n.d.). Crime reports [Data set]. Austin Open Data Portal. https://data.austintexas.gov/Public-Safety/Crime-Reports/fdj4-gpfu",
    "City of Chicago. (n.d.). Crimes—2001 to present [Data set]. Chicago Data Portal. https://data.cityofchicago.org/Public-Safety/Crimes-2001-to-Present/ijzp-q8t2",
    "Cleveland, W. S., & McGill, R. (1984). Graphical perception: Theory, experimentation, and application to the development of graphical methods. Journal of the American Statistical Association, 79(387), 531–554. https://doi.org/10.1080/01621459.1984.10478080",
    "Harris, C. R., Millman, K. J., van der Walt, S. J., Gommers, R., Virtanen, P., Cournapeau, D., Wieser, E., Taylor, J., Berg, S., Smith, N. J., Kern, R., Picus, M., Hoyer, S., van Kerkwijk, M. H., Brett, M., Haldane, A., del Río, J. F., Wiebe, M., Peterson, P., ... Oliphant, T. E. (2020). Array programming with NumPy. Nature, 585, 357–362. https://doi.org/10.1038/s41586-020-2649-2",
    "Hyndman, R. J., & Athanasopoulos, G. (2021). Forecasting: Principles and practice (3rd ed.). OTexts. https://otexts.com/fpp3/",
    "Hyndman, R. J., & Koehler, A. B. (2006). Another look at measures of forecast accuracy. International Journal of Forecasting, 22(4), 679–688. https://doi.org/10.1016/j.ijforecast.2006.03.001",
    "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. Computing in Science & Engineering, 9(3), 90–95. https://doi.org/10.1109/MCSE.2007.55",
    "McKinney, W. (2010). Data structures for statistical computing in Python. In S. van der Walt & J. Millman (Eds.), Proceedings of the 9th Python in Science Conference (pp. 56–61). https://doi.org/10.25080/Majora-92bf1922-00a",
    "Tashman, L. J. (2000). Out-of-sample tests of forecasting accuracy: An analysis and review. International Journal of Forecasting, 16(4), 437–450. https://doi.org/10.1016/S0169-2070(00)00065-0",
    "Welch, B. L. (1947). The generalization of Student’s problem when several different population variances are involved. Biometrika, 34(1/2), 28–35. https://doi.org/10.1093/biomet/34.1-2.28",
    "Wilke, C. O. (2019). Fundamentals of data visualization: A primer on making informative and compelling figures. O’Reilly Media. https://clauswilke.com/dataviz/",
    "World Health Organization. (2021). Violence against women prevalence estimates, 2018. https://www.who.int/publications/i/item/9789240022256",
]


FDS_REFERENCES = [
    "Brimicombe, A. J., & Cafe, R. (2012). Beware, win or lose: Domestic violence and the World Cup. Journal of Public Health, 34(1), 1–3. https://doi.org/10.1093/pubmed/fdr110",
    "Centers for Disease Control and Prevention. (2024). About intimate partner violence. https://www.cdc.gov/intimate-partner-violence/about/index.html",
    "City of Austin. (n.d.). Crime reports [Data set]. Austin Open Data Portal. https://data.austintexas.gov/Public-Safety/Crime-Reports/fdj4-gpfu",
    "City of Chicago. (n.d.). Crimes—2001 to present [Data set]. Chicago Data Portal. https://data.cityofchicago.org/Public-Safety/Crimes-2001-to-Present/ijzp-q8t2",
    "Donoho, D. (2017). 50 years of data science. Journal of Computational and Graphical Statistics, 26(4), 745–766. https://doi.org/10.1080/10618600.2017.1384734",
    "Harris, C. R., Millman, K. J., van der Walt, S. J., Gommers, R., Virtanen, P., Cournapeau, D., Wieser, E., Taylor, J., Berg, S., Smith, N. J., Kern, R., Picus, M., Hoyer, S., van Kerkwijk, M. H., Brett, M., Haldane, A., del Río, J. F., Wiebe, M., Peterson, P., ... Oliphant, T. E. (2020). Array programming with NumPy. Nature, 585, 357–362. https://doi.org/10.1038/s41586-020-2649-2",
    "Hyndman, R. J., & Athanasopoulos, G. (2021). Forecasting: Principles and practice (3rd ed.). OTexts. https://otexts.com/fpp3/",
    "Hunter, J. D. (2007). Matplotlib: A 2D graphics environment. Computing in Science & Engineering, 9(3), 90–95. https://doi.org/10.1109/MCSE.2007.55",
    "Kelleher, J. D., Namee, B. M., & D’Arcy, A. (2020). Fundamentals of machine learning for predictive data analytics (2nd ed.). MIT Press.",
    "Kuhn, M., & Johnson, K. (2013). Applied predictive modeling. Springer. https://doi.org/10.1007/978-1-4614-6849-3",
    "McKinney, W. (2010). Data structures for statistical computing in Python. In S. van der Walt & J. Millman (Eds.), Proceedings of the 9th Python in Science Conference (pp. 56–61). https://doi.org/10.25080/Majora-92bf1922-00a",
    "Tashman, L. J. (2000). Out-of-sample tests of forecasting accuracy: An analysis and review. International Journal of Forecasting, 16(4), 437–450. https://doi.org/10.1016/S0169-2070(00)00065-0",
    "Virtanen, P., Gommers, R., Oliphant, T. E., Haberland, M., Reddy, T., Cournapeau, D., Burovski, E., Peterson, P., Weckesser, W., Bright, J., van der Walt, S. J., Brett, M., Wilson, J., Millman, K. J., Mayorov, N., Nelson, A. R. J., Jones, E., Kern, R., Larson, E., ... Vázquez-Baeza, Y. (2020). SciPy 1.0: Fundamental algorithms for scientific computing in Python. Nature Methods, 17, 261–272. https://doi.org/10.1038/s41592-019-0686-2",
    "Wickham, H. (2014). Tidy data. Journal of Statistical Software, 59(10), 1–23. https://doi.org/10.18637/jss.v059.i10",
    "Wilke, C. O. (2019). Fundamentals of data visualization: A primer on making informative and compelling figures. O’Reilly Media. https://clauswilke.com/dataviz/",
    "World Health Organization. (2021). Violence against women prevalence estimates, 2018. https://www.who.int/publications/i/item/9789240022256",
]


def set_cell_shading(cell, color: str) -> None:
    properties = cell._tc.get_or_add_tcPr()
    shading = OxmlElement("w:shd")
    shading.set(qn("w:fill"), color)
    properties.append(shading)


def add_page_number(paragraph) -> None:
    paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = paragraph.add_run()
    field = OxmlElement("w:fldSimple")
    field.set(qn("w:instr"), "PAGE")
    run._r.addnext(field)


def configure_document(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    add_page_number(section.header.paragraphs[0])
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(12)
    normal.paragraph_format.line_spacing = 2
    normal.paragraph_format.space_after = Pt(0)
    for style_name in ("Heading 1", "Heading 2"):
        style = doc.styles[style_name]
        style.font.name = "Times New Roman"
        style.font.size = Pt(12)
        style.font.bold = True
        style.paragraph_format.keep_with_next = True


def add_title_page(doc: Document, title: str, course: str) -> None:
    for _ in range(4):
        doc.add_paragraph()
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = p.add_run(title)
    run.bold = True
    doc.add_paragraph("Austin and Chicago, 2002–2032", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("[Student Name]", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("[Institution]", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(course, style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("[Instructor]", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("[Due Date]", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph("Project report", style=None).alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_page_break()


def add_heading(doc: Document, title: str, level: int = 1) -> None:
    paragraph = doc.add_paragraph(style=f"Heading {level}")
    paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER if level == 1 else WD_ALIGN_PARAGRAPH.LEFT
    paragraph.add_run(title)


def add_body(doc: Document, text: str) -> None:
    doc.add_paragraph(text)


def add_table(doc: Document, headers: list[str], rows: list[list[str]]) -> None:
    table = doc.add_table(rows=1, cols=len(headers))
    table.style = "Table Grid"
    for cell, text in zip(table.rows[0].cells, headers):
        cell.text = text
        set_cell_shading(cell, "D9EAF7")
        for run in cell.paragraphs[0].runs:
            run.bold = True
            run.font.name = "Times New Roman"
            run.font.size = Pt(9)
    for row in rows:
        cells = table.add_row().cells
        for cell, text in zip(cells, row):
            cell.text = text
            for paragraph in cell.paragraphs:
                paragraph.paragraph_format.line_spacing = 1
                for run in paragraph.runs:
                    run.font.name = "Times New Roman"
                    run.font.size = Pt(9)
    doc.add_paragraph()


def add_references(doc: Document, references: list[str]) -> None:
    doc.add_page_break()
    add_heading(doc, "References")
    for reference in sorted(references, key=str.casefold):
        paragraph = doc.add_paragraph(reference)
        paragraph.paragraph_format.left_indent = Inches(0.5)
        paragraph.paragraph_format.first_line_indent = Inches(-0.5)
        paragraph.paragraph_format.line_spacing = 2
        paragraph.paragraph_format.space_after = Pt(0)


def significance_sentence(comparison: pd.DataFrame) -> str:
    statements = []
    for row in comparison.itertuples(index=False):
        status = "statistically significant" if row.p_value < 0.05 else "not statistically significant"
        statements.append(f"{row.city}'s exploratory Welch test was {status} (p = {row.p_value:.3f})")
    return " ".join(statements)


def add_forecast_figure(doc: Document) -> None:
    figure_path = OUTPUT_DIR / "city_forecasts.png"
    if not figure_path.exists():
        raise FileNotFoundError(
            f"Required forecast figure not found: {figure_path}. Run python src\\forecast.py first."
        )
    doc.add_picture(str(figure_path), width=Inches(6.3))
    doc.paragraphs[-1].alignment = WD_ALIGN_PARAGRAPH.CENTER
    caption = doc.add_paragraph()
    caption.paragraph_format.line_spacing = 1
    caption.add_run("Figure 1\n").bold = True
    caption.add_run(
        "Complete annual counts and city-specific forecasts. Partial-year counts are not used for fitting; shaded areas show bootstrap prediction intervals."
    ).italic = True


def format_number(value: float) -> str:
    return f"{value:,.0f}"


def model_name(forecasts: pd.DataFrame, city: str) -> str:
    model = forecasts.loc[forecasts["city"] == city, "model"].iloc[0]
    return "last-observation baseline" if model == "last_observation" else "linear trend"


def validation_metrics() -> dict[str, tuple[float, float]]:
    data = load_city_data(DATA_DIR / "city_domestic_violence_reports.csv")
    metrics = {}
    for city, rows in data.groupby("city", sort=True):
        complete = rows.loc[rows["complete"]].sort_values("year")
        metrics[city] = walk_forward_mae(
            complete["year"].to_numpy(), complete["reported_incidents"].to_numpy()
        )
    return metrics


def city_row(comparison: pd.DataFrame, city: str):
    matches = comparison.loc[comparison["city"] == city]
    if matches.empty:
        raise ValueError(f"Comparison output does not include {city}.")
    return matches.iloc[0]


def forecast_row(forecasts: pd.DataFrame, city: str, year: int):
    matches = forecasts.loc[(forecasts["city"] == city) & (forecasts["year"] == year)]
    if matches.empty:
        raise ValueError(f"Forecast output does not include {city} for {year}.")
    return matches.iloc[0]


def build_statistics_report(
    comparison: pd.DataFrame,
    forecasts: pd.DataFrame,
    metrics: dict[str, tuple[float, float]],
) -> Document:
    doc = Document()
    configure_document(doc)
    add_title_page(doc, "Domestic/Family-Violence Reports in World Cup and Non-World-Cup Years", "Statistics")

    austin = city_row(comparison, "Austin")
    chicago = city_row(comparison, "Chicago")
    austin_2030 = forecast_row(forecasts, "Austin", 2030)
    chicago_2030 = forecast_row(forecasts, "Chicago", 2030)
    add_heading(doc, "Abstract")
    add_body(
        doc,
        f"This project examines annual police-recorded domestic/family-violence reports in Austin, Texas, and Chicago, Illinois, comparing complete World Cup calendar years with complete non-World-Cup years and generating city-specific forecasts through {int(forecasts['year'].max())}. Austin’s mean was {format_number(austin['mean_world_cup'])} in World Cup years (n = {int(austin['n_world_cup'])}) and {format_number(austin['mean_non_world_cup'])} in other years (n = {int(austin['n_non_world_cup'])}); Chicago’s means were {format_number(chicago['mean_world_cup'])} (n = {int(chicago['n_world_cup'])}) and {format_number(chicago['mean_non_world_cup'])} (n = {int(chicago['n_non_world_cup'])}), respectively. {significance_sentence(comparison)}. Forecast backtesting selected {forecasts.loc[forecasts['city'] == 'Austin', 'model'].iloc[0]} for Austin and {forecasts.loc[forecasts['city'] == 'Chicago', 'model'].iloc[0]} for Chicago, with 2030 point estimates of {format_number(austin_2030['forecast_incidents'])} and {format_number(chicago_2030['forecast_incidents'])}, respectively. These results describe administrative counts, not prevalence or causal tournament effects; the city definitions differ, and 2026 partial counts were excluded."
    )
    add_body(doc, "Keywords: intimate partner violence, World Cup, police records, Welch test, forecasting")

    add_heading(doc, "Introduction")
    add_body(
        doc,
        "Intimate partner violence (IPV) is a major public-health and safety issue, but police-recorded incidents represent only a subset of victimization and depend on reporting, enforcement, and classification practices (Centers for Disease Control and Prevention [CDC], 2022, 2024; World Health Organization [WHO], 2021). Public discussion has linked major football tournaments with changes in domestic abuse reports. Brimicombe and Cafe (2012) urge caution in interpreting World Cup-related domestic-violence claims. This project tests a narrow descriptive question: do the average annual counts in two city datasets differ between World Cup and non-World-Cup calendar years?"
    )
    add_body(
        doc,
        "The hypothesis is assessed separately for each city: H0: the mean recorded count in World Cup years equals the mean in non-World-Cup years; H1: the means differ. Since annual records are observational and potentially dependent, the tests are exploratory and cannot establish that a tournament caused any difference (Brimicombe & Cafe, 2012)."
    )

    add_heading(doc, "Data and Measures")
    add_body(
        doc,
        "Austin’s series counts Austin Police Department reports marked Family Violence = Y, grouped by incident occurrence year. Chicago’s series counts Chicago Police Department records marked Domestic = true, grouped by incident date (City of Austin, n.d.; City of Chicago, n.d.). Both datasets are administrative records rather than population surveys. The definitions, coding rules, and reporting practices are not equivalent; therefore, all analyses are city-specific and raw city totals are not compared as measures of relative safety."
    )
    add_body(
        doc,
        "The comparison includes complete years through 2025. Austin has no 2002 observation, so it has five complete World Cup years (2006–2022), compared with 18 non-World-Cup years. Chicago has six complete tournament years (2002–2022), compared with 18 other years. The 2026 rows are partial and excluded. Austin’s source begins in 2003; annual aggregation also cannot isolate match dates or short-term changes."
    )

    add_heading(doc, "Statistical Method")
    add_body(
        doc,
        "For each city, the script calculated arithmetic means and sample standard deviations in the two groups. It estimated the World Cup minus non-World-Cup mean difference and a two-sided 95% Welch confidence interval, then applied Welch’s unequal-variance independent-samples t-test (Welch, 1947). Welch’s procedure avoids assuming equal group variances, but it does not correct for secular trends, serial dependence, changing population size, policy changes, or dataset reclassification. The visualization and numerical summaries were generated using pandas, NumPy, and Matplotlib (Harris et al., 2020; Hunter, 2007; McKinney, 2010); figures are interpreted with attention to perceptual clarity (Cleveland & McGill, 1984; Wilke, 2019)."
    )
    add_body(
        doc,
        "Forecasting used complete annual observations separately for each city. The analysis compared a linear trend and a last-observation baseline using expanding-window, one-year-ahead mean absolute error (MAE), following standard out-of-sample forecasting practice (Hyndman & Athanasopoulos, 2021; Tashman, 2000). The model with the smaller MAE was used for 2027–2032 forecasts, with bootstrap prediction intervals. MAE is reported on the original incident-count scale (Hyndman & Koehler, 2006). Tournament-year status was not used as a predictor."
    )

    add_heading(doc, "Results")
    comparison_rows = []
    for row in comparison.itertuples(index=False):
        comparison_rows.append(
            [
                row.city,
                f"{row.n_world_cup}",
                format_number(row.mean_world_cup),
                f"{row.n_non_world_cup}",
                format_number(row.mean_non_world_cup),
                f"{row.mean_difference:,.0f} ({row.percent_difference:+.2f}%)",
                f"[{row.ci_95_lower:,.0f}, {row.ci_95_upper:,.0f}]",
                f"{row.welch_t:.2f} ({row.welch_df:.1f}), p = {row.p_value:.3f}",
            ]
        )
    add_table(
        doc,
        ["City", "WC n", "WC mean", "Other n", "Other mean", "Difference", "95% CI", "Welch test"],
        comparison_rows,
    )
    add_body(
        doc,
        f"Austin averaged {format_number(austin['mean_world_cup'])} reports in complete World Cup years and {format_number(austin['mean_non_world_cup'])} in other years, a difference of {austin['mean_difference']:,.0f} ({austin['percent_difference']:+.2f}%), t({austin['welch_df']:.2f}) = {austin['welch_t']:.2f}, p = {austin['p_value']:.3f}. Chicago averaged {format_number(chicago['mean_world_cup'])} in World Cup years and {format_number(chicago['mean_non_world_cup'])} in other years, a difference of {chicago['mean_difference']:,.0f} ({chicago['percent_difference']:+.2f}%), t({chicago['welch_df']:.2f}) = {chicago['welch_t']:.2f}, p = {chicago['p_value']:.3f}. The 95% confidence intervals are [{austin['ci_95_lower']:,.0f}, {austin['ci_95_upper']:,.0f}] for Austin and [{chicago['ci_95_lower']:,.0f}, {chicago['ci_95_upper']:,.0f}] for Chicago. {significance_sentence(comparison)}."
    )
    austin_mae = metrics["Austin"]
    chicago_mae = metrics["Chicago"]
    add_body(
        doc,
        f"Backtesting selected the {model_name(forecasts, 'Austin')} for Austin (trend versus baseline MAE: {austin_mae[0]:,.0f} versus {austin_mae[1]:,.0f}) and the {model_name(forecasts, 'Chicago')} for Chicago (MAE: {chicago_mae[0]:,.0f} versus {chicago_mae[1]:,.0f}). The 2030 point forecasts are {format_number(austin_2030['forecast_incidents'])} for Austin (95% bootstrap interval: {austin_2030['lower_95']:,}–{austin_2030['upper_95']:,}) and {format_number(chicago_2030['forecast_incidents'])} for Chicago ({chicago_2030['lower_95']:,}–{chicago_2030['upper_95']:,}). Prediction intervals widen with horizon. These are baseline extrapolations, not estimates of a World Cup effect."
    )
    forecast_rows = []
    for row in forecasts.itertuples(index=False):
        if row.year in (2027, 2030, 2032):
            forecast_rows.append(
                [row.city, str(row.year), format_number(row.forecast_incidents), f"{row.lower_95:,}–{row.upper_95:,}", row.model]
            )
    add_table(doc, ["City", "Year", "Point forecast", "95% bootstrap interval", "Selected model"], forecast_rows)
    add_forecast_figure(doc)

    add_heading(doc, "Discussion")
    add_body(
        doc,
        f"The World Cup-minus-other-year differences have opposite directions: {austin['mean_difference']:,.0f} for Austin and {chicago['mean_difference']:,.0f} for Chicago. {significance_sentence(comparison)}. It would be misleading to pool the raw counts because city definitions and scales differ. Further, annual observations are not independent in the ordinary sense when counts are trending or classifications change, so the Welch p-values should not be treated as definitive causal tests."
    )
    add_body(
        doc,
        "Limitations include underreporting of abuse, administrative changes, population changes, inconsistent operational definitions, only five or six tournament observations, annual rather than match-level timing, and the incomplete 2026 data. The data cannot establish a national average or a causal relationship. A stronger follow-up would use harmonized incident-level records from multiple host cities, population denominators, matched comparison locations, tournament dates, and a prespecified interrupted-time-series or difference-in-differences design. Ethical reporting should avoid implying that an observed administrative count captures the full prevalence of violence (CDC, 2024; WHO, 2021)."
    )
    add_heading(doc, "Conclusion")
    add_body(
        doc,
        f"In the available complete annual records, Austin’s World Cup-minus-other-year difference is {austin['mean_difference']:,.0f} and Chicago’s is {chicago['mean_difference']:,.0f}. {significance_sentence(comparison)}. The {int(forecasts['year'].min())}–{int(forecasts['year'].max())} projections are city-specific baselines, not causal forecasts of tournament-related harm. Better standardized and time-resolved data are required to answer whether World Cup match periods coincide with changes in reports."
    )
    add_references(doc, STATISTICS_REFERENCES)
    return doc


def build_fds_report(
    comparison: pd.DataFrame,
    forecasts: pd.DataFrame,
    metrics: dict[str, tuple[float, float]],
) -> Document:
    doc = Document()
    configure_document(doc)
    add_title_page(doc, "A Reproducible Data Science Workflow for Domestic-Violence Report Analysis", "Fundamentals of Data Science")

    austin = city_row(comparison, "Austin")
    chicago = city_row(comparison, "Chicago")
    austin_2030 = forecast_row(forecasts, "Austin", 2030)
    chicago_2030 = forecast_row(forecasts, "Chicago", 2030)
    add_heading(doc, "Abstract")
    add_body(
        doc,
        f"This report documents a reproducible Python workflow for analyzing police-recorded domestic/family-violence reports in Austin and Chicago. The pipeline validates city-year data, separates incomplete years, computes a World Cup-year comparison, evaluates simple forecasting baselines using walk-forward validation, produces bootstrap forecast intervals, and generates figures and CSV outputs. The 2030 point forecasts are {format_number(austin_2030['forecast_incidents'])} for Austin and {format_number(chicago_2030['forecast_incidents'])} for Chicago. The project illustrates the data-science lifecycle and its limitations: data definitions differ, 2026 is partial, counts are not prevalence, and annual comparisons do not establish causation."
    )
    add_body(doc, "Keywords: data science, data quality, reproducibility, time series, Python")

    add_heading(doc, "Problem and Data-Science Context")
    add_body(
        doc,
        "The project asks how annual police-recorded family/domestic-violence incident counts compare between FIFA World Cup calendar years and other years, and what simple annual baselines project through 2032. Data science combines problem formulation, data acquisition and preparation, analysis, modeling, evaluation, communication, and responsible interpretation rather than treating a model as the entire project (Donoho, 2017; Kelleher et al., 2020; Kuhn & Johnson, 2013)."
    )
    add_body(
        doc,
        "Claims about domestic violence and major football tournaments have received public and scholarly attention, but should be evaluated carefully rather than presumed (Brimicombe & Cafe, 2012)."
    )
    add_body(
        doc,
        "The sources are Austin’s public Crime Reports dataset, filtered to Family Violence = Y, and Chicago’s Crimes—2001 to Present dataset, filtered to Domestic = true (City of Austin, n.d.; City of Chicago, n.d.). These are different administrative definitions. They record reported police incidents, not all incidents or underlying population prevalence. IPV is a serious public-health issue, but the analysis must not overstate what these particular datasets measure (CDC, 2022, 2024; WHO, 2021)."
    )

    add_heading(doc, "Data Preparation and Quality")
    add_body(
        doc,
        "The CSV is organized as one row per city and year with a count and a complete flag, a tidy tabular structure in which each observation and variable has a clear representation (Wickham, 2014). The loader checks required columns, missing or invalid values, integer years/counts, negative counts, duplicate city-year keys, gaps in each complete annual history, and whether incomplete years occur after complete history. This prevents silent interpolation and avoids treating partial 2026 totals as full-year counts."
    )
    add_body(
        doc,
        "The analysis retains each city as a separate series. Austin begins in 2003, while Chicago begins in 2002. Complete years through 2025 inform the comparison and forecasts; 2026 partial counts are excluded. This is an important data-quality decision: a plausible-looking calculation can still be invalid if observations have different exposure durations or incompatible definitions."
    )

    add_heading(doc, "Analysis Pipeline")
    add_body(
        doc,
        "The workflow is implemented in Python with pandas for tabular data handling, NumPy for numerical operations and bootstrap sampling, SciPy for the unequal-variance test, Matplotlib for plotting, and python-docx for these generated reports (Harris et al., 2020; Hunter, 2007; McKinney, 2010; Virtanen et al., 2020). The source code is organized into forecasting and supplementary-call-analysis modules. The report generator reads current forecast and comparison CSV outputs, so changing the data or rerunning the model updates the numeric tables and narrative results."
    )
    add_body(
        doc,
        "For the descriptive comparison, complete years from 2002 through 2025 are divided into World Cup calendar years and non-World-Cup years. The script calculates each group’s mean and standard deviation, the difference and percentage difference, a Welch 95% confidence interval, and a two-sided Welch t-test. This method allows unequal variances, but does not solve the dependence and trend problems inherent in a short annual time series (Welch, 1947)."
    )
    add_body(
        doc,
        "For prediction, a linear trend is compared with a last-observation baseline. Expanding-window evaluation generates one-year-ahead predictions, increasing the training set over time, and compares mean absolute error (Hyndman & Athanasopoulos, 2021; Tashman, 2000). The lower-MAE model is selected separately for each city. Bootstrap simulations produce horizon-specific prediction intervals; the 2030 World Cup indicator is visual context only and is not a model feature. Forecast errors are interpreted on the original count scale (Hyndman & Koehler, 2006)."
    )

    add_heading(doc, "Results and Interpretation")
    rows = []
    for row in comparison.itertuples(index=False):
        rows.append(
            [
                row.city,
                f"{row.n_world_cup} / {row.n_non_world_cup}",
                f"{row.mean_world_cup:,.0f}",
                f"{row.mean_non_world_cup:,.0f}",
                f"{row.mean_difference:,.0f} ({row.percent_difference:+.2f}%)",
                f"p = {row.p_value:.3f}",
            ]
        )
    add_table(
        doc,
        ["City", "WC / other n", "WC mean", "Other mean", "Mean difference", "Welch test"],
        rows,
    )
    add_body(
        doc,
        f"Austin’s World Cup-year mean is {format_number(austin['mean_world_cup'])} (n = {int(austin['n_world_cup'])}), compared with {format_number(austin['mean_non_world_cup'])} in other complete years (n = {int(austin['n_non_world_cup'])}), or {austin['percent_difference']:+.2f}%; p = {austin['p_value']:.3f}. Chicago’s World Cup-year mean is {format_number(chicago['mean_world_cup'])} (n = {int(chicago['n_world_cup'])}), compared with {format_number(chicago['mean_non_world_cup'])} (n = {int(chicago['n_non_world_cup'])}), or {chicago['percent_difference']:+.2f}%; p = {chicago['p_value']:.3f}. {significance_sentence(comparison)}. The comparisons cannot be generalized to all U.S. cities or interpreted as a causal World Cup effect."
    )
    add_body(
        doc,
        f"Walk-forward MAE for the trend and last-observation models was {metrics['Austin'][0]:,.0f} and {metrics['Austin'][1]:,.0f} for Austin, and {metrics['Chicago'][0]:,.0f} and {metrics['Chicago'][1]:,.0f} for Chicago. The selected models were the {model_name(forecasts, 'Austin')} for Austin and the {model_name(forecasts, 'Chicago')} for Chicago. The 2030 point forecasts are {format_number(austin_2030['forecast_incidents'])} for Austin (95% interval {austin_2030['lower_95']:,}–{austin_2030['upper_95']:,}) and {format_number(chicago_2030['forecast_incidents'])} for Chicago ({chicago_2030['lower_95']:,}–{chicago_2030['upper_95']:,}). When the last-observation model is selected, its point forecast remains at the latest observed count; this is not evidence that future counts will remain unchanged. The intervals widen with forecast horizon."
    )
    forecast_rows = []
    for row in forecasts.itertuples(index=False):
        forecast_rows.append(
            [row.city, str(row.year), f"{row.forecast_incidents:,}", f"{row.lower_95:,}–{row.upper_95:,}", "World Cup" if row.world_cup_year else ""]
        )
    add_table(doc, ["City", "Year", "Forecast", "95% interval", "Context"], forecast_rows)
    add_forecast_figure(doc)

    add_heading(doc, "Communication, Ethics, and Limitations")
    add_body(
        doc,
        "Separate city panels and clearly labeled prediction intervals avoid implying that the differently defined city counts are directly comparable. Figure design should make scales and uncertainty visible and avoid visual emphasis that could imply causation (Cleveland & McGill, 1984; Wilke, 2019). The descriptive estimates remain subject to underreporting, reporting behavior, police policy, population changes, and administrative recoding. A city-level annual total is not a measure of an individual’s risk, nor does it capture calls or reports that were not recorded in these datasets."
    )
    add_body(
        doc,
        "The model is intentionally simple and data-limited. There are only five or six complete World Cup years per city, annual data cannot test match-day spikes, and historic patterns may not persist. The World Cup year label is not a causal variable. A stronger next iteration would collect comparable daily incident data for multiple host and control cities; document exact event dates; normalize by population or reporting exposure; track classification and policy changes; and evaluate a prespecified design. The project does not use the separate Austin 911 dispatch categories as confirmed IPV cases because those categories are broad and not IPV-specific."
    )

    add_heading(doc, "Reproducibility")
    add_body(
        doc,
        "From the project root, install dependencies using python -m pip install -r requirements.txt, then run python src\\forecast.py followed by python src\\generate_reports.py. The forecast command creates the city forecast and World Cup comparison CSVs and updates the plot; the report command reads those current CSV files and writes both Word documents to the word folder. Dependencies and fixed bootstrap seed support repeatable computation for an unchanged input snapshot. Refreshing public source data may change results, and the data snapshot provenance and filters are documented in data\\README.md."
    )
    add_heading(doc, "Conclusion")
    add_body(
        doc,
        "This project demonstrates an end-to-end, reproducible workflow—from data validation and feature definition to statistical comparison, time-series evaluation, forecast communication, and ethical caveats. Results are best understood as city-specific exploratory descriptions and baseline projections. The pipeline should be updated alongside source data and code, while preserving clear boundaries between police reports, calls for service, population prevalence, and causal claims."
    )
    add_references(doc, FDS_REFERENCES)
    return doc


def main() -> None:
    comparison_path = OUTPUT_DIR / "world_cup_year_comparison.csv"
    forecast_path = OUTPUT_DIR / "city_forecasts_2027_2032.csv"
    for path in (comparison_path, forecast_path):
        if not path.exists():
            raise FileNotFoundError(
                f"Required analysis output not found: {path}. Run python src\\forecast.py first."
            )

    comparison = pd.read_csv(comparison_path)
    forecasts = pd.read_csv(forecast_path)
    metrics = validation_metrics()
    WORD_DIR.mkdir(parents=True, exist_ok=True)
    reports = {
        "statistics_report.docx": build_statistics_report(comparison, forecasts, metrics),
        "fundamentals_of_data_science_report.docx": build_fds_report(
            comparison, forecasts, metrics
        ),
    }
    for filename, document in reports.items():
        path = WORD_DIR / filename
        document.save(path)
        print(f"Saved report: {path}")


if __name__ == "__main__":
    main()
