# Nordic MedTech Sustainability Benchmark

A small KPI tracker that compares the published climate and packaging numbers of five Nordic MedTech
companies (Coloplast, Ambu, Demant, GN Store Nord, Getinge) year by year, using the ESRS (CSRD)
sustainability statements in their latest annual reports.

![Excel dashboard](images/dashboard.png)

*Dashboard sheet of the Excel workbook (rendered with LibreOffice, so fonts differ slightly from Excel).*

## What's in the repo

| Path | What it is |
|---|---|
| `data/Nordic_MedTech_KPI_Data.xlsx` | Sourced dataset: one row per company, KPI and year (`company | KPI | unit | year | value | source + page`), plus Targets, FX rates, Discrepancies, Data gaps and Sources sheets |
| `excel/Nordic_MedTech_KPI_Dashboard.xlsx` | Excel tracker: `Dashboard` (KPI table, 4 charts, target and packaging tables, latest/prior year switch) and `Benchmark` (every number as a live formula on the Data table) |
| `notebook/benchmark.ipynb` | pandas + matplotlib notebook: computes intensity per EUR m revenue and year-on-year change, checks it against the reported figures, and recreates the two main charts |
| `slides/Nordic_MedTech_Brief.pptx` | One-page PowerPoint brief with a native, editable chart |
| `scripts/` | Scripts that build the Excel dashboard and the slide from the dataset |
| `images/` | Dashboard screenshot and the notebook's charts |

## KPIs

Scope 1, Scope 2 (market-based), Scope 3, total GHG emissions, revenue, renewable share of total
energy (ESRS E1-5), one packaging indicator per company, and each company's headline climate target
with its SBTi status.

## Method

- **Sources:** each company's latest annual report (Coloplast and Ambu FY2025/26, Oct–Sep; Demant,
  GN Store Nord and Getinge 2025). Every value in `data/` has its report, page and URL. Targets were
  cross-checked against the SBTi Target Dashboard export.
- **Scope 2:** market-based for every company.
- **Intensity:** total market-based emissions ÷ revenue converted to EUR at the ECB annual average rate.
  The computed intensities match each company's own reported figure within rounding, with one
  exception (see Limitations).
- **Target progress:** Scope 1+2 reduction vs base year, compared with a straight-line path from base
  year to target year. This is a pacing check, not a forecast.

## Findings

1. **Scope 3 is 88–98% of every company's footprint.** The value chain (purchased materials, transport,
   product use and end-of-life) drives the footprint, not the companies' own sites.
2. **Own emissions are down about half, but the value chain keeps growing.** Scope 1+2 is down 48–54% vs
   base year at four of five companies (Demant −16%), while Scope 3 has risen at three of five.
3. **Intensity ranges from 72 (Demant) to 193 (Getinge) tCO2e per EUR m**; the median of the five is 118 (Coloplast sits exactly there). Equipment
   makers carry use-phase emissions: use of sold products is 55% of Getinge's Scope 3.
4. **Coloplast** has the lowest market-based Scope 2 in the group (40 tCO2e) and a 52% Scope 1+2 cut
   since 2018/19, which is slightly behind a straight-line path to its 90% target for 2030. Its Scope 3 is up 65%
   since 2018/19 on only three reported categories.
5. **Packaging KPIs are not comparable.** Each company reports a different indicator and Getinge reports
   none, so packaging is shown as a table, not a chart.

## Limitations

- Public, company-level data only. KPI definitions differ, so the benchmark is directional.
- Scope 3 boundaries differ: Coloplast reports 3 categories (1, 2, 4), peers 9 to 11. Compare Scope 1+2 with the most confidence.
- Coloplast restated its 2024/25 Scope 3 in AR 2025/26, but the 2024/25 intensity printed in that report (17)
  matches the pre-restatement total. The notebook flags this and uses the restated total (15.1 per DKK m).
- Getinge 2025 includes acquisitions (its like-for-like Scope 3 is used for the change-vs-base comparison on the slide).
- Fiscal years differ, and FX uses calendar-year averages (DKK is pegged to EUR, so the effect is small).
- More detail: `Discrepancies` and `Data_gaps` sheets in the dataset.

## Run it

```bash
pip install -r requirements.txt
jupyter notebook notebook/benchmark.ipynb          # rebuilds the charts in images/

# optional: rebuild the Excel dashboard and the slide from the dataset
python scripts/build_dashboard.py data/Nordic_MedTech_KPI_Data.xlsx excel/Nordic_MedTech_KPI_Dashboard.xlsx
python scripts/build_slide.py data/Nordic_MedTech_KPI_Data.xlsx slides/Nordic_MedTech_Brief.pptx
```

`build_dashboard.py` writes formulas without cached values. Open the file in Excel, which calculates them on open.

To update the tracker each reporting season, add rows to the `Data` table, then change the
latest/prior years in `Benchmark` section 1 (blue cells).
