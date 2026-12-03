# FDIC Unbanked Survey — Table Automation

Stata and R code to reproduce tables from the [FDIC National Survey of Unbanked and Underbanked Households](https://www.fdic.gov/analysis/household-survey/) annual report.

- **2023 report** (`code/2023_report/`): the 2019–2023 report tables and reusable table templates (sections below).
- **2025 report** (`code/R/`, `code/Stata/`): the survey is now called *How America Banks*. Its tables and charts are rebuilt with race/ethnicity added back, in parallel R and Stata versions. See [2025 survey](#2025-survey-tables-and-figures-with-raceethnicity-restored-coder-codestata).

### Folder layout

Run every script from the repo root. Code files keep a year suffix because each report's analysis differs.

```
code/
  R/              current analysis in R  (*_2025.R)
  Stata/          current analysis in Stata (*_2025.do); define_functions.do and
                  alternate_functions.do are earlier helper programs, kept for reference (outdated)
  2023_report/    2019–2023 report tables and templates (00_prep, 01, 03a–03c)
data/             git-ignored
  fdic_raw/       current FDIC release: multi-year file 2009–2025, hh2025_analys.csv,
                  single_yr_rep.csv, data dictionary
  census_raw/     Census CPS Supplement person files (jun23pub.csv, jun25pub.csv)
  fdic_2023_release/  the 2023 release (hhmultiyears.zip, hhmultiyear/), used by code/2023_report
  *.rds, *.dta    datasets built by the scripts
docs/             FDIC reports, appendix tables, technical notes and instruments (git-ignored)
output/           generated workbooks and figures (git-ignored)
```

---

## Setup

### 1. Download the data

This setup is for the 2023 report code in `code/2023_report/`. The 2025 code has its own inputs, listed in the [2025 section](#2025-survey-tables-and-figures-with-raceethnicity-restored-coder-codestata).

Go to the [FDIC Household Survey page](https://www.fdic.gov/analysis/household-survey/) and download the 2023 release's **multiyear public use file** (`hhmultiyears.zip`). Save it to `data/fdic_2023_release/`.

### 2. Extract the zip

From the repo root:

```bash
unzip data/fdic_2023_release/hhmultiyears.zip -d data/fdic_2023_release/
```

This creates `data/fdic_2023_release/hhmultiyear/` containing the analysis CSV and replicate weight files.

### 3. Load and prepare the data in Stata

Run this once (it is also `code/2023_report/00_prep.do`) to build the Stata dataset you will use for all table scripts:

```stata
set type double

* --- Load main multiyear analysis file ---
* Stata treats "." in the CSV as missing automatically for numeric columns.
import delimited using "data/fdic_2023_release/hhmultiyear/hh_multiyear_analys.csv", clear

* --- Keep only supplement respondents ---
keep if hsupresp == 1

save "data/fdic_2023_release/hhmultiyear_analys.dta", replace
```

Note: do **not** call `svyset` here. The table scripts set up the full BRR survey design (including replicate weights) themselves.

This dataset covers survey years 2009, 2011, 2013, 2015, 2017, 2019, 2021, and 2023.
Use `hryear4` to subset to a specific year or set of years.

---

## Running the table scripts

The scripts in `code/2023_report/` should be run from the repo root with the working directory set there. They read from `data/fdic_2023_release/hhmultiyear_analys.dta` (once it has been built per the setup above) and write `.xlsx` output to `output/`.

**To reproduce the published tables:**

Run `01_fdic_tables_putexcel.do` — produces one `.xlsx` per table section in `output/`, exactly matching the report layout (three year columns + Difference).

**To experiment with template approaches**, see the three template files described below.

---

## Code files

### Analysis scripts

**`01_fdic_tables_putexcel.do`** (Stata) / **`01_fdic_tables_r.R`** (R)  
Main scripts. Load the multiyear dataset (2019, 2021, 2023), merge the 160 Census Bureau BRR replicate weights from `hhmultiyear/hhrep19_23.csv`, and write each table to Excel. Layout exactly matches the published report: `Characteristic | 2019 | 2021 | 2023 | Difference (2023–2021)`. Significance (`*`) at the 10 percent level using BRR standard errors (Fay factor = 0.5, `combined.weights = TRUE` in R's `svrepdesign()`). To update for a future survey year, change `Y1`/`Y2`/`Y3` at the top and update the replicate weight file name.

**R packages required:** `haven`, `survey`, `dplyr`, `openxlsx`

---

### Table templates

Three progressively more advanced versions of reusable templates covering four table layouts found in the annual report:

| Type | Layout | Report examples |
|------|--------|-----------------|
| A | Binary outcome × years as columns × demographics as rows | Tables 1.1, 2.2, 3.1, 4.1 |
| B | Multiple binary outcomes as columns × demographics as rows, one year | Tables 3.3, 5.1 |
| C | Categorical distribution: rows = categories, one column of percentages | Tables 1.2, 3.2 |
| D | Rows = survey years, columns = ordered response categories | Tables 1.3, 1.4, 2.1, 2.3 |

**`03a_fdic_templates_putexcel.do`** (Stata) / **`03a_fdic_templates_r.R`** (R)  
Beginner-friendly templates for all four table types (A, B, C, D). Each type is a self-contained, heavily commented example showing the full pattern from data to Excel. The R version uses `survey` + `openxlsx` and is structured so a beginner can copy one function call to produce a new table with future data.

**`03b_fdic_templates_collect.do`** (Stata only)  
Intermediate version. Types B, C, and D are rewritten using `table` + `collect`, which is more concise and avoids manual matrix indexing. Type A keeps the loop+matrix approach because the diff column requires storing standard errors for a post-hoc z-test.

**`03c_fdic_templates_collect_reg.do`** (Stata only)  
Most advanced version. Type A is rewritten to use `svy: reg` (linear probability model). A single regression per demographic subgroup yields all year estimates, the difference, and its significance in one model — no post-hoc z-test needed.

---

## 2025 survey: tables and figures with race/ethnicity restored (`code/R/`, `code/Stata/`)

The 2025 FDIC report and household file leave out race/ethnicity: `praceeth`, `praceeth2` and `praceeth3` are blank for 2025. Following the FDIC/Census instructions, race is rebuilt by merging the Census Bureau's raw person-level Supplement file onto the FDIC household file by `QSTNUM` + `OCCURNUM` and applying FDIC's own recode of `PTDTRACE`/`PEHSPNON`.

The R and Stata versions are parallel, with the same steps, row definitions, conditions and Excel layout. Run each pair from the repo root.

| Step | R | Stata | What it does |
|------|---|-------|--------------|
| 1 | `code/R/10_build_race_2025.R` | `code/Stata/10_build_race_2025.do` | Builds the 2025 file with race (`hh2025_race.rds` / `.dta`) and a 2021/2023/2025 trend file with single-year replicate weights (`hh2021_2025_race.rds` / `.dta`) in `data/`. A self-test first rebuilds 2023 race and stops unless it equals FDIC's 2023 values. |
| 2 | `code/R/20_tables_race_2025.R` | `code/Stata/20_tables_race_2025.do` | Writes one Excel sheet per 2025 table that breaks results down by household characteristics: main text 1.3, 1.4, 3.1, 4.1, 4.2, A3.3; appendix A.1, A.2, A.5–A.7, B.1–B.5, C.1–C.4, D.1, D.4. Output goes to `output/fdic2025_tables_with_race_R.xlsx` (R) or `fdic2025_tables_with_race.xlsx` (Stata). Added rows are in italics. |
| 3 | `code/R/30_figures_race_2025.R` | `code/Stata/30_figures_race_2025.do` | 2025 versions of the 2023 report's race charts, which the 2025 report dropped: unbanked rates by race 2009–2025 (2023 Figs. ES.2/1.4), and unbanked rates and no traditional credit by income and race (Figs. 1.2, 5.2), plus relative-income versions. Also race breakouts of five other 2025-report trends: smartphone access, nonbank money orders or check cashing, falling behind on bills, no traditional credit, and bank branch visits. Each trend stars groups whose latest change is significant at 10% (single-year replicate weights). PNGs in `output/figures/` (Stata: `output/figures_stata/`), numbers for all seven race groups in `output/fdic2025_race_figures_data.xlsx` (Stata: `..._stata.xlsx`). It first checks that the same code reproduces all 68 numbers printed in the 2023 versions. |

**Running it.** From the repo root, run the steps in order:

```bash
Rscript code/R/10_build_race_2025.R    # about 15 seconds
Rscript code/R/20_tables_race_2025.R   # about 4 minutes
Rscript code/R/30_figures_race_2025.R  # about 20 seconds
```

In Stata, `do` the three files in `code/Stata/` in the same order. If Stata is not started in the repo root, edit the commented `cd` line at the top of each file.

R packages: `data.table`, `openxlsx`; the figures also need `ggplot2` and `ragg`. Stata needs version 16 or later (frames).

Generated files go to `output/` and are not committed; rerun the scripts to recreate them.

**Inputs.** Save them in `data/fdic_raw/` and `data/census_raw/` (git-ignored).
- FDIC ([downloads page](https://www.fdic.gov/household-survey/data-downloads-and-resources)): `hh2025_analys.csv` (single-year 2025 file with replicate weights), `hh_multiyear_analys.csv` (multi-year file), `single_yr_rep.csv` (single-year replicate weights).
- Census ([Supplement page](https://www.census.gov/data/datasets/time-series/demo/cps/cps-supp_cps-repwgt/cps-banked.html)): `jun25pub.csv` (June 2025 person file) and `jun23pub.csv` (only for the self-test).

**What is added.**
- *Race/Ethnicity* (every table): uses `praceeth3`, the 2023 report's definition. Hispanic households may be of any race. Black, Asian, AIAN, NHOPI and White households are non-Hispanic and single race; "Two or More Races" is non-Hispanic multiracial.
- *Family Income Level* (main-text tables): it was in the 2023 main-text tables. The 2025 appendix tables already have it.
- *Monthly income volatility* cannot be added: the 2025 survey dropped the question.

These are the only household characteristics that the 2023 tables had and the 2025 file leaves blank. The other variables that are filled in for 2023 but blank in 2025 are banking outcomes from questions that were dropped. The 2025 main text replaced the nominal dollar income brackets with *relative* family income (percentiles within state and year). The dollar brackets are unchanged and appear in the 2025 appendix as "Family Income Level."

**Race groups in the charts.** The figures follow the 2023 report's conventions:
- Lines over time show Black, Hispanic, White and AIAN households, with FDIC's caution that the AIAN sample is small (about 260–390 households a year).
- Income × race charts show Black, Hispanic and White households only.
- All seven groups are in the Excel files.
- Native Hawaiian or Other Pacific Islander households are NA in 2025: only 91 were sampled, under the 100-household minimum.

**Validation.** The R version was run with the real FDIC and Census files (Census posted `jun25pub.csv` on December 3, 2026).
- **Race build:** all 30,258 FDIC 2025 households match a Census record. The 2023 self-test gives the same race as FDIC's for all 29,483 households.
- **Tables:** every row that also appears in FDIC's published 2025 tables was compared with the PDFs. **4,173 of 4,184 cells match exactly**, including NAs, dashes, differences and significance stars. The other 11 are confidence-interval endpoints for a 2025–2023 difference in A.2/A.7, off by 0.1 at a rounding boundary.
- **Figures:**
  - The figures script reproduces all 68 numbers printed in the 2023 race charts.
  - Each new trend's all-household values match FDIC's 2025 figures.
  - The change tests for unbanked rates by race equal Table A.2's race rows.

The Stata versions implement the same calculations but have not been run. Their output should match the R workbooks.

**Known issue in the older code.** `code/2023_report/01_...` uses the pre-2019 race variable `praceeth` but labels category 7 "Two or More Races". In that variable, category 7 is "Other", and any householder reporting Black counts as Black even if Hispanic. So those scripts do not reproduce the 2023 report's race rows, which use `praceeth3`. The 2025 code uses `praceeth3`.

**FDIC 2025 methods reproduced.**
- Replicate design: 160 successive-difference replicate weights, with the variance centred on the replicate mean (R `survey` default `mse = FALSE`; in Stata `svyset [iw=repwgt0], sdrweight(repwgt1-repwgt160) vce(sdr) dof(159)` *without* FDIC's sample `mse` option). This is what reproduces the published CIs.
- Suppression: NA when the row has fewer than **100** sample households. The 2023 scripts in `code/2023_report/` use 30.
- Dash when an estimate rounds to zero; an exact zero in the bank-account-ownership rows is shown as 0.0, as FDIC does.
- Family Income Level is **`hhincome`** (includes imputed income), not `hhincome2`.
- 90% CIs for rates: logit scale, replicate variance, t with 159 df. CIs for differences and the * flag: Wald, t with 159 df.
- Year-to-year differences use the **single-year** replicate weights. The five-year files (`hhrep21_25.csv`) are for pooled five-year estimates and do not reproduce Appendix A.2.

---

## Requirements

**Stata scripts:** Stata 17 or later (the `collect` framework used in `03b` and `03c` requires Stata 17; `01` and `03a` require only Stata 15). The 2025 scripts need Stata 16 or later.

**R scripts:** R 4.0 or later with packages: `haven`, `survey`, `dplyr`, `openxlsx`. The 2025 scripts use `data.table`, `openxlsx`, `ggplot2` and `ragg`.

```r
install.packages(c("haven", "survey", "dplyr", "openxlsx", "data.table", "ggplot2", "ragg"))
```

**Data:** `hhmultiyears.zip` downloaded from the FDIC website and extracted to `data/fdic_2023_release/` (see Setup above). The 2025 scripts read their own inputs from `data/fdic_raw/` and `data/census_raw/` (see the 2025 section).

**Output directory:** `output/` must exist in the repo root (already tracked in git via `.gitkeep`)
