/*==============================================================================
  10_build_race_2025.do

  PURPOSE
    The FDIC's 2025 household-level analysis file leaves race/ethnicity blank:
    praceeth, praceeth2 and praceeth3 are empty for every 2025 household.
    This script restores them by following the FDIC/Census instructions:
      1. Load the FDIC household-level analysis file.
      2. Load the Census Bureau's raw person-level Supplement file.
      3. Merge 1:1 on QSTNUM (household id) + OCCURNUM (person id), which
         picks out the person whose characteristics FDIC uses for the
         household (the householder).
      4. Recode that person's PTDTRACE (race) and PEHSPNON (Hispanic origin)
         exactly as FDIC's own source code (ProcessRawDataVariableCreationFunction.R)
         did for every survey through 2023.

    The recode is checked by rebuilding 2023 race the same way and comparing
    it with FDIC's published 2023 variables (SELFTEST below). Checked in R on
    3 Dec 2026: 29,483 of 29,483 households agree on all three variables, and
    unbanked rates by praceeth3 match 2023 report Table 1.1 exactly.

  OUTPUTS (written to 2025/data/)
    hh2025_race.dta         2025 single-year file (with its 160 replicate
                            weights) plus praceeth, praceeth2, praceeth3
    hh2021_2025_race.dta    2021, 2023 and 2025 households with the
                            characteristics, the trend-table outcomes, race,
                            and single-year replicate weights (for Appendix
                            tables A.1, A.2 and A.7, which span several years)

  INPUT FILES (save in 2025/data/fdic_raw and 2025/data/census_raw)
    FDIC: https://www.fdic.gov/household-survey/data-downloads-and-resources
      hh2025_analys.csv        single-year (2025) analysis file with replicate weights
      hh_multiyear_analys.csv  multi-year analysis file (no replicate weights)
      single_yr_rep.csv        single-year replicate weights for every survey year
    Census: https://www.census.gov/data/datasets/time-series/demo/cps/cps-supp_cps-repwgt/cps-banked.html
      jun25pub.csv             June 2025 Supplement person file (posted after the FDIC release)
      jun23pub.csv             June 2023 Supplement person file (self-test only)

  NOTE ON THE CENSUS "SPONSOR" FILE: FDIC built its file from a sponsor version
  of the person data that differs from the public Census file only in seven
  county/metro variables (GTCBSA, GTCO, GTCBSAST, GTMETSTA, GTINDVPC, GTCBSASZ,
  GTCSA). We take only PTDTRACE and PEHSPNON from the Census file, so this
  does not affect anything here. Metro status still comes from the FDIC file.

  Run from the repo root (FDIC_Unbanked). Requires Stata 16+.
  Garret Christensen, December 2026
==============================================================================*/

clear all
set more off
set type double        // keep IDs and weights at full precision on import

* Change to the repo root if Stata is not already there (same path style as code/00_prep.do)
* cd "\\wsl.localhost\Ubuntu-24.04\home\gsc-ubuntu\FDIC_Unbanked"

*------------------------------------------------------------------------------
* SETTINGS
*------------------------------------------------------------------------------
global fdicraw   "2025/data/fdic_raw"           // FDIC downloads
global censusraw "2025/data/census_raw"         // Census downloads
global work      "2025/data"                    // .dta files written here

global CENSUS25  "${censusraw}/jun25pub.csv"    // June 2025 person file (edit name if Census uses another)
global CENSUS23  "${censusraw}/jun23pub.csv"    // June 2023 person file (self-test only)

* 1 = first rebuild 2023 race and stop with an error if it differs from FDIC's;
* 0 = skip (e.g. if you have not downloaded jun23pub.csv)
global SELFTEST 1

* Variables kept in the multi-year trend file. Keeping only what the
* trend tables use keeps the file small once 161 replicate weights are added.
global TRENDVARS hryear4 qstnum occurnum hsupresp hhsupwgt hunbnk hsmphonev2 ///
    hhincomerel hhincome peducgrp pagegrp pdisabl_age25to64 pempstat hhtenure ///
    hhtype pnativ gtmetsta gereg praceeth praceeth2 praceeth3


/*------------------------------------------------------------------------------
  PROGRAM fdic_race_recode
  Builds praceeth, praceeth2, praceeth3 from ptdtrace and pehspnon, which
  must already be in memory (one row per household = the householder).

  The three CASE statements in FDIC's R code assign the FIRST category
  whose condition is true. Each "replace ... if missing(var) & ..." below does
  the same thing: once a household has a category, later lines skip it.

  CPS codes: PEHSPNON 1 = Hispanic, 2 = Non-Hispanic.
             PTDTRACE 1 = White only, 2 = Black only, 3 = AIAN only,
             4 = Asian only, 5 = NHOPI only, 6-26 = multiracial combinations.

  Option prefix() writes chk_praceeth etc. instead, so the self-test can
  compare against FDIC's variables without overwriting them.
------------------------------------------------------------------------------*/
capture program drop fdic_race_recode
program define fdic_race_recode
    syntax [, prefix(name)]

    * --- praceeth: "previous definition" (7 groups) ---
    * Black = Black alone OR in combination with any race, even if Hispanic;
    * the ptdtrace list is every CPS race combination that includes Black
    gen byte `prefix'praceeth = .
    replace `prefix'praceeth = 1 if inlist(ptdtrace, 2, 6, 10, 11, 12, 16, 17, 18, 22, 23)
    * Hispanic (and not already Black)
    replace `prefix'praceeth = 2 if missing(`prefix'praceeth) & pehspnon == 1
    * Asian alone or in combination (every combination that includes Asian, minus Black combos above)
    replace `prefix'praceeth = 3 if missing(`prefix'praceeth) & inlist(ptdtrace, 4, 8, 13, 15, 19, 21, 24)
    * American Indian or Alaska Native alone or in combination (remaining AIAN combos)
    replace `prefix'praceeth = 4 if missing(`prefix'praceeth) & inlist(ptdtrace, 3, 7, 14, 20)
    * Native Hawaiian or Other Pacific Islander alone or with White
    replace `prefix'praceeth = 5 if missing(`prefix'praceeth) & inlist(ptdtrace, 5, 9)
    * White alone, non-Hispanic
    replace `prefix'praceeth = 6 if missing(`prefix'praceeth) & ptdtrace == 1
    * Everything else ("Other")
    replace `prefix'praceeth = 7 if missing(`prefix'praceeth)

    * --- praceeth2: previous definition, less detail (5 groups) ---
    gen byte `prefix'praceeth2 = .
    replace `prefix'praceeth2 = 1 if inlist(ptdtrace, 2, 6, 10, 11, 12, 16, 17, 18, 22, 23)              // Black, any combination
    replace `prefix'praceeth2 = 2 if missing(`prefix'praceeth2) & pehspnon == 1                           // Hispanic
    replace `prefix'praceeth2 = 3 if missing(`prefix'praceeth2) & inlist(ptdtrace, 4, 8, 13, 15, 19, 21, 24) // Asian, any combination
    replace `prefix'praceeth2 = 4 if missing(`prefix'praceeth2) & ptdtrace == 1                           // White alone
    replace `prefix'praceeth2 = 5 if missing(`prefix'praceeth2)                                           // Other

    * --- praceeth3: the definition used in the 2023 report's tables (7 groups) ---
    * Hispanic of any race; every other group is non-Hispanic and single race;
    * non-Hispanic multiracial householders are "Two or More Races"
    gen byte `prefix'praceeth3 = .
    replace `prefix'praceeth3 = 1 if ptdtrace == 2 & pehspnon == 2                                  // Black alone, non-Hispanic
    replace `prefix'praceeth3 = 2 if missing(`prefix'praceeth3) & pehspnon == 1                     // Hispanic, any race
    replace `prefix'praceeth3 = 3 if missing(`prefix'praceeth3) & ptdtrace == 4 & pehspnon == 2     // Asian alone, non-Hispanic
    replace `prefix'praceeth3 = 4 if missing(`prefix'praceeth3) & ptdtrace == 3 & pehspnon == 2     // AIAN alone, non-Hispanic
    replace `prefix'praceeth3 = 5 if missing(`prefix'praceeth3) & ptdtrace == 5 & pehspnon == 2     // NHOPI alone, non-Hispanic
    replace `prefix'praceeth3 = 6 if missing(`prefix'praceeth3) & ptdtrace == 1 & pehspnon == 2     // White alone, non-Hispanic
    replace `prefix'praceeth3 = 7 if missing(`prefix'praceeth3)                                     // Two or more races, non-Hispanic

    * FDIC's CASE statements have no missing-value branch, so a household with
    * no Census match would fall into "Other"/"Two or More". Set those back
    * to missing so unmatched households are left out of race rows.
    foreach v in praceeth praceeth2 praceeth3 {
        replace `prefix'`v' = . if missing(ptdtrace) | missing(pehspnon)
    }

    * Labels only for the real variables (the chk_ copies are temporary)
    if "`prefix'" == "" {
        * Label text follows the FDIC data dictionary
        label define praceeth_lbl 1 "Black" 2 "Hispanic" 3 "Asian" 4 "American Indian or Alaska Native" ///
            5 "Native Hawaiian or Other Pacific Islander" 6 "White" 7 "Other", replace
        label define praceeth2_lbl 1 "Black" 2 "Hispanic" 3 "Asian" 4 "White" 5 "Other", replace
        label define praceeth3_lbl 1 "Black" 2 "Hispanic" 3 "Asian" 4 "American Indian or Alaska Native" ///
            5 "Native Hawaiian or Other Pacific Islander" 6 "White" 7 "Two or More Races", replace
        label values praceeth  praceeth_lbl
        label values praceeth2 praceeth2_lbl
        label values praceeth3 praceeth3_lbl
        label variable praceeth  "Race/Ethnicity (previous definition), rebuilt from Census person file"
        label variable praceeth2 "Race/Ethnicity (previous definition, less detail), rebuilt from Census person file"
        label variable praceeth3 "Race/Ethnicity (2023 report definition), rebuilt from Census person file"
    }
end


/*------------------------------------------------------------------------------
  PROGRAM fdic_load_person
  Imports a Census Supplement person CSV and keeps only the merge keys and
  the two race items, then saves it to a .dta file.
------------------------------------------------------------------------------*/
capture program drop fdic_load_person
program define fdic_load_person
    args csvfile dtafile
    * Census CSVs have upper-case names (QSTNUM, PTDTRACE, ...); case(lower) matches FDIC's names
    import delimited using "`csvfile'", varnames(1) case(lower) clear
    keep qstnum occurnum ptdtrace pehspnon                // nothing else is needed from the person file
    isid qstnum occurnum                                  // stops if the keys are not unique
    * The FDIC file only contains interviewed householders, who always have
    * valid race and Hispanic-origin codes; -1 (not in universe) marks
    * non-interviewed records, which are recoded to missing here
    replace ptdtrace = . if ptdtrace < 1
    replace pehspnon = . if pehspnon < 1
    save "`dtafile'", replace
end


*==============================================================================
* STEP 1: Slim copy of the FDIC multi-year file (2021, 2023, 2025)
*   Used by the self-test (2023 rows) and the trend file (all three years).
*   The CSV is large (~580 MB), so it is imported once and saved.
*==============================================================================
import delimited using "${fdicraw}/hh_multiyear_analys.csv", varnames(1) case(lower) clear
keep if hsupresp == 1 & inlist(hryear4, 2021, 2023, 2025)   // Supplement respondents in the trend years
keep $TRENDVARS                                             // only the variables the trend tables use
compress
save "${work}/_multiyear_slim.dta", replace


*==============================================================================
* STEP 2 (optional): SELF-TEST on 2023
*   Rebuild 2023 race from the June 2023 Census file and require it to equal
*   FDIC's published 2023 values for every household.
*==============================================================================
if $SELFTEST == 1 {
    * Census June 2023 person file -> keys + race items
    fdic_load_person "${CENSUS23}" "${work}/_person2023.dta"

    * FDIC 2023 households
    use "${work}/_multiyear_slim.dta", clear
    keep if hryear4 == 2023

    * Same merge as for 2025: household id + person id
    merge 1:1 qstnum occurnum using "${work}/_person2023.dta", keep(master match)
    assert _merge == 3              // every 2023 household finds its person record
    drop _merge

    * Rebuild into chk_* and compare with FDIC's own variables
    fdic_race_recode, prefix(chk_)
    assert chk_praceeth  == praceeth
    assert chk_praceeth2 == praceeth2
    assert chk_praceeth3 == praceeth3
    display as result _n "SELF-TEST PASSED: rebuilt 2023 race/ethnicity matches FDIC for all " _N " households." _n
}


*==============================================================================
* STEP 3: 2025 single-year file + race
*==============================================================================
* Census June 2025 person file -> keys + race items
fdic_load_person "${CENSUS25}" "${work}/_person2025.dta"

* FDIC 2025 single-year file (includes repwgt0-repwgt160)
import delimited using "${fdicraw}/hh2025_analys.csv", varnames(1) case(lower) clear
keep if hsupresp == 1                                      // Supplement respondents only (FDIC's universe)
capture drop praceeth praceeth2 praceeth3                  // blank in 2025; rebuilt below

* Merge on household id + person id, as instructed by FDIC/Census
merge 1:1 qstnum occurnum using "${work}/_person2025.dta", keep(master match)

* FDIC says to keep households found in both files. We keep any household
* with no Census match too (its race is missing), so the "All" row and all
* other rows still cover every household. Unmatched households would only
* drop out of the race rows. In 2023 there were none.
quietly count if _merge == 1
if r(N) > 0 {
    display as error "WARNING: " r(N) " FDIC households have no record in the Census person file;"
    display as error "         their race/ethnicity is left missing."
}
else display as result "All " _N " FDIC 2025 households matched to the Census person file."
drop _merge

* Rebuild the three race/ethnicity variables
fdic_race_recode

* Quick look: weighted distribution and unbanked rate by race/ethnicity
tabulate praceeth3 [aw=repwgt0]                                  // share of households in each group
generate byte _unbanked = (hunbnk == 1)                          // temporary 0/1 unbanked flag
tabstat _unbanked [aw=repwgt0], by(praceeth3) statistics(mean n) // weighted unbanked rate and unweighted n
drop _unbanked

compress
save "${work}/hh2025_race.dta", replace


*==============================================================================
* STEP 4: Multi-year trend file (2021, 2023, 2025) with race and
*         single-year replicate weights
*   - 2021 and 2023 race come straight from FDIC's multi-year file.
*   - 2025 race (blank in that file) is filled in from STEP 3 with merge, update.
*   - Single-year replicate weights (single_yr_rep.csv) are what FDIC uses
*     for each year's estimate and for year-to-year differences. The
*     five-year files (hhrep21_25.csv) are for pooled five-year estimates,
*     not year-to-year comparisons; they do NOT reproduce Appendix A.2.
*==============================================================================
* Single-year replicate weights for the three trend years
import delimited using "${fdicraw}/single_yr_rep.csv", varnames(1) case(lower) clear
keep if inlist(hryear4, 2021, 2023, 2025)
keep hryear4 qstnum repwgt0-repwgt160
isid hryear4 qstnum                                         // one row per household per year
save "${work}/_repwgt_2021_2025.dta", replace

* Start from the slim multi-year file
use "${work}/_multiyear_slim.dta", clear

* Fill in 2025 race. "update" replaces missing values in memory with the
* 2025 values; 2021/2023 rows have no match and keep FDIC's values.
merge 1:1 hryear4 qstnum occurnum using "${work}/hh2025_race.dta", ///
    keepusing(praceeth praceeth2 praceeth3) update
assert inlist(_merge, 1, 3, 4)       // 2 = 2025 household missing from multi-year file; 5 = conflicting values
drop _merge
label values praceeth  praceeth_lbl   // value labels from hh2025_race.dta came along with the merge
label values praceeth2 praceeth2_lbl
label values praceeth3 praceeth3_lbl

* Attach replicate weights (repwgt0 = full-sample weight, repwgt1-160 = replicates)
merge 1:1 hryear4 qstnum using "${work}/_repwgt_2021_2025.dta", keep(master match)
assert _merge == 3                   // every household has replicate weights
drop _merge

* Check that race is filled in for every year
tabulate praceeth3 hryear4, missing

compress
save "${work}/hh2021_2025_race.dta", replace

* Remove intermediate files
erase "${work}/_multiyear_slim.dta"
erase "${work}/_repwgt_2021_2025.dta"
capture erase "${work}/_person2023.dta"
erase "${work}/_person2025.dta"

display as result _n "Done: ${work}/hh2025_race.dta and ${work}/hh2021_2025_race.dta"
