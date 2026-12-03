/*==============================================================================
  20_tables_race_2025.do

  PURPOSE
    Reproduce every table in the 2025 FDIC How America Banks report and
    appendix that breaks results down by household characteristics, adding
    the characteristics the 2023 report used that the 2025 tables do not:

      * Race/Ethnicity (all tables). Uses praceeth3, the definition in the
        2023 report: Hispanic of any race; Black, Asian, AIAN, NHOPI and
        White are non-Hispanic and single race; "Two or More Races" is
        non-Hispanic multiracial. Built by 10_build_race_2025.do.
      * Family Income Level (main-text tables only). The 2023 main-text
        tables had it; the 2025 main-text tables replaced it with relative
        family income. The 2025 appendix tables already include it.
      * Monthly Income Volatility CANNOT be added: the 2025 survey dropped
        that question (2023 item H10), so the data do not exist.

    Added rows are written in italics. All other rows reproduce the
    published FDIC numbers. Checked in R against the 2025 appendix PDF:
    3,057 of 3,057 cells (Tables A.5, A.6, B.1-B.5, C.1-C.4, D.1, D.4)
    match to the published decimal, and Table A.2's estimates, 90%
    confidence intervals and differences match.

  TABLES WRITTEN (one sheet each in 2025/output/fdic2025_tables_with_race.xlsx)
    Main text: 1.3, 1.4, 3.1, 4.1, 4.2, A3.3
    Appendix:  A.1, A.2, A.5, A.6, A.7, B.1-B.5, C.1-C.4, D.1, D.4
    (Not included: A.3/A.4/D.2/D.3 are by state/MSA, B.6 by reasons for not
    having an account, and the section 2 tables by previous ownership/interest.
    None of those break results down by household characteristics.)

  FDIC METHODS REPRODUCED HERE (2025 Technical Notes + checks against published tables)
    * Point estimates weight by repwgt0 (the household supplement weight).
    * "NA" when fewer than 100 sample households are in the row.
    * Dash when an estimate rounds to 0.0, except that an exact zero in the
      bank-account-ownership rows (true by definition, e.g. unbanked
      households keeping money in a bank account) is shown as 0.0, as FDIC does.
    * Standard errors: 160 successive-difference replicate weights:
          svyset [iw=repwgt0], sdrweight(repwgt1-repwgt160) vce(sdr) dof(159)
      Unlike FDIC's sample Stata program, this omits the "mse" option, so
      the variance uses deviations from the mean of the replicate
      estimates. That is the default of R's survey package, which FDIC's
      R pipeline uses, and it is what reproduces the published CIs.
    * 90% CI of a rate: logit scale, replicate variance of the logit, t with
      159 df. svy: logit gives exactly this replicate variance. Matches all
      88 published 2025 CIs in Tables A.2 and A.7 (checked in R).
    * 90% CI of a difference and the significance star: Wald, t with 159 df;
      * = significant at the 10% level. Matches 77 of 88 published CIs in
      A.2 and A.7; in the others one endpoint differs by 0.1 at a rounding
      boundary (FDIC has not published its exact code for differences).
      All published differences and stars match.
    * Year-to-year comparisons use FDIC's single-year replicate weights for
      each year (see 10_build_race_2025.do).
    * Family Income Level is hhincome, which includes imputed income
      (hhincome2 excludes it and does NOT match the published tables).

  Run 10_build_race_2025.do first. Run from the repo root. Stata 16+.
  Garret Christensen, December 2026
==============================================================================*/

clear all
set more off
set type double

* cd "\\wsl.localhost\Ubuntu-24.04\home\gsc-ubuntu\FDIC_Unbanked"   // edit if not already in repo root

*------------------------------------------------------------------------------
* SETTINGS
*------------------------------------------------------------------------------
global work    "2025/data"                                   // datasets from 10_build_race_2025.do
global outdir  "2025/output"                                 // Excel output folder
global XLFILE  "${outdir}/fdic2025_tables_with_race.xlsx"    // one workbook, one sheet per table
global MIN_N   100                                           // FDIC 2025 publication threshold (unweighted households)
global WGT     repwgt0                                       // full-sample household weight

capture mkdir "${outdir}"                                    // make the output folder if needed
capture erase "${XLFILE}"                                    // start a fresh workbook each run
global XL_STARTED ""                                         // first sheet creates the file; later sheets modify it

* Notes written under every table
global NOTE_ADDED "Rows in italics are not in the FDIC's published 2025 table. Race/ethnicity is that of the householder, built by merging the Census Bureau's June 2025 Supplement person file onto the FDIC household file by QSTNUM and OCCURNUM (as FDIC instructs) and applying the FDIC's 2023 definition (praceeth3). Hispanic households may be of any race. All other race groups are non-Hispanic, and every group except Two or More Races is single race."
global NOTE_NA    "NA indicates fewer than 100 sample households. Dash indicates an estimate that rounds to zero. Monthly income volatility, shown in 2023 tables, cannot be added: the 2025 survey dropped that question."


/*==============================================================================
  HELPER PROGRAMS
==============================================================================*/

*------------------------------------------------------------------------------
* _fdic25_block: add one characteristic block (a bold header row followed by
* one row per category) to the row-specification frame "rowspec".
*   header  section header text
*   var     characteristic variable (e.g. hhincomerel)
*   added   1 if this block is not in the FDIC table (shown in italics), else 0
*   codes   category codes, in display order (e.g. "1 2 3 4")
*   labels  row labels in the same order, each in double quotes
*------------------------------------------------------------------------------
capture program drop _fdic25_block
program define _fdic25_block
    args header var added codes labels
    * Header row: no condition; rvar kept so the distribution tables know the variable
    frame post rowspec ("H") (`"`header'"') ("") ("`var'") (`added')
    local k = 0                                          // position in the label list
    foreach c of local codes {
        local ++k
        local lab : word `k' of `labels'                 // k-th quoted label
        * Data row: the condition that selects this category, e.g. "hhincomerel==1"
        frame post rowspec ("R") (`"`lab'"') ("`var'==`c'") ("`var'") (`added')
    }
end

*------------------------------------------------------------------------------
* fdic25_rows: (re)build the frame "rowspec" that lists a table's rows.
*   set(main)     the main-text row set: All, Relative Family Income,
*                 [Family Income Level - added], Education, Age Group,
*                 [Race/Ethnicity - added], Disability (2 rows)
*   set(appendix) the appendix row set: All, [extra blocks], Relative Family
*                 Income, Family Income Level, Education, Age Group,
*                 [Race/Ethnicity - added], Disability (3 rows), Employment,
*                 Homeownership, Household Type, Citizenship, Metro status, Region
*   extra()       blocks placed right after "All", in the order given:
*                   bao  = Bank Account Ownership (Banked / Unbanked)
*                   bota = Ownership of Bank Accounts and Alt. Transaction Accounts
*                   prev = Previous Bank Account Ownership (unbanked only)
*   noall         omit the "All" row (distribution tables)
*   disabna       in the main set, also show "Not Applicable (Not Aged 25 to 64)"
* Returns r(N) = number of rows (headers included).
*------------------------------------------------------------------------------
capture program drop fdic25_rows
program define fdic25_rows, rclass
    syntax , set(string) [extra(string) noall disabna]

    * Fresh frame: kind (H=header, R=data row), label, condition, variable, added flag
    capture frame drop rowspec
    frame create rowspec str1 rkind str80 rlabel str120 rcond str32 rvar byte radded

    * "All" row (condition 1 = every household in the universe)
    if "`all'" == "" frame post rowspec ("R") ("All") ("1") ("") (0)

    * Extra blocks requested by the table (bank account ownership, etc.)
    foreach e of local extra {
        if "`e'" == "bao"  _fdic25_block "Bank Account Ownership" hunbnk 0 "2 1" `" "Banked" "Unbanked" "'
        if "`e'" == "bota" _fdic25_block "Ownership of Bank Accounts and Alternative Transaction Accounts" hbnkota 0 "1 2 3 4" ///
            `" "Banked, Has Alternative Transaction Accounts" "Banked, No Alternative Transaction Accounts" "Unbanked, Has Alternative Transaction Accounts" "Unbanked, No Alternative Transaction Accounts" "'
        if "`e'" == "prev" _fdic25_block "Previous Bank Account Ownership" hbnkprev 0 "1 2" `" "Previously Banked" "Never Banked" "'
    }

    * Relative family income (both sets)
    _fdic25_block "Relative Family Income" hhincomerel 0 "1 2 3 4" ///
        `" "Lowest Decile" "10th to 25th Percentile" "25th to 50th Percentile" "Above Median" "'

    * Family income level: in the 2025 appendix tables, added to the main-text tables
    local fi_added = ("`set'" == "main")
    _fdic25_block "Family Income Level" hhincome `fi_added' "1 2 3 4 5" ///
        `" "Less than $15,000" "$15,000 to $30,000" "$30,000 to $50,000" "$50,000 to $75,000" "At Least $75,000" "'

    * Education and age (both sets)
    _fdic25_block "Education" peducgrp 0 "1 2 3 4" ///
        `" "No High School Diploma" "High School Diploma" "Some College" "College Degree" "'
    _fdic25_block "Age Group" pagegrp 0 "1 2 3 4 5 6" ///
        `" "24 or Younger" "25 to 34" "35 to 44" "45 to 54" "55 to 64" "65 or Older" "'

    * Race/ethnicity: ADDED to every table; placed after Age Group as in the 2023 report
    _fdic25_block "Race/Ethnicity" praceeth3 1 "1 2 3 4 5 6 7" ///
        `" "Black" "Hispanic" "Asian" "American Indian or Alaska Native" "Native Hawaiian or Other Pacific Islander" "White" "Two or More Races" "'

    * Disability: the appendix (and disabna) also show the not-applicable row
    if "`set'" == "appendix" | "`disabna'" != "" {
        _fdic25_block "Disability Status" pdisabl_age25to64 0 "1 2 99" ///
            `" "Disabled, Aged 25 to 64" "Not Disabled, Aged 25 to 64" "Not Applicable (Not Aged 25 to 64)" "'
    }
    else {
        _fdic25_block "Disability Status" pdisabl_age25to64 0 "1 2" ///
            `" "Disabled, Aged 25 to 64" "Not Disabled, Aged 25 to 64" "'
    }

    * Remaining appendix-only blocks
    if "`set'" == "appendix" {
        _fdic25_block "Employment Status" pempstat 0 "1 2 3" `" "Employed" "Unemployed" "Not in Labor Force" "'
        _fdic25_block "Homeownership" hhtenure 0 "1 2" `" "Homeowner" "Non-Homeowner" "'
        _fdic25_block "Household Type" hhtype 0 "1 2 3 4 5 6" ///
            `" "Married Couple" "Unmarried Female-Householder Family" "Unmarried Male-Householder Family" "Female-Householder Nonfamily" "Male-Householder Nonfamily" "Other" "'
        _fdic25_block "Citizenship and Place of Birth" pnativ 0 "1 2 3" `" "U.S.-Born" "Foreign-Born Citizen" "Foreign-Born Noncitizen" "'
        _fdic25_block "Metropolitan and Nonmetropolitan Status" gtmetsta 0 "1 2 3" `" "Metropolitan Area" "Not in Metropolitan Area" "Not Identified" "'
        _fdic25_block "Geographic Region" gereg 0 "1 2 3 4" `" "Northeast" "Midwest" "South" "West" "'
    }

    * Count rows; r(N) from count is returned to the caller
    quietly frame rowspec: count
    return scalar N = r(N)
end

*------------------------------------------------------------------------------
* fdic25_xlopen: point putexcel at a new sheet of the workbook.
* The first sheet of a run creates the file; later sheets modify it.
* "open" keeps the workbook in memory until "putexcel save" (much faster
* than writing the file after every cell).
*------------------------------------------------------------------------------
capture program drop fdic25_xlopen
program define fdic25_xlopen
    args sheet
    if "${XL_STARTED}" == "" {
        putexcel set "${XLFILE}", sheet("`sheet'") replace open      // create workbook
        global XL_STARTED 1
    }
    else {
        putexcel set "${XLFILE}", sheet("`sheet'", replace) modify open   // add / overwrite this sheet
    }
end

*------------------------------------------------------------------------------
* fdic25_cell: write one percentage to a cell using FDIC's conventions:
*   missing        -> "NA" (too few households)
*   exact zero in a bank-account-ownership row (structural = 1) -> 0.0,
*                     because it is zero by definition, as FDIC prints it
*   rounds to 0.0  -> dash
*   otherwise      -> number rounded to one decimal, formatted 0.0
*------------------------------------------------------------------------------
capture program drop fdic25_cell
program define fdic25_cell
    args cell value structural
    if "`structural'" == "" local structural 0           // optional third argument
    if missing(`value') {
        putexcel `cell' = "NA"
    }
    else if `structural' == 1 & `value' == 0 {
        putexcel `cell' = (0), nformat("0.0")            // e.g. unbanked x kept money in a bank account
    }
    else if round(`value', 0.1) == 0 {
        putexcel `cell' = "–"
    }
    else {
        putexcel `cell' = (round(`value', 0.1)), nformat("0.0")
    }
end

*------------------------------------------------------------------------------
* fdic25_label: write a row label in column A
* (bold for section headers, indented for data rows, italic if added).
*------------------------------------------------------------------------------
capture program drop fdic25_label
program define fdic25_label
    args r kind lab added
    if "`kind'" == "H" & `added' == 1   putexcel A`r' = `"`lab'"', bold italic
    else if "`kind'" == "H"             putexcel A`r' = `"`lab'"', bold
    else if `added' == 1                putexcel A`r' = `"  `lab'"', italic
    else                                putexcel A`r' = `"  `lab'"'
end

*------------------------------------------------------------------------------
* fdic25_notes: write the standard notes two rows below the last table row.
*------------------------------------------------------------------------------
capture program drop fdic25_notes
program define fdic25_notes
    args lastrow extra
    local r = `lastrow' + 2
    if `"`extra'"' != "" {
        putexcel A`r' = `"Note: `extra'"'                // table-specific note (e.g. universe)
        local ++r
    }
    putexcel A`r' = "${NOTE_ADDED}"
    local ++r
    putexcel A`r' = "${NOTE_NA}"
end


/*==============================================================================
  TABLE PROGRAMS
==============================================================================*/

*------------------------------------------------------------------------------
* fdic25_table: one year, several outcome columns, characteristics as rows.
*   varlist   one 0/1 indicator per column (share of households with value 1)
*   heads()   column headers, each in double quotes, same order as varlist
*   univ()    universe condition (default: all households)
*   rowset(), extra(), noall, disabna  passed to fdic25_rows
* Used for Tables 1.3, 1.4, 3.1, 4.1, 4.2 and A.5, A.6, B.1-B.5, C.1-C.4, D.1, D.4.
*------------------------------------------------------------------------------
capture program drop fdic25_table
program define fdic25_table
    syntax varlist(numeric), sheet(string) title(string) heads(string asis) rowset(string) ///
        [univ(string) subtitle(string) extra(string) noall disabna note(string)]

    if `"`univ'"' == "" local univ "1"                   // default universe: every household
    local ncol : word count `varlist'
    local nhead : word count `heads'
    assert `ncol' == `nhead'                             // one header per column

    * Rows for this table
    fdic25_rows, set(`rowset') extra(`extra') `all' `disabna'
    local nrows = r(N)

    * --- Title block and column headers ---
    fdic25_xlopen "`sheet'"
    putexcel A1 = `"`title'"', bold
    putexcel A2 = `"`subtitle'"'
    putexcel A4 = "Characteristic", bold
    forvalues j = 1/`ncol' {
        local col = char(65 + `j')                       // column B, C, D, ...
        local h : word `j' of `heads'
        putexcel `col'4 = `"`h'"', bold
    }

    * --- One Excel row per rowspec row ---
    forvalues i = 1/`nrows' {
        local r = 4 + `i'                                // data start in Excel row 5
        local kind  = _frval(rowspec, rkind,  `i')       // H or R
        local lab   = _frval(rowspec, rlabel, `i')
        local cond  = _frval(rowspec, rcond,  `i')       // e.g. praceeth3==1
        local added = _frval(rowspec, radded, `i')
        local rvar  = _frval(rowspec, rvar,   `i')
        local strz  = inlist("`rvar'", "hunbnk", "hbnkota")   // 1 = zeros here can be true by definition
        fdic25_label `r' "`kind'" `"`lab'"' `added'
        if "`kind'" == "H" continue                      // headers have no numbers

        * FDIC suppression rule: fewer than MIN_N sample households -> NA for the whole row
        quietly count if (`univ') & (`cond')
        local n = r(N)

        local j = 0
        foreach v of local varlist {
            local ++j
            local col = char(65 + `j')
            if `n' < ${MIN_N} {
                local p = .                              // fdic25_cell writes NA
            }
            else {
                * Weighted share with the indicator = 1 (point estimate only; no SE needed)
                quietly summarize `v' [aw=${WGT}] if (`univ') & (`cond'), meanonly
                local p = 100 * r(mean)
            }
            fdic25_cell `col'`r' `p' `strz'
        }
    }

    fdic25_notes `=4 + `nrows'' `"`note'"'
    putexcel save                                        // write the sheet to disk
    display as text "  wrote sheet `sheet'"
end

*------------------------------------------------------------------------------
* fdic25_trend: one outcome over several survey years, characteristics as rows,
* followed by the 90% CI for the last year, the difference (last year minus
* the year before) with a star if significant at 10%, and the 90% CI of the
* difference. Same layout as Appendix Tables A.2 and A.7.
* Needs the multi-year trend file, svyset with single-year replicate weights.
*------------------------------------------------------------------------------
capture program drop fdic25_trend
program define fdic25_trend
    syntax varname(numeric), years(numlist ascending) sheet(string) title(string) rowset(string) ///
        [univ(string) subtitle(string) extra(string) note(string)]

    if `"`univ'"' == "" local univ "1"
    local y `varlist'                                    // 0/1 outcome
    local ny : word count `years'
    local ylast : word `ny' of `years'                   // most recent year (2025)
    local kprev = `ny' - 1
    local yprev : word `kprev' of `years'                // comparison year (2023)
    local tcrit = invttail(159, 0.05)                    // t critical value, 159 df (rate CIs)

    * Dummy for the most recent year: in a regression on it, the coefficient
    * is the difference in weighted means (last minus previous year)
    tempvar islast
    quietly generate byte `islast' = (hryear4 == `ylast')

    fdic25_rows, set(`rowset') extra(`extra')
    local nrows = r(N)

    * Column letters for the three columns after the year columns
    local cCI   = char(65 + `ny' + 1)                    // 90% CI, last year
    local cDiff = char(65 + `ny' + 2)                    // difference
    local cDCI  = char(65 + `ny' + 3)                    // 90% CI, difference

    * --- Title block and headers ---
    fdic25_xlopen "`sheet'"
    putexcel A1 = `"`title'"', bold
    putexcel A2 = `"`subtitle'"'
    putexcel A4 = "Characteristic", bold
    forvalues k = 1/`ny' {
        local col = char(65 + `k')
        local yr : word `k' of `years'
        putexcel `col'4 = "`yr'", bold
    }
    putexcel `cCI'4   = "90% Confidence Interval, `ylast'", bold
    putexcel `cDiff'4 = "Difference (`ylast'–`yprev')", bold
    putexcel `cDCI'4  = "90% Confidence Interval, Difference", bold

    * --- Rows ---
    forvalues i = 1/`nrows' {
        local r = 4 + `i'
        local kind  = _frval(rowspec, rkind,  `i')
        local lab   = _frval(rowspec, rlabel, `i')
        local cond  = _frval(rowspec, rcond,  `i')
        local added = _frval(rowspec, radded, `i')
        local rvar  = _frval(rowspec, rvar,   `i')
        local strz  = inlist("`rvar'", "hunbnk", "hbnkota")   // 1 = zeros here can be true by definition
        fdic25_label `r' "`kind'" `"`lab'"' `added'
        if "`kind'" == "H" continue

        * Point estimate for each year (NA below MIN_N households that year)
        forvalues k = 1/`ny' {
            local yr : word `k' of `years'
            local col = char(65 + `k')
            quietly count if hryear4 == `yr' & (`univ') & (`cond') & !missing(`y')
            if r(N) < ${MIN_N} {
                local p`k' = .
            }
            else {
                quietly summarize `y' [aw=${WGT}] if hryear4 == `yr' & (`univ') & (`cond'), meanonly
                local p`k' = 100 * r(mean)
            }
            fdic25_cell `col'`r' `p`k'' `strz'
        }
        local plast `p`ny''                              // estimate in the last year
        local pprev `p`kprev''                           // estimate in the comparison year

        * 90% CI for the last year: logit scale, replicate variance, t critical value (159 df).
        * For an intercept-only logit, _b[_cons] = logit(weighted share), and svy
        * re-fits it under each replicate weight, so _se[_cons] is the replicate
        * SE of the logit.
        if missing(`plast') {
            putexcel `cCI'`r' = "NA"
        }
        else {
            capture quietly svy, subpop(if hryear4 == `ylast' & (`univ') & (`cond')): logit `y'
            if _rc == 0 {
                local lo = trim(string(100 * invlogit(_b[_cons] - `tcrit' * _se[_cons]), "%9.1f"))
                local hi = trim(string(100 * invlogit(_b[_cons] + `tcrit' * _se[_cons]), "%9.1f"))
                putexcel `cCI'`r' = "(`lo', `hi')"
            }
            else {
                putexcel `cCI'`r' = "–"                  // share is exactly 0 or 1: logit cannot be fit
            }
        }

        * Difference, last year minus comparison year. Regressing y on the
        * last-year dummy, among households in those two years, gives
        * b = p(last) - p(prev). Its SE comes from the replicate weights, so it
        * includes any covariance between the two years' estimates.
        if missing(`plast') | missing(`pprev') {
            putexcel `cDiff'`r' = "NA"
            putexcel `cDCI'`r'  = "NA"
        }
        else {
            capture quietly svy, subpop(if inlist(hryear4, `yprev', `ylast') & (`univ') & (`cond')): regress `y' `islast'
            if _rc == 0 {
                local d     = 100 * _b[`islast']                 // difference, percentage points
                local se    = 100 * _se[`islast']                // its replicate SE
                local dcrit = invttail(e(df_r), 0.05)            // two-sided 10% critical value, df = 159
                local star ""
                if `se' > 0 & abs(`d' / `se') > `dcrit' local star "*"
                local ds  = trim(string(`d', "%9.1f"))
                if "`ds'" == "-0.0" local ds "0.0"               // avoid printing a negative zero
                local dlo = trim(string(`d' - `dcrit' * `se', "%9.1f"))
                local dhi = trim(string(`d' + `dcrit' * `se', "%9.1f"))
                putexcel `cDiff'`r' = "`ds'`star'"
                putexcel `cDCI'`r'  = "(`dlo', `dhi')"
            }
            else {
                putexcel `cDiff'`r' = "NA"
                putexcel `cDCI'`r'  = "NA"
            }
        }
    }

    local trendnote "Asterisk indicates differences that are statistically significant at the 10 percent level."
    if `"`note'"' != "" local trendnote `"`note' `trendnote'"'
    fdic25_notes `=4 + `nrows'' `"`trendnote'"'
    putexcel save
    display as text "  wrote sheet `sheet'"
end

*------------------------------------------------------------------------------
* fdic25_dist: column-percent distribution of household characteristics.
* Each column is a group of households (a year, or a banking type). Each cell
* is the weighted share of that group in the row's category. Shares are
* computed among households with a nonmissing value of the characteristic,
* so each block sums to 100.
*   colconds()  one condition per column, each in double quotes
*   heads()     one header per column, each in double quotes
* Used for Appendix Table A.1 (columns = years) and Table A3.3 (columns = banking types).
*------------------------------------------------------------------------------
capture program drop fdic25_dist
program define fdic25_dist
    syntax , sheet(string) title(string) colconds(string asis) heads(string asis) rowset(string) ///
        [subtitle(string) extra(string) noall disabna note(string)]

    local ncol : word count `heads'
    local ncond : word count `colconds'
    assert `ncol' == `ncond'                              // one condition per column

    fdic25_rows, set(`rowset') extra(`extra') `all' `disabna'
    local nrows = r(N)

    tempvar ind
    quietly generate byte `ind' = .                       // reused: 1 if household is in the row's category

    * --- Title block and headers ---
    fdic25_xlopen "`sheet'"
    putexcel A1 = `"`title'"', bold
    putexcel A2 = `"`subtitle'"'
    putexcel A4 = "Characteristic", bold
    forvalues j = 1/`ncol' {
        local col = char(65 + `j')
        local h : word `j' of `heads'
        putexcel `col'4 = `"`h'"', bold
    }

    * --- Rows ---
    forvalues i = 1/`nrows' {
        local r = 4 + `i'
        local kind  = _frval(rowspec, rkind,  `i')
        local lab   = _frval(rowspec, rlabel, `i')
        local cond  = _frval(rowspec, rcond,  `i')
        local var   = _frval(rowspec, rvar,   `i')       // characteristic variable for this block
        local added = _frval(rowspec, radded, `i')
        fdic25_label `r' "`kind'" `"`lab'"' `added'
        if "`kind'" == "H" continue

        quietly replace `ind' = (`cond')                  // 0/1 membership in this category
        local nonmiss "1"                                 // "All" row: no characteristic to check
        if "`var'" != "" local nonmiss "!missing(`var')"  // share among households with the characteristic observed

        forvalues j = 1/`ncol' {
            local col = char(65 + `j')
            local cc : word `j' of `colconds'             // this column's group condition
            quietly summarize `ind' [aw=${WGT}] if (`cc') & `nonmiss', meanonly
            fdic25_cell `col'`r' `=100 * r(mean)'
        }
    }

    local distnote "Column percentages within each household characteristic sum to 100."
    if `"`note'"' != "" local distnote `"`distnote' `note'"'
    fdic25_notes `=4 + `nrows'' `"`distnote'"'
    putexcel save
    display as text "  wrote sheet `sheet'"
end


/*==============================================================================
  PART A: 2025-ONLY TABLES (2025 single-year file with race)
==============================================================================*/
use "${work}/hh2025_race.dta", clear

* --- 0/1 indicators for Yes/No columns (1 = Yes, 2 = No; anything else -> missing) ---
foreach v in htranspymtapp htransvirtbnkapp htransppcard htransoth htransany ///   alternative transaction accounts
             hbnkbrgo ///                                                          visited a bank branch
             hcred12cc hcred12sc hcred12hmln hcred12car hcred12sl hcred12bnkv2 hcred12oth hcred12none ///  traditional credit
             huse12rto huse12pdl huse12pwn huse12atl huse12ralv2 huse12afscv3 {   // alternatives to traditional credit
    generate byte `v'_b = (`v' == 1) if inlist(`v', 1, 2)
}

* --- 0/1 indicators for each category of the multi-category columns ---
* Suffix = FDIC code, so ota1 = "Banked, has ATA", kmm4 = "kept most money in cash", etc.
foreach k in 1 2 3 4 {
    generate byte ota`k' = (hbnkota == `k') if !missing(hbnkota)            // Table 1.4 / A.6
}
foreach k in 1 2 3 4 98 {
    generate byte opdep`k' = (hopdeposit  == `k') if !missing(hopdeposit)   // B.1  (98 = don't know)
    generate byte opfee`k' = (hopfees     == `k') if !missing(hopfees)      // B.2
    generate byte opevd`k' = (hopeveryday == `k') if !missing(hopeveryday)  // B.3
}
foreach k in 1 2 3 4 {
    generate byte bint`k' = (hbnkint == `k') if hbnkint > 0 & !missing(hbnkint)   // B.5 (unbanked only; -1 = NIU)
}
foreach k in 1 2 3 4 5 6 {
    generate byte kmm`k' = (hmokmm  == `k') if !missing(hmokmm)             // C.1 kept most money
    generate byte inc`k' = (hmoincm == `k') if !missing(hmoincm)            // C.2 received most income
}
foreach k in 1 2 3 4 5 6 7 8 {
    generate byte pay`k' = (hmopaym == `k') if !missing(hmopaym)            // C.3 paid most bills
}
foreach k in 1 2 3 {
    generate byte core`k' = (hcorebnktyp == `k') if !missing(hcorebnktyp)   // 3.1 / C.4 core banking type
}

display as text _n "Writing 2025 tables to ${XLFILE} ..."

* ------------------------------------------------------------------------------
* MAIN-TEXT TABLES (row set: main = published rows + Family Income Level + Race/Ethnicity)
* ------------------------------------------------------------------------------
fdic25_table htranspymtapp_b htransvirtbnkapp_b htransppcard_b htransoth_b htransany_b, ///
    sheet("T1.3") rowset(main) subtitle("All Households, Percent") ///
    title("TABLE 1.3 Ownership of Alternative Transaction Accounts by Selected Household Characteristics, 2025") ///
    heads("Payment App" "Virtual Banking App" "Prepaid Card" "Other" "Any Alternative Transaction Account")

fdic25_table ota1 ota2 ota3 ota4, ///
    sheet("T1.4") rowset(main) subtitle("All Households, Row Percent") ///
    title("TABLE 1.4 Ownership of Bank Accounts and Alternative Transaction Accounts (ATA) by Selected Household Characteristics, 2025") ///
    heads("Banked: Has ATA" "Banked: No ATA" "Unbanked: Has ATA" "Unbanked: No ATA") ///
    note("Row percentages sum to 100.")

fdic25_table core1 core2 core3, ///
    sheet("T3.1") rowset(main) subtitle("All Households, Row Percent") ///
    title("TABLE 3.1 Core Banking Type by Selected Household Characteristics, 2025") ///
    heads("Bank-Primary" "Multi-Channel" "Unbanked")

fdic25_table hcred12cc_b hcred12sc_b hcred12hmln_b hcred12car_b hcred12sl_b hcred12bnkv2_b hcred12oth_b hcred12none_b, ///
    sheet("T4.1") rowset(main) subtitle("All Households, Percent") ///
    title("TABLE 4.1 Use of Traditional Credit Products by Selected Household Characteristics, 2025") ///
    heads("Credit Card" "Store Card" "Home Loan" "Auto Loan" "Student Loan" "Other Personal Bank Credit" "Other Personal Nonbank Credit" "No Traditional Credit")

fdic25_table huse12afscv3_b, ///
    sheet("T4.2") rowset(main) subtitle("All Households, Percent") ///
    title("TABLE 4.2 Use of Alternatives to Traditional Credit by Selected Household Characteristics, 2025") ///
    heads("Alternative to Traditional Credit")

* Table A3.3 (report appendix 3): distribution of characteristics by core banking type.
* Columns 5-7 use the previous (2023-report) banking-status measure, hbankstatv6 (2 = underbanked, 3 = fully banked).
fdic25_dist, sheet("TA3.3") rowset(main) noall disabna subtitle("All Households, Column Percent") ///
    title("TABLE A3.3 Distributions of Selected Household Characteristics by Core Banking Type, 2025") ///
    colconds("1" "hcorebnktyp==1" "hcorebnktyp==2" "hcorebnktyp==3" "hcorebnktyp==1 & hbankstatv6==2" "hcorebnktyp==2 & hbankstatv6==3" "hbankstatv6==2") ///
    heads("All" "Bank-Primary" "Multi-Channel" "Unbanked" "Bank-Primary (New) and Underbanked (Previous)" "Multi-Channel (New) and Fully Banked (Previous)" "Underbanked (Previous Measure)")

* ------------------------------------------------------------------------------
* APPENDIX TABLES, 2025 only (row set: appendix = published rows + Race/Ethnicity)
* ------------------------------------------------------------------------------
fdic25_table htranspymtapp_b htransvirtbnkapp_b htransppcard_b htransoth_b htransany_b, ///
    sheet("A.5") rowset(appendix) extra(bao) subtitle("All Households, Percent") ///
    title("A.5 Ownership of Alternative Transaction Accounts by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Payment App" "Virtual Banking App" "Prepaid Card" "Other" "Any Alternative Transaction Account")

fdic25_table ota1 ota2 ota3 ota4, ///
    sheet("A.6") rowset(appendix) subtitle("All Households, Row Percent") ///
    title("A.6 Ownership of Bank Accounts and Alternative Transaction Accounts by Household Characteristics, 2025") ///
    heads("Banked: Has Alternative Transaction Accounts" "Banked: No Alternative Transaction Accounts" "Unbanked: Has Alternative Transaction Accounts" "Unbanked: No Alternative Transaction Accounts") ///
    note("Row percentages sum to 100.")

fdic25_table opdep1 opdep2 opdep3 opdep4 opdep98, ///
    sheet("B.1") rowset(appendix) extra(bao) subtitle("All Households, Row Percent") ///
    title("B.1 Opinions on Whether Money Deposited in a Bank Is Safe by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Always Safe" "Usually Safe" "Rarely Safe" "Never Safe" "Don't Know")

fdic25_table opfee1 opfee2 opfee3 opfee4 opfee98, ///
    sheet("B.2") rowset(appendix) extra(bao) subtitle("All Households, Row Percent") ///
    title("B.2 Opinions on Whether Banks Communicate Account Fees Clearly by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Always Clearly" "Usually Clearly" "Rarely Clearly" "Never Clearly" "Don't Know")

fdic25_table opevd1 opevd2 opevd3 opevd4 opevd98, ///
    sheet("B.3") rowset(appendix) extra(bao) subtitle("All Households, Row Percent") ///
    title("B.3 Opinions on Whether Bank Accounts Work Well for Handling Everyday Finances by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Always Work Well" "Usually Work Well" "Rarely Work Well" "Never Work Well" "Don't Know")

fdic25_table hbnkbrgo_b, ///
    sheet("B.4") rowset(appendix) extra(bao) subtitle("All Households, Percent") ///
    title("B.4 Bank Branch Visits by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Visited a Bank Branch")

fdic25_table bint1 bint2 bint3 bint4, ///
    sheet("B.5") rowset(appendix) extra(prev) univ(hunbnk == 1) subtitle("Unbanked Households, Row Percent") ///
    title("B.5 Interest in Having a Bank Account by Previous Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Very Interested" "Somewhat Interested" "Not Very Interested" "Not at All Interested")

* C tables: columns follow the published order, which is not the FDIC code order
fdic25_table kmm1 kmm2 kmm4 kmm3 kmm5 kmm6, ///
    sheet("C.1") rowset(appendix) extra(bao bota) subtitle("All Households, Row Percent") ///
    title("C.1 How Households Stored Most Money Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025") ///
    heads("Bank Account" "Brokerage Account" "Cash" "Alternative Transaction Account" "Other" "Did Not Store Money")

fdic25_table inc1 inc3 inc4 inc2 inc5 inc6, ///
    sheet("C.2") rowset(appendix) extra(bao bota) subtitle("All Households, Row Percent") ///
    title("C.2 How Households Received Most Income Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025") ///
    heads("Direct Deposit: Bank Account" "Paper Check or Money Order" "Cash" "Direct Deposit: Alternative Transaction Account" "Other" "Did Not Receive Income")

fdic25_table pay1 pay2 pay6 pay4 pay3 pay5 pay7 pay8, ///
    sheet("C.3") rowset(appendix) extra(bao bota) subtitle("All Households, Row Percent") ///
    title("C.3 How Households Paid Most Bills Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025") ///
    heads("Bank Account" "Credit Card" "Cash" "Nonbank Money Order" "Alternative Transaction Account" "Nonbank Money Transfer Service" "Other" "Did Not Pay Bills")

fdic25_table core1 core2 core3, ///
    sheet("C.4") rowset(appendix) subtitle("All Households, Row Percent") ///
    title("C.4 Core Banking Type by Household Characteristics, 2025") ///
    heads("Bank-Primary" "Multi-Channel" "Unbanked")

fdic25_table hcred12cc_b hcred12sc_b hcred12hmln_b hcred12car_b hcred12sl_b hcred12bnkv2_b hcred12oth_b hcred12none_b, ///
    sheet("D.1") rowset(appendix) extra(bao) subtitle("All Households, Percent") ///
    title("D.1 Use of Traditional Credit Products by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Credit Card" "Store Card" "Home Loan" "Auto Loan" "Student Loan" "Other Personal Bank Credit" "Other Personal Nonbank Credit" "No Traditional Credit")

* "Any Alternative to Traditional Credit" is huse12afscv3 (huse12afscv4 does NOT match the published column)
fdic25_table huse12rto_b huse12pdl_b huse12pwn_b huse12atl_b huse12ralv2_b huse12afscv3_b, ///
    sheet("D.4") rowset(appendix) extra(bao) subtitle("All Households, Percent") ///
    title("D.4 Use of Alternatives to Traditional Credit by Bank Account Ownership and Household Characteristics, 2025") ///
    heads("Rent-to-Own Service" "Payday Loan" "Pawn Shop Loan" "Auto Title Loan" "Tax Refund Anticipation Loan" "Any Alternative to Traditional Credit")


/*==============================================================================
  PART B: MULTI-YEAR APPENDIX TABLES (2021, 2023, 2025 with single-year replicate weights)
==============================================================================*/
use "${work}/hh2021_2025_race.dta", clear

* Replicate-weight design. FDIC's sample Stata program adds "mse"; it is left
* out here so the variance is centred on the mean of the replicate estimates,
* as in R's survey package, which is what reproduces FDIC's published CIs.
svyset [iw=repwgt0], sdrweight(repwgt1-repwgt160) vce(sdr) dof(159)

* 0/1 outcomes (missing in years the question was not asked)
generate byte unbanked   = (hunbnk == 1)     if inlist(hunbnk, 1, 2)       // A.2
generate byte smartphone = (hsmphonev2 == 1) if inlist(hsmphonev2, 1, 2)   // A.7 (not asked in 2021)

* A.1: distribution of household characteristics by year (no "All" row)
fdic25_dist, sheet("A.1") rowset(appendix) noall subtitle("All Households, Column Percent") ///
    title("A.1 Distributions of Household Characteristics, 2021–2025") ///
    colconds("hryear4==2021" "hryear4==2023" "hryear4==2025") ///
    heads("2021" "2023" "2025")

* A.2: unbanked rates, 2021-2025, with 2025 CI and the 2025-2023 difference
* (the slowest step: two svy fits per row, each re-run under 160 replicate weights)
fdic25_trend unbanked, years(2021 2023 2025) sheet("A.2") rowset(appendix) ///
    subtitle("All Households, Percent") ///
    title("A.2 Unbanked Rates by Household Characteristics, 2021–2025")

* A.7: smartphone access, 2023-2025, with bank account ownership rows
fdic25_trend smartphone, years(2023 2025) sheet("A.7") rowset(appendix) extra(bao) ///
    subtitle("All Households, Percent") ///
    title("A.7 Smartphone Access by Bank Account Ownership and Household Characteristics, 2023–2025")

display as result _n "Done. All tables written to ${XLFILE}"
