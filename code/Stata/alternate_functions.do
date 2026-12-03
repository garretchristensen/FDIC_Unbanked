/******************************************************************************
ALTERNATE FUNCTIONS USING STATA 17+ collect + svy: mean
These achieve similar goals to define_functions.do but lean on the collect
suite instead of manual frames.

Honest comparison with define_functions.do:
  PRO: collect handles the row/column arrangement automatically -- less boilerplate
  PRO: svy: mean used consistently throughout (no mixing with summ [aw=])
  PRO: alt_yeardiff uses lincom after svy: mean, which is more semantically
       correct for a diff-of-means than the regression approach in yeardiff
  CON: collect export Excel layout is less customizable; title/label placement
       is handled by collect's own formatter, not cell(A1)/cell(B2) as in frames
  CON: collect does not produce Stata graphs; Xtime still needs a frame for plotting
  CON: diff columns (yeardiff) don't fit naturally into collect -- that function
       falls back to frames but uses svy: mean + lincom instead of svy: reg

Bottom line: collect is cleanest for varsbychars and Xtime. For yeardiff, the
frames approach remains clearer; we improve it here by switching from svy: reg
to svy: mean + lincom for the difference.

Requires: $output global set, $controls2 $controls3 $controls4 globals set,
          year20XX binary dummies, and hsupwgtk weight variable.
Garret Christensen, 2026
******************************************************************************/
cap gen all = 1   // universe dummy so "all" works like any subgroup dummy


*------------------------------------------------------------------------------
* HELPER: collect_show_mean
* After collect layout, call this to suppress everything except the point estimate.
* collect captures SE, CI, z, p automatically; we almost never want those in these tables.
*------------------------------------------------------------------------------
cap program drop collect_show_mean
program define collect_show_mean
    * Hide all result dimensions except _r_b (the point estimate)
    collect style cell result[_r_se _r_ci_lb _r_ci_ub _r_z _r_p], hide
    * Format point estimate as xx.x (percentage with one decimal)
    collect style cell result[_r_b], nformat(%6.1f)
end


******************************************************************************
* COLLECT_VARSBYCHARS
* Means of multiple outcome variables broken down by demographic characteristics.
* Variables across the top (columns), characteristics down the left (rows).
* Like 2023 Table 5.1. Equivalent to varsbychars in define_functions.do.
*
* EXAMPLE CALLS -- see bottom of file for a full worked example block
******************************************************************************
cap program drop collect_varsbychars
program define collect_varsbychars
syntax varlist(numeric min=1), frame(name) [chars(namelist)] [year(integer 2025)] [title(string)]
    *use full demographic set if no characteristics specified
    if "`chars'" == "" {
        local characteristics all $controls2 $controls3 $controls4 ///
            pdisabl_age25to64_disabled pdisabl_age25to64_notdisabled
    }
    else local characteristics `chars'

    collect clear   // start a fresh collection; avoids contamination from prior calls

    *loop over characteristics: one svy: mean call per subgroup, tagged with subgroup name
    *subpop() restricts universe to this characteristic AND to the survey year, with correct SEs
    foreach c of local characteristics {
        quietly collect, tags(characteristic["`c'"]): ///
            svy, subpop(if `c' & year`year'): mean `varlist'
    }

    *layout: variable names as rows, characteristics as columns
    collect layout (colname) (characteristic)
    collect_show_mean   // hide SE/CI/p, format as percent

    *add a title row if requested (collect's own title mechanism)
    if "`title'" != "" collect title "`title'"

    collect export "$output/`frame'_varsbychars.xlsx", replace
    disp "collect_varsbychars: saved $output/`frame'_varsbychars.xlsx"
end


******************************************************************************
* COLLECT_XTIME
* Means of outcome variables across multiple survey years, one row per year.
* Designed for charting in Excel (years on x-axis, variables as series).
* Like 2023 Fig 1.1. Equivalent to Xtime (without by) in define_functions.do.
*
* NOTE ON GRAPHS: collect does not produce Stata charts. This function exports
* the numeric table to Excel, which is where the final chart will be made anyway.
* If you also want a Stata preview chart, use Xtime from define_functions.do.
******************************************************************************
cap program drop collect_Xtime
program define collect_Xtime
syntax varlist(numeric min=1), years(numlist min=1) frame(name) [title(string)]

    collect clear

    *loop over years: each svy: mean result tagged with the survey year
    foreach yr of numlist `years' {
        quietly collect, tags(year[`yr']): ///
            svy, subpop(if year`yr'): mean `varlist'
    }

    *layout: years as rows, variable names as columns
    *this orientation matches a typical Excel line chart (year on x-axis)
    collect layout (year) (colname)
    collect_show_mean

    if "`title'" != "" collect title "`title'"

    collect export "$output/`frame'_Xtime.xlsx", replace
    disp "collect_Xtime: saved $output/`frame'_Xtime.xlsx"
end


******************************************************************************
* COLLECT_XTIME_BY
* Means of outcome variables over time, separately for each subgroup.
* Produces one column per variable x subgroup combination.
* Equivalent to Xtime with by() in define_functions.do.
******************************************************************************
cap program drop collect_Xtime_by
program define collect_Xtime_by
syntax varlist(numeric min=1), years(numlist min=1) by(namelist) frame(name) [title(string)]

    collect clear

    *triple loop: for every variable x subgroup x year, collect a tagged svy: mean
    *tagging on all three dimensions lets collect arrange them flexibly in the layout
    foreach var of varlist `varlist' {
        foreach sub of local by {
            foreach yr of numlist `years' {
                quietly collect, tags(variable["`var'"], subgroup["`sub'"], year[`yr']): ///
                    svy, subpop(if `sub' & year`yr'): mean `var'
            }
        }
    }

    *layout: years as rows; columns are variable x subgroup combinations
    *variable#subgroup creates one column per crossing, e.g. unbanked x black
    collect layout (year) (variable#subgroup)
    collect_show_mean

    if "`title'" != "" collect title "`title'"

    collect export "$output/`frame'_Xtime_by.xlsx", replace
    disp "collect_Xtime_by: saved $output/`frame'_Xtime_by.xlsx"
end


******************************************************************************
* ALT_YEARDIFF
* Means by demographic characteristics across years, plus a difference column
* with a significance star. Equivalent to yeardiff in define_functions.do.
*
* KEY IMPROVEMENT OVER ORIGINAL: uses svy: mean, over(yearcat) + lincom instead
* of svy: reg to get the year difference. This is more semantically correct
* (we want a diff of two survey-weighted means, not a regression coefficient)
* and gives the same answer. lincom gives us r(estimate), r(se), r(df) which
* are used to compute the p-value.
*
* WHY NOT COLLECT: the diff column is a lincom result, not a mean. Mixing
* these two result types in one collect layout requires workarounds that are
* harder to read than just building a frame. The year-means columns use the
* same frame approach, so everything ends up in one clean export.
******************************************************************************
cap program drop alt_yeardiff
program define alt_yeardiff
syntax varlist(numeric min=1), years(numlist min=1) diff1(integer) diff2(integer) ///
       frame(name) [chars(namelist)] [title(string)] [labels]

    *use full demographic set if no characteristics specified
    if "`chars'" == "" {
        local characteristics all $controls2 $controls3 $controls4 ///
            pdisabl_age25to64_disabled pdisabl_age25to64_notdisabled
    }
    else local characteristics `chars'

    *--- BUILD A TEMPORARY YEAR CATEGORICAL VARIABLE ---
    *svy: mean, over() needs a single variable, not binary year dummies
    *we create a tempvar that equals the year number for obs in any requested year
    tempvar yearcat
    gen `yearcat' = .
    foreach yr of numlist `years' {
        replace `yearcat' = `yr' if year`yr'   // assigns the year value to observations in that wave
    }

    *--- CREATE OUTPUT FRAME ---
    cap frame drop `frame'
    frame create `frame'
    local k : word count `characteristics'
    frame `frame': set obs `k'   // one row per demographic characteristic
    frame `frame': gen name = ""   // row-label column

    *create one year column per requested year and one diff+sig column pair per outcome variable
    foreach j of varlist `varlist' {
        foreach yr of numlist `years' {
            frame `frame': gen `j'Year`yr' = .   // e.g. unbankedYear2023
        }
        frame `frame': gen `j'diff`diff1'_`diff2' = .   // e.g. unbankediff2025_2023
        frame `frame': gen `j'sig`diff1'_`diff2'  = ""  // significance star(s)
    }

    *--- FILL FRAME ---
    foreach j of varlist `varlist' {
        local row = 0
        foreach c of local characteristics {
            local ++row
            frame `frame': qui replace name = "`c'" in `row'

            *get means for each year in a single svy: mean call using over(yearcat)
            *subpop restricts to this characteristic AND to obs in one of the requested years
            quietly svy, subpop(if `c' & `yearcat' != .): mean `j', over(`yearcat')
            foreach yr of numlist `years' {
                *the mean for year `yr' is stored as _b[`j'@`yr'] in the over() results
                frame `frame': qui replace `j'Year`yr' = 100 * round(_b[`j'@`yr'], .001) in `row'
            }

            *lincom computes diff1 mean minus diff2 mean with survey-correct SE
            *restrict to just the two diff years so the over() has exactly two levels
            quietly svy, subpop(if `c' & (`yearcat'==`diff1' | `yearcat'==`diff2')): ///
                mean `j', over(`yearcat')
            quietly lincom [`j']`diff1' - [`j']`diff2'   // r(estimate) = mean(diff1) - mean(diff2)
            local diff_est = 100 * round(r(estimate), .001)
            *two-tailed p-value from the lincom t-statistic and its degrees of freedom
            local p = 2 * ttail(r(df), abs(r(estimate) / r(se)))
            frame `frame': qui replace `j'diff`diff1'_`diff2' = `diff_est' in `row'
            frame `frame': qui replace `j'sig`diff1'_`diff2' = "*"  in `row' if `p' < 0.10
            frame `frame': qui replace `j'sig`diff1'_`diff2' = "**" in `row' if `p' < 0.05
        }
    }

    *--- EXPORT ---
    *store title scalar for consistency with oneframe in define_functions.do
    if "`title'" != "" scalar title_`frame' = "`title'"

    local outfile "$output/`frame'_yeardiff.xlsx"
    *row 3+ for data; rows 1-2 available for title and labels in Excel
    frame `frame': export excel using "`outfile'", sheet("Sheet1", replace) cell(A3) firstrow(variables)

    *write title to A1 and labels to B2 if requested, reusing the helpers from define_functions.do
    *those helpers must be defined (i.e. define_functions.do must have been run first)
    cap write_title `frame', filename("`outfile'")
    if "`labels'" != "" cap write_labels, filename("`outfile'") vars(`varlist')

    disp "alt_yeardiff: saved `outfile'"
end


******************************************************************************
* EXAMPLE CALLS
* These recreate tables and figures similar to those in the 2023 FDIC report.
* Assumes binary outcome variables and demographic dummies are already defined.
******************************************************************************
/*

* --- TABLE 5.1-STYLE: mainstream credit products by demographics (2025 data) ---
collect_varsbychars cc sc al sl hmln bpl nbpl, frame(mainstream) ///
    title("Table 5.1: Mainstream Credit Product Use by Demographic Characteristics, 2025")

* --- TABLE 5.2-STYLE: nonbank credit products by demographics ---
collect_varsbychars atl pdl pwn rto ral nonbank, frame(nonbank_credit) ///
    title("Table 5.2: Nonbank Credit Product Use by Demographic Characteristics, 2025")

* --- NARROWER CHARACTERISTICS: same table but income groups only ---
collect_varsbychars cc sc al sl hmln, frame(mainstream_income) ///
    chars(all hhincome_lt15k hhincome_15_30k hhincome_30_50k hhincome_50_75k hhincome_75kplus) ///
    title("Mainstream Credit by Income Group, 2025")

* --- FIGURE 1.1-STYLE: unbanked rate over all available survey years ---
collect_Xtime unbanked, years(2013 2015 2017 2019 2021 2023 2025) ///
    frame(unbanked_trend) title("Figure 1.1: Unbanked Rate Over Time")

* --- MULTIPLE OUTCOMES OVER TIME: banked and mainstream credit trends ---
collect_Xtime banked mainstream nomainstream, years(2017 2019 2021 2023 2025) ///
    frame(banking_trends) title("Banking and Credit Trends")

* --- XTIME BY SUBGROUP: unbanked rate over time by race ---
collect_Xtime_by unbanked, years(2019 2021 2023 2025) ///
    by(black hispanic asian white) frame(unbanked_by_race) ///
    title("Unbanked Rate by Race Over Time")

* --- MULTIPLE VARIABLES BY SUBGROUP OVER TIME ---
collect_Xtime_by banked mainstream, years(2021 2023 2025) ///
    by(black hispanic white) frame(credit_by_race) ///
    title("Banking and Credit by Race")

* --- TABLE 1.1-STYLE: unbanked rate by demographics, with year-over-year diff ---
alt_yeardiff unbanked, years(2021 2023 2025) diff1(2025) diff2(2023) ///
    frame(unbanked_yeardiff) title("Table 1.1: Unbanked Rate by Characteristics, with 2023-2025 Change")

* --- TABLE 2.2-STYLE: bank account access methods, with diff ---
alt_yeardiff teller mobile online atm, years(2021 2023 2025) diff1(2025) diff2(2023) ///
    frame(access_methods) title("Table 2.2: Bank Account Access Methods, 2021-2025")

* --- NARROWER CHARS: just show racial/ethnic groups ---
alt_yeardiff unbanked, years(2021 2023 2025) diff1(2025) diff2(2023) ///
    chars(all black hispanic asian white) frame(unbanked_race_diff) ///
    title("Unbanked Rate by Race/Ethnicity with 2023-2025 Change")

*/
