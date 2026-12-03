/*==============================================================================
  30_figures_race_2025.do   (Stata version of R/30_figures_race_2025.R)

  PURPOSE
    Make 2025 versions of the three 2023-report charts that broke results out
    by race and ethnicity. The 2025 report dropped all three.

      2023 Figures ES.2 / 1.4  Unbanked Rates by Race and Ethnicity, 2009-2023
         -> fig_unbanked_by_race_2009_2025.png  (lines, 2009-2025)
      2023 Figure 1.2  Unbanked Rates by Income Level and Race and Ethnicity, 2023
         -> fig_unbanked_by_income_race_2025.png
      2023 Figure 5.2  No Mainstream Credit by Income Level and Race and Ethnicity, 2023
         -> fig_nocredit_by_income_race_2025.png
         (The 2025 report renamed "mainstream credit" to "traditional credit".
          It is the same variable, hcred12none: the 2025 report's 2023 value,
          15.7 percent, is the 2023 report's value.)

    The two income charts also come in a relative-family-income version
    (*_relinc.png), because the 2025 report replaced the dollar income
    brackets with relative income in its main text.

    It also breaks out by race five other 2025-report trends that FDIC
    charts only by bank account ownership (files fig_trend_*.png):
      smartphone access 2013-2025 (2025 Fig. 1.8; no 2021 data)
      nonbank money orders or check cashing 2011-2025 (Fig. 3.10 shows the
        two separately and adds money transfers, asked only since 2021;
        here one line = used either)
      falling behind on bills 2015-2025 (Fig. 4.7; no 2019 or 2021 data)
      no traditional credit 2017-2025 (Fig. 4.2; no 2019 or 2021 data)
      bank branch visits 2017-2025 (Fig. 2.2; no 2021 or 2023 data)
    For every trend, a group's end label is starred when its change between
    the last two survey years is statistically significant at the 10% level
    (single-year replicate weights, same method as the tables: svy with
    sdrweight() and no mse option, regression on a last-year dummy, t with
    159 df). The all-household values of each series match FDIC's 2025 figures.

  GROUPS SHOWN (FDIC's 2023 conventions)
    * Line chart: Black, Hispanic, White, American Indian or Alaska Native.
      The AIAN sample is small (about 260-390 households a year), so its line
      moves around a lot from year to year; FDIC printed the same caution.
    * Income charts: Black, Hispanic, White only (FDIC: AIAN sample too small
      to split by income).
    * Every race group, with its sample size, is in the Excel data file.

  DEFINITIONS
    Race/ethnicity is praceeth3, the 2023 report's definition (Hispanic of any
    race; the other groups non-Hispanic, single race; Two or More Races
    non-Hispanic multiracial). 2009-2023 come from FDIC's multi-year file;
    2025 is rebuilt from the Census person file by 10_build_race_2025.do.
    Income level is hhincome (nominal dollar brackets, includes imputed
    income); relative income is hhincomerel.
    Estimates are weighted by the Supplement household weight. A value is
    missing (blank) when fewer than 100 sample households are in the cell
    (FDIC's 2025 rule). The charts show point estimates only, as FDIC's do.

  CHECK
    Before plotting, the do-file computes the 2023 values the same way and
    stops unless they equal every number printed in the 2023 report's
    Figures 1.4, 1.2 and 5.2 (68 values).

  OUTPUT (in 2025/output/; separate names so the R output is not overwritten)
    figures_stata/*.png                       the charts
    fdic2025_race_figures_data_stata.xlsx     the numbers behind them

  Run 10_build_race_2025.do first. Run from the repo root. Stata 16+ (frames).
  Garret Christensen, December 2026
==============================================================================*/

version 16
clear all
set more off
set type double

* cd "\\wsl.localhost\Ubuntu-24.04\home\gsc-ubuntu\FDIC_Unbanked"   // edit if not already in repo root

*------------------------------------------------------------------------------
* SETTINGS
*------------------------------------------------------------------------------
global fdicraw "2025/data/fdic_raw"                                  // FDIC downloads
global work    "2025/data"                                           // hh2025_race.dta from 10_build_race_2025.do
global outdir  "2025/output"                                         // output folder
global figdir  "${outdir}/figures_stata"                             // PNGs go here
global XLFIG   "${outdir}/fdic2025_race_figures_data_stata.xlsx"     // numbers behind the charts
global MIN_N   100                                                   // FDIC 2025 suppression rule
global TESTYEARS "2019, 2023, 2025"                                  // years the change tests compare (2019: branch visits)
global XLNOTE  "Percent of households; n = sample households. Blank = fewer than 100 sample households. * = change statistically significant at the 10 percent level."
capture mkdir "${outdir}"                                            // make the folders if needed
capture mkdir "${figdir}"

*------------------------------------------------------------------------------
* COLORS: one fixed color per group, the same in every chart (validated as a
* set for color-blind separation). Text is always dark ink, never the series color.
*------------------------------------------------------------------------------
global C_BLACK "37 125 224"      // blue
global C_HISP  "244 114 48"      // orange
global C_WHITE "0 184 148"       // aqua
global C_AIAN  "242 166 0"       // yellow
global INK     "25 25 25"        // main text
global INK2    "102 102 102"     // secondary text, axis labels
global GRID    "230 230 230"     // recessive grid lines

* Race names by praceeth3 code (used for Excel column headers)
global RACE1 "Black"
global RACE2 "Hispanic"
global RACE3 "Asian"
global RACE4 "American Indian or Alaska Native"
global RACE5 "Native Hawaiian or Other Pacific Islander"
global RACE6 "White"
global RACE7 "Two or More Races"

* Source note used on every chart (compound quotes: one string per line)
global SRC `" "Source: FDIC How America Banks Survey and Census Bureau CPS Unbanked/Underbanked Supplement. 2025 race and ethnicity is not in the" "FDIC file; it is rebuilt from the Census person file using FDIC's 2023 definition. Hispanic households may be of any race; Black, White and" "American Indian or Alaska Native households are non-Hispanic and single race. Not published by FDIC." "'

*------------------------------------------------------------------------------
* PROGRAM fdic_fig_labels: define the value labels. Value labels belong to a
* frame, so this is called in every frame that needs them.
*------------------------------------------------------------------------------
capture program drop fdic_fig_labels
program define fdic_fig_labels
    label define race_lbl 1 "Black" 2 "Hispanic" 3 "Asian" ///
        4 "American Indian or Alaska Native" ///
        5 "Native Hawaiian or Other Pacific Islander" 6 "White" ///
        7 "Two or More Races", replace
    label define inc_lbl 0 "All" 1 "Less Than \$15,000" 2 "\$15,000 to \$30,000" ///
        3 "\$30,000 to \$50,000" 4 "\$50,000 to \$75,000" 5 "At Least \$75,000", replace
    label define rel_lbl 0 "All" 1 "Lowest Decile" 2 "10th to 25th Percentile" ///
        3 "25th to 50th Percentile" 4 "Above Median", replace
end

*------------------------------------------------------------------------------
* PROGRAM race_rates: weighted percentage with y == 1 in each cell of by(),
* with the sample count, written to frame(). Missing when the cell has fewer
* than $MIN_N households. Households with missing y or race are left out.
*   race_rates unbanked if hryear4 == 2025, by(praceeth3) frame(res)
*------------------------------------------------------------------------------
capture program drop race_rates
program define race_rates
    syntax varname [if], by(varlist) frame(name)
    capture frame drop `frame'
    frame copy default `frame'                                       // work on a copy of the data
    frame `frame' {
        if `"`if'"' != "" keep `if'                                  // the requested subset
        drop if missing(`varlist') | missing(praceeth3)              // asked the question, race known
        generate byte _one = 1                                       // to count sample households
        collapse (mean) pct = `varlist' (rawsum) n = _one [aw = hhsupwgt], by(`by')
        replace pct = round(100 * pct, 0.1)                          // percent, one decimal
        replace pct = . if n < $MIN_N                                // too few households
    }
end

*------------------------------------------------------------------------------
* PROGRAM income_by_race: one outcome by income group x race for one year,
* plus an "All" row (grp = 0) for each race, written to frame().
*   inc() is hhincome (codes 1-5) or hhincomerel (codes 1-4)
*------------------------------------------------------------------------------
capture program drop income_by_race
program define income_by_race
    syntax varname, year(integer) inc(varname) frame(name)
    local maxcode = cond("`inc'" == "hhincomerel", 4, 5)             // valid income codes
    tempfile allrow
    race_rates `varlist' if hryear4 == `year', by(praceeth3) frame(`frame')     // "All" row
    frame `frame' {
        generate byte grp = 0
        save `allrow'
    }
    race_rates `varlist' if hryear4 == `year' & inrange(`inc', 1, `maxcode'), ///
        by(`inc' praceeth3) frame(`frame')                           // one row per income group
    frame `frame' {
        rename `inc' grp
        append using `allrow'
        sort grp praceeth3
    }
end

*------------------------------------------------------------------------------
* PROGRAM check_pub: stop unless every published value in frame pub() equals
* the computed pct in frame res(), matching on keys().
*------------------------------------------------------------------------------
capture program drop check_pub
program define check_pub
    syntax , res(name) pub(name) keys(string) what(string)
    tempfile p
    frame `pub': save `p'
    frame `res' {
        preserve
        merge 1:1 `keys' using `p', keep(using match)                // line up the published cells
        quietly count if _merge == 2 | abs(pct - pub) > 0.001        // missing or different
        if r(N) > 0 {
            list `keys' pct pub if _merge == 2 | abs(pct - pub) > 0.001
            display as error "2023 check failed: `what'"
            exit 9
        }
        quietly count
        display as result "Check passed: `what': " r(N) " published 2023 values reproduced."
        restore
    }
end

*------------------------------------------------------------------------------
* PROGRAM change_test: change in y between two survey years for each race
* group, with its 90% CI and a star when significant at the 10% level,
* written to frame(). Uses frame repf (households in the test years, with
* FDIC's single-year replicate weights, svyset). Missing when either year
* has fewer than $MIN_N households in the group. Rows are posted in race
* order 1-7, so row r of the frame is race r.
*------------------------------------------------------------------------------
capture program drop change_test
program define change_test
    syntax , y(name) yprev(integer) ylast(integer) frame(name)
    capture frame drop `frame'
    frame create `frame' byte praceeth3 int(yprev ylast) double(change lo hi) str1 star
    local tc = invttail(159, 0.05)                                   // two-sided 10% critical value
    frame repf {
        capture drop _islast
        generate byte _islast = (hryear4 == `ylast')                 // 1 = later year
        forvalues r = 1/7 {
            quietly count if praceeth3 == `r' & hryear4 == `ylast' & !missing(`y')
            local nl = r(N)
            quietly count if praceeth3 == `r' & hryear4 == `yprev' & !missing(`y')
            local np = r(N)
            if `nl' < $MIN_N | `np' < $MIN_N {                       // too few households
                frame post `frame' (`r') (`yprev') (`ylast') (.) (.) (.) ("")
                continue
            }
            * Regressing y on the later-year dummy among the group's households in
            * the two years gives b = p(later) - p(earlier); svy re-estimates it
            * under the 160 replicate weights for its SE.
            quietly svy, subpop(if inlist(hryear4, `yprev', `ylast') & praceeth3 == `r' & !missing(`y')): ///
                regress `y' _islast
            local d  = 100 * _b[_islast]                             // change, percentage points
            local se = 100 * _se[_islast]                            // replicate SE
            local st = cond(`se' > 0 & abs(`d' / `se') > `tc', "*", "")
            frame post `frame' (`r') (`yprev') (`ylast') (round(`d', 0.1)) ///
                (round(`d' - `tc' * `se', 0.1)) (round(`d' + `tc' * `se', 0.1)) ("`st'")
        }
    }
end

*------------------------------------------------------------------------------
* PROGRAM trend_chart: line chart of one outcome by race over time (Black,
* Hispanic, White, AIAN), from the rates frame and the change-test frame.
*   title() and subtitle() take one or more quoted lines
*   gapnote() is the note on survey years without data (optional)
*------------------------------------------------------------------------------
capture program drop trend_chart
program define trend_chart
    syntax , rates(name) test(name) file(string) title(string asis) subtitle(string asis) [gapnote(string)]
    capture frame drop _ln
    frame copy `rates' _ln
    frame _ln {
        keep if inlist(praceeth3, 1, 2, 6, 4) & !missing(pct)          // the four groups FDIC charted
        summarize hryear4, meanonly
        local first = r(min)                                         // first and last years with data
        local last  = r(max)
        local k = (`last' - `first') / 16                            // x offsets scale with the span

        * y axis: from 0 unless every value is high (then start near the lowest)
        summarize pct, meanonly
        local lo   = cond(r(min) > 30, floor((r(min) - 5) / 10) * 10, 0)
        local hi   = ceil((r(max) + 1) / 5) * 5
        local step = cond(`hi' - `lo' > 40, 10, 5)
        local gap  = 0.064 * (`hi' - `lo')                           // minimum label spacing

        * Direct labels at each end, spread apart so close values do not
        * overlap and kept inside the axis; the label keeps the true value.
        generate byte last  = hryear4 == `last'
        generate byte first = hryear4 == `first'
        foreach e in last first {
            generate double ylab_`e' = pct if `e'
            sort `e' pct                                             // the label rows at the bottom, low to high
            replace ylab_`e' = max(ylab_`e', ylab_`e'[_n-1] + `gap') if `e' & `e'[_n-1]   // push up (uses updated row above)
            summarize ylab_`e' if `e', meanonly
            local top = r(max)
            summarize pct if `e', meanonly
            replace ylab_`e' = ylab_`e' - max(0, (`top' - r(max)) / 2) if `e'          // re-centre a little
            summarize ylab_`e' if `e', meanonly
            replace ylab_`e' = ylab_`e' - max(0, r(max) - `hi') if `e'                 // keep the top label on the chart
        }

        * End label: group name, last value, star if the change is significant
        generate str40 txt_last = ""
        replace txt_last = "Black"    if praceeth3 == 1
        replace txt_last = "Hispanic" if praceeth3 == 2
        replace txt_last = "White"    if praceeth3 == 6
        replace txt_last = "AIAN"     if praceeth3 == 4              // short form; the legend spells it out
        foreach r in 1 2 6 4 {
            local star = _frval(`test', star, `r')                   // row r of the test frame is race r
            replace txt_last = txt_last + "  " + string(pct, "%4.1f") + "`star'" if last & praceeth3 == `r'
        }
        replace txt_last = "" if !last
        generate str8 txt_first = string(pct, "%4.1f") if first
        generate double x0 = hryear4 + 0.25 * `k' if last            // leader line from the point ...
        generate double x1 = hryear4 + 0.75 * `k' if last            // ... to the label
        generate double xl = hryear4 + 0.80 * `k' if last            // label x position
        generate double xs = hryear4 - 0.30 * `k' if first           // first-year value label x position
        sort praceeth3 hryear4

        * Notes: missing years, the star, the AIAN caution, the source
        local yprev = _frval(`test', yprev, 1)
        local nt `""* The change from `yprev' to `last' is statistically significant at the 10 percent level.""'
        if `"`gapnote'"' != "" local nt `""Note: `gapnote'" `nt'"'

        twoway ///
            (connected pct hryear4 if praceeth3 == 1, lcolor("${C_BLACK}") lwidth(medthick) ///
                msymbol(O) msize(medsmall) mfcolor(white) mlcolor("${C_BLACK}") mlwidth(medthick)) ///
            (connected pct hryear4 if praceeth3 == 2, lcolor("${C_HISP}") lwidth(medthick) ///
                msymbol(O) msize(medsmall) mfcolor(white) mlcolor("${C_HISP}") mlwidth(medthick)) ///
            (connected pct hryear4 if praceeth3 == 6, lcolor("${C_WHITE}") lwidth(medthick) ///
                msymbol(O) msize(medsmall) mfcolor(white) mlcolor("${C_WHITE}") mlwidth(medthick)) ///
            (connected pct hryear4 if praceeth3 == 4, lcolor("${C_AIAN}") lwidth(medthick) ///
                msymbol(O) msize(medsmall) mfcolor(white) mlcolor("${C_AIAN}") mlwidth(medthick)) ///
            (pcspike pct x0 ylab_last x1 if last, lcolor("${INK2}") lwidth(vthin)) ///
            (scatter ylab_last xl if last, msymbol(none) mlabel(txt_last) mlabposition(3) ///
                mlabgap(0.5) mlabcolor("${INK}") mlabsize(small)) ///
            (scatter ylab_first xs if first, msymbol(none) mlabel(txt_first) mlabposition(9) ///
                mlabgap(0) mlabcolor("${INK2}") mlabsize(vsmall)), ///
            legend(order(1 "Black" 2 "Hispanic" 3 "White" 4 "American Indian or Alaska Native (AIAN)") ///
                rows(1) position(12) ring(1) size(small) region(lcolor(white))) ///
            xlabel(`first'(2)`last', noticks labcolor("${INK2}")) xtitle("") ///
            xscale(range(`=`first' - 1.2 * `k'' `=`last' + 4.9 * `k'') noline) ///
            ylabel(`lo'(`step')`hi', angle(0) noticks labcolor("${INK2}") grid glcolor("${GRID}") glwidth(vthin)) ///
            yscale(range(`lo' `hi') noline) ytitle("") ///
            title(`title', span position(11) size(medium) color("${INK}")) ///
            subtitle(`subtitle', span position(11) size(small) color("${INK2}")) ///
            note(`nt' ///
                 "The sample of American Indian or Alaska Native households in each year (about 260 to 390 households) is much smaller" ///
                 "than the samples of Black, Hispanic and White households, so its estimates vary more from year to year." ${SRC}, ///
                span size(vsmall) color("${INK2}")) ///
            graphregion(color(white)) plotregion(color(white)) xsize(8.5) ysize(5.6)
        graph export "${figdir}/`file'", width(1870) replace
    }
    frame drop _ln
end

*------------------------------------------------------------------------------
* PROGRAM trend_excel: one sheet per trend: race, a column per year, the
* change test, then sample sizes per year. All seven race groups.
*------------------------------------------------------------------------------
capture program drop trend_excel
program define trend_excel
    syntax , rates(name) test(name) sheet(string) title(string)
    tempfile te
    capture frame drop _te
    frame copy `test' _te
    frame _te {
        local yprev = yprev[1]
        local ylast = ylast[1]
        generate str12 chg = cond(missing(change), "", string(change, "%4.1f") + star)   // e.g. "6.3*"
        generate str16 ci  = cond(missing(change), "", "(" + string(lo, "%4.1f") + ", " + string(hi, "%4.1f") + ")")
        keep praceeth3 chg ci
        save `te'
    }
    frame drop _te
    capture frame drop _xl
    frame copy `rates' _xl
    frame _xl {
        quietly levelsof hryear4, local(yrs)                         // survey years with data
        reshape wide pct n, i(praceeth3) j(hryear4)
        merge 1:1 praceeth3 using `te', nogenerate                   // add the change test
        generate str45 race = ""
        forvalues r = 1/7 {
            replace race = "${RACE`r'}" if praceeth3 == `r'          // race name
        }
        sort praceeth3
        drop praceeth3
        order race pct* chg ci n*
        label variable race "Race/ethnicity"
        foreach y of local yrs {
            label variable pct`y' "`y'"
            label variable n`y'   "n `y'"
        }
        label variable chg "Change `yprev'-`ylast'"
        label variable ci  "90% CI of change"
        export excel using "${XLFIG}", sheet("`sheet'", replace) firstrow(varlabels) cell(A4)
    }
    frame drop _xl
    putexcel set "${XLFIG}", sheet("`sheet'") modify
    putexcel A1 = "`title'"
    putexcel A2 = "${XLNOTE}"
end

*------------------------------------------------------------------------------
* PROGRAM do_trend: rates by race and year from year from(), the test of the
* change between the last two survey years, the chart and the Excel sheet.
*------------------------------------------------------------------------------
capture program drop do_trend
program define do_trend
    syntax , y(name) from(integer) file(string) sheet(string) xltitle(string) ///
        title(string asis) subtitle(string asis) [gapnote(string)]
    race_rates `y' if hryear4 >= `from', by(praceeth3 hryear4) frame(tr_`y')   // every race group and year
    frame tr_`y': quietly levelsof hryear4, local(yrs)               // years the question was asked
    local ny : word count `yrs'
    local ylast : word `ny' of `yrs'
    local yprev : word `=`ny' - 1' of `yrs'
    change_test, y(`y') yprev(`yprev') ylast(`ylast') frame(te_`y')
    trend_chart, rates(tr_`y') test(te_`y') file(`file') title(`title') subtitle(`subtitle') gapnote(`gapnote')
    trend_excel, rates(tr_`y') test(te_`y') sheet(`sheet') title(`xltitle')
end

*==============================================================================
* 1. DATA: 2009-2023 from FDIC's multi-year file, 2025 from the race build
*==============================================================================
local keep hryear4 qstnum hhsupwgt hunbnk hhincome hhincomerel hcred12none praceeth3 ///
    hsmphonev2 huse12mo huse12cc hbilldq hbnkbrgo
import delimited using "${fdicraw}/hh_multiyear_analys.csv", varnames(1) case(lower) clear
keep if hsupresp == 1 & hryear4 <= 2023                          // Supplement respondents; 2025 race is blank here
keep `keep'
tempfile multi
save `multi'
use `keep' using "${work}/hh2025_race.dta", clear                // 2025 with rebuilt race
append using `multi'                                             // one file, 2009-2025

* 0/1 outcomes (FDIC codes yes = 1, no = 2; anything else = not asked)
generate byte unbanked = cond(inlist(hunbnk, 1, 2), hunbnk == 1, .)
generate byte nocredit = cond(inlist(hcred12none, 1, 2), hcred12none == 1, .)
generate byte smartphone = cond(inlist(hsmphonev2, 1, 2), hsmphonev2 == 1, .)
generate byte bills      = cond(inlist(hbilldq, 1, 2), hbilldq == 1, .)
generate byte branch     = cond(inlist(hbnkbrgo, 1, 2), hbnkbrgo == 1, .)
generate byte afs        = cond(inlist(huse12mo, 1, 2) & inlist(huse12cc, 1, 2), ///
                                huse12mo == 1 | huse12cc == 1, .)   // 1 = used a money order or check cashing
fdic_fig_labels
label values praceeth3 race_lbl

* Single-year replicate weights for the change tests, merged by year and
* qstnum onto the households in the test years only (frame repf)
tempfile repwts
capture frame drop repw
frame create repw
frame repw {
    import delimited using "${fdicraw}/single_yr_rep.csv", varnames(1) case(lower) clear
    keep if inlist(hryear4, ${TESTYEARS})
    keep hryear4 qstnum repwgt*
    isid hryear4 qstnum                                              // one row per household-year
    save `repwts'
}
frame drop repw
capture frame drop repf
frame copy default repf
frame repf {
    keep if inlist(hryear4, ${TESTYEARS})
    merge 1:1 hryear4 qstnum using `repwts', keep(master match)
    assert _merge == 3                                               // every household has weights
    drop _merge
    svyset [iw=repwgt0], sdrweight(repwgt1-repwgt160) vce(sdr) dof(159)   // no mse: matches FDIC's published CIs
}

*==============================================================================
* 2. CHECK: the same code must reproduce the 2023 report's printed numbers
*==============================================================================
* Figure 1.4 (and ES.2): unbanked rate by race, 2009-2023
race_rates unbanked, by(praceeth3 hryear4) frame(trend)
capture frame drop pub
frame create pub
frame change pub
input byte praceeth3 double(pub2009 pub2011 pub2013 pub2015 pub2017 pub2019 pub2021 pub2023)
1 21.4 21.3 20.5 18.5 16.8 13.8 11.3 10.6
2 19.6 20.4 18.2 16.3 14.4 12.2  9.3  9.5
6  3.3  4.0  3.6  3.1  3.0  2.5  2.1  1.9
4 23.0 22.7 23.7 15.3 18.0 16.3  6.9 12.2
end
reshape long pub, i(praceeth3) j(hryear4)
frame change default
check_pub, res(trend) pub(pub) keys(praceeth3 hryear4) what(Figure 1.4 (unbanked by race, 2009-2023))

* Figure 1.2 (unbanked) and 5.2 (no mainstream credit), 2023:
* rows All (0) and the five income levels; columns Black (1), Hispanic (2), White (6)
frame drop pub
frame create pub
frame change pub
input byte grp double(pub1 pub2 pub6)
0 10.6  9.5  1.9
1 35.1 28.2 13.2
2 17.4 17.4  4.2
3  6.4 11.1  1.9
4  3.5  4.5  0.8
5  1.6  2.6  0.3
end
reshape long pub, i(grp) j(praceeth3)
frame change default
income_by_race unbanked, year(2023) inc(hhincome) frame(chk)
check_pub, res(chk) pub(pub) keys(grp praceeth3) what(Figure 1.2 (unbanked by income and race))

frame drop pub
frame create pub
frame change pub
input byte grp double(pub1 pub2 pub6)
0 28.6 25.5 11.2
1 64.8 60.6 45.9
2 48.1 42.6 26.9
3 24.5 32.8 15.4
4 17.7 15.7  8.3
5  9.3  9.1  3.4
end
reshape long pub, i(grp) j(praceeth3)
frame change default
income_by_race nocredit, year(2023) inc(hhincome) frame(chk)
check_pub, res(chk) pub(pub) keys(grp praceeth3) what(Figure 5.2 (no credit by income and race))
frame drop pub
frame drop chk

*==============================================================================
* 3. INCOME x RACE NUMBERS FOR 2025
*==============================================================================
income_by_race unbanked, year(2025) inc(hhincome)    frame(unb_inc)
income_by_race nocredit, year(2025) inc(hhincome)    frame(cr_inc)
income_by_race unbanked, year(2025) inc(hhincomerel) frame(unb_rel)
income_by_race nocredit, year(2025) inc(hhincomerel) frame(cr_rel)

*==============================================================================
* 4. TREND CHARTS BY RACE (and their Excel sheets)
*==============================================================================
capture erase "${XLFIG}"                                             // start a fresh workbook

do_trend, y(unbanked) from(2009) file(fig_unbanked_by_race_2009_2025.png) ///
    sheet(Unbanked by race 2009-2025) xltitle(Unbanked Rates by Race and Ethnicity, 2009-2025) ///
    title("Unbanked Rates by Race and Ethnicity, 2009–2025 (Percent)") ///
    subtitle("Share of households with no checking or savings account")
do_trend, y(smartphone) from(2013) file(fig_trend_smartphone_by_race.png) ///
    sheet(Smartphone by race 2013-2025) xltitle(Smartphone Access by Race and Ethnicity, 2013-2025) ///
    title("Smartphone Access by Race and Ethnicity, 2013–2025 (Percent)") ///
    subtitle("Share of households with a smartphone") ///
    gapnote(Estimates are not available for 2021.)
do_trend, y(afs) from(2011) file(fig_trend_moneyorder_checkcash_by_race.png) ///
    sheet(Money order-check cash by race) ///
    xltitle(Use of Nonbank Money Orders or Check Cashing by Race and Ethnicity, 2011-2025) ///
    title("Use of Nonbank Money Orders or Check Cashing by Race and Ethnicity," "2011–2025 (Percent)") ///
    subtitle("Share of households that used a nonbank money order or nonbank check cashing in the past 12 months") ///
    gapnote(FDIC Figure 3.10 shows the two services separately; here a household counts if it used either.)
do_trend, y(bills) from(2015) file(fig_trend_behind_on_bills_by_race.png) ///
    sheet(Behind on bills by race) xltitle(Falling Behind on Bills by Race and Ethnicity, 2015-2025) ///
    title("Falling Behind on Bills by Race and Ethnicity, 2015–2025 (Percent)") ///
    subtitle("Share of households that fell behind on bill payments in the past 12 months") ///
    gapnote(Estimates are not available for 2019 and 2021.)
do_trend, y(nocredit) from(2017) file(fig_trend_no_traditional_credit_by_race.png) ///
    sheet(No trad credit by race) xltitle(No Traditional Credit by Race and Ethnicity, 2017-2025) ///
    title("No Traditional Credit by Race and Ethnicity, 2017–2025 (Percent)") ///
    subtitle("Share of households that did not use traditional credit (such as a credit card, mortgage, auto loan" ///
             "or student loan) in the past 12 months") ///
    gapnote(Estimates are not available for 2019 and 2021.)
do_trend, y(branch) from(2017) file(fig_trend_branch_visits_by_race.png) ///
    sheet(Branch visits by race) xltitle(Bank Branch Visits by Race and Ethnicity, 2017-2025) ///
    title("Bank Branch Visits by Race and Ethnicity, 2017–2025 (Percent)") ///
    subtitle("Share of households that visited a bank branch in the past 12 months") ///
    gapnote(Estimates are not available for 2021 and 2023.)

*==============================================================================
* 5. INCOME x RACE BAR CHARTS (2025)
*==============================================================================
* title() and subtitle() take one or more quoted lines, e.g. title("Line 1" "Line 2")
capture program drop bar_chart
program define bar_chart
    syntax , frame(name) file(string) grplabel(name) title(string asis) subtitle(string asis)
    capture frame drop _bar
    frame copy `frame' _bar
    frame _bar {
        fdic_fig_labels                                              // labels live in each frame
        keep if inlist(praceeth3, 1, 2, 6)                           // FDIC: these three only
        label values grp `grplabel'
        label values praceeth3 race_lbl
        graph hbar (asis) pct, over(praceeth3) over(grp, label(labsize(small) labcolor("${INK}"))) ///
            asyvars bargap(12) outergap(35) ///
            bar(1, color("${C_BLACK}") lwidth(none)) bar(2, color("${C_HISP}") lwidth(none)) ///
            bar(3, color("${C_WHITE}") lwidth(none)) ///
            blabel(bar, format(%4.1f) size(vsmall) color("${INK}") position(outside)) ///
            ylabel(, angle(0) noticks labcolor("${INK2}") grid glcolor("${GRID}") glwidth(vthin)) ///
            yscale(noline) ytitle("") ///
            legend(order(1 "Black" 2 "Hispanic" 3 "White") rows(1) position(12) ring(1) ///
                size(small) region(lcolor(white))) ///
            title(`title', span position(11) size(medium) color("${INK}")) ///
            subtitle(`subtitle', span position(11) size(small) color("${INK2}")) ///
            note("Note: American Indian or Alaska Native households are not shown because the sample is too small to split by" ///
                 "income (as in the 2023 report); all groups are in the Excel data file." ${SRC}, ///
                span size(vsmall) color("${INK2}")) ///
            graphregion(color(white)) plotregion(color(white)) xsize(7.5) ysize(6.2)
        graph export "${figdir}/`file'", width(1650) replace
    }
    frame drop _bar
end

bar_chart, frame(unb_inc) grplabel(inc_lbl) file(fig_unbanked_by_income_race_2025.png) ///
    title("Unbanked Rates by Income Level and Race and Ethnicity, 2025 (Percent)") ///
    subtitle("Share of households with no checking or savings account")
bar_chart, frame(cr_inc) grplabel(inc_lbl) file(fig_nocredit_by_income_race_2025.png) ///
    title("No Traditional Credit by Income Level and Race and Ethnicity," "2025 (Percent)") ///
    subtitle("Share of households that did not use traditional credit (such as a credit card, mortgage," ///
             "auto loan or student loan) in the past 12 months")
bar_chart, frame(unb_rel) grplabel(rel_lbl) file(fig_unbanked_by_income_race_2025_relinc.png) ///
    title("Unbanked Rates by Relative Family Income and Race and Ethnicity," "2025 (Percent)") ///
    subtitle("Share of households with no checking or savings account" ///
             "Income relative to other households in the same state")
bar_chart, frame(cr_rel) grplabel(rel_lbl) file(fig_nocredit_by_income_race_2025_relinc.png) ///
    title("No Traditional Credit by Relative Family Income and Race and" "Ethnicity, 2025 (Percent)") ///
    subtitle("Share of households that did not use traditional credit (such as a credit card, mortgage," ///
             "auto loan or student loan) in the past 12 months" ///
             "Income relative to other households in the same state")

*==============================================================================
* 6. EXCEL SHEETS FOR THE BAR CHARTS (trend sheets were written in section 4)
*==============================================================================
*--- Income x race: races across ------------------------------------------------
capture program drop bar_excel
program define bar_excel
    syntax , frame(name) sheet(string) grplabel(name) title(string)
    capture frame drop _xl
    frame copy `frame' _xl
    frame _xl {
        fdic_fig_labels
        reshape wide pct n, i(grp) j(praceeth3)
        label values grp `grplabel'
        decode grp, generate(income)                                 // "All", "Less Than $15,000", ...
        drop grp
        order income pct* n*
        label variable income "Income"
        forvalues r = 1/7 {
            capture confirm variable pct`r'                          // a race with no cells has no column
            if !_rc {
                label variable pct`r' "${RACE`r'}"
                label variable n`r'   "n: ${RACE`r'}"
            }
        }
        export excel using "${XLFIG}", sheet("`sheet'", replace) firstrow(varlabels) cell(A4)
    }
    frame drop _xl
    putexcel set "${XLFIG}", sheet("`sheet'") modify
    putexcel A1 = "`title'"
    putexcel A2 = "${XLNOTE}"
end

bar_excel, frame(unb_inc) grplabel(inc_lbl) sheet(unbanked by income race) ///
    title(Unbanked Rates by Income Level and Race and Ethnicity, 2025)
bar_excel, frame(cr_inc)  grplabel(inc_lbl) sheet(nocredit by income race) ///
    title(No Traditional Credit by Income Level and Race and Ethnicity, 2025)
bar_excel, frame(unb_rel) grplabel(rel_lbl) sheet(unbanked by income race relinc) ///
    title(Unbanked Rates by Relative Family Income and Race and Ethnicity, 2025)
bar_excel, frame(cr_rel)  grplabel(rel_lbl) sheet(nocredit by income race relinc) ///
    title(No Traditional Credit by Relative Family Income and Race and Ethnicity, 2025)

display as result _n "Done. Charts in ${figdir} and numbers in ${XLFIG}"
