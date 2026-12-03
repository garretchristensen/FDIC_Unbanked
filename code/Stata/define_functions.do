/********************************************************************
DEFINE ALL THE FUNCTIONS NECESSARY FOR THE BULK OF THE FDIC UNBANKED REPORT
*In order:
1)means by characteristics "varsbychars", like 2023 Table 5.1
2)variables over time "Xtime", like 2023 Fig 1.1
3)by year with diff "yeardiff", like 2023 Table 1.1 and 2.2
4)make one excel file "oneframe" to combine a section for layout

helper programs (called internally, not directly by user): write_title, write_labels

All Excel outputs use a consistent layout: row 1 = title, row 2 = variable labels, row 3+ = data.

Make sure you have an ./output/ directory wherever you are working.
Garret Christensen, April 2026
**********************************************************************/
cap gen all=1   // all=1 serves as a universe dummy so chars like "all" work the same as subgroup dummies

*------------------------------------------------------------------------------
* HELPER: write_title
* Writes the frame-specific title scalar to cell A1 of the named Excel sheet.
* The title scalar is named title_<framename> and is set by the main functions.
* Silent no-op if that scalar was never set, so safe to call unconditionally.
*------------------------------------------------------------------------------
cap program drop write_title
program define write_title
	syntax anything(name=framename), filename(string) [sheet(string)]
	if "`sheet'" == "" local sheet "Sheet1"   // default sheet name used by the main functions
	* Check whether a title scalar was stored for this frame; exit quietly if not
	* (scalars are global in Stata, named title_<framename> to avoid collisions across calls)
	cap confirm scalar title_`framename'
	if _rc != 0 exit   // scalar was never defined, nothing to write
	local t = scalar(title_`framename')
	if `"`t'"' == "" exit   // scalar exists but is empty
	* Write via a one-row temp frame -- export excel is simpler here than putexcel set/save
	cap frame drop _tmp_title   // clear any leftover from a prior failed call
	frame create _tmp_title
	frame _tmp_title: set obs 1
	frame _tmp_title: gen A = `"`t'"'   // single string column; exports to cell A1
	frame _tmp_title: export excel using "`filename'", sheet("`sheet'", modify) cell(A1)
	cap frame drop _tmp_title   // clean up temp frame
end

*------------------------------------------------------------------------------
* HELPER: write_labels
* Reads variable labels from the default (original data) frame for each var in
* vars() and writes them to row 2 starting at column B.
* Column A is always the row-identifier (name or Year) so labels start at B.
* For generated column names that don't exist in the default frame (e.g. tellerYear2021),
* cap catches the "variable not found" error and the column name is used as the label.
* Called by the main functions and by oneframe.
*------------------------------------------------------------------------------
cap program drop write_labels
program define write_labels
	syntax , filename(string) vars(namelist) [sheet(string)]
	if "`sheet'" == "" local sheet "Sheet1"
	cap frame drop _tmp_labels   // clear any leftover from a prior failed call
	frame create _tmp_labels
	frame _tmp_labels: set obs 1   // one row, one column per variable label
	* Loop over every variable that needs a label in row 2
	foreach v in `vars' {
		* Read from the default (original data) frame where real variable labels live
		* cap handles generated names like tellerYear2021 that don't exist there
		cap local lbl : variable label `v'
		if _rc != 0 | "`lbl'" == "" local lbl "`v'"   // fall back to variable name if unlabelled or not found
		frame _tmp_labels: gen `v' = "`lbl'"   // one string column per variable
	}
	* cell(B2) leaves column A free for the name/Year identifier column
	frame _tmp_labels: export excel using "`filename'", sheet("`sheet'", modify) cell(B2)
	cap frame drop _tmp_labels   // clean up temp frame
end


*MEANS BY CHARACTERISTICS: variables across the top, characteristics listed on the left, like 2023 Table 5.1
*EXAMPLE CALL: varsbychars cc sc al sl hmln bpl nbpl, frame(mainstream)
*EXAMPLE CALL: varsbychars cc sc al sl hmln bpl nbpl, frame(mainstream) chars(hhincomerel_less10th hhincomerel_10th25th hhincomerel_25th50th hhincomerel_50thplus) year(2024) graph(hbar)

cap program drop varsbychars
program define varsbychars
*arguments: varlist = outcome variables; frame = output frame/file name
*options: chars() = demographic characteristics (default: full set); year() = survey year (default 2025)
*         graph() = bar or hbar; transpose = swap var/char axes in chart; stack; title(); labels
syntax varlist(numeric min=1), frame(name) [chars(namelist)] [graph(string)] [transpose] [stack] [year(integer 2025)] [title(string)] [labels]
	*if no characteristics specified, use the full default set of demographic controls
	*if you want a bar chart, add graph(bar) or graph(hbar), and stack if you want stacked bars
	*if you want a year other than 2025, tell it year(2024) or whatever; it defaults to 2025
	*sometimes graphs work better transposed -- flip the bar arrangement with the 'transpose' option
	if "`chars'" == "" {
		local characteristics all $controls2 $controls3 $controls4 pdisabl_age25to64_disabled pdisabl_age25to64_notdisabled
	}
	else local characteristics `chars'   // use caller-supplied characteristics instead

	*create a fresh output frame, dropping any existing one with the same name
	cap frame drop `frame'
	frame create `frame'
	*store title as a scalar named for this frame so write_title and oneframe can find it later
	if "`title'" != "" scalar title_`frame' = "`title'"
	*count rows needed: one per demographic characteristic
	local k: word count `characteristics'
	frame `frame': set obs `k'
	*name column holds the characteristic label string for each row (e.g. "black", "age25to34")
	frame `frame': qui gen name=""

	*outer loop: one column per outcome variable
	foreach j in `varlist' {
		frame `frame': qui gen `j'=.   // create the column for this outcome variable
		local row=0   // reset row counter for each new variable column
		*inner loop: one row per demographic characteristic
		foreach var in `characteristics' {   // the list of controls along the left column was set above
			*[aw=hsupwgtk] applies the household survey weight; meanonly skips variance for speed
			summ `j' [aw=hsupwgtk] if year`year' & `var', meanonly
			local ++row
			frame `frame': qui replace name="`var'" in `row'   // fill row label (duplicative after first variable but harmless)
			frame `frame': qui replace `j'=100*round(r(mean), .001) in `row'   // store as percentage, rounded to 0.1pp
		}
	}

	*build the output filename once so export and both helpers point to the same file
	local outfile "$output/`frame'varsbychars.xlsx"
	*data starts at row 3: row 1 reserved for title, row 2 for labels
	frame `frame': export excel using "`outfile'", sheet("Sheet1", replace) cell(A3) firstrow(variables)
	*write variable labels to row 2 if the labels option was given
	if "`labels'" != "" write_labels, filename("`outfile'") vars(`varlist')
	*write title to row 1; silent no-op if no title was provided
	write_title `frame', filename("`outfile'")

	*optionally produce a bar/hbar chart
	if "`graph'" != "" {
		*transpose swaps orientation: vars become rows, characteristics become bar series
		*useful when there are many characteristics and few variables
		if "`transpose'" == "transpose" {
			cap frame drop `frame'S   // S for "swapped" -- transposed version of the frame
			frame create `frame'S
			local k: word count `varlist'   // now rows = number of variables (not characteristics)
			frame `frame'S: set obs `k'
			frame `frame'S: qui gen name=""   // row label will be the variable name
			*one column per characteristic (the bar series in the transposed chart)
			foreach c in `characteristics' {
				frame `frame'S: gen `c'=.
			}
			local r=0   // row counter
			*fill the transposed frame: each row is a variable, each column is a characteristic
			foreach v in `varlist' {
				local ++r
				frame `frame'S: replace name="`v'" in `r'   // label this row with the variable name
				foreach c in `characteristics' {
					quietly summarize `v' [aw=hsupwgtk] if year`year' & `c', meanonly
					frame `frame'S: replace `c'=100*round(r(mean), .001) in `r'
				}
			}
			frame `frame'S: graph `graph' `characteristics', over(name) `stack' blabel(bar) title("`title'")
		}
		*default orientation: characteristics as groups on x-axis, variables as bar series
		else {
			frame `frame': graph `graph' `varlist', over(name) `stack' blabel(bar) title("`title'")
		}
		graph export "$output/`frame'`graph'.png", replace
	}
	disp "Frame `frame' generated and `frame'varsbychars.xlsx saved."
end




***********************************************************************************
*MULTIPLE VARIABLES OVER TIME*
*variable across the top, years as the rows
*formatted for easy plotting with Stata 'twoway connected' or Excel
*EXAMPLE CALL: Xtime mainstream nomainstream, years(2017 2023 2025) frame(credit)

cap program drop Xtime
program define Xtime
*arguments: varlist = outcome variables; years = survey years; frame = output frame/file name
*options: by() = subgroup variable(s) to cross each var with; title(); labels
syntax varlist(numeric min=1), years(numlist min=1) frame(name) [by(namelist)] [title(string)] [labels]
	*makes a new frame with the mean for each var in each year
	*without by(): years as rows, vars as columns -- one series per variable
	*with by(): years as rows, var x subgroup combinations as columns -- one series per crossing
	cap frame drop `frame'
	frame create `frame'
	*numlist expands ranges like "2019/2023" to individual years; count them to size the frame
	numlist "`years'"
	local expanded `r(numlist)'
	local yearcount: word count `expanded'
	frame `frame': set obs `yearcount'   // one row per year
	frame `frame': qui gen Year=.   // Year column is the x-axis in the time series chart
	*store title scalar so write_title and oneframe can find it later
	if "`title'" != "" scalar title_`frame' = "`title'"
	*build the output filename once so export and helpers point to the same file
	local outfile "$output/`frame'Xtime.xlsx"

	if "`by'" == "" {   // without 'by': one column per variable, one row per year
		*outer loop: one column per outcome variable
		foreach var in `varlist' {
			local row=1   // row counter resets for each variable (years are the same for all)
			frame `frame': qui gen `var'=.   // create the column for this variable
			*inner loop: fill one row per survey year
			foreach YYYY in `years' {
				summ `var' [aw=hsupwgtk] if year`YYYY', meanonly   // weighted mean for this year
				frame `frame': qui replace Year=`YYYY' in `row'   // fill year label (duplicative after first var but harmless)
				frame `frame': qui replace `var'=100*round(r(mean), .001) in `row'   // store as percentage
				local ++row
			}
		}
		*data at row 3 for consistent layout (title row 1, labels row 2)
		frame `frame': export excel using "`outfile'", sheet("Sheet1", replace) cell(A3) firstrow(variables)
		if "`labels'" != "" write_labels, filename("`outfile'") vars(`varlist')
		write_title `frame', filename("`outfile'")
		*twoway connected draws a line with points; mlabel puts the value next to each point
		frame `frame': twoway connected `varlist' Year, mlabel(`varlist') title("`title'")
		graph export "$output/`frame'Xtime.png", replace
		disp "Frame `frame' generated with years `years', Excel `frame'Xtime.xlsx and graph `frame'Xtime.png saved."
	}
	else {   // with 'by': cross each variable with each subgroup for separate series
		*outer loops: one column per variable x subgroup combination
		foreach var in `varlist' {
			foreach sub in `by' {
				local row=1
				frame `frame': qui gen `var'by`sub'=.   // crossed column, e.g. unbankedbyblack
				*inner loop: one row per year, restricted to the subgroup
				foreach YYYY in `years' {
					summ `var' [aw=hsupwgtk] if year`YYYY' & `sub', meanonly
					frame `frame': qui replace Year=`YYYY' in `row'   // fill year label (duplicative after first crossing but harmless)
					frame `frame': qui replace `var'by`sub'=100*round(r(mean), .001) in `row'
					local ++row
				}
			}
		}
		frame `frame': export excel using "`outfile'", sheet("Sheet1", replace) cell(A3) firstrow(variables)
		*ds Year, not returns all variables except Year -- these are the crossed series to plot and label
		frame `frame': ds Year, not
		local others `r(varlist)'
		if "`labels'" != "" write_labels, filename("`outfile'") vars(`others')
		write_title `frame', filename("`outfile'")
		frame `frame': twoway connected `others' Year, mlabel(`others') title("`title'")
		graph export "$output/`frame'Xtime_by.png", replace
		disp "Frame `frame' generated with years `years', Excel `frame'Xtime.xlsx and graph `frame'Xtime_by.png saved."
	}
end

**************************************************************************************
*BY YEAR WITH DIFF
*Summarizes variables by demographic characteristics across multiple years, plus a difference column.
*Characteristics as rows, years and the diff as columns. Like 2023 Tables 1.1 and 2.2.
cap program drop yeardiff
program define yeardiff
*EXAMPLE CALL: yeardiff teller mobile, years(2021 2023 2025) diff1(2025) diff2(2023) frame(tellermobilebanking)
*EXAMPLE CALL: yeardiff teller, years(2021 2023 2025) diff1(2025) diff2(2023) frame(tellermobilebanking) chars(banked unbanked)
*You can send it fewer characteristics if you want a smaller table. By default you get the full list.
syntax varlist(numeric min=1), years(numlist min=1) diff1(numlist) diff2(numlist) frame(name) [chars(namelist)] [labels] [title(string)]

	*if no characteristics specified, use the full default set of demographic controls
	if "`chars'" == "" {
		local characteristics all $controls2 $controls3 $controls4 pdisabl_age25to64_disabled pdisabl_age25to64_notdisabled
	}
	else local characteristics `chars'   // use caller-supplied characteristics instead

	*create a fresh output frame, dropping any existing one with the same name
	cap frame drop `frame'
	frame create `frame'
	local k: word count `characteristics'
	frame `frame': set obs `k'   // one row per demographic characteristic
	*name column holds the characteristic label string for each row
	frame `frame': gen name=""

	*create all the columns first, then fill them in below
	*each outcome variable gets: one column per year, one diff column, one significance column
	foreach j in `varlist' {
		foreach YYYY in `years' {
			frame `frame': qui gen `j'Year`YYYY'=.   // e.g. tellerYear2021
		}
		*diff column holds the pp change (coefficient on the year dummy from svy regression)
		frame `frame': qui gen `j'diff`diff1'_`diff2'=.   // e.g. tellerdiff2025_2023
		*p column holds significance stars (* = p<0.1); string so it can hold the asterisk
		frame `frame': qui gen `j'p`diff1'_`diff2'=""   // e.g. tellerp2025_2023
	}

	*--- FILL YEAR COLUMNS ---
	*outer loop: one outcome variable at a time
	foreach j in `varlist' {
		*middle loop: fill one year column at a time
		foreach YYYY in `years' {
			local row=0   // reset row counter for each year column
			*inner loop: one row per demographic characteristic
			foreach var in `characteristics' {
				summ `j' [aw=hsupwgtk] if year`YYYY' & `var', meanonly   // weighted mean, this var/year/char cell
				local ++row
				frame `frame': qui replace name="`var'" in `row'   // fill row label
				frame `frame': qui replace `j'Year`YYYY'=100*round(r(mean), .001) in `row'   // store as percentage
			}
		}

		*--- FILL DIFF COLUMN ---
		*separate loop because we need svy regression rather than just a mean
		local row=0
		foreach var in `characteristics' {
			disp "running `var' regressions, gimme a sec..."
			*regress outcome on a year`diff1' dummy using only the two diff years
			*the coefficient gives the pp change in diff1 relative to diff2 baseline
			cap svy: qui reg `j' year`diff1' if (year`diff1' | year`diff2') & `var'
			local ++row
			*compute t-statistic and two-tailed p-value from the regression results
			local t = _b[year`diff1']/_se[year`diff1']
			local p = 2*ttail(e(df_r), abs(`t'))
			frame `frame': qui replace `j'diff`diff1'_`diff2'=100*round(_b[year`diff1'], .001) in `row'
			*flag p<0.1 with a star; could extend to ** for p<0.05 if needed
			frame `frame': qui replace `j'p`diff1'_`diff2'="*" in `row' if `p'<0.1
		}
	}

	*store title scalar so write_title and oneframe can find it later
	if "`title'" != "" scalar title_`frame' = "`title'"

	*build the output filename once so export and helpers point to the same file
	local outfile "$output/`frame'yeardiff.xlsx"
	*data at row 3 for consistent layout (title row 1, labels row 2)
	frame `frame': export excel using "`outfile'", sheet("Sheet1", replace) cell(A3) firstrow(variables)
	*write variable labels to row 2 if requested (generated col names like tellerYear2021 fall back to col name)
	if "`labels'" != "" write_labels, filename("`outfile'") vars(`varlist')
	*write title to row 1; silent no-op if no title was provided
	write_title `frame', filename("`outfile'")

	disp "Frame `frame' generated, Excel file `frame'yeardiff.xlsx saved."
end

************************************************************************************************
*COMBINE FRAMES INTO ONE EXCEL FILE
*Exports each named frame to its own sheet, applying the same title/labels layout as the
*individual functions: row 1 = title, row 2 = labels, row 3+ = data.
cap program drop oneframe
program define oneframe
	syntax anything(name=frames), filename(string)
	*build the full output path once so all calls below point to the same file
	local outpath "$output/`filename'.xlsx"

	*first frame uses 'replace' to create a fresh workbook; subsequent frames append sheets
	local first : word 1 of `frames'
	frame `first': export excel using "`outpath'", sheet("`first'") replace cell(A3) firstrow(variables)
	write_title `first', filename("`outpath'") sheet("`first'")
	*build labvars: all columns except the row-identifier columns name and Year
	*'ds' returns all variable names in the frame; we filter out the identifiers manually
	*because ds varlist, not errors if the exclusion vars don't exist in that frame
	frame `first': ds
	local allvars `r(varlist)'
	local labvars ""
	foreach v of local allvars {
		if "`v'" != "name" & "`v'" != "Year" local labvars `labvars' `v'
	}
	if "`labvars'" != "" write_labels, filename("`outpath'") vars(`labvars') sheet("`first'")

	*remaining frames: append as new sheets to the same workbook
	foreach f of local frames {
		if "`f'" != "`first'" {   // skip first frame, already handled above
			frame `f': export excel using "`outpath'", sheet("`f'") sheetreplace cell(A3) firstrow(variables)
			sleep 350   // brief pause to avoid write conflicts from rapid consecutive opens of the xlsx
			write_title `f', filename("`outpath'") sheet("`f'")
			*same labvars logic as above: get all columns, strip the row identifiers
			frame `f': ds
			local allvars `r(varlist)'
			local labvars ""
			foreach v of local allvars {
				if "`v'" != "name" & "`v'" != "Year" local labvars `labvars' `v'
			}
			if "`labvars'" != "" write_labels, filename("`outpath'") vars(`labvars') sheet("`f'")
		}
	}
end
