# FDIC Unbanked Analysis — Conversation Log

> Note: This conversation spans two sessions. The first session's content is
> reconstructed from a summary (the full transcript was compacted out of context).
> The second session is verbatim.

---

## Session 1 (reconstructed from summary)

**User:** You are in a new folder: FDIC_Unbanked. You are doing analysis of the public
version of the FDIC National Survey of Unbanked and Underbanked Households. I want Stata
code that will produce Excel output that will closely match the tables used in the report.
Binary variables are coded 1=YES, 2=NO. Write code using the `table`, `dtable`, and Excel
commands. Use `svyset [pw=hhsupwgt]`.

**Assistant:** *(Read the metadata and report PDF; wrote `fdic_unbanked_tables.do` and
`fdic_add_diffs.do`. Key decisions: `fdic_demo_table` program with `replace`/`modify` option
to avoid overwriting workbooks; `postfile` for estimates storage; z-test for year-over-year
significance.)*

---

**User:** Sorry, I only gave you the instrument before. I added the Report, which has the
tables I want to recreate. Also note the `./code` and `./data` folders that I made — put
your work in there.

**Assistant:** *(Re-read the report PDF pages 23–54 to confirm table layouts; updated code
to output to `../data/`; fixed a bug where `putexcel set ... replace` was overwriting the
whole workbook on each call by adding a `[REPLACE]` option.)*

---

**User:** OK, this is good. Save it as version 1. Copy the current files to
`fdic_unbanked_tables_v1.do` and `fdic_add_diffs_v1.do` and keep them as-is. But what I
want is a little simpler. My colleagues don't know how to automate table generation with
Stata, basically at all. So I want *simple* code that can make each of the common types of
tables in the report. You'll notice that Tables 1.1, 2.2, 3.1, and 4.1 all have similar
formats — variables over years, a year difference, by household characteristics — and 3.3
and 5.1 have similar formats — multiple variables by household characteristics — and 1.2
and 3.2 are similar, and 1.4 is a common type as well. So what I really want is dummy code
that could easily generate the rough outline of those tables, so my colleagues could take
your code and use it to make similar tables for 2025. Note that the data for multiple years
is all in one dataset — there are variables called `year2017`, `year2019`, `year2021`, etc.
that indicate which year a given observation is from. Use that to create simple Stata code
for each table format. I'd prefer the code to use `dtable`, rather than individual lines of
`putexcel`. If `dtable` won't work, let me know — maybe `estout`/`esttab` could do it.

**Assistant:** *(Saved v1 copies. Wrote `fdic_table_templates.do` with four templates:)*

- **Type A** — Binary outcome × years as columns × demographics as rows (Tables 1.1, 2.2,
  3.1, 4.1). Uses `svy, subpop(): mean` in nested loops, stores in matrix `M`, exports with
  `putexcel B2 = matrix(M)`.
- **Type B** — Multiple binary outcomes as columns × demographics as rows, one year (Tables
  3.3, 5.1). Same loop structure as A but iterates over outcomes instead of years.
- **Type C** — Categorical distribution, one column of percentages (Tables 1.2, 3.2). Uses
  `svy: proportion` and extracts `e(b)`.
- **Type D** — Rows = survey years, columns = ordered response categories (Tables 1.4, 1.3,
  2.1). Runs `svy: proportion` once per year, stores each result as a row in matrix `MD`.

Re `dtable`: Stata's `dtable` is designed for sample-description tables (means/SDs by
group). It does not support years-as-columns or multiple-outcomes-as-columns layouts, so
these templates use `svy: mean` loops and `putexcel matrix(M)` export instead.

---

## Session 2 (verbatim)

**User:** OK, that's good to know about `dtable`. But what about `table`? That looks
flexible enough — could that be combined with `collect` to make these tables? Don't write
me the code yet, just explain why that may or may not work.

**Assistant:** Good question. Here's the honest assessment for each type:

**Where `table` + `collect` works well:**
- **Type C** (single categorical distribution): `svy: table catvar` is essentially one line
  and `collect export` handles the rest. Clean and simple.
- **Type D** (rows=years, columns=categories): If you first create a single `year` variable
  from the indicator dummies, `svy: table year catvar` maps almost directly to the desired
  layout. Very natural fit.

**Where it gets complicated:**

**Types A and B** both need the full demographic stacking (race + age + income + disability
+ HH type + metro all as rows). `table` handles one row variable at a time. To get the
stacked layout, you'd run `table` 6–7 times (once per demographic), then use `collect
layout` to combine the pieces into one table. `collect layout` is powerful but has a
non-trivial syntax for rearranging dimensions — it's not obviously simpler than an explicit
loop for a beginner.

**The difference column in Type A** is the bigger problem. `table` has no built-in way to
compute "column 3 minus column 2." You'd still need to compute it separately and write it
with `putexcel` or by manipulating the collect namespace — which brings you back to manual
steps regardless.

**The `svy:` compatibility caveat:** `svy: table` works but supports a narrower set of
statistics than `svy: mean`. For proportions of binary outcomes it's fine, but it's worth
testing since some statistics silently fall back to unweighted in older point releases.

**Bottom line:** `table` + `collect` is genuinely better than the current templates for
Types C and D — shorter, more readable, no manual matrix indexing. For Types A and B it
trades one kind of complexity (loops) for another (`collect layout` gymnastics plus a
separate diff-column step), so the net gain for beginners is modest at best. Want me to
rewrite C and D using `table`/`collect` and keep A and B as loops?

---

**User:** Don't rewrite yet — let's discuss more. For the statistical difference columns,
how are each of those entries generated? If it's just a matter of generating a new
variable, that's easy. But maybe every entry is a coefficient from a regression (you'll
notice there are indicators of statistical significance)?

**Assistant:** Each entry in the diff column is just simple arithmetic —
`diff = pct_2023 - pct_2021` — but the significance star requires a proper two-sample
test, so it's not as trivial as generating a new variable in a running dataset.

Here's the issue: the two estimates being differenced (say, unbanked rate for Black
households in 2021 vs. 2023) don't exist as observations in the same row of your data.
They're outputs of separate `svy: mean` calls, each with its own standard error. To test
significance you need:

```
z = (pct_2023 - pct_2021) / sqrt(SE_2023² + SE_2021²)
```

That's a **two-sample z-test treating the survey years as independent cross-sections** —
which is valid because each year is a separate sample. This is what `fdic_add_diffs_v1.do`
implements. It is *not* a regression coefficient.

A regression approach is possible though. You could run `svy: reg outcome i.year` within
each subgroup, and the coefficient on `year2023` *is* the difference, with a t-statistic
already computed. That would collapse the "estimate two cells, compute diff, compute SE of
diff" into one command per subgroup. The point estimates would be identical; the SEs would
be very slightly different because regression pools residual variance across years while the
z-test uses each year's own SE.

So the practical question for template design is: do you want to store estimates from each
year separately and compute diffs afterward (what v1 does), or run a small regression per
subgroup and extract the coefficient directly? The regression approach fits naturally with
`collect` — `svy: reg outcome i.year` repeated across subgroups, then `collect layout` to
assemble the table. But you'd still need a post-processing step to convert t-statistics to
your `*`/`**` significance markers, since `collect` doesn't do that automatically.

---

**User:** Output the text of our conversation to `./conversation.md`.

**Assistant:** *(This file.)*

---

**User:** Give me one quick example of how table+collect would look for table styles A and B.

**Assistant:** **Type A** — one demographic at a time is clean; stacking them is where it gets verbose:

```stata
gen year = 2019*year2019 + 2021*year2021 + 2023*year2023

* One demographic — very clean:
collect clear
svy: table praceeth year, statistic(mean unbanked) nformat(%6.1f)
collect layout (praceeth) (year)
collect export "../data/table_A.xlsx", replace

* All demographics stacked — requires tagging each table call:
collect clear
foreach dv in praceeth pagegrp peducgrp hhincome2 hhtypev2 gtmetsta {
    collect, tag(demo[`dv']): svy: table `dv' year, statistic(mean unbanked)
}
collect layout (demo[praceeth]#praceeth  demo[pagegrp]#pagegrp  ///
                demo[peducgrp]#peducgrp  demo[hhincome2]#hhincome2 ///
                demo[hhtypev2]#hhtypev2  demo[gtmetsta]#gtmetsta) (year)
collect export "../data/table_A.xlsx", replace
* Diff column: not produced by table — still needs manual z-test step
```

**Type B** — actually quite natural, multiple statistics become columns automatically:

```stata
collect clear
svy, subpop(if year2023==1): table praceeth, ///
    statistic(mean huse12mo_b) ///
    statistic(mean huse12cc_b) ///
    statistic(mean huse12mt_b)
collect layout (praceeth) (result)
collect export "../data/table_B.xlsx", replace
```

The takeaway: Type B with `table`+`collect` is genuinely cleaner than the loop-and-matrix approach. Type A is a wash — you escape the year loop but pay for it in that `collect layout` line, which needs every demographic variable named explicitly and in the right dimension syntax. And the diff column is still a manual step either way.

---

**User:** OK, it seems like 3 of 4 types are simpler with table+collect? Save a new version, v2 that uses table and collect. Also, I notice that both templates A and B have the list of household characteristic locals being made. Isn't that duplicative? We call these globals like $Controls1 - $Controls13. Couldn't which controls/characteristics you want just be listed, or sent to a function once or something?

**Assistant:** *(Wrote `fdic_table_templates_v2.do`. Key changes:)*

- **Types B, C, D** rewritten with `table`+`collect`. Type A keeps the loop+matrix approach since the diff column needs z-test computation that collect doesn't support.
- **`$Controls1`–`$Controls7`** and `$nControls` defined once in SETUP; all collect templates loop over them with `forvalues i = 1/$nControls`.
- **`build_demo_rows` program** uses `c_local` (Stata's mechanism for returning locals to the calling environment) to set the parallel label/variable/value lists for Template A — defined in one place, called with one line.
- **`all_hh`** constant variable added for national-total rows in collect templates.
- Template B builds a `stat_string` programmatically and uses `collect label` to rename result columns from `mean(huse12mo_b)` to "Money order" etc.

---

**User:** Ok, 3 out of 4. Save a new version, v3 that uses the regression method you mentioned above. That's the way we've been doing it.

**Assistant:** *(Wrote `fdic_table_templates_v3.do`. Only Template A changes; B/C/D identical to v2.)*

Template A now runs one `svy: reg outcome ib`diff_from'.year` per demographic subgroup instead of looping over years with `svy: mean`. Everything comes from that single regression:

- `_b[_cons]` → base year (diff_from) estimate
- `_b[yr.year]` + `_b[_cons]` → other year estimates
- `_b[diff_to.year]` → the diff directly (no subtraction needed)
- `_b[diff_to.year] / _se[diff_to.year]` → t-stat (no manual SE combining)

Uses `colnumb(BETA, "yr.year")` to safely check whether a year's coefficient exists before storing it, so subgroups with missing years go to `.` rather than erroring.

---

**User:** 2

**Assistant:** Not sure what you meant by "2" — could you clarify?

---

**User:** Tool loaded.

---

**User:** append the rest of this conversation to the conversation document.

**Assistant:** *(This append.)*

---

## Session 3 — 2025 survey release (December 3, 2026)

**User:** The 2025 edition of the FDIC household survey was released today, with many
changes from 2023. In particular, race and ethnicity is not used. Following the FDIC and
Census instructions (merge the single-year household analysis file with the Census raw
person-level file by QSTNUM and OCCURNUM, keep common observations), write code that
extends the 2025 tables that break results down by household characteristics to include
race/ethnicity, and any other characteristics that were in 2023 but not 2025.

**Assistant:** *(Wrote `2025/code/10_build_race_2025.do` and `20_tables_race_2025.do`.
Key findings:)*

- `praceeth`, `praceeth2`, `praceeth3` are blank for 2025. Race is rebuilt from the Census
  person file (`PTDTRACE`, `PEHSPNON`) with FDIC's own recode. The 2023 report uses
  `praceeth3`; a self-test on 2023 matches FDIC for all 29,483 households.
- Monthly income volatility cannot be added (question dropped in 2025). Family Income
  Level was added back to the main-text tables.
- To match the published tables: NA when n < 100; Family Income Level is `hhincome`
  (not `hhincome2`); any alternative credit is `huse12afscv3`; year-to-year comparisons
  use the single-year replicate weights (`single_yr_rep.csv`), not the five-year ones.

---

**User:** I was actually hoping for an R version of the code, but since you've already
done Stata, just write parallel versions and put them in ./code/R and ./code/Stata folders.

**Assistant:** *(Moved the Stata files to `2025/code/Stata/` and wrote parallel R versions
in `2025/code/R/` (data.table + openxlsx). Checked the R output against the published 2025
PDFs: 4,173 of 4,184 cells match exactly. Fixes found along the way and applied to both
versions:)*

- The SDR variance must be centred on the mean of the replicates (R `survey` default;
  Stata `svyset` **without** FDIC's sample `mse` option). Rate CIs: logit scale, t with
  159 df — matches all 88 published CIs in A.2/A.7. The remaining 11 mismatches are
  difference-CI endpoints off by 0.1 at rounding boundaries.
- Exact zeros in bank-account-ownership rows print as 0.0, as FDIC does.

---

**User:** Is the data up now? *(Census page link)*

**Assistant:** *(Yes. Downloaded `jun25pub.csv`, ran the R pipeline: all 30,258 FDIC 2025
households matched. 2025 unbanked rates: Black 10.0, Hispanic 9.1, Asian 1.7, AIAN 7.9,
White 1.7, Two or More Races 3.5; NHOPI is NA (91 households). No 2023–2025 change by
race is significant.)*

---

**User:** Is race and ethnicity the only characteristic to be left out of the tables? I
know the definition of income changed as well.

**Assistant:** Race/ethnicity and income volatility are the only household characteristics
populated in 2023 and blank in 2025 (the other 18 such variables are dropped outcome
questions). Income wasn't dropped: the 2025 main text leads with *relative* family income
(state-year percentiles); the old nominal dollar brackets are unchanged (2021/2023 values
match the 2023 report) and appear in the 2025 appendix as "Family Income Level."

---

**User:** Are there any graphs over time in the 2023 or 2025 report that break out (or
would be interesting to break out) by race/ethnicity?

**Assistant:** The 2023 report had race charts (ES.2/1.4 unbanked 2009–2023; 1.2 and 5.2
income × race) that the 2025 report dropped. Several 2025 trend charts would be worth
splitting by race; NHOPI is too small to chart.

---

**User:** Did we combine AIAN and NHOPI in 2023, or what were the categories used in 2023?
And how did they deal with multiple races?

**Assistant:** Not combined. 2023 used seven `praceeth3` groups: Hispanic of any race first,
then non-Hispanic single-race Black, Asian, AIAN, NHOPI, White, and non-Hispanic "Two or
More Races." The 2009–2017 reports (`praceeth`) used a hierarchy (any Black → Black, even if
Hispanic; then Hispanic, Asian, AIAN, NHOPI, White alone, Other). Noted that the old
`code/01_...` scripts use `praceeth` but label category 7 "Two or More Races."

---

**User:** Yeah but the charts. The charts didn't have 7 different race lines on them, did they?

**Assistant:** No. ES.2/1.4 showed Black, Hispanic, White and AIAN (with a small-sample
caution for AIAN); 1.2 and 5.2 showed Black, Hispanic and White only.

---

**User:** make the 2025 versions of those charts in R

**Assistant:** *(Wrote `2025/code/R/30_figures_race_2025.R`: unbanked by race 2009–2025,
unbanked and no-traditional-credit by income × race for 2025 (dollar and relative-income
versions), and an Excel file of the numbers for all seven groups. The script first
reproduces all 68 published 2023 chart values. "No mainstream credit" (2023) and "no
traditional credit" (2025) are the same variable, `hcred12none`.)*

---

**User:** build an analogous Stata version

**Assistant:** *(Wrote `2025/code/Stata/30_figures_race_2025.do`, same steps and checks;
output to `figures_stata/` and `..._stata.xlsx`. Not run — no Stata on this machine.)*

---

**User:** Is the unbanked rate over time figure you made the only one over time that's
worth doing by race/ethnicity?

**Assistant:** No. Ranked candidates after checking year coverage and race gaps: money
orders/check cashing (2011–2025), falling behind on bills, smartphone access; no traditional
credit and branch visits have only three years each; interest in a bank account and payday
loans are too thin.

---

**User:** build all five (the 3 charts and 2 better as table) as charts.

**Assistant:** *(Added five trend charts by race to both the R and Stata figure scripts:
smartphone access, nonbank money orders or check cashing, falling behind on bills, no
traditional credit, branch visits. All-household values of each series match FDIC's 2025
figures. Each chart stars groups whose latest change is significant at 10% (single-year
replicate weights; matches Table A.2's race rows for unbanked). Significant 2023–2025
changes: falling behind on bills up for Black (+6.3 pts), Hispanic and White households;
money order/check cashing use rose for Black, Hispanic and White households; branch visits
fell sharply 2019–2025 for all three.)*

---

**User:** commit the work done so far today

**Assistant:** *(Committed the R and Stata code, the README section and
`2025/data/.gitignore` on a new branch `fdic-2025-race` (commit `cfa885b`). Not committed:
data (git-ignored), generated output, the FDIC PDFs, and older untracked files.)*

---

**User:** Do we have a project log? Update that.

**Assistant:** *(This append.)*
