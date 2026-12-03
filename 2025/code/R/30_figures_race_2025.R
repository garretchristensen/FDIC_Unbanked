#==============================================================================
# 30_figures_race_2025.R
#
# PURPOSE
#   Make 2025 versions of the three 2023-report charts that broke results out
#   by race and ethnicity. The 2025 report dropped all three.
#
#     2023 Figures ES.2 / 1.4  Unbanked Rates by Race and Ethnicity, 2009-2023
#        -> fig_unbanked_by_race_2009_2025.png  (lines, 2009-2025)
#     2023 Figure 1.2  Unbanked Rates by Income Level and Race and Ethnicity, 2023
#        -> fig_unbanked_by_income_race_2025.png
#     2023 Figure 5.2  No Mainstream Credit by Income Level and Race and Ethnicity, 2023
#        -> fig_nocredit_by_income_race_2025.png
#        (The 2025 report renamed "mainstream credit" to "traditional credit".
#         It is the same variable, hcred12none: the 2025 report's 2023 value,
#         15.7 percent, is the 2023 report's value.)
#
#   The two income charts also come in a relative-family-income version
#   (*_relinc.png), because the 2025 report replaced the dollar income
#   brackets with relative income in its main text.
#
#   It also breaks out by race five other 2025-report trends that FDIC
#   charts only by bank account ownership (file: fig_trend_*.png):
#     smartphone access 2013-2025 (2025 Fig. 1.8; no 2021 data)
#     nonbank money orders or check cashing 2011-2025 (Fig. 3.10 shows the
#       two separately and adds money transfers, asked only since 2021;
#       here one line = used either)
#     falling behind on bills 2015-2025 (Fig. 4.7; no 2019 or 2021 data)
#     no traditional credit 2017-2025 (Fig. 4.2; no 2019 or 2021 data)
#     bank branch visits 2017-2025 (Fig. 2.2; no 2021 or 2023 data)
#   For every trend, the end label of a group is starred when its change
#   between the last two survey years is statistically significant at the
#   10% level (single-year replicate weights, same method as the tables:
#   SDR variance around the replicate mean, Wald test, t with 159 df).
#   The all-household values of each series match FDIC's 2025 figures.
#
# GROUPS SHOWN (FDIC's 2023 conventions)
#   * Line chart: Black, Hispanic, White, American Indian or Alaska Native.
#     The AIAN sample is small (about 260-390 households a year), so its line
#     moves around a lot from year to year; FDIC printed the same caution.
#   * Income charts: Black, Hispanic, White only (FDIC: AIAN sample too small
#     to split by income).
#   * Every race group, with its sample size, is in the Excel data file.
#     Asian, NHOPI and Two or More Races were never in FDIC's charts.
#
# DEFINITIONS
#   Race/ethnicity is praceeth3, the 2023 report's definition (Hispanic of any
#   race; the other groups non-Hispanic, single race; Two or More Races
#   non-Hispanic multiracial). 2009-2023 come from FDIC's multi-year file;
#   2025 is rebuilt from the Census person file by 10_build_race_2025.R.
#   Income level is hhincome (nominal dollar brackets, includes imputed
#   income); relative income is hhincomerel.
#   Estimates are weighted by the Supplement household weight. A value is NA
#   when fewer than 100 sample households are in the cell (FDIC's 2025 rule).
#   The charts show point estimates only, as FDIC's charts do.
#
# CHECK
#   Before plotting, the script computes the 2023 values the same way and
#   stops unless they equal every number printed in the 2023 report's
#   Figures 1.4, 1.2 and 5.2. (No race breakdown of the other trends has
#   been published, so those have no published numbers to check against.)
#
# OUTPUT (in 2025/output/)
#   figures/*.png                      the charts
#   fdic2025_race_figures_data.xlsx    the numbers behind them, all race groups
#
# Run 10_build_race_2025.R first. Run from the repo root:
#   Rscript 2025/code/R/30_figures_race_2025.R
# Packages: data.table, ggplot2, ragg, openxlsx
# Garret Christensen, December 2026
#==============================================================================

library(data.table)
library(ggplot2)
library(openxlsx)

#------------------------------------------------------------------------------
# SETTINGS (only assigned if not already set, so they can be overridden)
#------------------------------------------------------------------------------
if (!exists("path_fdicraw")) path_fdicraw <- "2025/data/fdic_raw"           # FDIC downloads
if (!exists("path_work"))    path_work    <- "2025/data"                    # hh2025_race.rds lives here
if (!exists("path_outdir"))  path_outdir  <- "2025/output"                  # Excel file goes here
path_figdir <- file.path(path_outdir, "figures")                            # PNGs go here
dir.create(path_figdir, showWarnings = FALSE, recursive = TRUE)             # make the folder if needed
MIN_N <- 100                                                                # FDIC 2025 suppression rule

#------------------------------------------------------------------------------
# LABELS
#------------------------------------------------------------------------------
# praceeth3 codes -> labels, in FDIC's table order
race_lab <- c("1" = "Black", "2" = "Hispanic", "3" = "Asian",
              "4" = "American Indian or Alaska Native",
              "5" = "Native Hawaiian or Other Pacific Islander",
              "6" = "White", "7" = "Two or More Races")
# Income level (hhincome) and relative income (hhincomerel) labels
inc_lab    <- c("1" = "Less Than $15,000", "2" = "$15,000 to $30,000",
                "3" = "$30,000 to $50,000", "4" = "$50,000 to $75,000",
                "5" = "At Least $75,000")
relinc_lab <- c("1" = "Lowest Decile", "2" = "10th to 25th Percentile",
                "3" = "25th to 50th Percentile", "4" = "Above Median")

#------------------------------------------------------------------------------
# COLORS: one fixed color per group, the same in every chart, so a group
# never changes color between charts. Validated as a set for color-blind
# separation. Text is always dark ink, never the series color.
#------------------------------------------------------------------------------
race_col <- c("Black"                            = "#257de0",   # blue
              "Hispanic"                         = "#f47230",   # orange
              "White"                            = "#00b894",   # aqua
              "American Indian or Alaska Native" = "#f2a600")   # yellow
ink  <- "#191919"                                               # main text
ink2 <- "#666666"                                               # secondary text, axes
grid <- "#e6e6e6"                                               # recessive grid lines

#==============================================================================
# 1. DATA: 2009-2023 from FDIC's multi-year file, 2025 from the race build
#==============================================================================
keep <- c("hryear4", "qstnum", "hhsupwgt", "hunbnk", "hhincome", "hhincomerel",
          "hcred12none", "praceeth3", "hsmphonev2", "huse12mo", "huse12cc",
          "hbilldq", "hbnkbrgo")                                        # only what the charts need
multi <- fread(file.path(path_fdicraw, "hh_multiyear_analys.csv"),
               select = c(keep, "hsupresp"))                            # read only these columns
multi <- multi[hsupresp == 1 & hryear4 <= 2023, ..keep]                 # Supplement respondents; 2025 race is blank here
h25   <- readRDS(file.path(path_work, "hh2025_race.rds"))[, ..keep]     # 2025 with rebuilt race
d     <- rbind(multi, h25)                                              # one file, 2009-2025
rm(multi, h25)

# 0/1 outcomes (FDIC codes yes = 1, no = 2; anything else = not asked)
d[, unbanked := fifelse(hunbnk %in% 1:2, as.numeric(hunbnk == 1), NA_real_)]
d[, nocredit := fifelse(hcred12none %in% 1:2, as.numeric(hcred12none == 1), NA_real_)]
d[, smartphone := fifelse(hsmphonev2 %in% 1:2, as.numeric(hsmphonev2 == 1), NA_real_)]
d[, bills    := fifelse(hbilldq %in% 1:2, as.numeric(hbilldq == 1), NA_real_)]
d[, branch   := fifelse(hbnkbrgo %in% 1:2, as.numeric(hbnkbrgo == 1), NA_real_)]
d[, afs      := fifelse(huse12mo %in% 1:2 & huse12cc %in% 1:2,             # both questions answered
                        as.numeric(huse12mo == 1 | huse12cc == 1), NA_real_)]  # 1 = used either
d[, race := race_lab[as.character(praceeth3)]]                          # label; NA if race missing

#------------------------------------------------------------------------------
# rates(): weighted percentage with y == 1 for each cell defined by `by`,
# with the sample count. NA when the cell has fewer than MIN_N households.
#------------------------------------------------------------------------------
rates <- function(dt, y, by) {
  out <- dt[!is.na(get(y)),                                             # households asked the question
            .(pct = 100 * sum(hhsupwgt * get(y)) / sum(hhsupwgt),       # weighted share
              n   = .N),                                                # sample households
            keyby = by]
  out[n < MIN_N, pct := NA_real_]                                       # too few households: NA
  out[, pct := round(pct, 1)]                                           # one decimal, as published
  out[]
}

#------------------------------------------------------------------------------
# Replicate weights for the change tests: FDIC's single-year replicate
# weights (repwgt0 = full-sample weight, repwgt1-160), merged by year and
# qstnum. Only the years the tests compare are needed.
#------------------------------------------------------------------------------
TEST_YEARS <- c(2019, 2023, 2025)                                       # 2019 only for branch visits
rep <- fread(file.path(path_fdicraw, "single_yr_rep.csv"),
             select = c("hryear4", "qstnum", paste0("repwgt", 0:160)))
rep <- rep[hryear4 %in% TEST_YEARS]
stopifnot(uniqueN(rep, by = c("hryear4", "qstnum")) == nrow(rep))      # one row per household-year
dr  <- merge(d[hryear4 %in% TEST_YEARS], rep, by = c("hryear4", "qstnum"))   # households in test years
stopifnot(nrow(dr) == nrow(d[hryear4 %in% TEST_YEARS]))                # every household has weights
W0  <- dr$repwgt0                                                       # full-sample weight
RW  <- as.matrix(dr[, paste0("repwgt", 1:160), with = FALSE])           # 160 replicate weights
dr[, paste0("repwgt", 0:160) := NULL]                                   # keep the matrix only
rm(rep)
tcrit <- qt(0.95, df = 159)                                             # two-sided 10% test, 159 df

# Replicate estimates of a weighted share: list(theta0, thetar = 160 values)
rep_share <- function(y, sel) {
  s  <- as.numeric(sel & !is.na(y))                                     # households used
  ys <- ifelse(is.na(y), 0, y) * s
  list(theta0 = sum(W0 * ys) / sum(W0 * s),
       thetar = as.vector(crossprod(RW, ys) / crossprod(RW, s)))
}
# SDR variance: 4/160 * squared deviations from the mean of the replicates
sdr_var <- function(thetar) 4 / length(thetar) * sum((thetar - mean(thetar))^2)

#------------------------------------------------------------------------------
# change_test(): change in y between two years for each race group, with its
# 90% CI and a star when significant at 10%. NA when either year has fewer
# than MIN_N households in the group.
#------------------------------------------------------------------------------
change_test <- function(y, yprev, ylast) {
  rbindlist(lapply(as.integer(names(race_lab)), function(r) {
    inr <- dr$praceeth3 %in% r & !is.na(dr[[y]])                       # group members asked the question
    nl  <- sum(inr & dr$hryear4 == ylast); np <- sum(inr & dr$hryear4 == yprev)
    out <- data.table(race = race_lab[as.character(r)], yprev = yprev, ylast = ylast,
                      change = NA_real_, lo = NA_real_, hi = NA_real_, star = "")
    if (nl < MIN_N || np < MIN_N) return(out)                          # too few households
    a <- rep_share(dr[[y]], inr & dr$hryear4 == ylast)
    b <- rep_share(dr[[y]], inr & dr$hryear4 == yprev)
    d0 <- 100 * (a$theta0 - b$theta0)                                   # change, percentage points
    se <- 100 * sqrt(sdr_var(a$thetar - b$thetar))                      # replicate SE of the change
    out[, `:=`(change = round(d0, 1), lo = round(d0 - tcrit * se, 1), hi = round(d0 + tcrit * se, 1),
               star = if (se > 0 && abs(d0 / se) > tcrit) "*" else "")]
    out
  }))
}

#------------------------------------------------------------------------------
# income_by_race(): one outcome by income group x race for one year, plus an
# "All" row for each race (the top row of FDIC's chart).
#   inc_var  "hhincome" or "hhincomerel";  labs  its labels
#------------------------------------------------------------------------------
income_by_race <- function(y, year, inc_var, labs) {
  x   <- d[hryear4 == year & !is.na(race)]                              # that year, race known
  all <- rates(x, y, "race")[, grp := "All"]                            # All row
  byi <- rates(x[get(inc_var) %in% as.integer(names(labs))], y,         # valid income codes only
               c(inc_var, "race"))
  byi[, grp := labs[as.character(get(inc_var))]][, (inc_var) := NULL]   # code -> label
  out <- rbind(all, byi)
  out[, grp := factor(grp, levels = c("All", labs))]                    # FDIC row order
  out[, race := factor(race, levels = race_lab)]                        # FDIC race order
  out[order(grp, race)]
}

#==============================================================================
# 2. CHECK: the same code must reproduce the 2023 report's printed numbers
#==============================================================================
# Published 2023 values, typed from the 2023 report.
# Figure 1.4 (and ES.2): unbanked rate by race, 2009-2023
pub_trend <- data.table(
  race = rep(c("Black", "Hispanic", "White", "American Indian or Alaska Native"), each = 8),
  hryear4 = rep(seq(2009, 2023, 2), 4),
  pct = c(21.4, 21.3, 20.5, 18.5, 16.8, 13.8, 11.3, 10.6,       # Black
          19.6, 20.4, 18.2, 16.3, 14.4, 12.2,  9.3,  9.5,       # Hispanic
           3.3,  4.0,  3.6,  3.1,  3.0,  2.5,  2.1,  1.9,       # White
          23.0, 22.7, 23.7, 15.3, 18.0, 16.3,  6.9, 12.2))      # AIAN
# Figures 1.2 (unbanked) and 5.2 (no mainstream credit), 2023: rows All and
# the five income levels; columns Black, Hispanic, White
pub_inc <- function(v) data.table(grp = rep(c("All", inc_lab), each = 3),
                                  race = rep(c("Black", "Hispanic", "White"), 6), pct = v)
pub_unb <- pub_inc(c(10.6,  9.5,  1.9,  35.1, 28.2, 13.2,  17.4, 17.4,  4.2,
                      6.4, 11.1,  1.9,   3.5,  4.5,  0.8,   1.6,  2.6,  0.3))
pub_cr  <- pub_inc(c(28.6, 25.5, 11.2,  64.8, 60.6, 45.9,  48.1, 42.6, 26.9,
                     24.5, 32.8, 15.4,  17.7, 15.7,  8.3,   9.3,  9.1,  3.4))

# check(): stop with the mismatching rows unless computed == published
check <- function(mine, pub, what, on) {
  cmp <- merge(pub, mine[, c(on, "pct"), with = FALSE], by = on,
               suffixes = c("_pub", "_mine"), all.x = TRUE)             # line up the published cells
  bad <- cmp[is.na(pct_mine) | abs(pct_pub - pct_mine) > 1e-9]
  if (nrow(bad) > 0) { print(bad); stop("2023 check failed: ", what) }
  cat(sprintf("Check passed: %-45s %d of %d published 2023 values reproduced.\n",
              what, nrow(cmp), nrow(cmp)))
}
check(rates(d[!is.na(race)], "unbanked", c("race", "hryear4")), pub_trend,
      "Figure 1.4 (unbanked by race, 2009-2023)", c("race", "hryear4"))
for (z in list(list("unbanked", pub_unb, "Figure 1.2 (unbanked by income and race)"),
               list("nocredit", pub_cr,  "Figure 5.2 (no credit by income and race)"))) {
  mine <- income_by_race(z[[1]], 2023, "hhincome", inc_lab)
  mine[, `:=`(grp = as.character(grp), race = as.character(race))]      # match the typed values
  check(mine, z[[2]], z[[3]], c("grp", "race"))
}

#==============================================================================
# 3. NUMBERS FOR 2025
#==============================================================================
# One entry per line chart: outcome, years shown, chart text, file and sheet
# names, and a note on survey years without data (FDIC's wording).
trend_specs <- list(
  list(y = "unbanked", from = 2009, file = "fig_unbanked_by_race_2009_2025.png",
       sheet = "Unbanked by race 2009-2025",
       title = "Unbanked Rates by Race and Ethnicity, 2009\u20132025 (Percent)",
       subtitle = "Share of households with no checking or savings account", gap_note = ""),
  list(y = "smartphone", from = 2013, file = "fig_trend_smartphone_by_race.png",
       sheet = "Smartphone by race 2013-2025",
       title = "Smartphone Access by Race and Ethnicity, 2013\u20132025 (Percent)",
       subtitle = "Share of households with a smartphone",
       gap_note = "Estimates are not available for 2021."),
  list(y = "afs", from = 2011, file = "fig_trend_moneyorder_checkcash_by_race.png",
       sheet = "Money order-check cash by race",
       title = "Use of Nonbank Money Orders or Check Cashing by Race and Ethnicity, 2011\u20132025 (Percent)",
       subtitle = "Share of households that used a nonbank money order or nonbank check cashing in the past 12 months",
       gap_note = "FDIC's Figure 3.10 shows the two services separately; here a household counts if it used either."),
  list(y = "bills", from = 2015, file = "fig_trend_behind_on_bills_by_race.png",
       sheet = "Behind on bills by race",
       title = "Falling Behind on Bills by Race and Ethnicity, 2015\u20132025 (Percent)",
       subtitle = "Share of households that fell behind on bill payments in the past 12 months",
       gap_note = "Estimates are not available for 2019 and 2021."),
  list(y = "nocredit", from = 2017, file = "fig_trend_no_traditional_credit_by_race.png",
       sheet = "No trad credit by race",
       title = "No Traditional Credit by Race and Ethnicity, 2017\u20132025 (Percent)",
       subtitle = "Share of households that did not use traditional credit (such as a credit card, mortgage, auto loan or student loan) in the past 12 months",
       gap_note = "Estimates are not available for 2019 and 2021."),
  list(y = "branch", from = 2017, file = "fig_trend_branch_visits_by_race.png",
       sheet = "Branch visits by race",
       title = "Bank Branch Visits by Race and Ethnicity, 2017\u20132025 (Percent)",
       subtitle = "Share of households that visited a bank branch in the past 12 months",
       gap_note = "Estimates are not available for 2021 and 2023."))

# Rates for every race group and year, and the test of the latest change
for (i in seq_along(trend_specs)) {
  sp <- trend_specs[[i]]
  tr <- rates(d[!is.na(race) & hryear4 >= sp$from], sp$y, c("race", "hryear4"))
  tr <- tr[!is.na(pct) | n > 0]                                          # years the question was asked
  tr[, race := factor(race, levels = race_lab)]
  setorder(tr, race, hryear4)
  yrs <- sort(unique(tr$hryear4))
  trend_specs[[i]]$rates <- tr
  trend_specs[[i]]$test  <- change_test(sp$y, yrs[length(yrs) - 1], max(yrs))   # last two survey years
}

bars <- list(                                                           # name -> table, chart title
  unbanked_by_income_race = list(income_by_race("unbanked", 2025, "hhincome", inc_lab),
    "Unbanked Rates by Income Level and Race and Ethnicity, 2025 (Percent)"),
  nocredit_by_income_race = list(income_by_race("nocredit", 2025, "hhincome", inc_lab),
    "No Traditional Credit by Income Level and Race and Ethnicity, 2025 (Percent)"),
  unbanked_by_income_race_relinc = list(income_by_race("unbanked", 2025, "hhincomerel", relinc_lab),
    "Unbanked Rates by Relative Family Income and Race and Ethnicity, 2025 (Percent)"),
  nocredit_by_income_race_relinc = list(income_by_race("nocredit", 2025, "hhincomerel", relinc_lab),
    "No Traditional Credit by Relative Family Income and Race and Ethnicity, 2025 (Percent)"))

#==============================================================================
# 4. CHARTS
#==============================================================================
src_note <- paste0("Source: FDIC How America Banks Survey and Census Bureau CPS Unbanked/Underbanked ",
                   "Supplement. 2025 race and ethnicity is not in the FDIC file; it is rebuilt from the ",
                   "Census person file using FDIC's 2023 definition. Hispanic households may be of any ",
                   "race; Black, White and American Indian or Alaska Native households are non-Hispanic ",
                   "and single race. Not published by FDIC.")

# Shared look: recessive grid, dark text, no chart border
theme_fdic <- function() {
  theme_minimal(base_size = 10) +
    theme(text = element_text(colour = ink),
          axis.text = element_text(colour = ink2),
          plot.title = element_text(face = "bold", size = 11.5),
          plot.subtitle = element_text(colour = ink2),
          plot.caption = element_text(colour = ink2, hjust = 0, size = 7.5, lineheight = 1.1),
          plot.caption.position = "plot", plot.title.position = "plot",
          legend.position = "top", legend.justification = "left",
          legend.title = element_blank(), legend.text = element_text(colour = ink),
          panel.grid.minor = element_blank(),
          plot.margin = margin(12, 16, 10, 12))
}
wrap <- function(s, w = 135) paste(strwrap(s, w), collapse = "\n")     # wrap long notes

save_png <- function(p, file, w, h) {                                   # high-resolution PNG
  ggsave(file.path(path_figdir, file), p, width = w, height = h, dpi = 220,
         device = ragg::agg_png, bg = "white")
  cat("  wrote", file.path(path_figdir, file), "\n")
}

#--- 4a. Line charts: one outcome by race over time --------------------------
show <- names(race_col)                                                  # the four groups FDIC charted

# Direct labels at each end. Spread them apart vertically so close values
# (e.g. 10.0, 9.1, 7.9) do not overlap; the label keeps the true value.
spread <- function(y, gap, top = Inf) {                                 # push labels >= gap apart
  o <- order(y); z <- y[o]
  for (i in seq_along(z)[-1]) z[i] <- max(z[i], z[i - 1] + gap)         # push up
  shift <- max(0, max(z) - max(y)); z <- z - shift / 2                  # re-centre a little
  z <- z - max(0, max(z) - top)                                         # keep the top label on the chart
  z[o] <- z; z
}

trend_chart <- function(sp) {
  ln <- sp$rates[race %in% show & !is.na(pct)][, race := factor(race, levels = show)]
  first <- min(ln$hryear4); last <- max(ln$hryear4)
  k  <- (last - first) / 16                                             # x offsets scale with the span

  # y axis: from 0 unless every value is high (then start near the lowest)
  lo <- if (min(ln$pct) > 30) floor((min(ln$pct) - 5) / 10) * 10 else 0
  hi <- ceiling((max(ln$pct) + 1) / 5) * 5
  gap <- 0.064 * (hi - lo)                                              # minimum label spacing

  lab_end <- ln[hryear4 == last]
  lab_end <- merge(lab_end, sp$test[, .(race, star)], by = "race")      # star if the change is significant
  lab_end[, ylab := spread(pct, gap, hi)]
  lab_end[, short := fifelse(race == "American Indian or Alaska Native", "AIAN", as.character(race))]
  lab_end[, txt := sprintf("%s  %.1f%s", short, pct, star)]
  lab_start <- ln[hryear4 == first][, ylab := spread(pct, gap, hi)]         # first-year values, left end

  yprev <- sp$test$yprev[1]
  notes <- c(if (nzchar(sp$gap_note)) paste("Note:", sp$gap_note),
             sprintf("* The change from %d to %d is statistically significant at the 10 percent level.", yprev, last),
             paste("The sample of American Indian or Alaska Native households in each year (about 260 to 390",
                   "households) is much smaller than the samples of Black, Hispanic and White households, so",
                   "its estimates vary more from year to year."),
             src_note)

  p <- ggplot(ln, aes(hryear4, pct, colour = race)) +
    geom_line(linewidth = 0.9) +                                        # thin lines
    geom_point(size = 2.2, stroke = 0.9, shape = 21, fill = "white") +  # hollow markers ring each point
    geom_segment(data = lab_end, aes(x = hryear4 + 0.25 * k, xend = hryear4 + 0.75 * k,
                                     y = pct, yend = ylab), linewidth = 0.3) +  # leader to label
    geom_text(data = lab_end, aes(x = hryear4 + 0.85 * k, y = ylab, label = txt),
              colour = ink, hjust = 0, size = 3.1) +                    # name + last value, dark ink
    geom_text(data = lab_start, aes(x = hryear4 - 0.35 * k, y = ylab, label = sprintf("%.1f", pct)),
              colour = ink2, hjust = 1, size = 2.8) +                   # first-year value
    scale_colour_manual(values = race_col,
                        labels = c(show[1:3], "American Indian or Alaska Native (AIAN)")) +
    scale_x_continuous(breaks = seq(first, last, 2),                    # every survey year, with or without data
                       expand = expansion(add = c(1.2 * k, 4.9 * k))) +
    scale_y_continuous(limits = c(lo, hi), breaks = seq(lo, hi, if (hi - lo > 40) 10 else 5),
                       expand = expansion(add = c(0, 0.02 * (hi - lo)))) +
    labs(title = wrap(sp$title, 75), subtitle = wrap(sp$subtitle, 100), x = NULL, y = NULL,
         caption = paste(sapply(notes, wrap), collapse = "\n")) +
    theme_fdic() +
    theme(panel.grid.major.x = element_blank(),
          panel.grid.major.y = element_line(colour = grid, linewidth = 0.3)) +
    guides(colour = guide_legend(override.aes = list(shape = NA)))
  save_png(p, sp$file, 8.5, 5.6)
}
for (sp in trend_specs) trend_chart(sp)

#--- 4b. Grouped horizontal bars: outcome by income x race, 2025 --------------
bar_chart <- function(tab, title, subtitle, file) {
  b <- tab[race %in% c("Black", "Hispanic", "White")]                   # FDIC: these three only
  b[, race := factor(race, levels = c("Black", "Hispanic", "White"))]
  b[, grp := factor(grp, levels = rev(levels(grp)))]                    # first row at the top
  b[, txt := fifelse(is.na(pct), "NA", sprintf("%.1f", pct))]
  top <- max(b$pct, na.rm = TRUE)
  p <- ggplot(b, aes(y = grp, x = pct, fill = race)) +
    geom_col(position = position_dodge2(width = 0.8, reverse = TRUE, padding = 0.12),
             width = 0.8, na.rm = TRUE) +                               # gap between bars
    geom_text(aes(x = fifelse(is.na(pct), 0, pct), label = txt, group = race),
              position = position_dodge2(width = 0.8, reverse = TRUE, padding = 0.12),
              hjust = -0.2, size = 2.8, colour = ink) +                 # value at bar end, dark ink
    scale_fill_manual(values = race_col[c("Black", "Hispanic", "White")]) +
    scale_x_continuous(limits = c(0, top * 1.1), expand = expansion(add = c(0, 0)),
                       breaks = scales::pretty_breaks(5)) +
    labs(title = wrap(title, 68), subtitle = subtitle, x = NULL, y = NULL,   # wrap long titles
         caption = wrap(paste(
           "Note: American Indian or Alaska Native households are not shown because the sample is too",
           "small to split by income (as in the 2023 report); all groups are in the Excel data file.",
           "NA: fewer than 100 sample households.", src_note), 120)) +
    theme_fdic() +
    theme(panel.grid.major.y = element_blank(),
          panel.grid.major.x = element_line(colour = grid, linewidth = 0.3),
          axis.text.y = element_text(colour = ink, size = 9.5))
  save_png(p, file, 7.5, 6.2)
}
sub_unb <- "Share of households with no checking or savings account"
sub_cr  <- "Share of households that did not use traditional credit (such as a credit card, mortgage, auto loan or student loan) in the past 12 months"
bar_chart(bars$unbanked_by_income_race[[1]], bars$unbanked_by_income_race[[2]], sub_unb,
          "fig_unbanked_by_income_race_2025.png")
bar_chart(bars$nocredit_by_income_race[[1]], bars$nocredit_by_income_race[[2]], wrap(sub_cr, 95),
          "fig_nocredit_by_income_race_2025.png")
bar_chart(bars$unbanked_by_income_race_relinc[[1]], bars$unbanked_by_income_race_relinc[[2]],
          paste(sub_unb, "\nIncome relative to other households in the same state"),
          "fig_unbanked_by_income_race_2025_relinc.png")
bar_chart(bars$nocredit_by_income_race_relinc[[1]], bars$nocredit_by_income_race_relinc[[2]],
          paste(wrap(sub_cr, 95), "\nIncome relative to other households in the same state"),
          "fig_nocredit_by_income_race_2025_relinc.png")

#==============================================================================
# 5. EXCEL: the numbers behind every chart, all seven race groups
#==============================================================================
wb <- createWorkbook()
hdr <- createStyle(textDecoration = "bold")
add <- function(sheet, title, tab) {                                     # one sheet per chart
  addWorksheet(wb, sheet)
  writeData(wb, sheet, title, startRow = 1)
  writeData(wb, sheet, paste("Percent of households; n = sample households. Blank = fewer than 100 sample households.",
                             "* = change statistically significant at the 10 percent level."), startRow = 2)
  writeData(wb, sheet, tab, startRow = 4, headerStyle = hdr)
  setColWidths(wb, sheet, 1, 44)
}
# Trends: years across, then the change test, then sample sizes
for (sp in trend_specs) {
  wide_p <- dcast(sp$rates, race ~ hryear4, value.var = "pct")
  wide_n <- dcast(sp$rates, race ~ hryear4, value.var = "n")
  setnames(wide_n, -1, paste0("n ", names(wide_n)[-1]))
  t  <- sp$test
  ch <- t[, .(race = factor(race, levels = race_lab),
              chg = fifelse(is.na(change), NA_character_, sprintf("%.1f%s", change, star)),
              ci  = fifelse(is.na(change), NA_character_, sprintf("(%.1f, %.1f)", lo, hi)))]
  setnames(ch, c("chg", "ci"), c(sprintf("Change %d-%d", t$yprev[1], t$ylast[1]), "90% CI of change"))
  tab <- merge(merge(wide_p, ch, by = "race", sort = FALSE), wide_n, by = "race", sort = FALSE)
  add(sp$sheet, gsub(" \\(Percent\\)", "", sp$title), tab)
}
for (nm in names(bars)) {                                               # income x race: races across
  tab <- bars[[nm]][[1]]
  wp <- dcast(tab, grp ~ race, value.var = "pct", drop = FALSE)
  wn <- dcast(tab, grp ~ race, value.var = "n",   drop = FALSE)
  setnames(wn, -1, paste0("n: ", names(wn)[-1]))
  setnames(wp, "grp", "Income")
  add(substr(gsub("_", " ", nm), 1, 31), bars[[nm]][[2]], cbind(wp, wn[, -1]))
}
xl <- file.path(path_outdir, "fdic2025_race_figures_data.xlsx")
saveWorkbook(wb, xl, overwrite = TRUE)
cat("Done. Charts in", path_figdir, "and numbers in", xl, "\n")
