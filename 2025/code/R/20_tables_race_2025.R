#==============================================================================
# 20_tables_race_2025.R   (R version of Stata/20_tables_race_2025.do)
#
# PURPOSE
#   Reproduce every table in the 2025 FDIC How America Banks report and
#   appendix that breaks results down by household characteristics, adding
#   the characteristics the 2023 report used that the 2025 tables do not:
#
#     * Race/Ethnicity (all tables). Uses praceeth3, the definition in the
#       2023 report: Hispanic of any race; Black, Asian, AIAN, NHOPI and White
#       are non-Hispanic and single race; "Two or More Races" is non-Hispanic
#       multiracial. Built by 10_build_race_2025.R.
#     * Family Income Level (main-text tables only). The 2023 main-text tables
#       had it; the 2025 main-text tables replaced it with relative income.
#       The 2025 appendix tables already include it.
#     * Monthly Income Volatility CANNOT be added: the 2025 survey dropped
#       that question (2023 item H10).
#
#   Added rows are written in italics. Every other row reproduces the
#   published FDIC numbers (checked against the 2025 appendix PDF).
#
# TABLES WRITTEN (one sheet each in 2025/output/fdic2025_tables_with_race_R.xlsx)
#   Main text: 1.3, 1.4, 3.1, 4.1, 4.2, A3.3
#   Appendix:  A.1, A.2, A.5, A.6, A.7, B.1-B.5, C.1-C.4, D.1, D.4
#
# FDIC METHODS REPRODUCED HERE (2025 Technical Notes + checks against published tables)
#   * Point estimates weight by repwgt0 (the household supplement weight).
#   * "NA" when fewer than 100 sample households are in the row.
#   * Dash when an estimate rounds to 0.0, except that an exact zero in the
#     bank-account-ownership rows (true by definition, e.g. unbanked households
#     keeping money in a bank account) is shown as 0.0, as FDIC does.
#   * Standard errors: 160 successive-difference replicate weights:
#       Var(theta) = 4/160 * sum_r (theta_r - mean of the theta_r)^2
#     i.e. survey::svrepdesign(type = "successive-difference") with its default
#     mse = FALSE (deviations from the replicate mean), the same as Stata's
#       svyset [iw=repwgt0], sdrweight(repwgt1-repwgt160) vce(sdr) dof(159)
#     It is coded directly here because it is fast and easy to read.
#   * 90% CI of a rate: logit scale, replicate variance of the logit, t with
#     159 df (survey::svyciprop(method = "logit")). Matches all 88 published
#     2025 CIs in Tables A.2 and A.7.
#   * 90% CI of a difference and the significance star: Wald, t with 159 df,
#     replicate variance of the difference. Matches 77 of 88 published CIs in
#     A.2 and A.7; in the others one endpoint differs by 0.1 at a rounding
#     boundary (FDIC has not published its exact code for differences).
#   * Year-to-year comparisons use FDIC's single-year replicate weights.
#   * Family Income Level is hhincome (includes imputed income), not hhincome2.
#
# Run 10_build_race_2025.R first. Run from the repo root:
#   Rscript 2025/code/R/20_tables_race_2025.R
# Packages: data.table, openxlsx
# Garret Christensen, December 2026
#==============================================================================

library(data.table)
library(openxlsx)

#------------------------------------------------------------------------------
# SETTINGS (only assigned if not already set, so they can be overridden)
#------------------------------------------------------------------------------
if (!exists("path_work"))   path_work   <- "2025/data"                       # .rds files from 10_build_race_2025.R
if (!exists("path_outdir")) path_outdir <- "2025/output"                     # Excel output folder
if (!exists("xlfile"))      xlfile      <- file.path(path_outdir, "fdic2025_tables_with_race_R.xlsx")
MIN_N <- 100                                                                  # FDIC 2025 publication threshold
dir.create(path_outdir, showWarnings = FALSE, recursive = TRUE)

# Notes written under every table
NOTE_ADDED <- paste("Rows in italics are not in the FDIC's published 2025 table.",
  "Race/ethnicity is that of the householder, built by merging the Census Bureau's June 2025",
  "Supplement person file onto the FDIC household file by QSTNUM and OCCURNUM (as FDIC instructs)",
  "and applying the FDIC's 2023 definition (praceeth3). Hispanic households may be of any race.",
  "All other race groups are non-Hispanic, and every group except Two or More Races is single race.")
NOTE_NA <- paste("NA indicates fewer than 100 sample households. Dash indicates an estimate that",
  "rounds to zero. Monthly income volatility, shown in 2023 tables, cannot be added: the 2025",
  "survey dropped that question.")


#==============================================================================
# ROW SPECIFICATIONS
# A table's rows are a data.table with one row per Excel row:
#   rkind  "H" = section header, "R" = data row
#   rlabel row label
#   rcond  condition selecting the category, e.g. "hhincomerel==1"
#   rvar   characteristic variable of the block
#   radded TRUE if the block is not in the FDIC table (shown in italics)
#==============================================================================

# One characteristic block: a header row plus one row per category code
block <- function(header, var, added, codes, labels) {
  data.table(rkind  = c("H", rep("R", length(codes))),
             rlabel = c(header, labels),
             rcond  = c("", paste0(var, "==", codes)),
             rvar   = var,
             radded = added)
}

# make_rows(): the same row sets as fdic25_rows in the Stata version.
#   set = "main"     All, Relative Family Income, [Family Income Level - added],
#                    Education, Age Group, [Race/Ethnicity - added], Disability (2 rows)
#   set = "appendix" All, [extra blocks], Relative Family Income, Family Income
#                    Level, Education, Age Group, [Race/Ethnicity - added],
#                    Disability (3 rows), Employment, Homeownership, Household
#                    Type, Citizenship, Metro status, Region
#   extra   blocks right after "All": "bao" bank account ownership,
#           "bota" bank account + alternative transaction account ownership,
#           "prev" previous bank account ownership
#   all     include the "All" row
#   disabna in the main set, also show "Not Applicable (Not Aged 25 to 64)"
make_rows <- function(set, extra = character(), all = TRUE, disabna = FALSE) {
  b <- list()
  if (all) b[[length(b) + 1]] <- data.table(rkind = "R", rlabel = "All", rcond = "1", rvar = "", radded = FALSE)

  for (e in extra) {
    b[[length(b) + 1]] <- switch(e,
      bao  = block("Bank Account Ownership", "hunbnk", FALSE, c(2, 1), c("Banked", "Unbanked")),
      bota = block("Ownership of Bank Accounts and Alternative Transaction Accounts", "hbnkota", FALSE, 1:4,
                   c("Banked, Has Alternative Transaction Accounts", "Banked, No Alternative Transaction Accounts",
                     "Unbanked, Has Alternative Transaction Accounts", "Unbanked, No Alternative Transaction Accounts")),
      prev = block("Previous Bank Account Ownership", "hbnkprev", FALSE, 1:2, c("Previously Banked", "Never Banked")))
  }

  b[[length(b) + 1]] <- block("Relative Family Income", "hhincomerel", FALSE, 1:4,
    c("Lowest Decile", "10th to 25th Percentile", "25th to 50th Percentile", "Above Median"))
  # Family income level: in the 2025 appendix tables, added to the main-text tables
  b[[length(b) + 1]] <- block("Family Income Level", "hhincome", set == "main", 1:5,
    c("Less than $15,000", "$15,000 to $30,000", "$30,000 to $50,000", "$50,000 to $75,000", "At Least $75,000"))
  b[[length(b) + 1]] <- block("Education", "peducgrp", FALSE, 1:4,
    c("No High School Diploma", "High School Diploma", "Some College", "College Degree"))
  b[[length(b) + 1]] <- block("Age Group", "pagegrp", FALSE, 1:6,
    c("24 or Younger", "25 to 34", "35 to 44", "45 to 54", "55 to 64", "65 or Older"))
  # Race/ethnicity: ADDED to every table; placed after Age Group as in the 2023 report
  b[[length(b) + 1]] <- block("Race/Ethnicity", "praceeth3", TRUE, 1:7,
    c("Black", "Hispanic", "Asian", "American Indian or Alaska Native",
      "Native Hawaiian or Other Pacific Islander", "White", "Two or More Races"))
  # Disability: appendix (and disabna) also show the not-applicable row
  if (set == "appendix" || disabna) {
    b[[length(b) + 1]] <- block("Disability Status", "pdisabl_age25to64", FALSE, c(1, 2, 99),
      c("Disabled, Aged 25 to 64", "Not Disabled, Aged 25 to 64", "Not Applicable (Not Aged 25 to 64)"))
  } else {
    b[[length(b) + 1]] <- block("Disability Status", "pdisabl_age25to64", FALSE, c(1, 2),
      c("Disabled, Aged 25 to 64", "Not Disabled, Aged 25 to 64"))
  }
  # Remaining appendix-only blocks
  if (set == "appendix") {
    b[[length(b) + 1]] <- block("Employment Status", "pempstat", FALSE, 1:3, c("Employed", "Unemployed", "Not in Labor Force"))
    b[[length(b) + 1]] <- block("Homeownership", "hhtenure", FALSE, 1:2, c("Homeowner", "Non-Homeowner"))
    b[[length(b) + 1]] <- block("Household Type", "hhtype", FALSE, 1:6,
      c("Married Couple", "Unmarried Female-Householder Family", "Unmarried Male-Householder Family",
        "Female-Householder Nonfamily", "Male-Householder Nonfamily", "Other"))
    b[[length(b) + 1]] <- block("Citizenship and Place of Birth", "pnativ", FALSE, 1:3,
      c("U.S.-Born", "Foreign-Born Citizen", "Foreign-Born Noncitizen"))
    b[[length(b) + 1]] <- block("Metropolitan and Nonmetropolitan Status", "gtmetsta", FALSE, 1:3,
      c("Metropolitan Area", "Not in Metropolitan Area", "Not Identified"))
    b[[length(b) + 1]] <- block("Geographic Region", "gereg", FALSE, 1:4, c("Northeast", "Midwest", "South", "West"))
  }
  rbindlist(b)
}


#==============================================================================
# ESTIMATION HELPERS
#==============================================================================

# Evaluate a condition string (e.g. "praceeth3==1") on the data. A missing
# value counts as FALSE, as in Stata's "if": unmatched households drop out of race rows.
eval_cond <- function(dt, cond) {
  x <- eval(parse(text = cond), dt)
  if (length(x) == 1) x <- rep(x, nrow(dt))   # "1" (All row / default universe) -> every row
  x & !is.na(x)
}

# Weighted share of v == 1 among selected rows with nonmissing v
wmean <- function(v, w, sel) {
  m <- sel & !is.na(v)
  if (!any(m)) return(NA_real_)
  sum(w[m] * v[m]) / sum(w[m])
}

# Turn a percentage into what the cell shows: NA -> "NA", rounds to 0.0 ->
# dash, else the number rounded to one decimal. Returns list(value, is_number).
# structural = TRUE (bank-account-ownership rows): an exact zero is a zero by
# definition and FDIC prints it as 0.0 rather than a dash.
pct_cell <- function(p, structural = FALSE) {
  if (is.na(p))                return(list("NA", FALSE))
  if (structural && p == 0)    return(list(0, TRUE))        # e.g. unbanked x kept money in a bank account
  if (round(p, 1) == 0)        return(list("–", FALSE))     # en dash
  list(round(p, 1), TRUE)
}
OWNERSHIP_VARS <- c("hunbnk", "hbnkota")   # row blocks whose zeros can be true by definition

# Replicate estimates of a weighted share.
#   y   0/1 outcome (NA allowed), sel logical selection
#   W0  full-sample weight, R matrix of the 160 replicate weights (rows = households)
# Returns list(theta0 = full-sample share, thetar = vector of 160 replicate shares)
rep_share <- function(y, sel, W0, R) {
  s  <- as.numeric(sel & !is.na(y))           # households used
  ys <- ifelse(is.na(y), 0, y) * s            # outcome, zeroed outside the selection
  list(theta0 = sum(W0 * ys) / sum(W0 * s),
       thetar = as.vector(crossprod(R, ys) / crossprod(R, s)))   # one share per replicate
}

# SDR variance: 4/160 * sum of squared deviations of the replicate estimates
# from their mean (the survey package default, mse = FALSE)
sdr_var <- function(thetar) 4 / length(thetar) * sum((thetar - mean(thetar))^2)

fmt1 <- function(x) { s <- sprintf("%.1f", x); ifelse(s == "-0.0", "0.0", s) }   # one decimal, no negative zero


#==============================================================================
# EXCEL WRITER
#==============================================================================
wb <- createWorkbook()
st_bold   <- createStyle(textDecoration = "bold")
st_ital   <- createStyle(textDecoration = "italic")
st_boldit <- createStyle(textDecoration = c("bold", "italic"))
st_num    <- createStyle(numFmt = "0.0")

# write_sheet(): title in A1, subtitle in A2, headers in row 4, rows from row 5.
#   cells  list-matrix (rows x columns) of pct_cell()-style list(value, is_number) or strings
write_sheet <- function(sheet, title, subtitle, heads, rows, cells, note = "") {
  addWorksheet(wb, sheet)
  writeData(wb, sheet, title, startCol = 1, startRow = 1); addStyle(wb, sheet, st_bold, rows = 1, cols = 1)
  writeData(wb, sheet, subtitle, startCol = 1, startRow = 2)
  hdr <- c("Characteristic", heads)
  for (j in seq_along(hdr)) writeData(wb, sheet, hdr[j], startCol = j, startRow = 4)
  addStyle(wb, sheet, st_bold, rows = 4, cols = seq_along(hdr))

  for (i in seq_len(nrow(rows))) {
    r <- 4 + i
    # Label: bold headers, indented data rows, italics for added blocks
    lab <- if (rows$rkind[i] == "H") rows$rlabel[i] else paste0("  ", rows$rlabel[i])
    writeData(wb, sheet, lab, startCol = 1, startRow = r)
    st <- if (rows$rkind[i] == "H" && rows$radded[i]) st_boldit else if (rows$rkind[i] == "H") st_bold else if (rows$radded[i]) st_ital else NULL
    if (!is.null(st)) addStyle(wb, sheet, st, rows = r, cols = 1)
    if (rows$rkind[i] == "H") next
    # Cells: numbers stored as numbers (format 0.0); "NA", dash and CI strings as text
    for (j in seq_len(ncol(cells))) {
      cell <- cells[[i, j]]
      if (is.list(cell) && cell[[2]]) {
        writeData(wb, sheet, cell[[1]], startCol = j + 1, startRow = r)
        addStyle(wb, sheet, st_num, rows = r, cols = j + 1)
      } else {
        writeData(wb, sheet, if (is.list(cell)) cell[[1]] else cell, startCol = j + 1, startRow = r)
      }
    }
  }
  # Notes two rows below the table
  r <- 4 + nrow(rows) + 2
  for (txt in c(if (nzchar(note)) paste("Note:", note), NOTE_ADDED, NOTE_NA)) {
    writeData(wb, sheet, txt, startCol = 1, startRow = r); r <- r + 1
  }
  cat("  wrote sheet", sheet, "\n")
}


#==============================================================================
# TABLE FUNCTIONS
#==============================================================================

# fdic25_table(): one year, several 0/1 outcome columns, characteristics as rows.
# Used for Tables 1.3, 1.4, 3.1, 4.1, 4.2 and A.5, A.6, B.1-B.5, C.1-C.4, D.1, D.4.
fdic25_table <- function(dt, vars, sheet, title, heads, rowset, univ = "1", subtitle = "",
                         extra = character(), all = TRUE, disabna = FALSE, note = "") {
  stopifnot(length(vars) == length(heads))                       # one header per column
  rows  <- make_rows(rowset, extra, all, disabna)
  u     <- eval_cond(dt, univ)                                   # universe
  w     <- dt$repwgt0                                            # full-sample weight
  cells <- matrix(list(), nrow(rows), length(vars))
  for (i in which(rows$rkind == "R")) {
    sel <- u & eval_cond(dt, rows$rcond[i])
    n   <- sum(sel)                                              # unweighted sample households
    for (j in seq_along(vars)) {
      p <- if (n < MIN_N) NA_real_ else 100 * wmean(dt[[vars[j]]], w, sel)   # NA rule, else weighted share
      cells[[i, j]] <- pct_cell(p, structural = rows$rvar[i] %in% OWNERSHIP_VARS)
    }
  }
  write_sheet(sheet, title, subtitle, heads, rows, cells, note)
}

# fdic25_trend(): one outcome over several survey years, then the 90% CI for
# the last year, the difference (last year minus the year before) with a star
# if significant at 10%, and the 90% CI of the difference. Layout of A.2 / A.7.
fdic25_trend <- function(dt, y, years, sheet, title, rowset, univ = "1", subtitle = "",
                         extra = character(), note = "") {
  rows  <- make_rows(rowset, extra)
  ny    <- length(years); ylast <- years[ny]; yprev <- years[ny - 1]
  tcrit <- qt(0.95, df = 159)                                    # t critical value, 159 df (rate and difference CIs)
  u     <- eval_cond(dt, univ)
  yv    <- dt[[y]]
  W0    <- dt$repwgt0
  R     <- as.matrix(dt[, paste0("repwgt", 1:160), with = FALSE])   # 160 replicate weights
  cells <- matrix(list(), nrow(rows), ny + 3)

  for (i in which(rows$rkind == "R")) {
    rc <- u & eval_cond(dt, rows$rcond[i])

    # Point estimate for each year (NA below MIN_N households that year)
    p <- sapply(years, function(yr) {
      sel <- rc & dt$hryear4 == yr & !is.na(yv)
      if (sum(sel) < MIN_N) NA_real_ else 100 * wmean(yv, W0, sel)
    })
    for (k in seq_len(ny)) cells[[i, k]] <- pct_cell(p[k], structural = rows$rvar[i] %in% OWNERSHIP_VARS)

    # 90% CI for the last year: replicate variance of the logit, t critical value
    if (is.na(p[ny])) {
      cells[[i, ny + 1]] <- "NA"
    } else {
      e <- rep_share(yv, rc & dt$hryear4 == ylast, W0, R)
      if (e$theta0 <= 0 || e$theta0 >= 1) {
        cells[[i, ny + 1]] <- "–"                           # share is 0 or 1: no logit CI
      } else {
        se <- sqrt(sdr_var(qlogis(e$thetar)))                    # replicate SE of the logit
        ci <- 100 * plogis(qlogis(e$theta0) + c(-1, 1) * tcrit * se)
        cells[[i, ny + 1]] <- if (is.finite(se)) sprintf("(%s, %s)", fmt1(ci[1]), fmt1(ci[2])) else "NA"
      }
    }

    # Difference, last year minus comparison year. The replicate SE of the
    # difference uses the same replicate in both years, so any covariance
    # between the years is included (same as svy: regress on a year dummy).
    if (is.na(p[ny]) || is.na(p[ny - 1])) {
      cells[[i, ny + 2]] <- "NA"; cells[[i, ny + 3]] <- "NA"
    } else {
      a  <- rep_share(yv, rc & dt$hryear4 == ylast, W0, R)
      b  <- rep_share(yv, rc & dt$hryear4 == yprev, W0, R)
      d  <- 100 * (a$theta0 - b$theta0)                          # difference, percentage points
      se <- 100 * sqrt(sdr_var(a$thetar - b$thetar))            # replicate SE of the difference
      star <- if (se > 0 && abs(d / se) > tcrit) "*" else ""
      cells[[i, ny + 2]] <- paste0(fmt1(d), star)
      cells[[i, ny + 3]] <- sprintf("(%s, %s)", fmt1(d - tcrit * se), fmt1(d + tcrit * se))
    }
  }
  heads <- c(as.character(years), paste0("90% Confidence Interval, ", ylast),
             paste0("Difference (", ylast, "–", yprev, ")"), "90% Confidence Interval, Difference")
  note  <- trimws(paste(note, "Asterisk indicates differences that are statistically significant at the 10 percent level."))
  write_sheet(sheet, title, subtitle, heads, rows, cells, note)
}

# fdic25_dist(): column-percent distribution of household characteristics.
# Each column is a group (a year, or a banking type); each cell is the weighted
# share of that group in the row's category, among households with the
# characteristic observed. Used for Appendix A.1 and Table A3.3.
fdic25_dist <- function(dt, colconds, heads, sheet, title, rowset, subtitle = "",
                        extra = character(), all = FALSE, disabna = FALSE, note = "") {
  stopifnot(length(colconds) == length(heads))
  rows  <- make_rows(rowset, extra, all, disabna)
  w     <- dt$repwgt0
  grp   <- lapply(colconds, function(cc) eval_cond(dt, cc))       # column groups
  cells <- matrix(list(), nrow(rows), length(colconds))
  for (i in which(rows$rkind == "R")) {
    ind  <- as.numeric(eval_cond(dt, rows$rcond[i]))              # 1 if in this category
    obs  <- if (nzchar(rows$rvar[i])) !is.na(dt[[rows$rvar[i]]]) else rep(TRUE, nrow(dt))
    for (j in seq_along(colconds)) cells[[i, j]] <- pct_cell(100 * wmean(ind, w, grp[[j]] & obs))
  }
  note <- trimws(paste("Column percentages within each household characteristic sum to 100.", note))
  write_sheet(sheet, title, subtitle, heads, rows, cells, note)
}


#==============================================================================
# PART A: 2025-ONLY TABLES (2025 single-year file with race)
#==============================================================================
h <- readRDS(file.path(path_work, "hh2025_race.rds"))

# 0/1 indicators for Yes/No columns (1 = Yes, 2 = No; anything else -> NA)
yesno <- c("htranspymtapp", "htransvirtbnkapp", "htransppcard", "htransoth", "htransany",   # alternative transaction accounts
           "hbnkbrgo",                                                                      # visited a bank branch
           "hcred12cc", "hcred12sc", "hcred12hmln", "hcred12car", "hcred12sl",              # traditional credit
           "hcred12bnkv2", "hcred12oth", "hcred12none",
           "huse12rto", "huse12pdl", "huse12pwn", "huse12atl", "huse12ralv2", "huse12afscv3")  # alternatives to traditional credit
for (v in yesno) h[, paste0(v, "_b") := fifelse(get(v) %in% c(1, 2), as.numeric(get(v) == 1), NA_real_)]

# 0/1 indicators for each category of the multi-category columns (suffix = FDIC code)
catind <- function(v, codes, prefix, valid = !is.na(h[[v]])) {
  for (k in codes) h[, paste0(prefix, k) := fifelse(valid, as.numeric(get(v) == k), NA_real_)]
}
catind("hbnkota",     1:4,              "ota")     # Table 1.4 / A.6
catind("hopdeposit",  c(1:4, 98),       "opdep")   # B.1 (98 = don't know)
catind("hopfees",     c(1:4, 98),       "opfee")   # B.2
catind("hopeveryday", c(1:4, 98),       "opevd")   # B.3
catind("hbnkint",     1:4,              "bint", valid = h$hbnkint > 0 & !is.na(h$hbnkint))  # B.5 (-1 = NIU)
catind("hmokmm",      1:6,              "kmm")     # C.1 kept most money
catind("hmoincm",     1:6,              "inc")     # C.2 received most income
catind("hmopaym",     1:8,              "pay")     # C.3 paid most bills
catind("hcorebnktyp", 1:3,              "core")    # 3.1 / C.4 core banking type

cat("Writing 2025 tables to", xlfile, "...\n")

# --- MAIN-TEXT TABLES (row set: main = published rows + Family Income Level + Race/Ethnicity) ---
fdic25_table(h, c("htranspymtapp_b", "htransvirtbnkapp_b", "htransppcard_b", "htransoth_b", "htransany_b"),
  sheet = "T1.3", rowset = "main", subtitle = "All Households, Percent",
  title = "TABLE 1.3 Ownership of Alternative Transaction Accounts by Selected Household Characteristics, 2025",
  heads = c("Payment App", "Virtual Banking App", "Prepaid Card", "Other", "Any Alternative Transaction Account"))

fdic25_table(h, paste0("ota", 1:4),
  sheet = "T1.4", rowset = "main", subtitle = "All Households, Row Percent",
  title = "TABLE 1.4 Ownership of Bank Accounts and Alternative Transaction Accounts (ATA) by Selected Household Characteristics, 2025",
  heads = c("Banked: Has ATA", "Banked: No ATA", "Unbanked: Has ATA", "Unbanked: No ATA"),
  note = "Row percentages sum to 100.")

fdic25_table(h, paste0("core", 1:3),
  sheet = "T3.1", rowset = "main", subtitle = "All Households, Row Percent",
  title = "TABLE 3.1 Core Banking Type by Selected Household Characteristics, 2025",
  heads = c("Bank-Primary", "Multi-Channel", "Unbanked"))

credit_vars  <- c("hcred12cc_b", "hcred12sc_b", "hcred12hmln_b", "hcred12car_b", "hcred12sl_b",
                  "hcred12bnkv2_b", "hcred12oth_b", "hcred12none_b")
credit_heads <- c("Credit Card", "Store Card", "Home Loan", "Auto Loan", "Student Loan",
                  "Other Personal Bank Credit", "Other Personal Nonbank Credit", "No Traditional Credit")
fdic25_table(h, credit_vars,
  sheet = "T4.1", rowset = "main", subtitle = "All Households, Percent",
  title = "TABLE 4.1 Use of Traditional Credit Products by Selected Household Characteristics, 2025",
  heads = credit_heads)

fdic25_table(h, "huse12afscv3_b",
  sheet = "T4.2", rowset = "main", subtitle = "All Households, Percent",
  title = "TABLE 4.2 Use of Alternatives to Traditional Credit by Selected Household Characteristics, 2025",
  heads = "Alternative to Traditional Credit")

# Table A3.3 (report appendix 3): distribution of characteristics by core banking type.
# Columns 5-7 use the previous (2023-report) measure, hbankstatv6 (2 = underbanked, 3 = fully banked).
fdic25_dist(h, sheet = "TA3.3", rowset = "main", all = FALSE, disabna = TRUE,
  subtitle = "All Households, Column Percent",
  title = "TABLE A3.3 Distributions of Selected Household Characteristics by Core Banking Type, 2025",
  colconds = c("1", "hcorebnktyp==1", "hcorebnktyp==2", "hcorebnktyp==3",
               "hcorebnktyp==1 & hbankstatv6==2", "hcorebnktyp==2 & hbankstatv6==3", "hbankstatv6==2"),
  heads = c("All", "Bank-Primary", "Multi-Channel", "Unbanked",
            "Bank-Primary (New) and Underbanked (Previous)", "Multi-Channel (New) and Fully Banked (Previous)",
            "Underbanked (Previous Measure)"))

# --- APPENDIX TABLES, 2025 only (row set: appendix = published rows + Race/Ethnicity) ---
fdic25_table(h, c("htranspymtapp_b", "htransvirtbnkapp_b", "htransppcard_b", "htransoth_b", "htransany_b"),
  sheet = "A.5", rowset = "appendix", extra = "bao", subtitle = "All Households, Percent",
  title = "A.5 Ownership of Alternative Transaction Accounts by Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Payment App", "Virtual Banking App", "Prepaid Card", "Other", "Any Alternative Transaction Account"))

fdic25_table(h, paste0("ota", 1:4),
  sheet = "A.6", rowset = "appendix", subtitle = "All Households, Row Percent",
  title = "A.6 Ownership of Bank Accounts and Alternative Transaction Accounts by Household Characteristics, 2025",
  heads = c("Banked: Has Alternative Transaction Accounts", "Banked: No Alternative Transaction Accounts",
            "Unbanked: Has Alternative Transaction Accounts", "Unbanked: No Alternative Transaction Accounts"),
  note = "Row percentages sum to 100.")

fdic25_table(h, paste0("opdep", c(1:4, 98)),
  sheet = "B.1", rowset = "appendix", extra = "bao", subtitle = "All Households, Row Percent",
  title = "B.1 Opinions on Whether Money Deposited in a Bank Is Safe by Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Always Safe", "Usually Safe", "Rarely Safe", "Never Safe", "Don't Know"))

fdic25_table(h, paste0("opfee", c(1:4, 98)),
  sheet = "B.2", rowset = "appendix", extra = "bao", subtitle = "All Households, Row Percent",
  title = "B.2 Opinions on Whether Banks Communicate Account Fees Clearly by Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Always Clearly", "Usually Clearly", "Rarely Clearly", "Never Clearly", "Don't Know"))

fdic25_table(h, paste0("opevd", c(1:4, 98)),
  sheet = "B.3", rowset = "appendix", extra = "bao", subtitle = "All Households, Row Percent",
  title = "B.3 Opinions on Whether Bank Accounts Work Well for Handling Everyday Finances by Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Always Work Well", "Usually Work Well", "Rarely Work Well", "Never Work Well", "Don't Know"))

fdic25_table(h, "hbnkbrgo_b",
  sheet = "B.4", rowset = "appendix", extra = "bao", subtitle = "All Households, Percent",
  title = "B.4 Bank Branch Visits by Bank Account Ownership and Household Characteristics, 2025",
  heads = "Visited a Bank Branch")

fdic25_table(h, paste0("bint", 1:4),
  sheet = "B.5", rowset = "appendix", extra = "prev", univ = "hunbnk == 1",
  subtitle = "Unbanked Households, Row Percent",
  title = "B.5 Interest in Having a Bank Account by Previous Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Very Interested", "Somewhat Interested", "Not Very Interested", "Not at All Interested"))

# C tables: columns follow the published order, which is not the FDIC code order
fdic25_table(h, paste0("kmm", c(1, 2, 4, 3, 5, 6)),
  sheet = "C.1", rowset = "appendix", extra = c("bao", "bota"), subtitle = "All Households, Row Percent",
  title = "C.1 How Households Stored Most Money Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025",
  heads = c("Bank Account", "Brokerage Account", "Cash", "Alternative Transaction Account", "Other", "Did Not Store Money"))

fdic25_table(h, paste0("inc", c(1, 3, 4, 2, 5, 6)),
  sheet = "C.2", rowset = "appendix", extra = c("bao", "bota"), subtitle = "All Households, Row Percent",
  title = "C.2 How Households Received Most Income Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025",
  heads = c("Direct Deposit: Bank Account", "Paper Check or Money Order", "Cash",
            "Direct Deposit: Alternative Transaction Account", "Other", "Did Not Receive Income"))

fdic25_table(h, paste0("pay", c(1, 2, 6, 4, 3, 5, 7, 8)),
  sheet = "C.3", rowset = "appendix", extra = c("bao", "bota"), subtitle = "All Households, Row Percent",
  title = "C.3 How Households Paid Most Bills Last Month by Ownership of Bank Accounts and Alternative Transaction Accounts and by Household Characteristics, 2025",
  heads = c("Bank Account", "Credit Card", "Cash", "Nonbank Money Order", "Alternative Transaction Account",
            "Nonbank Money Transfer Service", "Other", "Did Not Pay Bills"))

fdic25_table(h, paste0("core", 1:3),
  sheet = "C.4", rowset = "appendix", subtitle = "All Households, Row Percent",
  title = "C.4 Core Banking Type by Household Characteristics, 2025",
  heads = c("Bank-Primary", "Multi-Channel", "Unbanked"))

fdic25_table(h, credit_vars,
  sheet = "D.1", rowset = "appendix", extra = "bao", subtitle = "All Households, Percent",
  title = "D.1 Use of Traditional Credit Products by Bank Account Ownership and Household Characteristics, 2025",
  heads = credit_heads)

# "Any Alternative to Traditional Credit" is huse12afscv3 (huse12afscv4 does NOT match the published column)
fdic25_table(h, c("huse12rto_b", "huse12pdl_b", "huse12pwn_b", "huse12atl_b", "huse12ralv2_b", "huse12afscv3_b"),
  sheet = "D.4", rowset = "appendix", extra = "bao", subtitle = "All Households, Percent",
  title = "D.4 Use of Alternatives to Traditional Credit by Bank Account Ownership and Household Characteristics, 2025",
  heads = c("Rent-to-Own Service", "Payday Loan", "Pawn Shop Loan", "Auto Title Loan",
            "Tax Refund Anticipation Loan", "Any Alternative to Traditional Credit"))
rm(h); invisible(gc())


#==============================================================================
# PART B: MULTI-YEAR APPENDIX TABLES (2021, 2023, 2025, single-year replicate weights)
#==============================================================================
m <- readRDS(file.path(path_work, "hh2021_2025_race.rds"))
m[, unbanked   := fifelse(hunbnk %in% c(1, 2), as.numeric(hunbnk == 1), NA_real_)]           # A.2
m[, smartphone := fifelse(hsmphonev2 %in% c(1, 2), as.numeric(hsmphonev2 == 1), NA_real_)]   # A.7 (not asked in 2021)

# A.1: distribution of household characteristics by year (no "All" row)
fdic25_dist(m, sheet = "A.1", rowset = "appendix", subtitle = "All Households, Column Percent",
  title = "A.1 Distributions of Household Characteristics, 2021–2025",
  colconds = c("hryear4==2021", "hryear4==2023", "hryear4==2025"), heads = c("2021", "2023", "2025"))

# A.2: unbanked rates, 2021-2025, with 2025 CI and the 2025-2023 difference
fdic25_trend(m, "unbanked", c(2021, 2023, 2025), sheet = "A.2", rowset = "appendix",
  subtitle = "All Households, Percent",
  title = "A.2 Unbanked Rates by Household Characteristics, 2021–2025")

# A.7: smartphone access, 2023-2025, with bank account ownership rows
fdic25_trend(m, "smartphone", c(2023, 2025), sheet = "A.7", rowset = "appendix", extra = "bao",
  subtitle = "All Households, Percent",
  title = "A.7 Smartphone Access by Bank Account Ownership and Household Characteristics, 2023–2025")

saveWorkbook(wb, xlfile, overwrite = TRUE)
cat("Done. All tables written to", xlfile, "\n")
