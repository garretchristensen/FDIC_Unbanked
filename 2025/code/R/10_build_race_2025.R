#==============================================================================
# 10_build_race_2025.R   (R version of Stata/10_build_race_2025.do)
#
# PURPOSE
#   The FDIC's 2025 household-level analysis file leaves race/ethnicity blank:
#   praceeth, praceeth2 and praceeth3 are empty for every 2025 household.
#   This script restores them by following the FDIC/Census instructions:
#     1. Load the FDIC household-level analysis file.
#     2. Load the Census Bureau's raw person-level Supplement file.
#     3. Merge on QSTNUM (household id) + OCCURNUM (person id), which picks
#        out the person whose characteristics FDIC uses for the household
#        (the householder).
#     4. Recode that person's PTDTRACE (race) and PEHSPNON (Hispanic origin)
#        exactly as FDIC's own source code (ProcessRawDataVariableCreationFunction.R)
#        did for every survey through 2023.
#
#   SELFTEST rebuilds 2023 race the same way and stops unless it is identical
#   to FDIC's published 2023 variables (29,483 of 29,483 households agree).
#
# OUTPUTS (written to 2025/data/)
#   hh2025_race.rds        2025 single-year file (with its 160 replicate
#                          weights) plus praceeth, praceeth2, praceeth3
#   hh2021_2025_race.rds   2021, 2023 and 2025 households with the
#                          characteristics, trend-table outcomes, race, and
#                          single-year replicate weights (Appendix A.1, A.2, A.7)
#
# INPUT FILES (save in 2025/data/fdic_raw and 2025/data/census_raw)
#   FDIC: https://www.fdic.gov/household-survey/data-downloads-and-resources
#     hh2025_analys.csv        single-year (2025) analysis file with replicate weights
#     hh_multiyear_analys.csv  multi-year analysis file (no replicate weights)
#     single_yr_rep.csv        single-year replicate weights for every survey year
#   Census: https://www.census.gov/data/datasets/time-series/demo/cps/cps-supp_cps-repwgt/cps-banked.html
#     jun25pub.csv             June 2025 Supplement person file
#     jun23pub.csv             June 2023 Supplement person file (self-test only)
#
# The Census "sponsor" file FDIC used differs from the public file only in
# seven county/metro variables; we take only PTDTRACE and PEHSPNON from it.
#
# Run from the repo root (FDIC_Unbanked):  Rscript 2025/code/R/10_build_race_2025.R
# Packages: data.table
# Garret Christensen, December 2026
#==============================================================================

library(data.table)

#------------------------------------------------------------------------------
# SETTINGS
# Each setting is only assigned if it does not already exist, so you can
# override it before source()-ing this file (e.g. path_census25 <- "...").
#------------------------------------------------------------------------------
if (!exists("path_fdicraw"))   path_fdicraw   <- "2025/data/fdic_raw"                    # FDIC downloads
if (!exists("path_censusraw")) path_censusraw <- "2025/data/census_raw"                  # Census downloads
if (!exists("path_work"))      path_work      <- "2025/data"                             # .rds files written here
if (!exists("path_census25"))  path_census25  <- file.path(path_censusraw, "jun25pub.csv")  # June 2025 person file
if (!exists("path_census23"))  path_census23  <- file.path(path_censusraw, "jun23pub.csv")  # June 2023 (self-test)
if (!exists("SELFTEST"))       SELFTEST       <- TRUE   # FALSE skips the 2023 check (needs jun23pub.csv)

# Variables kept in the multi-year trend file (only what the trend tables use)
trendvars <- c("hryear4", "qstnum", "occurnum", "hsupresp", "hhsupwgt", "hunbnk", "hsmphonev2",
               "hhincomerel", "hhincome", "peducgrp", "pagegrp", "pdisabl_age25to64", "pempstat",
               "hhtenure", "hhtype", "pnativ", "gtmetsta", "gereg", "praceeth", "praceeth2", "praceeth3")


#------------------------------------------------------------------------------
# race_recode(): build praceeth, praceeth2, praceeth3 from ptdtrace/pehspnon.
#
# fcase() returns the FIRST category whose condition is TRUE, which is how
# the CASE statements in FDIC's R/SQL code work.
#
# CPS codes: PEHSPNON 1 = Hispanic, 2 = Non-Hispanic.
#            PTDTRACE 1 = White only, 2 = Black only, 3 = AIAN only,
#            4 = Asian only, 5 = NHOPI only, 6-26 = multiracial combinations.
#
# Returns a data.table with the three new columns (one row per input row).
#------------------------------------------------------------------------------
race_recode <- function(ptdtrace, pehspnon) {
  black_any <- c(2, 6, 10, 11, 12, 16, 17, 18, 22, 23)   # every CPS race combination that includes Black
  asian_any <- c(4, 8, 13, 15, 19, 21, 24)               # combinations with Asian (Black combos already taken)
  aian_any  <- c(3, 7, 14, 20)                           # remaining combinations with AIAN
  nhopi_any <- c(5, 9)                                   # NHOPI alone or with White

  # praceeth: "previous definition" (Black alone or in combination, even if Hispanic)
  r1 <- fcase(ptdtrace %in% black_any, 1L,
              pehspnon == 1,           2L,   # Hispanic, not Black
              ptdtrace %in% asian_any, 3L,
              ptdtrace %in% aian_any,  4L,
              ptdtrace %in% nhopi_any, 5L,
              ptdtrace == 1,           6L,   # White alone, non-Hispanic
              default = 7L)                  # Other

  # praceeth2: previous definition, less detail
  r2 <- fcase(ptdtrace %in% black_any, 1L,   # Black, any combination
              pehspnon == 1,           2L,   # Hispanic
              ptdtrace %in% asian_any, 3L,   # Asian, any combination
              ptdtrace == 1,           4L,   # White alone
              default = 5L)                  # Other

  # praceeth3: the definition in the 2023 report's tables.
  # Hispanic of any race; every other group is non-Hispanic single race;
  # non-Hispanic multiracial = "Two or More Races"
  r3 <- fcase(ptdtrace == 2 & pehspnon == 2, 1L,   # Black alone
              pehspnon == 1,                 2L,   # Hispanic, any race
              ptdtrace == 4 & pehspnon == 2, 3L,   # Asian alone
              ptdtrace == 3 & pehspnon == 2, 4L,   # AIAN alone
              ptdtrace == 5 & pehspnon == 2, 5L,   # NHOPI alone
              ptdtrace == 1 & pehspnon == 2, 6L,   # White alone
              default = 7L)                        # Two or more races

  # FDIC's CASE has no missing-value branch, so an unmatched household would
  # land in "Other". Keep those missing so they drop out of race rows only.
  miss <- is.na(ptdtrace) | is.na(pehspnon)
  r1[miss] <- NA_integer_; r2[miss] <- NA_integer_; r3[miss] <- NA_integer_

  data.table(praceeth = r1, praceeth2 = r2, praceeth3 = r3)
}

# Value labels (FDIC data dictionary), used for the printed checks below
lab_praceeth3 <- c("Black", "Hispanic", "Asian", "American Indian or Alaska Native",
                   "Native Hawaiian or Other Pacific Islander", "White", "Two or More Races")


#------------------------------------------------------------------------------
# load_person(): read a Census Supplement person CSV, keeping only the merge
# keys and the two race items (column names lower-cased to match FDIC's).
#------------------------------------------------------------------------------
load_person <- function(csvfile) {
  hdr  <- names(fread(csvfile, nrows = 0))                                     # Census names are upper case
  want <- c("qstnum", "occurnum", "ptdtrace", "pehspnon")
  p    <- fread(csvfile, select = hdr[tolower(hdr) %in% want])                # read only these 4 columns
  setnames(p, tolower(names(p)))
  stopifnot(uniqueN(p, by = c("qstnum", "occurnum")) == nrow(p))              # keys must be unique
  # -1 = not in universe (non-interview records); interviewed householders always have valid codes
  p[ptdtrace < 1, ptdtrace := NA]
  p[pehspnon < 1, pehspnon := NA]
  p
}


#==============================================================================
# STEP 1: Slim copy of the FDIC multi-year file (2021, 2023, 2025)
#==============================================================================
cat("Reading multi-year file...\n")
multi <- fread(file.path(path_fdicraw, "hh_multiyear_analys.csv"), select = trendvars)
multi <- multi[hsupresp == 1 & hryear4 %in% c(2021, 2023, 2025)]       # Supplement respondents in trend years


#==============================================================================
# STEP 2 (optional): SELF-TEST on 2023
#==============================================================================
if (SELFTEST) {
  p23 <- load_person(path_census23)
  h23 <- multi[hryear4 == 2023, .(qstnum, occurnum, praceeth, praceeth2, praceeth3)]
  m   <- merge(h23, p23, by = c("qstnum", "occurnum"), all.x = TRUE)      # same merge as for 2025
  stopifnot(!anyNA(m$ptdtrace))                                         # every 2023 household matched
  chk <- race_recode(m$ptdtrace, m$pehspnon)
  stopifnot(identical(chk$praceeth,  as.integer(m$praceeth)),
            identical(chk$praceeth2, as.integer(m$praceeth2)),
            identical(chk$praceeth3, as.integer(m$praceeth3)))
  cat("SELF-TEST PASSED: rebuilt 2023 race/ethnicity matches FDIC for all", nrow(m), "households.\n")
  rm(p23, h23, m, chk)
}


#==============================================================================
# STEP 3: 2025 single-year file + race
#==============================================================================
p25 <- load_person(path_census25)

cat("Reading 2025 single-year file...\n")
h25 <- fread(file.path(path_fdicraw, "hh2025_analys.csv"))
h25 <- h25[hsupresp == 1]                                                # Supplement respondents only
h25[, intersect(c("praceeth", "praceeth2", "praceeth3"), names(h25)) := NULL]   # blank in 2025; rebuilt below

# Merge on household id + person id. all.x = TRUE keeps any household with no
# Census match (race missing) so every non-race row still covers all households.
h25 <- merge(h25, p25, by = c("qstnum", "occurnum"), all.x = TRUE, sort = FALSE)
n_unmatched <- sum(is.na(h25$ptdtrace))
if (n_unmatched > 0) {
  warning(n_unmatched, " FDIC households have no record in the Census person file; their race is left missing.")
} else {
  cat("All", nrow(h25), "FDIC 2025 households matched to the Census person file.\n")
}

# Rebuild the three race/ethnicity variables
h25[, c("praceeth", "praceeth2", "praceeth3") := race_recode(ptdtrace, pehspnon)]

# Quick look: weighted share of households and unbanked rate by race/ethnicity
look <- h25[, .(share_pct    = round(100 * sum(repwgt0) / sum(h25$repwgt0), 1),   # % of households
                unbanked_pct = round(100 * weighted.mean(hunbnk == 1, repwgt0), 1), # unbanked rate
                n            = .N),                                                 # sample households
            keyby = praceeth3]
look[, group := lab_praceeth3[praceeth3]]                                           # NA label for unmatched
print(look)

saveRDS(h25, file.path(path_work, "hh2025_race.rds"))


#==============================================================================
# STEP 4: Multi-year trend file (2021, 2023, 2025) with race and single-year
#         replicate weights
#   - 2021 and 2023 race come straight from FDIC's multi-year file.
#   - 2025 race (blank there) is filled in from STEP 3.
#   - Single-year replicate weights are what FDIC uses for each year and for
#     year-to-year differences. The five-year files (hhrep21_25.csv) are for
#     pooled five-year estimates and do NOT reproduce Appendix A.2.
#==============================================================================
# Fill in 2025 race by joining on the household/person keys (2025 rows only)
multi[h25[, .(hryear4, qstnum, occurnum, praceeth, praceeth2, praceeth3)],
      on = c("hryear4", "qstnum", "occurnum"),
      `:=`(praceeth = i.praceeth, praceeth2 = i.praceeth2, praceeth3 = i.praceeth3)]
stopifnot(nrow(multi[hryear4 == 2025]) == nrow(h25))     # same 2025 households in both FDIC files

# Single-year replicate weights for the three trend years
cat("Reading single-year replicate weights...\n")
rep <- fread(file.path(path_fdicraw, "single_yr_rep.csv"))
rep <- rep[hryear4 %in% c(2021, 2023, 2025), c("hryear4", "qstnum", paste0("repwgt", 0:160)), with = FALSE]
stopifnot(uniqueN(rep, by = c("hryear4", "qstnum")) == nrow(rep))   # one row per household-year

multi <- merge(multi, rep, by = c("hryear4", "qstnum"), all.x = TRUE)
stopifnot(!anyNA(multi$repwgt0))                                   # every household has weights

# Check that race is filled in for every year
print(dcast(multi[, .N, by = .(hryear4, praceeth3)], praceeth3 ~ hryear4, value.var = "N"))

saveRDS(multi, file.path(path_work, "hh2021_2025_race.rds"))
cat("Done:", file.path(path_work, "hh2025_race.rds"), "and", file.path(path_work, "hh2021_2025_race.rds"), "\n")
