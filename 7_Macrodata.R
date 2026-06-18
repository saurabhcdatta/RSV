# =============================================================================
# Macro-indicators workbook: CREATE if missing, otherwise REFRESH in place
# -----------------------------------------------------------------------------
# Sheets:  "Menu"  "1- CPI"  "2- Interest Rate"  "3- HPI Nat"  "4- HPI State"
#
# Sources (all public, no API key required):
#   CPI            FRED series CPIAUCNS   (identical to BLS CUUR0000SA0, CPI-U, NSA)
#   3-Month T-Bill FRED series TB3MS
#   HPI national   FHFA hpi_po_us_and_census.txt  (purchase-only, quarterly)
#   HPI by state   FHFA hpi_po_state.txt          (purchase-only, quarterly; incl. Warning)
#
# Behaviour:
#   - If wb_path does NOT exist  -> a new .xlsx is built (Menu + 4 data tables).
#   - If wb_path DOES exist      -> a dated backup is written, then each data
#     table is refreshed in place so the Menu sheet, hyperlinks, column widths,
#     frozen header and table styling are preserved.
#   Either way each sheet is a full refresh from source, so FHFA's quarterly
#   revisions to prior periods are captured (an append-only paste would miss them).
#
# NOTE: all workbook edits use openxlsx2's in-place R6 methods (wb$add_worksheet(),
# wb$add_data_table(), ...) which mutate the object directly. Do NOT switch these
# back to the wb_*() functional wrappers without reassigning their return value.
# =============================================================================

# ---- Packages ---------------------------------------------------------------
# install.packages(c("openxlsx2", "readr", "dplyr", "tidyr", "lubridate"))
library(openxlsx2)
library(readr)
library(dplyr)
library(tidyr)
library(lubridate)

options(timeout = 300)

# ---- Config -----------------------------------------------------------------
wb_path <- "/Users/saurabhdatta/Documents/Economic_Data.xlsx"   # <-- SET THIS

# Earliest period kept in each sheet (defaults match the original workbook).
cpi_start_year   <- 1989
rate_start_ym    <- "1986-01"
hpi_nat_start_yr <- 1991
hpi_st_start_yr  <- 2000        # set to 1991 for the full FHFA state history

# Excel table style per sheet (used on create, and re-applied on refresh).
# Click a table in Excel -> "Table Design" to read the exact style name.
tbl_style <- c(
  "1- CPI"           = "TableStyleMedium2",
  "2- Interest Rate" = "TableStyleMedium2",
  "3- HPI Nat"       = "TableStyleMedium4",
  "4- HPI State"     = "TableStyleMedium2"
)

fred_csv_tmpl  <- "https://fred.stlouisfed.org/graph/fredgraph.csv?id=%s"
fhfa_nat_txt   <- "https://www.fhfa.gov/hpi/download/quarterly_datasets/hpi_po_us_and_census.txt"
fhfa_state_txt <- "https://www.fhfa.gov/hpi/download/quarterly_datasets/hpi_po_state.txt"

# ---- Download helper --------------------------------------------------------
# macOS/Linux use libcurl by default and need no extra setup. Behind a corporate
# proxy (e.g. on Windows) either set Sys.setenv(https_proxy = "http://host:port")
# or add method = "wininet" to the download.file() call below.
download_tmp <- function(url, ext) {
  tmp <- tempfile(fileext = ext)
  utils::download.file(url, tmp, mode = "wb", quiet = TRUE)
  tmp
}

read_fred <- function(series_id) {
  df <- read_csv(download_tmp(sprintf(fred_csv_tmpl, series_id), ".csv"),
                 show_col_types = FALSE, progress = FALSE)
  names(df)[1:2] <- c("date", "value")          # header is observation_date,<ID>
  df %>%
    mutate(date  = as.Date(date),
           value = suppressWarnings(as.numeric(value))) %>%
    filter(!is.na(value))
}

# ---- 1. CPI  (wide: Year | m1 ... m12) -------------------------------------
get_cpi <- function() {
  read_fred("CPIAUCNS") %>%
    transmute(Year = year(date), m = paste0("m", month(date)), value) %>%
    filter(Year >= cpi_start_year) %>%
    pivot_wider(names_from = m, values_from = value) %>%
    select(Year, all_of(paste0("m", 1:12))) %>%   # incomplete current year -> trailing blanks
    arrange(Year)
}

# ---- 2. 3-Month T-Bill  (long: YearMonth | Interest_Rate) ------------------
get_rate <- function() {
  read_fred("TB3MS") %>%
    transmute(YearMonth = format(date, "%Y-%m"),  # kept as TEXT, never a date serial
              Interest_Rate = value) %>%
    filter(YearMonth >= rate_start_ym) %>%
    arrange(YearMonth)
}

# ---- 3. HPI national (division year qtr index_po_nsa index_po_sa) ----------
get_hpi_nat <- function() {
  read_table(download_tmp(fhfa_nat_txt, ".txt"), show_col_types = FALSE, progress = FALSE) %>%
    transmute(division = as.character(division),
              year = as.integer(year),
              qtr  = as.integer(qtr),
              index_po_not_seasonally_adjusted = round(as.numeric(index_po_not_seasonally_adjusted), 2),
              index_po_seasonally_adjusted     = round(as.numeric(index_po_seasonally_adjusted), 2)) %>%
    filter(division == "USA", year >= hpi_nat_start_yr) %>%
    arrange(year, qtr)
}

# ---- 4. HPI by state (state yr qtr index_nsa index_sa Warning) -------------
# The Warning field is quoted in the source (contains spaces), so parse line by
# line: first five whitespace tokens, then the remainder is the (optional) note.
get_hpi_state <- function() {
  raw <- readLines(download_tmp(fhfa_state_txt, ".txt"), warn = FALSE)
  raw <- raw[nzchar(trimws(raw))][-1L]            # drop blank lines + header
  pat <- "^\\s*(\\S+)\\s+(\\d{4})\\s+([1-4])\\s+(\\S+)\\s+(\\S+)\\s*(.*)$"
  mm  <- regmatches(raw, regexec(pat, raw))
  mm  <- mm[lengths(mm) == 7L]
  g   <- function(i) vapply(mm, `[`, character(1), i)
  tibble(
    state     = g(2),
    yr        = as.integer(g(3)),
    qtr       = as.integer(g(4)),
    index_nsa = round(suppressWarnings(as.numeric(g(5))), 2),
    index_sa  = round(suppressWarnings(as.numeric(g(6))), 2),
    Warning   = gsub('^"|"$', "", trimws(g(7)))   # strip surrounding quotes
  ) %>%
    filter(!is.na(index_nsa), yr >= hpi_st_start_yr) %>%
    arrange(state, yr, qtr)
}

# ---- Menu sheet text (written only when the workbook is created) -----------
menu_text <- function() c(
  "ECONOMIC INDICATORS - auto-updated workbook",
  "",
  paste0("Last refreshed: ", format(Sys.time(), "%Y-%m-%d %H:%M")),
  "Refreshed by update_workbook.R (R + openxlsx2). Do not edit the data sheets by",
  "hand - rerun the script. Column names, number formats and table structure are",
  "preserved across runs.",
  "",
  "SHEETS & SOURCES",
  "1- CPI            CPI-U, all items, U.S. city average, NSA (monthly).",
  "                  FRED CPIAUCNS  (= BLS CUUR0000SA0).",
  "                  https://fred.stlouisfed.org/series/CPIAUCNS",
  "",
  "2- Interest Rate  3-Month Treasury Bill, secondary market rate (monthly).",
  "                  FRED TB3MS.   https://fred.stlouisfed.org/series/TB3MS",
  "",
  "3- HPI Nat        FHFA Purchase-Only HPI, U.S. (quarterly, NSA & SA).",
  "                  https://www.fhfa.gov/hpi/download/quarterly_datasets/hpi_po_us_and_census.txt",
  "",
  "4- HPI State      FHFA Purchase-Only HPI by state (quarterly, NSA & SA).",
  "                  https://www.fhfa.gov/hpi/download/quarterly_datasets/hpi_po_state.txt"
)

# ---- Static reference: state abbreviation / FIPS / name crosswalk ----------
# Mirrors the hidden "i- state_abr_map" sheet. Used ONLY when building a new
# workbook; on refresh of an existing file this sheet is left untouched and
# preserved as-is (openxlsx2 keeps hidden sheets and their hidden state).
# Confirmed rows (50 states + DC + GU) are below. If your original also lists
# other territories, add them here: PR 72, VI 78, MP 69, AS 60.
state_xwalk <- tibble::tribble(
  ~state_abr, ~state_fips, ~state,
  "AK",  2L, "Alaska",        "AL",  1L, "Alabama",       "AR",  5L, "Arkansas",
  "AZ",  4L, "Arizona",       "CA",  6L, "California",     "CO",  8L, "Colorado",
  "CT",  9L, "Connecticut",   "DC", 11L, "District of Columbia", "DE", 10L, "Delaware",
  "FL", 12L, "Florida",       "GA", 13L, "Georgia",        "GU", 66L, "Guam",
  "HI", 15L, "Hawaii",        "IA", 19L, "Iowa",           "ID", 16L, "Idaho",
  "IL", 17L, "Illinois",      "IN", 18L, "Indiana",        "KS", 20L, "Kansas",
  "KY", 21L, "Kentucky",      "LA", 22L, "Louisiana",      "MA", 25L, "Massachusetts",
  "MD", 24L, "Maryland",      "ME", 23L, "Maine",          "MI", 26L, "Michigan",
  "MN", 27L, "Minnesota",     "MO", 29L, "Missouri",       "MS", 28L, "Mississippi",
  "MT", 30L, "Montana",       "NC", 37L, "North Carolina", "ND", 38L, "North Dakota",
  "NE", 31L, "Nebraska",      "NH", 33L, "New Hampshire",  "NJ", 34L, "New Jersey",
  "NM", 35L, "New Mexico",    "NV", 32L, "Nevada",         "NY", 36L, "New York",
  "OH", 39L, "Ohio",          "OK", 40L, "Oklahoma",       "OR", 41L, "Oregon",
  "PA", 42L, "Pennsylvania",  "RI", 44L, "Rhode Island",   "SC", 45L, "South Carolina",
  "SD", 46L, "South Dakota",  "TN", 47L, "Tennessee",      "TX", 48L, "Texas",
  "UT", 49L, "Utah",          "VA", 51L, "Virginia",       "VT", 50L, "Vermont",
  "WA", 53L, "Washington",    "WI", 55L, "Wisconsin",      "WV", 54L, "West Virginia",
  "WY", 56L, "Wyoming"
)

# ---- Workbook helpers (all mutations via in-place R6 methods) --------------
sheet_names <- function(wb) {
  out <- tryCatch(wb$get_sheet_names(), error = function(e) NULL)
  if (is.null(out)) out <- tryCatch(wb$sheet_names, error = function(e) NULL)
  unname(if (is.null(out)) character(0) else out)
}

existing_table_name <- function(wb, sheet) {
  tabs <- tryCatch(wb$get_tables(sheet = sheet), error = function(e) NULL)
  if (is.null(tabs)) return(NA_character_)
  nms <- if (is.data.frame(tabs)) tabs$tab_name else as.character(tabs)
  nms <- nms[!is.na(nms) & nzchar(nms)]
  if (length(nms)) nms[1] else NA_character_
}

# Drop any existing table on the sheet, overwrite the data, re-add the table.
refresh_sheet <- function(wb, sheet, data, fallback_name) {
  orig <- existing_table_name(wb, sheet)
  tabs <- tryCatch(wb$get_tables(sheet = sheet), error = function(e) NULL)
  if (!is.null(tabs)) {
    nms <- if (is.data.frame(tabs)) tabs$tab_name else as.character(tabs)
    for (nm in nms[!is.na(nms) & nzchar(nms)]) {
      try(wb$remove_tables(sheet = sheet, table = nm), silent = TRUE)
    }
  }
  nm <- if (!is.na(orig)) orig else fallback_name   # reuse original name if present
  wb$add_data_table(
    sheet = sheet, x = data, dims = "A1",
    table_name  = nm,
    table_style = unname(tbl_style[sheet]),
    with_filter = TRUE,
    na.strings  = ""
  )
  invisible(wb)
}

# ---- Run --------------------------------------------------------------------
# Pull everything first, so a source outage fails before any file is touched.
datasets <- list(
  "1- CPI"           = get_cpi(),
  "2- Interest Rate" = get_rate(),
  "3- HPI Nat"       = get_hpi_nat(),
  "4- HPI State"     = get_hpi_state()
)

fallbacks <- c("1- CPI" = "tbl_CPI", "2- Interest Rate" = "tbl_Interest_Rate",
               "3- HPI Nat" = "tbl_HPI_Nat", "4- HPI State" = "tbl_HPI_State")

created <- !file.exists(wb_path)

if (created) {
  out_dir <- dirname(wb_path)
  if (!dir.exists(out_dir)) { dir.create(out_dir, recursive = TRUE); message("Created directory: ", out_dir) }
  wb <- wb_workbook()
  wb$add_worksheet("Menu")
  wb$add_data(sheet = "Menu",
              x = data.frame(menu = menu_text(), stringsAsFactors = FALSE),
              col_names = FALSE, dims = "A1")
  # hidden reference crosswalk, kept as the 2nd tab to match the original workbook
  wb$add_worksheet("i- state_abr_map")
  wb$add_data(sheet = "i- state_abr_map", x = state_xwalk, col_names = TRUE, dims = "A1")
  try(wb$set_col_widths("i- state_abr_map", cols = 1:3, widths = "auto"), silent = TRUE)
  try(wb$set_sheet_visibility(sheet = "i- state_abr_map", visible = FALSE), silent = TRUE)
  for (s in names(datasets)) wb$add_worksheet(s)
  message("Creating new workbook: ", wb_path)
} else {
  backup <- sub("\\.xlsx$", sprintf("_backup_%s.xlsx", format(Sys.time(), "%Y%m%d_%H%M%S")), wb_path)
  file.copy(wb_path, backup)
  message("Backup written: ", backup)
  wb <- wb_load(wb_path)
}

for (sheet in names(datasets)) {
  if (!(sheet %in% sheet_names(wb))) wb$add_worksheet(sheet)
  refresh_sheet(wb, sheet, datasets[[sheet]], fallbacks[[sheet]])
  if (created) {
    try(wb$set_col_widths(sheet, cols = seq_len(ncol(datasets[[sheet]])), widths = "auto"), silent = TRUE)
    try(wb$freeze_pane(sheet, first_active_row = 2), silent = TRUE)
  }
  d <- datasets[[sheet]]
  message(sprintf("  %-16s %5d rows (latest: %s)", sheet, nrow(d),
                  paste(utils::tail(d, 1)[1, seq_len(min(3, ncol(d)))], collapse = " ")))
}

wb$save(wb_path, overwrite = TRUE)
message(if (created) "Created: " else "Updated: ", wb_path)
