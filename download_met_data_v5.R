##........................................................................................
## MET ÉIREANN | DOWNLOAD AND PROCESS HISTORICAL WEATHER DATA IN R ----
##........................................................................................

# Author       Dr. Benjamin Macartan
# Version      5.1.0 | Standalone teaching and research script
# Data         https://www.met.ie/climate/available-data/historical-data
# Data attribution (applies to the data only)
# Copyright Met Éireann
# https://www.met.ie/
# Creative Commons Attribution 4.0 International (CC BY 4.0)
# https://creativecommons.org/licenses/by/4.0/
# https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf
# Met Éireann accepts no liability for data errors, omissions, availability or loss or damage arising from use.
# Irish Climate Data filtered and reformatted observations, standardised dates and added derived fields and metadata. Source indicator columns were omitted.
# The station directory adapts Met Éireann records. Names and availability flags were standardised and metadata notes added.
# Keep the source credit, licence, disclaimer and modification history when sharing. Identify any further changes.
# R version    4.1 or later
#
# GETTING STARTED IN RSTUDIO
# 1. Open this .R file with File > Open File. Use UTF-8 if prompted.
# 2. Install missing packages using the commented line in Section 1.
# 3. Click Source once to load all definitions. No other R file is needed.
# 4. In Section 10, select a complete example and press Ctrl+Enter (Cmd+Enter on Mac).
#    Alternatively, set RUN_EXAMPLES to TRUE below, then click Source again.
# 5. Set SAVE_EXCEL to TRUE as well to save the example workbooks.
#    Change OUTPUT_DIR below to choose a different folder.
#
# RStudio's document outline lists all sections. Source the entire file first
# because download_met_data() uses the helpers, dictionary and station list below.

##........................................................................................
## 1. Packages and settings ----
##........................................................................................

# Run this line once if the packages are missing. Remove the initial # first.
# install.packages(c("httr2", "writexl"), repos = "https://cloud.r-project.org")

# httr2 downloads the catalogue and weather CSV. writexl creates Excel workbooks.
# The functions use package::function() so library() calls are unnecessary.
# Date handling, sorting, filtering and quality calculations use base R.

if (getRversion() < "4.1.0") stop("Please use R 4.1 or later.")
if (!requireNamespace("httr2", quietly = TRUE))
  message('To download weather data, run install.packages("httr2").')
if (!requireNamespace("writexl", quietly = TRUE))
  message('For Excel export, run install.packages("writexl").')

# Minute archives require both dates. Optional start_time and end_time are inclusive UTC HH:MM.
# x <- download_met_data("10min", "2026-11-01", "2026-11-01", station = 1775, end_time = "00:50")
RUN_EXAMPLES <- FALSE
SAVE_EXCEL   <- FALSE
OUTPUT_DIR   <- getwd()

##........................................................................................
## 2. How the function works ----
##........................................................................................

# The function checks the station and frequency, downloads a fresh CSV, finds
# the header, parses the dates, filters the observations and sorts them by time.
# The station list is cached in memory. An embedded list is available if GitHub
# cannot be reached. Weather observations still require an internet connection.
#
# Argument       Default    Purpose
# timeline       "hourly"   Choose "1min", "10min", "hourly", "daily" or "monthly".
# start_date     NULL       First date as YYYY-MM-DD or a Date object.
# end_date       NULL       Last date as YYYY-MM-DD or a Date object.
# station        "1775"     Met Éireann ID. Johnstown Castle is in County Wexford.
# timeout_sec    60         Time allowed for each network attempt in seconds.
# max_retries    3          Maximum attempts including the first.
# refresh_cache  FALSE      Refresh the station catalogue from GitHub.
# verbose        TRUE       Show progress and a completion summary.
# variables      NULL       Keep all measurements or specify a character vector.
# quality_check  TRUE       Calculate completeness, duplicates and gaps.
# export_excel   NULL       Supply a new .xlsx path to export during download.
#
# The function returns a data frame. Its attributes contain the variable
# dictionary, quality report and metadata. Save the original with saveRDS()
# before changing observations. The reports do not update after manual edits.
#
# Dates are inclusive in UTC. Monthly data represent whole overlapping months.
# Days ranks observed dates. A missing day does not advance this rank.
# Time columns are added automatically. Use only measurement names in variables.
# The lists below describe possible fields. Each station supplies a subset.

##........................................................................................
## 3. Hourly variables and units ----
##........................................................................................

# Timestamp   Date and time                                    UTC
# Date        Calendar date (month start for monthly data)     YYYY-MM-DD
# Hour        Hour of day in UTC                               0 to 23
# Days        Sequential rank of observed dates                index
# rain        Precipitation amount                             mm
# temp        Air temperature                                  °C
# wetb        Wet bulb temperature                             °C
# dewpt       Dew point temperature                            °C
# vappr       Vapour pressure                                  hPa
# rhum        Relative humidity                                %
# msl         Mean sea level pressure                          hPa
# wdsp        Mean wind speed                                  kt
# wddir       Predominant wind direction                       degrees
# ww          Present weather                                  SYNOP code
# w           Past weather                                     SYNOP code
# sun         Sunshine duration                                hours
# vis         Horizontal visibility                            m
# clht        Cloud ceiling height (999 can denote no cloud ceiling, check source) 100s of feet
# clamt       Cloud amount                                     oktas

# ww and w are categorical codes. Do not average them as physical quantities.
# Check the source definition of special values such as 999 for cloud height.

##........................................................................................
## 4. Daily variables and units ----
##........................................................................................

# Date        Calendar date (month start for monthly data)     YYYY-MM-DD
# Days        Sequential rank of observed dates                index
# rain        Precipitation amount                             mm
# maxtp       Maximum air temperature                          °C
# mintp       Minimum air temperature                          °C
# gmin        Grass minimum temperature                        °C
# soil        Mean soil temperature at 10 cm depth             °C
# cbl         CBL pressure                                hPa
# wdsp        Mean wind speed                                  kt
# hm          Highest 10-minute mean wind speed                kt
# ddhm        Wind direction at the highest 10-minute mean speed degrees
# hg          Highest wind gust                                kt
# sun         Sunshine duration                                hours
# pe          Potential evapotranspiration                     mm
# evap        Evaporation                                      mm
# smd_wd      Soil moisture deficit, well-drained soil         mm
# smd_md      Soil moisture deficit, moderately drained soil   mm
# smd_pd      Soil moisture deficit, poorly drained soil       mm
# glorad      Global radiation                                 J cm⁻²
# g_rad       Global radiation                                 J cm⁻²
# dos         Depth of snow                                    Check source

# Some files use g_rad instead of glorad. Check the station notes for snow units.

##........................................................................................
## 5. Monthly variables and units ----
##........................................................................................

# Date        Calendar date (month start for monthly data)     YYYY-MM-DD
# year        Calendar year                                    year
# month       Month number                                     1 to 12
# rain        Precipitation amount                             mm
# meant       Mean air temperature                             °C
# maxtp       Maximum air temperature                          °C
# mintp       Minimum air temperature                          °C
# mnmax       Mean daily maximum air temperature               °C
# mnmin       Mean daily minimum air temperature               °C
# gmin        Grass minimum temperature                        °C
# wdsp        Mean wind speed                                  kt
# mxgt        Highest wind gust                                kt
# maxgt       Highest wind gust                                kt
# sun         Sunshine duration                                hours

# Month Name is the English month label. Date is the first day of that month.
# The function accepts either gust spelling and retains the actual CSV heading.

##........................................................................................
## 6. Interpreting the Data Quality report ----
##........................................................................................

# Complete pct uses every expected period in the requested date range.
# Complete in coverage pct uses only the overlap with the station record.
# Coverage runs from the first to the last readable timestamp in the file.
# Individual sensors can have shorter measurement histories.
#
# Example: 18 measured hours out of 24 requested hours gives 75% completeness.
# If four hours preceded the station record, within-coverage completeness is 90%.
# Duplicate rows remain in the data. A time period counts at most once.
# Readings between hours do not fill gaps in whole-hour observations.
# A recorded zero counts. Blank cells and missing codes are converted to NA.
# Invalid source dates are counted across the source before date filtering.
# Source indicators are excluded. Completeness alone does not establish accuracy.

##........................................................................................
## 7. Download, station validation and data processing helpers ----
##........................................................................................

.met5_credit <- list(
  data_copyright = "Copyright Met Éireann",
  data_source_url = "https://www.met.ie/",
  data_licence = "Creative Commons Attribution 4.0 International (CC BY 4.0)",
  data_licence_url = "https://creativecommons.org/licenses/by/4.0/",
  data_licence_notice = "https://clidata.met.ie/cli/climate_data/showdata.php?action=data&file=Data_Licence.pdf",
  data_disclaimer = "Met Éireann accepts no liability for data errors, omissions, availability or loss or damage arising from use.",
  data_modifications = "Irish Climate Data filtered and reformatted observations, standardised dates and added derived fields and metadata. Source indicator columns were omitted.",
  station_modifications = "The station directory adapts Met Éireann records. Names and availability flags were standardised and metadata notes added.",
  data_reuse = "Keep the source credit, licence, disclaimer and modification history when sharing. Identify any further changes."
)
.met5_url <- "https://raw.githubusercontent.com/bsocialsites/Met_data_download/main/Met%20Stations.csv"
.met5_cache <- new.env(parent = emptyenv())

.met5_stop <- function(...) stop(..., call. = FALSE)

.met5_fetch <- function(url, path, timeout_sec, max_retries) {
  if (!requireNamespace("httr2", quietly = TRUE))
    .met5_stop("Install httr2 before downloading.")
  req <- httr2::request(url) |>
    httr2::req_user_agent("R download_met_data/5.1.0") |>
    httr2::req_timeout(timeout_sec) |>
    httr2::req_retry(max_tries = max_retries, backoff = ~ 2^.x)
  httr2::req_perform(req, path = path)
  if (!isTRUE(file.size(path) > 0)) .met5_stop("Empty response from ", url)
  invisible(path)
}

.met5_catalogue <- function(path) {
  db <- utils::read.csv(path, check.names = FALSE, colClasses = "character",
                        strip.white = TRUE, fileEncoding = "UTF-8-BOM")
  nm <- tolower(gsub("[^a-zA-Z0-9]", "", names(db)))
  nm[nm %in% c("stationnumber", "stationid")] <- "station"
  nm[nm == "stationname"] <- "name"
  keys <- c("station", "name", "county", "hourly", "daily", "monthly")
  if (!nrow(db) || !all(keys %in% nm) || anyDuplicated(nm))
    .met5_stop("Station catalogue has missing or repeated headers.")
  names(db) <- nm
  if (!"minutely" %in% nm) db$minutely <- "NO"
  db <- db[c(keys,"minutely")]
  db$minutely <- toupper(trimws(db$minutely))
  db[] <- lapply(db, trimws)
  if (anyNA(db) || any(!nzchar(db$name)) || any(!nzchar(db$county)) ||
      anyDuplicated(db$station) || any(!grepl("^[0-9]+$", db$station)))
    .met5_stop("Invalid or duplicate station details.")
  for (key in keys[4:6]) {
    db[[key]] <- toupper(db[[key]])
    if (!all(db[[key]] %in% c("YES", "NO"))) .met5_stop("Invalid availability in ", key)
  }
  db
}

.met5_stations <- function(refresh, timeout_sec, max_retries, verbose) {
  if (!refresh && !is.null(.met5_cache$db)) return(.met5_cache$db)
  path <- tempfile(fileext = ".csv")
  on.exit(unlink(path))
  if (verbose) message("Retrieving station catalogue...")
  tryCatch({
    .met5_fetch(.met5_url, path, timeout_sec, max_retries)
    db <- .met5_catalogue(path)
    attr(db, "origin") <- .met5_url
    attr(db, "retrieved") <- format(Sys.time(), tz = "UTC", usetz = TRUE)
    .met5_cache$db <- db
    db
  }, error = function(e) {
    db <- .met5_cache$db
    if (is.null(db)) {
      writeLines(.met5_backup, path, useBytes = TRUE)
      db <- .met5_catalogue(path)
      attr(db, "origin") <- "Embedded catalogue, 2026-12-23"
    }
    warning("Station lookup failed. Using ", if (is.null(.met5_cache$db)) "the embedded list" else "the previous catalogue",
            ". ", conditionMessage(e), call. = FALSE)
    db
  })
}

##........................................................................................
## Dates and source headers ----
##........................................................................................

.met5_date <- function(x, label) {
  if (is.null(x)) return(NULL)
  if (length(x) == 1L && !is.na(x)) {
    if (inherits(x, "Date") && is.finite(x)) return(x)
    if (is.character(x) && grepl("^[0-9]{4}-[0-9]{2}-[0-9]{2}$", x)) {
      d <- as.Date(x, "%Y-%m-%d")
      if (!is.na(d) && format(d, "%Y-%m-%d") == x) return(d)
    }
  }
  .met5_stop(label, " must be a single valid Date or YYYY-MM-DD string.")
}

.met5_parse <- function(raw, timeline) {
  if (timeline == "monthly") {
    m <- tolower(trimws(raw$month))
    i <- match(m, tolower(c(month.abb, month.name)))
    num <- grepl("^[0-9]{1,2}$", m)
    m <- (i - 1L) %% 12L + 1L
    m[num] <- as.integer(raw$month[num])
    ok <- grepl("^[0-9]{4}$", raw$year) & m %in% 1:12
    return(as.Date(ifelse(ok, sprintf("%s-%02d-01", raw$year, m), NA_character_),
                   format = "%Y-%m-%d"))
  }
  x <- trimws(raw$date)
  # Convert English month abbreviations without changing the user's locale.
  # Vectorised month conversion also handles upper-case abbreviations.
  parts <- substr(x, 4L, 6L)
  idx <- match(tolower(parts), tolower(month.abb))
  has_month <- !is.na(idx) & substr(x, 3L, 3L) == "-" & substr(x, 7L, 7L) == "-"
  x[has_month] <- paste0(substr(x[has_month], 1L, 3L), sprintf("%02d", idx[has_month]),
                         substring(x[has_month], 7L))
  short <- grepl("^[0-9]-[A-Za-z]{3}-", x)
  if (any(short)) {
    j <- match(tolower(substr(x[short], 3, 5)), tolower(month.abb))
    x[short] <- paste0(substr(x[short], 1, 2), sprintf("%02d", j), substring(x[short], 6))
  }
  x <- sub("^([0-9]{1,2})-([0-9]{1,2})-([0-9]{4})", "\\3-\\2-\\1", x)
  pattern <- "^[0-9]{4}-[0-9]{1,2}-[0-9]{1,2}"
  if (timeline == "daily") {
    x[!grepl(paste0(pattern, "$"), x)] <- NA_character_
    return(as.Date(x, format = "%Y-%m-%d"))
  }
  x <- sub("T", " ", x, fixed = TRUE)
  x <- sub(" ([0-9]{1,2}:[0-9]{2})$", " \\1:00", x)
  ok <- grepl(paste0(pattern, " +([01]?[0-9]|2[0-3]):[0-5][0-9]:[0-5][0-9]$"), x)
  x[!ok] <- NA_character_
  as.POSIXct(x, format = "%Y-%m-%d %H:%M:%S", tz = "UTC")
}

.met5_read <- function(path, timeline) {
  lines <- readLines(path, n = 500L, warn = FALSE, encoding = "unknown")
  token <- tolower(trimws(gsub("[\"']", "", sub(",.*", "", lines))))
  header <- match(if (timeline == "monthly") "year" else "date", token)
  if (is.na(header)) .met5_stop("No weather CSV header found in the first 500 lines.")
  x <- utils::read.csv(path, skip = header - 1L, check.names = FALSE,
                       colClasses = "character", na.strings = character(),
                       strip.white = TRUE, row.names = NULL, comment.char = "")
  if (!nrow(x)) .met5_stop("Station file contains no observations.")
  nm <- tolower(trimws(names(x)))
  drop <- startsWith(nm, "ind") | nm %in% c("igmin","imaxdy","imindy","irrd","iffhm","iddhm","iffhg")
  empty <- which(nm == "")
  for (j in empty) if (all(!nzchar(trimws(x[[j]])))) drop[j] <- TRUE
  if (anyDuplicated(nm[!drop]) || any(!nzchar(nm[!drop])))
    .met5_stop("Repeated or unnamed measurement column. Check the source file.")
  x <- x[!drop]
  names(x) <- nm[!drop]
  required <- if (timeline == "monthly") c("year","month") else "date"
  if (!all(required %in% names(x))) .met5_stop("Missing date columns.")
  list(raw = x, notes = lines[seq_len(header - 1L)])
}

##........................................................................................
## Variable definitions and quality assessment ----
##........................................................................................

.met5_variables <- function(fields, notes) {
  result <- data.frame(Variable = fields, Description = "See original station file",
                       Unit = "Unspecified", stringsAsFactors = FALSE)
  for (i in seq_along(fields)) {
    key <- fields[i]
    if (key %in% names(.met5_dict)) {
      result[i, 2:3] <- as.list(.met5_dict[[key]])
    } else {
      for (line in notes) {
        line <- trimws(gsub('"', '', line, fixed = TRUE))
        if (tolower(sub("[[:space:]:].*", "", line)) != key) next
        info <- sub("^[^[:space:]:]+[[:space:]]*:?[[:space:]]*-[[:space:]]*", "", line)
        result$Description[i] <- sub("[[:space:]]*\\([^()]+\\)$", "", info)
        if (grepl("\\([^()]+\\)$", info)) result$Unit[i] <- sub(".*\\(([^()]+)\\)$", "\\1", info)
        break
      }
    }
  }
  result
}

##........................................................................................
## Read published monthly minute archives into a temporary measurement CSV
##........................................................................................
.met5_minutes <- function(path, station, timeline, start, end, a, b, timeout, tries) {
  step <- if (timeline == "1min") 1L else 10L
  limit <- if (step == 1L) 31L else 62L
  if (is.null(start) || is.null(end) || as.numeric(end - start) >= limit)
    .met5_stop("Supply both dates and choose at most ", limit, " calendar days.")
  if (is.null(a)) a <- "00:00"
  if (is.null(b)) b <- if (step == 1L) "23:59" else "23:50"
  valid <- function(x) is.character(x) && length(x) == 1L && !is.na(x) &&
    grepl("^([01][0-9]|2[0-3]):[0-5][0-9]$", x) && as.integer(substr(x, 4, 5)) %% step == 0
  if (!valid(a) || !valid(b) || (start == end && a > b))
    .met5_stop("Choose ordered HH:MM times aligned with the selected UTC interval.")
  window <- as.POSIXct(paste(c(start, end), c(a, b)), format = "%Y-%m-%d %H:%M", tz = "UTC")
  months <- seq(as.Date(format(start, "%Y-%m-01")), as.Date(format(end, "%Y-%m-01")), by = "month")
  tags <- paste(station, format(months, "%Y_%m"), sep = "_")
  urls <- paste0("https://clidata.met.ie/cli/climate_data/showdata.php?action=download&file=mindata/mindata_", tags, ".zip")
  folder <- tempfile()
  dir.create(folder)
  on.exit(unlink(folder, recursive = TRUE))
  schema <- NULL
  for (i in seq_along(tags)) {
    archive <- file.path(folder, paste0(tags[i], ".zip"))
    .met5_fetch(urls[i], archive, timeout, tries)
    name <- paste0("data_", timeline, "_", tags[i], ".csv")
    if (!name %in% utils::unzip(archive, list = TRUE)$Name) .met5_stop("Unavailable archive member ", name)
    utils::unzip(archive, files = name, exdir = folder)
    x <- utils::read.csv(file.path(folder, name), colClasses = "character", na.strings = character(),
                         check.names = FALSE, fill = FALSE, strip.white = TRUE)
    nm <- names(x)
    if (!nrow(x) || !identical(nm[1:7], c("stno","year","month","day","hour","minute","date")) ||
        ncol(x) < 9 || ncol(x) %% 2 != 1 || any(x$stno != station)) .met5_stop("Invalid minute file ", name)
    idx <- seq(9L, ncol(x), by = 2L)
    if (!all(startsWith(nm[idx-1L], "i")) || any(startsWith(nm[idx], "i")) ||
        (!is.null(schema) && !identical(nm, schema))) .met5_stop("Unexpected minute columns in ", name)
    schema <- nm
    for (j in idx) x[[j]][x[[j-1L]] == "4"] <- ""
    utils::write.table(x[c(7L,idx)], file = path, append = i > 1L, sep = ",",
                       quote = TRUE, row.names = FALSE, col.names = i == 1L, qmethod = "double")
  }
  list(url = paste(urls, collapse = " | "), window = window)
}

.met5_position <- function(x, timeline) {
  if (timeline %in% c("1min","10min")) return(floor(as.numeric(x) / if (timeline == "1min") 60 else 600))
  switch(timeline,
    hourly = floor(as.numeric(x) / 3600),
    daily = as.numeric(x),
    monthly = as.numeric(format(x, "%Y")) * 12 + as.numeric(format(x, "%m")))
}

.met5_quality <- function(times, values, invalid, timeline, bounds, coverage, bad_dates) {
  hourly <- timeline == "hourly"
  period <- switch(timeline, "1min" = "1-minute intervals", "10min" = "10-minute intervals", hourly = "hours", daily = "days", monthly = "months")
  pos <- .met5_position(times, timeline)
  regular <- if (hourly) as.numeric(times) %% 3600 == 0 else rep(TRUE, length(pos))
  if (timeline %in% c("1min","10min")) regular <- as.numeric(times) %% (if (timeline == "1min") 60 else 600) == 0
  expected <- diff(bounds) + 1
  lo <- max(bounds[1], coverage[1])
  hi <- min(bounds[2], coverage[2])
  within <- max(0, hi - lo + 1)
  summarise_one <- function(name, ok, errors) {
    slots <- unique(pos[regular & ok])
    n <- length(slots)
    longest <- if (within > 0) max(diff(c(lo - 1, slots, hi + 1)) - 1) else NA_real_
    data.frame(Variable = name, Expected = expected, Outside_coverage = expected - within,
               Expected_in_coverage = within, Available = n, Missing_in_coverage = within - n,
               Missing_total = expected - n, Complete_pct = round(100 * n / expected, 2),
               Complete_in_coverage_pct = if (within) round(100 * n / within, 2) else NA_real_,
               Longest_gap = max(diff(c(bounds[1] - 1, slots, bounds[2] + 1)) - 1),
               Longest_gap_in_coverage = longest, Invalid_measurements = errors,
               check.names = FALSE, row.names = NULL)
  }
  stats <- list(summarise_one("Timestamps", TRUE, NA_integer_))
  for (key in names(values))
    stats[[length(stats) + 1L]] <- summarise_one(key, is.finite(values[[key]]), invalid[[key]])
  result <- do.call(rbind, stats)
  result$Gap_unit <- period
  result$Duplicate_rows <- c(sum(duplicated(times)), rep(NA_integer_, length(values)))
  result$Off_hour_rows <- c(sum(!regular), rep(NA_integer_, length(values)))
  result$Invalid_source_dates <- c(bad_dates, rep(NA_integer_, length(values)))
  if (timeline %in% c("1min","10min")) names(result)[names(result) == "Off_hour_rows"] <- "Off_grid_rows"
  names(result) <- gsub("_", " ", names(result))
  result
}

.met5_process <- function(path, timeline, start_date, end_date, variables, quality_check, window = NULL) {
  input <- .met5_read(path, timeline)
  raw <- input$raw
  fields <- setdiff(names(raw), if (timeline == "monthly") c("year","month") else "date")
  if (!is.null(variables)) {
    # Accept both spellings of the monthly gust header. Retain the source name.
    if (timeline == "monthly") {
      gust <- intersect(c("maxgt","mxgt"), fields)
      if (length(gust) == 1L) variables[variables %in% c("maxgt","mxgt")] <- gust
    }
    missing <- setdiff(variables, fields)
    if (length(missing)) .met5_stop("Unavailable: ", paste(missing, collapse = ", "),
                                  ". Available: ", paste(fields, collapse = ", "))
    fields <- unique(variables)
  }
  if (!length(fields)) .met5_stop("No weather measurements found.")
  times <- .met5_parse(raw, timeline)
  bad <- sum(is.na(times))
  if (bad == length(times)) .met5_stop("No valid source timestamps.")
  if (bad) warning(bad, " source rows with invalid dates excluded.", call. = FALSE)
  hourly <- timeline == "hourly" || !is.null(window)
  monthly <- timeline == "monthly"
  full <- range(times, na.rm = TRUE)
  coverage <- .met5_position(full, timeline)
  dates <- as.Date(times, tz = "UTC")
  if (is.null(start_date)) start_date <- min(as.Date(full[1], tz = "UTC"),
                                           if (is.null(end_date)) as.Date(full[1], tz = "UTC") else end_date)
  if (is.null(end_date)) end_date <- max(start_date, as.Date(full[2], tz = "UTC"))
  bounds <- if (!is.null(window)) .met5_position(window, timeline) else if (hourly) as.numeric(c(start_date, end_date)) * 24 + c(0,23) else
    .met5_position(c(start_date, end_date), timeline)
  pos <- .met5_position(times, timeline)
  keep <- which(pos >= bounds[1] & pos <= bounds[2])
  if (!is.null(window)) keep <- which(times >= window[1] & times <= window[2])
  keep <- keep[order(times[keep], method = "radix")]
  if (!length(keep)) warning("No observations in the requested period.", call. = FALSE)
  times <- times[keep]
  dates <- dates[keep]
  day_rank <- match(dates, unique(dates))
  if (hourly) {
    out <- data.frame(Timestamp = times, Date = dates,
                      Hour = as.integer(format(times, "%H", tz = "UTC")), Days = day_rank)
    if (!is.null(window)) {
      out$Minute <- as.integer(format(times, "%M", tz = "UTC"))
      out <- out[c("Timestamp","Date","Hour","Minute","Days")]
    }
  } else if (monthly) {
    mo <- as.integer(format(dates, "%m"))
    out <- data.frame(Date = dates, year = as.integer(format(dates, "%Y")), month = mo,
                      "Month Name" = month.name[mo], check.names = FALSE)
  } else {
    out <- data.frame(Date = dates, Days = day_rank)
  }
  if (any(fields %in% names(out))) .met5_stop("Measurement conflicts with a time column.")
  errors <- setNames(integer(length(fields)), fields)
  for (key in fields) {
    x <- trimws(raw[[key]][keep])
    x[is.na(x) | toupper(x) %in% c("", "NA", "N/A", "NAN", "NULL")] <- NA_character_
    number <- suppressWarnings(as.numeric(x))
    errors[key] <- sum(!is.na(x) & !is.finite(number))
    number[!is.finite(number)] <- NA_real_
    out[[key]] <- number
  }
  if (sum(errors)) warning(sum(errors), " invalid measurements set to NA in ",
                           paste(names(errors)[errors > 0], collapse = ", "), ".", call. = FALSE)
  attr(out, "variables") <- .met5_variables(names(out), input$notes)
  if (quality_check) attr(out, "data_quality") <- .met5_quality(
    times, out[fields], errors, timeline, bounds, coverage, bad)
  attr(out, "metadata") <- list(
    timeline = timeline, requested_start = start_date, requested_end = end_date,
    period_start = if (nrow(out)) dates[1] else as.Date(NA_character_),
    period_end = if (nrow(out)) dates[nrow(out)] else as.Date(NA_character_),
    source_first = full[1], source_last = full[2], observations = nrow(out),
    measurements = paste(fields, collapse = ", "), invalid_source_dates = bad,
    invalid_measurements = sum(errors), quality_check = quality_check,
    assessment_period = "Inclusive UTC dates. Monthly rows represent whole overlapping months.",
    coverage = "First through last parseable source period. Individual sensors may have shorter records.",
    completeness_calculation = "Each expected period counts once if any row has a finite value. Zero counts.",
    duplicate_and_irregular_observations = "Retained. Between-hour readings do not fill hourly gaps.",
    missing_values = "Blanks, NA, N/A, NaN and NULL are missing. Other invalid numbers count as invalid measurements.",
    interpretation = "Completeness measures availability only. Source indicators are excluded. Review original data before analysis.")
  out
}

##........................................................................................
## Export a result to Excel. Existing files are protected. ----
##........................................................................................

write_met_excel <- function(data, path) {
  if (!requireNamespace("writexl", quietly = TRUE)) .met5_stop("Install writexl to export Excel files.")
  if (!is.character(path) || length(path) != 1L || is.na(path) || !grepl("\\.xlsx$", path, ignore.case = TRUE))
    .met5_stop("Use a single .xlsx path.")
  if (!dir.exists(dirname(path))) .met5_stop("Output folder does not exist.")
  if (file.exists(path)) .met5_stop("File already exists. Use a new filename: ", path)
  meta <- attr(data, "metadata", exact = TRUE)
  vars <- attr(data, "variables", exact = TRUE)
  quality <- attr(data, "data_quality", exact = TRUE)
  if (is.null(meta) || !identical(vars$Variable, names(data)) || !identical(meta$observations, nrow(data)))
    .met5_stop("Export the original, unmodified download result.")
  if (nrow(data) > 1048575L) .met5_stop("Too many rows for one worksheet. Request a shorter period.")
  if (is.null(quality)) quality <- data.frame(Note = "Assessment disabled by quality_check = FALSE.")
  names(quality) <- gsub(" pct", " (%)", names(quality), fixed = TRUE)
  info <- data.frame(Field = names(meta), Value = vapply(meta, function(x) {
    if (inherits(x, "POSIXt")) return(format(x, "%Y-%m-%d %H:%M:%S UTC", tz = "UTC"))
    as.character(x)
  }, character(1)), row.names = NULL)
  sheets <- list(Variables = vars, "Weather Data" = data, "Data Quality" = quality, Metadata = info)
  tmp <- tempfile(tmpdir = dirname(path), fileext = ".xlsx")
  on.exit(unlink(tmp))
  writexl::write_xlsx(sheets, path = tmp)
  if (file.exists(path) || !file.rename(tmp, path)) .met5_stop("Unable to save workbook: ", path)
  invisible(path)
}

##........................................................................................
## 8. Main function | download_met_data() ----
## The first eight parameters retain their Version 4.4 order.
## variables    optional measurement names. Time columns are always included.
## quality_check    attach the coverage and measurement report.
## export_excel     optional path for a new Excel workbook.
##........................................................................................

download_met_data <- function(
    timeline      = c("hourly", "daily", "monthly", "1min", "10min"),
    start_date    = NULL,
    end_date      = NULL,
    station       = "1775",
    timeout_sec   = 60,
    max_retries   = 3,
    refresh_cache = FALSE,
    verbose       = TRUE,
    variables     = NULL,
    quality_check = TRUE,
    export_excel  = NULL,
    start_time    = NULL,
    end_time      = NULL
) {
  started <- Sys.time()
  timeline <- match.arg(timeline)
  station <- trimws(as.character(station))
  if (length(station) != 1L || is.na(station) || !grepl("^[0-9]+$", station))
    .met5_stop("Provide one station number, e.g. 1775.")
  positive <- function(x) is.numeric(x) && length(x) == 1L && is.finite(x) && x > 0
  if (!positive(timeout_sec)) .met5_stop("timeout_sec must be positive and finite.")
  if (!positive(max_retries) || max_retries != floor(max_retries) || max_retries > .Machine$integer.max)
    .met5_stop("max_retries must be a positive whole number of attempts.")
  for (flag in list(refresh_cache, verbose, quality_check))
    if (!is.logical(flag) || length(flag) != 1L || is.na(flag))
      .met5_stop("refresh_cache, verbose and quality_check each require TRUE or FALSE.")
  start_date <- .met5_date(start_date, "start_date")
  end_date <- .met5_date(end_date, "end_date")
  if (!is.null(start_date) && !is.null(end_date) && start_date > end_date)
    .met5_stop("start_date must be on or before end_date.")
  if (!is.null(variables)) {
    if (!is.character(variables) || !length(variables) || anyNA(variables) || any(!nzchar(trimws(variables))))
      .met5_stop("Provide measurement names or leave variables = NULL.")
    variables <- unique(tolower(trimws(variables)))
  }
  if (!is.null(export_excel)) {
    if (!is.character(export_excel) || length(export_excel) != 1L || is.na(export_excel) ||
        !grepl("\\.xlsx$", export_excel, ignore.case = TRUE) || !dir.exists(dirname(export_excel)) ||
        file.exists(export_excel)) .met5_stop("Choose a new .xlsx filename in an existing folder.")
    if (!requireNamespace("writexl", quietly = TRUE)) .met5_stop("Install writexl for Excel export.")
  }

  db <- .met5_stations(refresh_cache, timeout_sec, max_retries, verbose)
  i <- match(station, db$station)
  if (is.na(i)) .met5_stop("Station ", station, " is absent from the current catalogue. Try refresh_cache = TRUE.")
  st <- db[i, ]
  options <- c("hourly","daily","monthly")
  available <- options[unlist(st[options], use.names = FALSE) == "YES"]
  if (isTRUE(st$minutely == "YES")) available <- c(available, "1min", "10min")
  if (!timeline %in% available)
    .met5_stop(st$name, " does not provide ", timeline, " data. Available: ",
               if (length(available)) paste(available, collapse = ", ") else "none")
  if (verbose) message("Station found. ", st$name, " (", station, "), County ", st$county,
                       ". Downloading ", timeline, " data...")

  prefix <- switch(timeline, hourly = "hly", daily = "dly", monthly = "mly")
  url <- paste0("https://clidata.met.ie/cli/climate_data/showdata.php?action=download&file=",
                prefix, station, ".csv")
  path <- tempfile(fileext = ".csv")
  on.exit(unlink(path))
  window <- NULL
  if (timeline %in% c("1min","10min")) {
    info <- .met5_minutes(path, station, timeline, start_date, end_date, start_time, end_time, timeout_sec, max_retries)
    url <- info$url
    window <- info$window
  } else {
    if (!is.null(start_time) || !is.null(end_time)) .met5_stop("Times apply only to 1min and 10min.")
    .met5_fetch(url, path, timeout_sec, max_retries)
  }
  downloaded <- Sys.time()
  result <- .met5_process(path, timeline, start_date, end_date, variables, quality_check, window)
  meta <- c(list(station_id = station, station_name = st$name, county = st$county),
            attr(result, "metadata"),
            list(downloaded = downloaded, source = "Met Éireann Climate Database", download_url = url,
                 source_bytes = file.size(path), source_md5 = unname(tools::md5sum(path)),
                 httr2_version = as.character(utils::packageVersion("httr2")),
                 catalogue = attr(db, "origin"), catalogue_retrieved = if (is.null(attr(db, "retrieved"))) "Embedded" else attr(db, "retrieved"),
                 function_version = "5.1.0", R_version = R.version.string))
  if (!is.null(window)) {
    meta$start_utc <- format(window[1], tz = "UTC", usetz = TRUE)
    meta$end_utc <- format(window[2], tz = "UTC", usetz = TRUE)
    meta$interval_minutes <- if (timeline == "1min") 1L else 10L
    meta$duplicate_and_irregular_observations <- "Monthly ZIPs. Source bounds cover retrieved months only. Size and MD5 describe the temporary combined CSV. Indicator 4 blanked. Estimates retained. Only on-grid observations count."
  }
  attr(result, "metadata") <- c(meta, .met5_credit)
  if (!is.null(export_excel)) write_met_excel(result, export_excel)
  if (verbose) {
    elapsed <- as.numeric(difftime(Sys.time(), started, units = "secs"))
    message("\nDownload complete\nStation   : ", st$name, " (", station, "), County ", st$county,
            "\nTimeline  : ", tools::toTitleCase(timeline),
            "\nPeriod    : ", if (nrow(result)) paste(meta$period_start, "to", meta$period_end) else "No observations",
            "\nRows      : ", format(nrow(result), big.mark = ","), "\nColumns   : ", ncol(result))
    if (quality_check) {
      q <- attr(result, "data_quality")
      message("Timestamps: ", q$Available[1], " of ", q$Expected[1], " (", q[["Complete pct"]][1], "%)",
              "\nGaps in coverage: ", q[["Missing in coverage"]][1],
              " | Outside coverage: ", q[["Outside coverage"]][1],
              " | Duplicate rows: ", q[["Duplicate rows"]][1])
    }
    if (!is.null(export_excel)) message("Excel     : ", export_excel)
    message(sprintf("Elapsed   : %.2f sec", elapsed))
  }
  result
}

##........................................................................................
## 9. Field definitions and fallback catalogue snapshot ----
##........................................................................................
.met5_dict <- list(
  "speed" = c("Wind speed", "kt"),
  "dir" = c("Wind direction", "degrees"),
  "maxgust" = c("Maximum instantaneous wind speed", "kt"),
  "dirmgust" = c("Direction at maximum gust", "degrees"),
  "timemgust" = c("Time of maximum gust", "s"),
  "minspeed" = c("Minimum instantaneous wind speed", "kt"),
  "speedstdev" = c("Wind speed standard deviation", "kt"),
  "drybulb" = c("Dry bulb temperature", "°C"),
  "grasstemp" = c("Grass temperature", "°C"),
  "t5cm" = c("Soil temperature at 5 cm", "°C"),
  "t10cm" = c("Soil temperature at 10 cm", "°C"),
  "t20cm" = c("Soil temperature at 20 cm", "°C"),
  "t30cm" = c("Earth temperature at 30 cm", "°C"),
  "t50cm" = c("Earth temperature at 50 cm", "°C"),
  "t100cm" = c("Earth temperature at 100 cm", "°C"),
  "relhum" = c("Relative humidity", "%"),
  "soltot" = c("Solar radiation", "J/cm²"),
  "maxdry" = c("Maximum dry bulb temperature", "°C"),
  "mindry" = c("Minimum dry bulb temperature", "°C"),
  "stdddry" = c("Standard deviation of dry bulb temperature", "°C"),
  "maxgrass" = c("Maximum grass temperature", "°C"),
  "mingrass" = c("Minimum grass temperature", "°C"),
  "stdgrass" = c("Standard deviation of grass temperature", "°C"),
  "maxsoil5" = c("Maximum soil temperature at 5 cm", "°C"),
  "minsoil5" = c("Minimum soil temperature at 5 cm", "°C"),
  "stdsoil5" = c("Standard deviation of soil temperature at 5 cm", "°C"),
  "maxsoil10" = c("Maximum soil temperature at 10 cm", "°C"),
  "minsoil10" = c("Minimum soil temperature at 10 cm", "°C"),
  "stdsoil10" = c("Standard deviation of soil temperature at 10 cm", "°C"),
  "maxsoil20" = c("Maximum soil temperature at 20 cm", "°C"),
  "minsoil20" = c("Minimum soil temperature at 20 cm", "°C"),
  "stdsoil20" = c("Standard deviation of soil temperature at 20 cm", "°C"),
  "maxearth30" = c("Maximum earth temperature at 30 cm", "°C"),
  "minearth30" = c("Minimum earth temperature at 30 cm", "°C"),
  "stdearth30" = c("Standard deviation of earth temperature at 30 cm", "°C"),
  "maxearth50" = c("Maximum earth temperature at 50 cm", "°C"),
  "minearth50" = c("Minimum earth temperature at 50 cm", "°C"),
  "stdearth50" = c("Standard deviation of earth temperature at 50 cm", "°C"),
  "maxearth100" = c("Maximum earth temperature at 100 cm", "°C"),
  "minearth100" = c("Minimum earth temperature at 100 cm", "°C"),
  "stdearth100" = c("Standard deviation of earth temperature at 100 cm", "°C"),
  "maxhum" = c("Maximum relative humidity", "%"),
  "minhum" = c("Minimum relative humidity", "%"),
  "stdhum" = c("Standard deviation of relative humidity", "%"),
  "maxbaro" = c("Maximum CBL pressure", "hPa"),
  "minbaro" = c("Minimum CBL pressure", "hPa"),
  "stdbaro" = c("Standard deviation of CBL pressure", "hPa"),
  "Minute" = c("Minute of hour in UTC", "0 to 59"),

  "rain" = c("Precipitation amount", "mm"),
  "temp" = c("Air temperature", "°C"),
  "wetb" = c("Wet bulb temperature", "°C"),
  "dewpt" = c("Dew point temperature", "°C"),
  "vappr" = c("Vapour pressure", "hPa"),
  "rhum" = c("Relative humidity", "%"),
  "msl" = c("Mean sea level pressure", "hPa"),
  "wdsp" = c("Mean wind speed", "kt"),
  "wddir" = c("Predominant wind direction", "degrees"),
  "ww" = c("Present weather", "SYNOP code"),
  "w" = c("Past weather", "SYNOP code"),
  "sun" = c("Sunshine duration", "hours"),
  "vis" = c("Horizontal visibility", "m"),
  "clht" = c("Cloud ceiling height (999 can denote no cloud ceiling, check source)", "100s of feet"),
  "clamt" = c("Cloud amount", "oktas"),
  "maxtp" = c("Maximum air temperature", "°C"),
  "mintp" = c("Minimum air temperature", "°C"),
  "gmin" = c("Grass minimum temperature", "°C"),
  "soil" = c("Mean soil temperature at 10 cm depth", "°C"),
  "cbl" = c("CBL pressure", "hPa"),
  "hm" = c("Highest 10-minute mean wind speed", "kt"),
  "ddhm" = c("Wind direction at the highest 10-minute mean speed", "degrees"),
  "hg" = c("Highest wind gust", "kt"),
  "pe" = c("Potential evapotranspiration", "mm"),
  "evap" = c("Evaporation", "mm"),
  "smd_wd" = c("Soil moisture deficit, well-drained soil", "mm"),
  "smd_md" = c("Soil moisture deficit, moderately drained soil", "mm"),
  "smd_pd" = c("Soil moisture deficit, poorly drained soil", "mm"),
  "glorad" = c("Global radiation", "J cm⁻²"),
  "meant" = c("Mean air temperature", "°C"),
  "mnmax" = c("Mean daily maximum air temperature", "°C"),
  "mnmin" = c("Mean daily minimum air temperature", "°C"),
  "mxgt" = c("Highest wind gust", "kt"),
  "Timestamp" = c("Date and time", "UTC"),
  "Date" = c("Calendar date (month start for monthly data)", "YYYY-MM-DD"),
  "Days" = c("Sequential rank of observed dates", "index"),
  "Hour" = c("Hour of day in UTC", "0 to 23"),
  "year" = c("Calendar year", "year"),
  "month" = c("Month number", "1 to 12"),
  "Month Name" = c("Calendar month", "name"),
  "maxgt" = c("Highest wind gust", "kt"),
  "g_rad" = c("Global radiation", "J cm⁻²"),
  "dos" = c("Depth of snow", "Check source")
)
.met5_backup <- c(
  "Station Number,Station Name,County,Minutely,Hourly,Daily,Monthly",
  "7719,Abbey (Creggpark),Galway,No,No,Yes,Yes",
  "3310,Abbeyfeale (Caherlane),Limerick,No,No,Yes,Yes",
  "6085,Abbeyfeale_wwtp,Limerick,No,No,Yes,No",
  "7412,Adamstown,Waterford,No,No,Yes,No",
  "1985,Adare Manor,Limerick,No,No,Yes,No",
  "6411,Adare Manor,Limerick,No,No,Yes,No",
  "5704,Aherlamore,Cork,No,No,Yes,Yes",
  "196,Aldergrove,Unlisted,No,No,Yes,No",
  "4885,Ardara Wwtp,Donegal,No,No,Yes,Yes",
  "2638,Ardee (Boharnamoe),Louth,No,No,Yes,Yes",
  "485,Ardee (Bohernamoe),Louth,No,No,Yes,No",
  "1838,Ardee (St.Brigid'S Hosp.),Louth,No,No,Yes,Yes",
  "1609,Ardfert (Liscahane),Kerry,No,No,Yes,Yes",
  "2009,Ardfert Ballymacquinn,Kerry,No,No,Yes,No",
  "8612,Ardfinnan (Garryduff),Tipperary,No,No,Yes,Yes",
  "4011,Ardnacrusha (Gen.Stn.No.2),Clare,No,No,Yes,Yes",
  "2440,Ardnawark Barnesmore,Donegal,No,No,Yes,Yes",
  "2821,Ardrahan (Grannagh),Galway,No,No,Yes,Yes",
  "2736,Ardtarmon,Sligo,No,No,Yes,Yes",
  "1785,Arklow (Ballyrichard House),Wicklow,No,No,Yes,No",
  "3324,Arklow (Ballyrichard House),Wicklow,No,No,Yes,No",
  "6337,Arvagh (Cormore),Cavan,No,No,Yes,Yes",
  "1585,Ashford (Cronykeery),Wicklow,No,No,Yes,No",
  "3924,Ashford (Cronykeery),Wicklow,No,No,Yes,Yes",
  "3124,Ashford (Glanmore Gardens),Wicklow,No,No,Yes,Yes",
  "2610,Athea (Templeathea),Limerick,No,No,Yes,Yes",
  "1875,Athenry,Galway,Yes,Yes,Yes,Yes",
  "2928,Athleague,Roscommon,No,No,Yes,Yes",
  "4629,Athlone (Glynnwood),Westmeath,No,No,Yes,Yes",
  "1929,Athlone O.P.W.,Westmeath,No,No,Yes,Yes",
  "6414,Athy (Chanterlands),Kildare,No,No,Yes,Yes",
  "7014,Athy (Levitstown),Kildare,No,No,Yes,Yes",
  "3937,Aughnasheelan (Miskawn),Leitrim,No,No,Yes,Yes",
  "2820,Aughrim (Killacloran),Wicklow,No,No,Yes,Yes",
  "2920,Avoca (Tigroney),Wicklow,No,No,Yes,Yes",
  "4031,Bailieboro (Duneena),Cavan,No,No,Yes,Yes",
  "4131,Bailieboro (Leiter),Cavan,No,No,Yes,Yes",
  "4835,Ballina (Attymass),Mayo,No,No,Yes,Yes",
  "3735,Ballina (Shanaghy),Mayo,No,No,Yes,Yes",
  "5535,Ballina Golf Club,Mayo,No,No,Yes,Yes",
  "7529,Ballinagare (Ballincool),Roscommon,No,No,Yes,Yes",
  "5385,Ballinamore,Leitrim,No,No,Yes,Yes",
  "5937,Ballinamore (Creevy No.2),Leitrim,No,No,Yes,Yes",
  "6137,Ballinamore-Tullyoscar,Leitrim,No,No,Yes,Yes",
  "5506,Ballinamult (Doon),Waterford,No,No,Yes,Yes",
  "2628,Ballinasloe (Derrymullen),Galway,No,No,Yes,Yes",
  "2828,Ballinasloe (Pollboy Lock),Galway,No,No,Yes,Yes",
  "2485,Ballincurrig (Peafield),Cork,No,No,Yes,Yes",
  "6204,Ballincurrig_(Peafield),Cork,No,No,Yes,Yes",
  "5002,Ballineen (Caherkirky),Cork,No,No,Yes,Yes",
  "4602,Ballineen (Carbery),Cork,No,No,Yes,Yes",
  "3004,Ballingeary (Voc.Sch.),Cork,No,No,Yes,Yes",
  "8204,Ballingeary_tooreenduff,Cork,No,No,Yes,Yes",
  "4105,Ballinskelligs The Glen,Kerry,No,No,Yes,Yes",
  "5702,Ballinspittle (Kilkerran),Cork,No,No,Yes,Yes",
  "2731,Ballivor (Hill Of Down),Westmeath,No,No,Yes,Yes",
  "6623,Ballyboden,Dublin,No,No,Yes,Yes",
  "1642,Ballybofey Navenny,Donegal,No,No,Yes,Yes",
  "2885,Ballybunion Wwtp,Kerry,No,No,Yes,Yes",
  "4637,Ballyconnell (Mullaghduff),Cavan,No,No,Yes,Yes",
  "4385,Ballycroy,Mayo,No,No,Yes,Yes",
  "2834,Ballycroy (Knockmoyleen),Mayo,No,No,Yes,Yes",
  "6006,Ballydesmond,Kerry,No,No,Yes,Yes",
  "3524,Ballyedmonduff House,Dublin,No,No,Yes,Yes",
  "2528,Ballyforan (Bord Na Mona),Galway,No,No,Yes,Yes",
  "6311,Ballyhahill_glenbawn,Limerick,No,No,Yes,Yes",
  "675,Ballyhaise,Cavan,Yes,Yes,Yes,Yes",
  "5727,Ballyhaunis (Lavallyroe),Mayo,No,No,Yes,Yes",
  "7906,Ballyhooly (Castleblagh),Cork,No,No,Yes,Yes",
  "2030,Ballyjamesduff (Kilcully),Cavan,No,No,Yes,Yes",
  "4404,Ballymacoda (Mountcotton),Cork,No,No,Yes,Yes",
  "5585,Ballymore,Roscommon,No,No,Yes,Yes",
  "6729,Ballymore,Roscommon,No,No,Yes,Yes",
  "3823,Ballymore Eustace D.C.W.W.,Kildare,No,No,Yes,Yes",
  "4236,Ballymote (Culfadda) Ii,Sligo,No,No,Yes,Yes",
  "4136,Ballymote (Keenaghan),Sligo,No,No,Yes,Yes",
  "4036,Ballymote (Lavagh),Sligo,No,No,Yes,Yes",
  "3824,Ballynahinch,Wicklow,No,No,Yes,Yes",
  "5313,Ballyroan (Oatlands),Laois,No,No,Yes,Yes",
  "2237,Ballyshannon (Cathleen'S Fall),Donegal,No,No,Yes,Yes",
  "3237,Ballyshannon (Cherrymount),Donegal,No,No,Yes,Yes",
  "8085,Ballyshannon_cherrymount,Donegal,No,No,Yes,Yes",
  "2321,Ballyvaughan (Ballyconry),Clare,No,No,Yes,Yes",
  "5802,Bandon (Killountain),Cork,No,No,Yes,No",
  "5502,Bandon Waterworks,Cork,No,No,Yes,Yes",
  "1834,Bangor Erris (Main St.),Mayo,No,No,Yes,Yes",
  "7785,Bangor_erris_wwtp,Mayo,No,No,Yes,Yes",
  "1108,Bannow,Wexford,No,No,Yes,No",
  "5012,Bansha (Aherlow W.W.),Tipperary,No,No,Yes,Yes",
  "6306,Banteer Lyre,Cork,No,No,Yes,Yes",
  "2601,Bantry (Deerpark House),Cork,No,No,Yes,Yes",
  "2501,Bantry (Maulikeeve),Cork,No,No,Yes,Yes",
  "2201,Bantry (Shandrum),Cork,No,No,Yes,Yes",
  "7006,Bartlemy,Cork,No,No,Yes,Yes",
  "3605,Bawnaskehy Castleisland,Kerry,No,No,Yes,Yes",
  "2276,Beentee Mtn,Kerry,No,No,Yes,No",
  "5627,Belcarra (Carrajames),Mayo,No,No,Yes,Yes",
  "4485,Belderrig,Mayo,No,No,Yes,Yes",
  "4535,Belderrig,Mayo,No,No,Yes,Yes",
  "5402,Belgooly,Cork,No,No,Yes,Yes",
  "2332,Bellewstown (Collierstown),Meath,No,No,Yes,Yes",
  "2375,Belmullet,Mayo,Yes,Yes,Yes,Yes",
  "5037,Belturbet (Naughan),Cavan,No,No,Yes,Yes",
  "8623,Blessington (Hempstown),Wicklow,No,No,Yes,Yes",
  "1544,Bloody Foreland,Donegal,No,No,Yes,Yes",
  "4615,Boolavogue (Knockavocca),Wexford,No,No,Yes,Yes",
  "5229,Boyle (Marian Road),Roscommon,No,No,Yes,Yes",
  "7923,Brittas (Glenaraneen),Dublin,No,No,Yes,Yes",
  "2640,Bruckless,Donegal,No,No,Yes,Yes",
  "4215,Bunclody (Corragh),Wexford,No,No,Yes,Yes",
  "6285,Bunclody Wwtp,Wexford,No,No,Yes,No",
  "9312,Cahir (Toureen),Tipperary,No,No,Yes,Yes",
  "4612,Cahir (Voc.Sch.),Tipperary,No,No,Yes,Yes",
  "6412,Cahir Park Ii,Tipperary,No,No,Yes,Yes",
  "1116,Cahore (Kilmichael House),Wexford,No,No,Yes,Yes",
  "6985,Cahore-Kilmichael,Wexford,No,No,Yes,Yes",
  "4113,Callan (Moonarche),Kilkenny,No,No,Yes,Yes",
  "2225,Camus,Galway,No,No,Yes,Yes",
  "8106,Cappoquin (Station House),Waterford,No,No,Yes,Yes",
  "2018,Carheeny Beg,Galway,No,No,Yes,Yes",
  "197,Carmoney,Unlisted,No,No,Yes,No",
  "2227,Carndolla,Galway,No,No,Yes,Yes",
  "645,Carndonagh (Rocksmount) Ii,Donegal,No,No,Yes,Yes",
  "5015,Carnew (Cronyhorn),Wicklow,No,No,Yes,Yes",
  "6812,Carrick-On-Suir Ii,Tipperary,No,No,Yes,Yes",
  "2038,Carrickmacross (Dunoge),Monaghan,No,No,Yes,Yes",
  "3604,Carrigadrohid (Gen.Stn.),Cork,No,No,Yes,Yes",
  "6004,Carrigaline-Kilnagleary,Cork,No,No,Yes,Yes",
  "6237,Carrigallen (Calloughs),Leitrim,No,No,Yes,Yes",
  "1942,Carrigans (Kildrum),Donegal,No,No,Yes,Yes",
  "1718,Carron,Clare,No,No,Yes,Yes",
  "3385,Carron,Clare,No,No,Yes,Yes",
  "4235,Carrowmore Lacken,Mayo,No,No,Yes,Yes",
  "3723,Casement,Dublin,No,Yes,Yes,Yes",
  "2012,Cashel (Ballinamona),Tipperary,No,No,Yes,Yes",
  "2085,Cashel (Ballydoyle House),Tipperary,No,No,Yes,No",
  "7612,Cashel (Ballydoyle House),Tipperary,No,No,Yes,Yes",
  "3836,Castle Dargan Golf Club,Sligo,No,No,Yes,No",
  "3035,Castlebar (Burren),Mayo,No,No,Yes,Yes",
  "6437,Castleblaney (Coose),Monaghan,No,No,Yes,Yes",
  "5715,Castlebridge (Ballyboggan Lower),Wexford,No,No,Yes,Yes",
  "5919,Castleconnell,Limerick,No,No,Yes,No",
  "5414,Castledermot Kilkea House,Kildare,No,No,Yes,Yes",
  "1205,Castleisland (Coom),Kerry,No,No,Yes,Yes",
  "4905,Castleisland (Kilmurry),Kerry,No,No,Yes,Yes",
  "6785,Castleisland_wwtp,Kerry,No,No,Yes,Yes",
  "8606,Castlelyons (Ballymacsimon),Cork,No,No,Yes,Yes",
  "5706,Castlemagner,Cork,No,No,Yes,No",
  "4911,Castlemahon W.W.,Limerick,No,No,Yes,Yes",
  "7504,Castlemartyr-Dower_pumphouse,Cork,No,No,Yes,Yes",
  "1885,Castlerea_wwtp,Roscommon,No,No,Yes,Yes",
  "4137,Cavan (Drumconnick),Cavan,No,No,Yes,Yes",
  "10023,Celbridge_moortown,Kildare,No,No,Yes,Yes",
  "9006,Charleville_golf_club,Cork,No,No,Yes,Yes",
  "2175,Claremorris,Mayo,Yes,Yes,Yes,Yes",
  "3485,Clareville Wtp,Limerick,No,No,Yes,Yes",
  "2126,Cleggan (Cloch Breac),Galway,No,No,Yes,Yes",
  "2226,Clifden,Galway,No,No,Yes,Yes",
  "509,Cloghane,Kerry,No,No,Yes,Yes",
  "3338,Clogher Head (Port),Louth,No,No,Yes,Yes",
  "2585,Clonakilty (Agri College),Cork,No,No,Yes,Yes",
  "5202,Clonakilty (Castleview),Cork,No,No,Yes,No",
  "3222,Clonaslee Waterworks Ii,Laois,No,No,Yes,Yes",
  "6027,Clonbur_petersburgoec,Galway,No,No,Yes,Yes",
  "5537,Clones (Dunseark),Monaghan,No,No,Yes,Yes",
  "5405,Clonkeen (Upper Coomacullin),Kerry,No,No,Yes,Yes",
  "5685,Clonmacnoise,Offaly,No,No,Yes,No",
  "7429,Clonmacnoise,Offaly,No,No,Yes,Yes",
  "5512,Clonmel (Redmondstown),Tipperary,No,No,Yes,Yes",
  "6885,Clonmel_wwtp,Tipperary,No,No,Yes,Yes",
  "8112,Clonoulty_clogher,Tipperary,No,No,Yes,Yes",
  "5415,Clonroche (Knoxtown),Wexford,No,No,Yes,Yes",
  "3135,Cloonacool (Lough Easkey),Sligo,No,No,Yes,Yes",
  "1705,Cloone Lake (Caragh River Area),Kerry,No,No,Yes,Yes",
  "6385,Cloone_lake,Kerry,No,No,Yes,Yes",
  "1425,Cloosh (For.Stn.),Galway,No,No,Yes,No",
  "3885,Cloosh (For.Stn.),Galway,No,No,Yes,No",
  "7019,Cloughjordan-Oxpark,Tipperary,No,No,Yes,Yes",
  "6304,Cloyne (Lisanley),Cork,No,No,Yes,Yes",
  "5731,Collinstown (Lough Bawn),Westmeath,No,No,Yes,Yes",
  "8406,Conna (Castleview),Cork,No,No,Yes,Yes",
  "3985,Connemara National Park,Galway,No,No,Yes,No",
  "6419,Cooga (Lower Doon),Limerick,No,No,Yes,Yes",
  "1130,Coole (Coolnagun),Westmeath,No,No,Yes,Yes",
  "2230,Coole (Coolure),Westmeath,No,No,Yes,Yes",
  "1616,Coolgreaney (St.Martins),Wexford,No,No,Yes,Yes",
  "5214,Coolgreany Castlewarren,Kilkenny,No,No,Yes,Yes",
  "1901,Coomclogh,Cork,No,No,Yes,Yes",
  "4831,Corbetstown,Offaly,No,No,Yes,Yes",
  "198,Corgary,Unlisted,No,No,Yes,No",
  "3904,Cork Airport,Cork,No,Yes,Yes,Yes",
  "5404,Cork Montenotte,Cork,No,No,Yes,Yes",
  "718,Corofin,Clare,No,No,Yes,Yes",
  "6427,Corrandulla (Grange),Galway,No,No,Yes,Yes",
  "2318,Corrofin (Soheen),Clare,No,No,Yes,Yes",
  "1225,Costelloe Fishery,Galway,No,No,Yes,Yes",
  "5911,Craggaunowen,Clare,No,No,Yes,Yes",
  "2521,Craughwell (Grenage),Galway,No,No,Yes,Yes",
  "844,Creeslough (Brockagh),Donegal,No,No,Yes,Yes",
  "944,Creeslough (Carrownamaddy),Donegal,No,No,Yes,Yes",
  "6211,Croagh (Smithfield),Limerick,No,No,Yes,Yes",
  "1641,Crolly (Filter Works),Donegal,No,No,Yes,Yes",
  "5035,Crossmolina (Castlehill),Mayo,No,No,Yes,Yes",
  "2618,Crusheen (Ballinruan),Clare,No,No,Yes,Yes",
  "2518,Crusheen (Cloonawillin),Clare,No,No,Yes,Yes",
  "2037,Cuilcagh Mtns.,Cavan,No,No,Yes,Yes",
  "2016,Curracloe-Coolrainey,Wexford,No,No,Yes,Yes",
  "7385,Curragh_racecourse,Kildare,No,No,Yes,Yes",
  "5435,Curry,Sligo,No,No,Yes,Yes",
  "2426,Delphi Lodge Ii,Mayo,No,No,Yes,Yes",
  "7685,Delphi_lodge,Mayo,No,No,Yes,Yes",
  "5331,Delvin Castle G.C.,Westmeath,No,No,Yes,No",
  "4505,Dereen,Kerry,No,No,Yes,Yes",
  "1803,Derriana,Kerry,No,No,Yes,Yes",
  "3431,Derrygreenagh,Offaly,No,No,Yes,Yes",
  "1941,Derryhenny Doochary,Donegal,No,No,Yes,Yes",
  "2635,Derryhillagh,Mayo,No,No,Yes,Yes",
  "5227,Derrypark,Mayo,No,No,Yes,Yes",
  "1909,Dingle (Baile Na Ngall),Kerry,No,No,Yes,Yes",
  "6685,Dingle_wwtp,Kerry,No,No,Yes,Yes",
  "2804,Donoughmore,Cork,No,No,Yes,Yes",
  "1117,Doo-Lough,Clare,No,No,Yes,Yes",
  "1934,Dooagh (Water Treatment Plant),Mayo,No,No,Yes,Yes",
  "4705,Dooks,Kerry,No,No,Yes,Yes",
  "2985,Dooks Golf Club,Kerry,No,No,Yes,Yes",
  "2734,Dooncarton,Mayo,No,No,Yes,Yes",
  "4112,Drangan (Moanvurrin),Tipperary,No,No,Yes,Yes",
  "4502,Drimoleague (Angram),Cork,No,No,Yes,Yes",
  "1936,Dromahair (Market St.),Leitrim,No,No,Yes,Yes",
  "1829,Dromod (Ruskey),Leitrim,No,No,Yes,Yes",
  "418,Dromoland Castle,Clare,No,No,Yes,Yes",
  "4124,Druids Glen (Golf Course),Wicklow,No,No,Yes,No",
  "2826,Drummin (Tawneyard),Mayo,No,No,Yes,Yes",
  "1729,Drumshanbo,Leitrim,No,No,Yes,Yes",
  "1529,Drumsna (Albert Lock),Roscommon,No,No,Yes,Yes",
  "1823,Dublin (Glasnevin),Dublin,No,No,Yes,Yes",
  "5985,Dublin (Glasnevin),Dublin,No,No,Yes,No",
  "3923,Dublin (Merrion Square),Dublin,No,No,Yes,Yes",
  "2523,Dublin (Ringsend),Dublin,No,No,Yes,Yes",
  "7523,Dublin (Simmonscourt),Dublin,No,No,Yes,No",
  "532,Dublin Airport,Dublin,No,Yes,Yes,Yes",
  "9223,Dun Laoghaire,Dublin,No,No,Yes,Yes",
  "908,Duncannon,Wexford,No,No,Yes,Yes",
  "585,Dundalk (Annaskeagh),Louth,No,No,Yes,No",
  "1944,Dunfanaghy (Murroe),Donegal,No,No,Yes,Yes",
  "1407,Dungarvan (Carriglea),Waterford,No,No,Yes,Yes",
  "5013,Dungarvan (Castlefield),Kilkenny,No,No,Yes,Yes",
  "1085,Dungarvan Wwtp,Waterford,No,No,Yes,No",
  "2341,Dungloe,Donegal,No,No,Yes,Yes",
  "2641,Dunlewy Lough,Donegal,No,No,Yes,Yes",
  "4902,Dunmanway (Demesne),Cork,No,No,Yes,Yes",
  "2785,Dunmanway Wwtp,Cork,No,No,Yes,Yes",
  "5931,Dunmoe-Graigs_lane,Meath,No,No,Yes,Yes",
  "2307,Dunmore East (Kilmacleague),Waterford,No,No,Yes,Yes",
  "1375,Dunsany,Meath,Yes,Yes,Yes,Yes",
  "2532,Dunshaughlin (Lagore),Meath,No,No,Yes,Yes",
  "5513,Durrow,Laois,No,No,Yes,Yes",
  "8385,Durrow_castlewood,Laois,No,No,Yes,Yes",
  "3436,Easkey (Bunowna),Sligo,No,No,Yes,Yes",
  "6314,Edenderry (Ballinla),Offaly,No,No,Yes,Yes",
  "1685,Edenderry-Ballinla,Offaly,No,No,Yes,Yes",
  "839,Emyvale,Monaghan,No,No,Yes,Yes",
  "685,Emyvale Wwtp,Monaghan,No,No,Yes,No",
  "5631,Enfield (Newcastle House),Meath,No,No,Yes,Yes",
  "4015,Enniscorthy (Brownswood),Wexford,No,No,Yes,Yes",
  "5735,Enniscrone Golf Club,Sligo,No,No,Yes,Yes",
  "2217,Ennistymon (Deerpark),Clare,No,No,Yes,Yes",
  "2335,Eskeragh,Mayo,No,No,Yes,Yes",
  "2632,Fairyhouse Racecourse,Meath,No,No,Yes,Yes",
  "1844,Falcarragh (Lough Altan),Donegal,No,No,Yes,Yes",
  "1107,Fenor (Islandtarsney),Waterford,No,No,Yes,Yes",
  "2107,Fenor_south,Waterford,No,No,Yes,Yes",
  "4715,Ferns Iii,Wexford,No,No,Yes,Yes",
  "7112,Fethard (Parsonshill),Tipperary,No,No,Yes,Yes",
  "2075,Finner,Donegal,Yes,Yes,Yes,Yes",
  "1742,Fintown (Kingarrow),Donegal,No,No,Yes,Yes",
  "6604,Fota Island (Golf Club),Cork,No,No,Yes,Yes",
  "108,Foulkesmill (Longraigue),Wexford,No,No,Yes,Yes",
  "5806,Freemount Pumping Station,Cork,No,No,Yes,Yes",
  "6129,Frenchpark Callow,Roscommon,No,No,Yes,Yes",
  "5815,Galbally-Coolafullaun,Wexford,No,No,Yes,Yes",
  "5406,Galtee Mountains Skeheenarinky,Tipperary,No,No,Yes,Yes",
  "6327,Galway-Circular_road,Galway,No,No,Yes,Yes",
  "405,Gap Of Dunloe,Kerry,No,No,Yes,No",
  "7314,Geashill (Sranure),Offaly,No,No,Yes,Yes",
  "7104,Gernapeka,Cork,No,No,Yes,Yes",
  "2334,Gladree,Mayo,No,No,Yes,Yes",
  "2415,Glen Imaal (For.Stn.),Wicklow,No,No,Yes,Yes",
  "3127,Glenamaddy (Gortnagier),Galway,No,No,Yes,Yes",
  "5623,Glenasmole (Supt'S Lodge),Dublin,No,No,Yes,Yes",
  "1923,Glenasmole D.C.W.W.,Dublin,No,No,Yes,No",
  "5305,Glenbeigh (Dooks),Kerry,No,No,Yes,Yes",
  "3223,Glenbride Lodge,Wicklow,No,No,Yes,Yes",
  "8006,Glencairn (Tourtane House),Waterford,No,No,Yes,Yes",
  "3905,Glencar (Dreenagh),Kerry,No,No,Yes,Yes",
  "2824,Glenealy (Kilmacurragh Park),Wicklow,No,No,Yes,Yes",
  "201,Glengarriff (Ilnacullin),Cork,No,No,Yes,Yes",
  "5785,Glengarriff_ilnacullin,Cork,No,No,Yes,Yes",
  "1420,Glenmacnass,Wicklow,No,No,Yes,Yes",
  "441,Glenties Hatchery,Donegal,No,No,Yes,Yes",
  "8185,Glenveagh_national_park,Donegal,No,No,Yes,Yes",
  "1605,Glenvickee (Caragh River Area),Kerry,No,No,Yes,Yes",
  "5615,Glynn (Bulgan),Wexford,No,No,Yes,Yes",
  "4802,Goleen,Cork,No,No,Yes,Yes",
  "1816,Gorey (Garden City),Wexford,No,No,Yes,Yes",
  "3685,Gort (Derrybrien),Galway,No,No,Yes,Yes",
  "2121,Gort (Derrybrien) Ii,Galway,No,No,Yes,Yes",
  "6514,Gowran,Kilkenny,No,No,Yes,Yes",
  "6814,Graiguenamanagh-Ballyogan_house,Kilkenny,No,No,Yes,Yes",
  "7229,Granard (Ballymore),Longford,No,No,Yes,Yes",
  "3040,Grange (Mountemple),Sligo,No,No,Yes,Yes",
  "542,Greencastle,Donegal,No,No,Yes,Yes",
  "1475,Gurteen,Tipperary,Yes,Yes,Yes,Yes",
  "2441,Gweedore Weir,Donegal,No,No,Yes,Yes",
  "4985,Gweedore Weir,Donegal,No,No,Yes,Yes",
  "2115,Hacketstown (Voc.Sch.),Carlow,No,No,Yes,Yes",
  "4527,Headford O.P.W.,Galway,No,No,Yes,Yes",
  "9512,Holycross-Cabragh_wetlands,Tipperary,No,No,Yes,Yes",
  "3522,Horseleap,Offaly,No,No,Yes,Yes",
  "1443,Illies (Pollan Dam Waterworks),Donegal,No,No,Yes,Yes",
  "8285,Illies_wtp,Donegal,No,No,Yes,Yes",
  "3785,Inagh (Mount Callan),Clare,No,No,Yes,Yes",
  "417,Inagh (Mt.Callan),Clare,No,No,Yes,Yes",
  "2026,Inishbofin,Galway,No,No,Yes,Yes",
  "3704,Inishcarra (Gen.Stn.),Cork,No,No,Yes,Yes",
  "2685,Inishcarra Wtp,Cork,No,No,Yes,Yes",
  "2221,Inishere,Galway,No,No,Yes,No",
  "1925,Inishmore,Galway,No,No,Yes,Yes",
  "285,Jfk Park,Wexford,No,No,Yes,No",
  "4514,John F Kennedy Park,Wexford,No,No,Yes,No",
  "1775,Johnstown Castle 2,Wexford,Yes,Yes,Yes,Yes",
  "1406,Kanturk (Voc.Sch.),Cork,No,No,Yes,Yes",
  "2435,Keenagh Beg,Mayo,No,No,Yes,Yes",
  "1903,Kenmare,Kerry,No,No,Yes,Yes",
  "603,Kenmare (Derreen),Kerry,No,No,Yes,Yes",
  "1637,Keshcarrigan G.S.,Leitrim,No,No,Yes,Yes",
  "6611,Kilbane (Clongaheen),Clare,No,No,Yes,Yes",
  "6714,Kilberry Ii,Kildare,No,No,Yes,No",
  "4024,Kilbride (Togher),Wicklow,No,No,Yes,Yes",
  "6202,Kilbrittain (Granfeen),Cork,No,No,Yes,Yes",
  "2340,Kilcar (Cronasillagh),Donegal,No,No,Yes,Yes",
  "2241,Kilclooney More,Donegal,No,No,Yes,Yes",
  "5885,Kilcogy_wwtp,Cavan,No,No,Yes,Yes",
  "3624,Kilcoole (Treatment Plant),Wicklow,No,No,Yes,Yes",
  "6711,Kildysart (Cappanavarnogue),Clare,No,No,Yes,Yes",
  "1603,Kilgarvan (Gortnaboul),Kerry,No,No,Yes,Yes",
  "2117,Kilkee (Moveen),Clare,No,No,Yes,Yes",
  "5127,Kilkeeran,Mayo,No,No,Yes,Yes",
  "5613,Kilkenny (Greenshill),Kilkenny,No,No,Yes,Yes",
  "4513,Kilkenny (Lavistown House) Ii,Kilkenny,No,No,Yes,Yes",
  "785,Kilkit Wtp,Monaghan,No,No,Yes,No",
  "1926,Killadoon,Mayo,No,No,Yes,Yes",
  "6019,Killaloe Docks,Clare,No,No,Yes,Yes",
  "3085,Killarney (Muckross House),Kerry,No,No,Yes,Yes",
  "3205,Killarney (Muckross House),Kerry,No,No,Yes,Yes",
  "4904,Killeagh (Monabraher),Cork,No,No,Yes,Yes",
  "7304,Killeagh_mogeely,Cork,No,No,Yes,Yes",
  "5837,Killeshandra (Bawn),Cavan,No,No,Yes,Yes",
  "6637,Killeshandra-Drumroosk,Cavan,No,No,Yes,Yes",
  "705,Killorglin (Callinafercy),Kerry,No,No,Yes,No",
  "2042,Killygordon (Ballyarrell),Donegal,No,No,Yes,Yes",
  "1543,Kilmacrennan (Massreagh),Donegal,No,No,Yes,Yes",
  "1507,Kilmacthomas (Graiguerush),Waterford,No,No,Yes,Yes",
  "1317,Kilmihil (Shyan),Clare,No,No,Yes,Yes",
  "9112,Kilsheelan,Tipperary,No,No,Yes,Yes",
  "5131,Kilskyre (Robinstown),Meath,No,No,Yes,Yes",
  "4115,Kiltealy (Askinvillar),Wexford,No,No,Yes,Yes",
  "2719,Kiltormer,Galway,No,No,Yes,Yes",
  "8706,Kilworth (Kilally),Cork,No,No,Yes,Yes",
  "2041,Kincasslagh,Donegal,No,No,Yes,Yes",
  "3638,Kingscourt (Drummond),Monaghan,No,No,Yes,Yes",
  "3038,Kingscourt Gypsum,Meath,No,No,Yes,Yes",
  "4631,Kinnegad (Mullingar Road),Westmeath,No,No,Yes,Yes",
  "2802,Kinsale (Voc.Sch.),Cork,No,No,Yes,Yes",
  "3036,Kinsellagh,Sligo,No,No,Yes,Yes",
  "5205,Knightstown,Kerry,No,No,Yes,No",
  "4935,Knock Airport,Mayo,No,Yes,Yes,Yes",
  "6511,Knockaderry (Lissaniska),Limerick,No,No,Yes,Yes",
  "4006,Knockanore,Waterford,No,No,Yes,Yes",
  "2710,Knocknagoshel (Meinleitrim),Kerry,No,No,Yes,Yes",
  "2626,Kylemore Abbey Gardens,Galway,No,No,Yes,Yes",
  "4135,Laherdane (Cum),Mayo,No,No,Yes,Yes",
  "6929,Lanesboro (Cloonadra),Roscommon,No,No,Yes,Yes",
  "4929,Lanesboro (Doire Dharog),Longford,No,No,Yes,Yes",
  "4129,Lecarrow,Roscommon,No,No,Yes,Yes",
  "2726,Leenane (Glanagimla),Galway,No,No,Yes,Yes",
  "1043,Letterkenny (Dromore),Donegal,No,No,Yes,Yes",
  "2285,Limerick Junction,Tipperary,No,No,Yes,No",
  "6719,Limerick Junction (Solohead),Tipperary,No,No,Yes,Yes",
  "2921,Lisdoonvarna (Treatment Plant),Clare,No,No,Yes,Yes",
  "4635,Lisglennon Waterworks,Mayo,No,No,Yes,Yes",
  "4585,Lisglennon Wtp,Mayo,No,No,Yes,Yes",
  "3410,Listowel (Bunaghara),Kerry,No,No,Yes,Yes",
  "3010,Listowel (Gurtocloghane),Kerry,No,No,Yes,Yes",
  "6504,Little Island,Cork,No,No,Yes,Yes",
  "6712,Littleton Ii B. Na M.,Tipperary,No,No,Yes,Yes",
  "6206,Lombardstown (Drompeach),Cork,No,No,Yes,Yes",
  "8806,Lombardstown-Gortmore,Cork,No,No,Yes,Yes",
  "195,Long Kesh,Unlisted,No,No,Yes,No",
  "7011,Loophead-Kilbaha_sth,Clare,No,No,Yes,Yes",
  "2636,Lough Gill,Sligo,No,No,Yes,No",
  "3336,Lough Glencar,Leitrim,No,No,Yes,Yes",
  "5085,Lough Mourne Wtp,Donegal,No,No,Yes,Yes",
  "7885,Lough_easkey_wtp,Sligo,No,No,Yes,Yes",
  "7985,Loughan_house,Cavan,No,No,Yes,Yes",
  "1128,Loughglinn,Roscommon,No,No,Yes,Yes",
  "2721,Loughrea (Rathruddy West),Galway,No,No,Yes,Yes",
  "7214,Lullymore_nature_centre,Kildare,No,No,Yes,Yes",
  "9005,M.Ballaghbeama Gap,Kerry,No,No,Yes,Yes",
  "19023,M.Ballinatona,Wicklow,No,No,Yes,No",
  "9604,M.Ballingeary (Meelin Mtn.),Cork,No,No,Yes,Yes",
  "9704,M.Ballingeary (Tooreenaneen),Cork,No,No,Yes,Yes",
  "9804,M.Ballyvourney (Knockacommeen),Cork,No,No,Yes,Yes",
  "8905,M.Beenreagh Mtn.,Kerry,No,No,Yes,Yes",
  "9936,M.Beltra Forest,Sligo,No,No,Yes,No",
  "9907,M.Crohaun,Waterford,No,No,Yes,Yes",
  "9103,M.Cummeragh No.1,Kerry,No,No,Yes,Yes",
  "9203,M.Cummeragh No.2,Kerry,No,No,Yes,Yes",
  "9303,M.Cummeragh No.3,Kerry,No,No,Yes,Yes",
  "9403,M.Cummeragh No.4,Kerry,No,No,Yes,Yes",
  "9503,M.Cummeragh No.5,Kerry,No,No,Yes,Yes",
  "9220,M.Duff Hill,Wicklow,No,No,Yes,Yes",
  "9420,M.Glenmalure (Cloghernagh For.),Wicklow,No,No,Yes,Yes",
  "9641,M.Glentornan (Grogan More),Donegal,No,No,Yes,Yes",
  "9741,M.Glentornan (L.Nabruckbaddy),Donegal,No,No,Yes,Yes",
  "9942,M.Greencastle (Craughaulin Mtn),Donegal,No,No,Yes,No",
  "9904,M.Inchigeelagh (Pipe Hill),Cork,No,No,Yes,Yes",
  "9940,M.Lough Eske (Burns Mtn.),Donegal,No,No,Yes,Yes",
  "9820,M.Lough Ouler,Wicklow,No,No,Yes,Yes",
  "9827,M.Maam (Mt.Rinavore),Galway,No,No,Yes,No",
  "19323,M.Moanbane No.1,Wicklow,No,No,Yes,Yes",
  "19523,M.Moanbane No.4,Wicklow,No,No,Yes,Yes",
  "8720,M.Mullaghcleevaun,Wicklow,No,No,Yes,Yes",
  "9520,M.Rathdrum (Ballintombay For.),Wicklow,No,No,Yes,Yes",
  "19723,M.Sally Gap,Wicklow,No,No,Yes,Yes",
  "4185,Maam Valley,Galway,No,No,Yes,No",
  "4827,Maam Valley,Galway,No,No,Yes,Yes",
  "275,Mace Head,Galway,Yes,Yes,Yes,Yes",
  "7204,Macroom (Cahirbaroule),Cork,No,No,Yes,Yes",
  "5204,Macroom (Curraleigh),Cork,No,No,Yes,Yes",
  "7604,Macroom (Kilnamartyra),Cork,No,No,Yes,Yes",
  "3804,Macroom (Renaniree),Cork,No,No,Yes,Yes",
  "1332,Malahide Castle,Dublin,No,No,Yes,Yes",
  "1575,Malin Head,Donegal,Yes,Yes,Yes,Yes",
  "706,Mallow (Hazelwood),Cork,No,No,Yes,Yes",
  "3185,Mallow (Hazelwood),Cork,No,No,Yes,Yes",
  "9306,Mallow-Racecourse,Cork,No,No,Yes,Yes",
  "7406,Mallow_(Spahouse),Cork,No,No,Yes,Yes",
  "2236,Manorhamilton (Amorset),Leitrim,No,No,Yes,Yes",
  "1275,Markree,Sligo,Yes,Yes,Yes,Yes",
  "1519,Meelick (Victoria Lock),Offaly,No,No,Yes,Yes",
  "6906,Millstreet (Coomlogane),Cork,No,No,Yes,Yes",
  "6506,Millstreet Sewage Works,Cork,No,No,Yes,Yes",
  "6585,Millstreet_drishane_castle,Cork,No,No,Yes,Yes",
  "3027,Milltown,Galway,No,No,Yes,Yes",
  "8206,Mitchelstown (Glenatluckey),Cork,No,No,Yes,Yes",
  "639,Monaghan (Castleshane),Monaghan,No,No,Yes,Yes",
  "739,Monaghan (Knockroe),Monaghan,No,No,Yes,Yes",
  "1416,Monamolin,Wexford,No,No,Yes,Yes",
  "5311,Moneypoint E.S.B.,Clare,No,No,Yes,Yes",
  "820,Moneystown,Wicklow,No,No,Yes,Yes",
  "575,Moore Park,Cork,Yes,Yes,Yes,Yes",
  "2385,Mount Russell,Limerick,No,No,Yes,No",
  "5306,Mount Russell,Limerick,No,No,Yes,Yes",
  "5485,Mountbellew_agric_col,Galway,No,No,Yes,Yes",
  "2526,Moyard (Shanbolard),Galway,No,No,Yes,Yes",
  "5527,Moycullen (Loughwell),Galway,No,No,Yes,Yes",
  "5531,Moynalty (Shancarnan),Meath,No,No,Yes,No",
  "1975,Mt Dillon,Roscommon,Yes,Yes,Yes,Yes",
  "1417,Mullagh (Carrowlagan),Clare,No,No,Yes,Yes",
  "6312,Mullinahone (Killaghy),Tipperary,No,No,Yes,Yes",
  "6912,Mullinavat (Glendonnell),Kilkenny,No,No,Yes,Yes",
  "9612,Mullinavat_garrygaug,Kilkenny,No,No,Yes,Yes",
  "875,Mullingar,Westmeath,Yes,Yes,Yes,Yes",
  "1233,Mulrany (Doughbeg),Mayo,No,No,Yes,Yes",
  "1033,Murrisk,Mayo,No,No,Yes,Yes",
  "8906,Mushera,Cork,No,No,Yes,Yes",
  "6104,Muskerry (Golf Club),Cork,No,No,Yes,Yes",
  "5323,Naas (C.B.S.),Kildare,No,No,Yes,Yes",
  "8423,Naas (Osberstown),Kildare,No,No,Yes,Yes",
  "885,Navan (Randalstown),Meath,No,No,Yes,No",
  "7485,Nealstown,Laois,No,No,Yes,Yes",
  "5714,New Ross W.W.,Wexford,No,No,Yes,No",
  "4237,Newbliss (Crappagh),Monaghan,No,No,Yes,Yes",
  "3637,Newbliss (Drumshannon),Monaghan,No,No,Yes,Yes",
  "5711,Newcastle West (Castle Demesne),Limerick,No,No,Yes,Yes",
  "7306,Newmarket (New Street),Cork,No,No,Yes,Yes",
  "5206,Newmarket Ballinatona P.H.,Cork,No,No,Yes,Yes",
  "1175,Newport,Mayo,Yes,Yes,Yes,Yes",
  "1733,Newport (Ardagh Lodge),Mayo,No,No,Yes,Yes",
  "6919,Newport (Coole),Tipperary,No,No,Yes,Yes",
  "833,Newport (Furnace),Mayo,No,No,Yes,Yes",
  "2724,Newtownmountkennedy Forest Lab.,Wicklow,No,No,Yes,Yes",
  "375,Oak Park,Carlow,Yes,Yes,Yes,Yes",
  "1308,Old Ross (Dunanore),Wexford,No,No,Yes,Yes",
  "2420,Oldbridge (Oakview),Wicklow,No,No,Yes,Yes",
  "1338,Omeath,Louth,No,No,Yes,Yes",
  "5427,Oughterard Golf Club,Galway,No,No,Yes,Yes",
  "4213,Parknahown Cullahill,Laois,No,No,Yes,Yes",
  "4811,Patrickswell (Dooneen),Limerick,No,No,Yes,Yes",
  "5514,Paulstown (Shankill Castle),Kilkenny,No,No,Yes,Yes",
  "5737,Pettigo (Belault),Donegal,No,No,Yes,Yes",
  "1042,Pettigo (Lough Derg),Donegal,No,No,Yes,Yes",
  "175,Phoenix Park,Dublin,Yes,Yes,Yes,Yes",
  "1185,Piltown (Agr Coll),Kilkenny,No,No,Yes,No",
  "5912,Piltown (Kildalton Agr.Coll.),Kilkenny,No,No,Yes,No",
  "6114,Pollmounty Fish Farm,Carlow,No,No,Yes,Yes",
  "1485,Portlaoise Wwtp,Laois,No,No,Yes,No",
  "8212,Portlaw-Mayfield Ii,Waterford,No,No,Yes,Yes",
  "1819,Portumna O.P.W.,Galway,No,No,Yes,Yes",
  "2242,Quigley'S Point (Three Trees),Donegal,No,No,Yes,Yes",
  "2017,Quilty,Clare,No,No,Yes,Yes",
  "2342,Raphoe (Tops),Donegal,No,No,Yes,Yes",
  "5185,Raphoe (Tops),Donegal,No,No,Yes,Yes",
  "5111,Rathkeale (Duxton),Limerick,No,No,Yes,Yes",
  "9406,Rathmore_bounard,Kerry,No,No,Yes,Yes",
  "4331,Rathwire,Westmeath,No,No,Yes,Yes",
  "2432,Ratoath,Meath,No,No,Yes,Yes",
  "3438,Riverstown (Glenmore Upper),Louth,No,No,Yes,Yes",
  "4605,Roads,Kerry,No,No,Yes,Yes",
  "1075,Roches Point,Cork,Yes,Yes,Yes,Yes",
  "3210,Rockchapel,Cork,No,No,Yes,Yes",
  "5829,Roscommon (Voc.Sch.) Ii,Roscommon,No,No,Yes,Yes",
  "7585,Roscommon_wwtp,Roscommon,No,No,Yes,Yes",
  "6119,Roscrea (New Road),Tipperary,No,No,Yes,Yes",
  "4202,Rosscarbery (Froe),Cork,No,No,Yes,Yes",
  "3140,Rossinver Organic Centre,Leitrim,No,No,Yes,Yes",
  "1725,Roundstone,Galway,No,No,Yes,Yes",
  "2425,Roundstone_toombeola,Galway,No,No,Yes,Yes",
  "1024,Roundwood (Filter Beds),Wicklow,No,No,Yes,Yes",
  "6819,Scarriff (Fossabeg),Clare,No,No,Yes,Yes",
  "5004,Shanagarry North,Cork,No,No,Yes,Yes",
  "6111,Shanagolden (Old Abbey),Limerick,No,No,Yes,Yes",
  "6185,Shanganagh Wwtp,Dublin,No,No,Yes,No",
  "518,Shannon Airport,Clare,No,Yes,Yes,Yes",
  "5437,Shantonagh (Tooa),Monaghan,No,No,Yes,Yes",
  "3402,Sherkin Island,Cork,No,No,Yes,Yes",
  "775,Sherkinisland,Cork,Yes,Yes,Yes,Yes",
  "4819,Silvermines Mtns.(Curreeny),Tipperary,No,No,Yes,Yes",
  "4302,Skibereen (Watertreatmentplant),Cork,No,No,Yes,Yes",
  "3936,Skreen Ii,Sligo,No,No,Yes,Yes",
  "5231,Slane (Ardcalf),Meath,No,No,Yes,Yes",
  "3513,Slieve Bloom Mtns.(Nealstown),Laois,No,No,Yes,Yes",
  "2936,Sligo Airport,Sligo,No,No,Yes,Yes",
  "5285,Sligo Airport,Sligo,No,No,Yes,Yes",
  "1103,Sneem,Kerry,No,No,Yes,Yes",
  "2203,Sneem (Boolananave),Kerry,No,No,Yes,Yes",
  "3285,Springfield Castle,Limerick,No,No,Yes,Yes",
  "6011,Springfield Castle,Limerick,No,No,Yes,Yes",
  "8823,Straffan (Turnings),Kildare,No,No,Yes,Yes",
  "3335,Straide,Mayo,No,No,Yes,Yes",
  "4685,Straide,Mayo,No,No,Yes,Yes",
  "1242,Stranorlar (Cavan Lower),Donegal,No,No,Yes,No",
  "6329,Strokestown (Carrowclogher),Roscommon,No,No,Yes,Yes",
  "1208,Taghmon (Kilgarvan),Wexford,No,No,Yes,Yes",
  "6406,Tallow Kilmore,Waterford,No,No,Yes,Yes",
  "7706,Tallowbridge,Waterford,No,No,Yes,Yes",
  "7111,Tarbert-Kilpadogue,Kerry,No,No,Yes,Yes",
  "1143,Termon (Goldrum),Donegal,No,No,Yes,Yes",
  "6829,Termonbarry,Longford,No,No,Yes,Yes",
  "4085,Terryland Wtp,Galway,No,No,Yes,No",
  "1285,Thomastown (Mt Juliet),Kilkenny,No,No,Yes,No",
  "4913,Thomastown (Mt. Juliet),Kilkenny,No,No,Yes,No",
  "2185,Thurles Racecourse,Tipperary,No,No,Yes,No",
  "8712,Thurles Racecourse,Tipperary,No,No,Yes,No",
  "2520,Tinahely (Mucklagh),Wicklow,No,No,Yes,Yes",
  "3538,Togher (Barmeath Castle),Louth,No,No,Yes,Yes",
  "4927,Tourmakeady (Watertreatmentplant,Mayo,No,No,Yes,Yes",
  "4785,Tourmakeady Wtp,Mayo,No,No,Yes,Yes",
  "1509,Tralee (Lisaboula),Kerry,No,No,Yes,Yes",
  "1209,Tralee U.D.C.,Kerry,No,No,Yes,No",
  "2309,Tralee U.D.C. Yard,Kerry,No,No,Yes,Yes",
  "2207,Tramore (Ard Na Groi),Waterford,No,No,Yes,Yes",
  "4285,Tuam Wwtp,Galway,No,No,Yes,Yes",
  "1218,Tulla,Clare,No,No,Yes,Yes",
  "3585,Tulla Wtp,Clare,No,No,Yes,Yes",
  "4515,Tullow (Ardoyne Glebe),Carlow,No,No,Yes,Yes",
  "4415,Tullow (Waterworks),Carlow,No,No,Yes,Yes",
  "5637,Tullyco (Artonagh),Cavan,No,No,Yes,Yes",
  "3022,Tyrrellspass,Westmeath,No,No,Yes,Yes",
  "2275,Valentia Observatory,Kerry,Yes,Yes,Yes,Yes",
  "3705,Ventry The Boat Slip,Kerry,No,No,Yes,Yes",
  "6031,Virginia,Cavan,No,No,Yes,Yes",
  "6131,Virginia (Murmod Ii),Cavan,No,No,Yes,Yes",
  "1812,Waterford (Tycor),Waterford,No,No,Yes,Yes",
  "1385,Waterford Tycor,Waterford,No,No,Yes,No",
  "5804,Watergrasshill (Tinageragh),Cork,No,No,Yes,Yes",
  "703,Waterville Octive No.9,Kerry,No,No,Yes,Yes",
  "5827,Westport (Ayle),Mayo,No,No,Yes,Yes",
  "1433,Westport (Carrabawn),Mayo,No,No,Yes,Yes",
  "3415,Wexford (Newtown W.W.),Wexford,No,No,Yes,Yes",
  "185,Wexford Wildfowl Reserve,Wexford,No,No,Yes,No",
  "4815,Wexford Wildfowl Reserve,Wexford,No,No,Yes,Yes",
  "5031,Wilkinstown (Yellow River),Meath,No,No,Yes,Yes",
  "3021,Woodlawn,Galway,No,No,Yes,Yes",
  "4106,Youghal (Glendine W.W.),Waterford,No,No,Yes,Yes",
  "6485,Youghal_wwtp,Cork,No,No,Yes,Yes",
  "326,Aasleagh Hse.,Mayo,No,No,Yes,Yes",
  "1726,Aasleagh Lodge,Mayo,No,No,Yes,Yes",
  "610,Abbeydorney G.S.,Kerry,No,No,Yes,Yes",
  "110,Abbeyfeale (Presbytery),Limerick,No,No,Yes,Yes",
  "410,Abbeyfeale (Springmount),Limerick,No,No,Yes,Yes",
  "1410,Abbeyfeale (St.Ita'S Coll.),Limerick,No,No,Yes,Yes",
  "4713,Abbeyleix,Laois,No,No,Yes,Yes",
  "613,Abbeyleix (Blandsfort),Laois,No,No,Yes,Yes",
  "113,Abbeyleix (Laburnum Lodge),Laois,No,No,Yes,Yes",
  "3313,Abbeyleix G.S.,Laois,No,No,Yes,Yes",
  "1230,Abbeyshrule G.S.,Longford,No,No,Yes,Yes",
  "334,Achill Sound G.S.,Mayo,No,No,Yes,Yes",
  "1035,Aclare G.S.,Sligo,No,No,Yes,Yes",
  "2811,Adare G.S.,Limerick,No,No,Yes,Yes",
  "628,Ahascragh (Clonbrock),Galway,No,No,Yes,Yes",
  "1728,Ahascragh G.S.,Galway,No,No,Yes,Yes",
  "9012,Aherlow (Mackenagh),Tipperary,No,No,Yes,Yes",
  "3414,Allenwood (Gen.Stn.),Kildare,No,No,Yes,Yes",
  "1203,Allihies G.S.,Cork,No,No,Yes,Yes",
  "2142,Altnapaste,Donegal,No,No,Yes,Yes",
  "2220,Annamoe (Glendalough House),Wicklow,No,No,Yes,Yes",
  "306,Araglen G.S.,Cork,No,No,Yes,Yes",
  "5006,Araglen Trout Farm,Cork,No,No,Yes,No",
  "6806,Araglen Trout Farm Ii,Cork,No,No,Yes,Yes",
  "1716,Ardamine House (Middletown Hse),Wexford,No,No,Yes,Yes",
  "2141,Ardara (Lurganboy),Donegal,No,No,Yes,Yes",
  "841,Ardara (Woodhill),Donegal,No,No,Yes,Yes",
  "1541,Ardara(Kilgole),Donegal,No,No,Yes,Yes",
  "2238,Ardee (De La Salle),Louth,No,No,Yes,Yes",
  "438,Ardee (Lisrenny),Louth,No,No,Yes,Yes",
  "2738,Ardee O.P.W.,Louth,No,No,Yes,Yes",
  "709,Ardfert G.S.,Kerry,No,No,Yes,Yes",
  "2732,Ardgillan,Dublin,No,No,Yes,No",
  "1111,Ardnacrusha (Power House No.1),Clare,No,No,No,Yes",
  "1321,Ardrahan G.S.,Galway,No,No,Yes,Yes",
  "5929,Arigna Power Station,Roscommon,No,No,Yes,Yes",
  "2720,Arklow (Cooladangan House),Wicklow,No,No,Yes,Yes",
  "1220,Arklow (Shelton Abbey),Wicklow,No,No,Yes,Yes",
  "1920,Arklow Ferrybank,Wicklow,No,No,Yes,Yes",
  "1020,Arklow W.W.,Wicklow,No,No,Yes,Yes",
  "1241,Arranmore Island,Donegal,No,No,Yes,Yes",
  "5137,Arva (Kilgarve),Cavan,No,No,Yes,Yes",
  "1907,Ashtown,Waterford,No,No,Yes,Yes",
  "2911,Askeaton G.S.,Limerick,No,No,Yes,Yes",
  "4711,Askeaton(Cloonreask) G.S.,Limerick,No,No,Yes,Yes",
  "231,Athboy (Frankville),Meath,No,No,Yes,Yes",
  "1031,Athboy (Frayne),Meath,No,No,Yes,Yes",
  "3031,Athboy G.S.,Meath,No,No,Yes,Yes",
  "710,Athea G.S.,Limerick,No,No,Yes,Yes",
  "1121,Athenry (Agr.Coll.),Galway,No,No,Yes,Yes",
  "1221,Athenry (Attymon),Galway,No,No,Yes,Yes",
  "1921,Athenry (Mellowes Agr.Coll.),Galway,No,No,Yes,Yes",
  "2028,Athleague G.S.,Roscommon,No,No,Yes,Yes",
  "6029,Athlone (Moydrum),Westmeath,No,No,Yes,Yes",
  "129,Athlone (Twyford),Westmeath,No,No,Yes,Yes",
  "4014,Athy (Closeburn),Kildare,No,No,Yes,Yes",
  "114,Athy (Cromaboo Bridge),Kildare,No,No,Yes,Yes",
  "614,Athy (Moone),Kildare,No,No,Yes,Yes",
  "5114,Athy (St.Joseph'S Terrace),Kildare,No,No,Yes,Yes",
  "5014,Athy (The Maltings),Kildare,No,No,Yes,Yes",
  "1814,Athy (Voc.Sch.),Kildare,No,No,Yes,Yes",
  "6429,Aughafin,Roscommon,No,No,Yes,Yes",
  "120,Aughavannagh (For.Stn.),Wicklow,No,No,Yes,Yes",
  "5113,Aughnacross,Laois,No,No,Yes,Yes",
  "1320,Aughrim (Ballyteige),Wicklow,No,No,Yes,Yes",
  "920,Aughrim G.S.,Wicklow,No,No,Yes,Yes",
  "1720,Avoca (Copper Mines),Wicklow,No,No,Yes,Yes",
  "1414,Bagenalstown (Fenagh Hse.),Carlow,No,No,Yes,Yes",
  "5314,Bagenalstown (Fenagh Ii),Carlow,No,No,Yes,Yes",
  "5914,Bagenalstown (Kildreenagh),Carlow,No,No,Yes,Yes",
  "6214,Bagenalstown (Rathellin),Carlow,No,No,Yes,Yes",
  "3631,Bailieboro' Castle,Cavan,No,No,Yes,Yes",
  "2431,Bailieboro' G.S.,Cavan,No,No,Yes,Yes",
  "1532,Balbriggan (Kilsaugh),Dublin,No,No,Yes,Yes",
  "832,Balbriggan (Trans.Stn.),Dublin,No,No,Yes,Yes",
  "208,Baldwinstown G.S.,Wexford,No,No,Yes,Yes",
  "1835,Balla G.S.,Mayo,No,No,Yes,Yes",
  "5213,Ballacolla (Farren House),Laois,No,No,Yes,Yes",
  "3413,Ballacolla G.S.,Laois,No,No,Yes,Yes",
  "3629,Ballaghaderreen (Voc.Sch.),Roscommon,No,No,Yes,Yes",
  "1335,Ballina (Trans.Stn.),Mayo,No,No,Yes,Yes",
  "135,Ballina Rectory,Mayo,No,No,Yes,Yes",
  "1104,Ballinacurra,Cork,No,No,Yes,Yes",
  "5304,Ballinacurra No.2,Cork,No,No,Yes,Yes",
  "1636,Ballinafad G.S.,Sligo,No,No,Yes,Yes",
  "7129,Ballinagare,Roscommon,No,No,Yes,Yes",
  "2937,Ballinagh G.S.,Cavan,No,No,Yes,Yes",
  "2504,Ballinagree (Horsemount),Cork,No,No,Yes,Yes",
  "2904,Ballinagree (Mushera),Cork,No,No,Yes,Yes",
  "2429,Ballinahown G.S.,Westmeath,No,No,Yes,Yes",
  "1613,Ballinakill (Salesian Coll.),Laois,No,No,Yes,Yes",
  "1429,Ballinalee (For.Stn.),Longford,No,No,Yes,Yes",
  "629,Ballinameen G.S.,Roscommon,No,No,Yes,Yes",
  "3337,Ballinamore,Leitrim,No,No,Yes,Yes",
  "3737,Ballinamore (Creevy),Leitrim,No,No,Yes,Yes",
  "1837,Ballinamore (Maryville),Leitrim,No,No,Yes,Yes",
  "2329,Ballinamuck,Longford,No,No,Yes,Yes",
  "506,Ballinamult G.S.,Waterford,No,No,Yes,Yes",
  "2728,Ballinasloe (St.Enda'S),Galway,No,No,Yes,Yes",
  "2328,Ballinasloe (The Pines),Galway,No,No,Yes,Yes",
  "2428,Ballinasloe(Kilclooney),Galway,No,No,Yes,Yes",
  "828,Ballinasloe(St.Brigid'S Hosp.),Galway,No,No,Yes,Yes",
  "720,Ballinastoe,Wicklow,No,No,Yes,Yes",
  "2304,Ballincurrig G.S.,Cork,No,No,Yes,Yes",
  "328,Ballinderry G.S.,Roscommon,No,No,Yes,Yes",
  "3327,Ballindine G.S.,Mayo,No,No,Yes,Yes",
  "6415,Ballindoney House (Templeludigan,Wexford,No,No,Yes,No",
  "4002,Ballineen,Cork,No,No,Yes,Yes",
  "2602,Ballineen G.S.,Cork,No,No,Yes,Yes",
  "4613,Ballingarry (Jessefield House),Tipperary,No,No,Yes,Yes",
  "1013,Ballingarry Sth. G.S.,Tipperary,No,No,Yes,Yes",
  "104,Ballinhassig Rectory,Cork,No,No,Yes,Yes",
  "428,Ballinlough (Disp. Res.),Roscommon,No,No,Yes,Yes",
  "3827,Ballinrobe (Creagh),Mayo,No,No,Yes,Yes",
  "1727,Ballinrobe G.S.,Mayo,No,No,Yes,Yes",
  "903,Ballinskelligs G.S.,Kerry,No,No,Yes,Yes",
  "2102,Ballinspittle G.S.,Cork,No,No,Yes,Yes",
  "1736,Ballintogher G.S.,Sligo,No,No,Yes,Yes",
  "940,Ballintra G.S.,Donegal,No,No,Yes,Yes",
  "4402,Ballintrideen,Cork,No,No,Yes,Yes",
  "1228,Ballintubber G.S.,Roscommon,No,No,Yes,Yes",
  "3012,Ballinure G.S.,Tipperary,No,No,Yes,Yes",
  "1731,Ballivor G.S.,Meath,No,No,Yes,Yes",
  "1815,Ballon G.S.,Carlow,No,No,Yes,Yes",
  "937,Ballybay (Trans.Stn.),Monaghan,No,No,Yes,Yes",
  "6037,Ballybay_wetlands,Monaghan,No,No,Yes,Yes",
  "342,Ballybofey (Barnesmore Gap),Donegal,No,No,Yes,Yes",
  "1142,Ballybofey (Lough Mourne),Donegal,No,No,Yes,Yes",
  "1842,Ballybofey Lough Mourne Ii,Donegal,No,No,Yes,Yes",
  "4414,Ballybrittas,Laois,No,No,Yes,Yes",
  "1435,Ballycastle G.S.,Mayo,No,No,Yes,Yes",
  "237,Ballyconnell G.S.,Cavan,No,No,Yes,Yes",
  "634,Ballycroy G.S.,Mayo,No,No,Yes,Yes",
  "308,Ballycullane G.S.,Wexford,No,No,Yes,Yes",
  "622,Ballycumber (Belair),Offaly,No,No,Yes,Yes",
  "722,Ballycumber (Boher Sch.),Offaly,No,No,Yes,Yes",
  "3122,Ballycumber (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "922,Ballycumber G.S.,Offaly,No,No,Yes,Yes",
  "1702,Ballydehob G.S.,Cork,No,No,Yes,Yes",
  "3906,Ballydesmond (East) G.S.,Cork,No,No,Yes,Yes",
  "4306,Ballydesmond (Turreengarrive),Kerry,No,No,Yes,Yes",
  "1006,Ballydesmond G.S.,Cork,No,No,Yes,Yes",
  "5106,Ballydineen Doneraile,Cork,No,No,Yes,Yes",
  "810,Ballyduff G.S.,Kerry,No,No,Yes,Yes",
  "2124,Ballyedmonduff,Dublin,No,No,Yes,Yes",
  "2621,Ballyfa,Galway,No,No,Yes,Yes",
  "409,Ballyferriter G.S.,Kerry,No,No,Yes,Yes",
  "3713,Ballyfin (Patrician Coll.),Laois,No,No,Yes,Yes",
  "1528,Ballyforan G.S.,Roscommon,No,No,Yes,Yes",
  "2228,Ballygar,Galway,No,No,Yes,Yes",
  "728,Ballygar (Aughrane),Galway,No,No,Yes,Yes",
  "1427,Ballyglass G.S.,Mayo,No,No,Yes,Yes",
  "927,Ballyglunin Hse.,Galway,No,No,Yes,Yes",
  "737,Ballyhaise (Agr.Coll.),Cavan,No,No,Yes,Yes",
  "2913,Ballyhale G.S.,Kilkenny,No,No,Yes,Yes",
  "5235,Ballyhaunis (Aghamore),Mayo,No,No,Yes,Yes",
  "5135,Ballyhaunis (Coogue South),Mayo,No,No,Yes,Yes",
  "2827,Ballyhaunis (Voc.Sch.),Mayo,No,No,Yes,Yes",
  "427,Ballyhean G.S.,Mayo,No,No,Yes,Yes",
  "809,Ballyheigue G.S.,Kerry,No,No,Yes,Yes",
  "430,Ballyjamesduff G.S.,Cavan,No,No,Yes,Yes",
  "2311,Ballylanders G.S.,Limerick,No,No,Yes,Yes",
  "1411,Ballylongford G.S.,Kerry,No,No,Yes,Yes",
  "3412,Ballylooby G.S.,Tipperary,No,No,Yes,Yes",
  "3612,Ballymacarbery G.S.,Waterford,No,No,Yes,Yes",
  "9412,Ballymacarbry (Graignagower),Tipperary,No,No,Yes,No",
  "105,Ballymacelligot Rectory,Kerry,No,No,Yes,Yes",
  "130,Ballymahon (Newcastle),Longford,No,No,Yes,Yes",
  "1430,Ballymahon (Voc.Sch.),Longford,No,No,Yes,Yes",
  "2924,Ballyman Bray,Wicklow,No,No,Yes,Yes",
  "2128,Ballymoe G.S.,Galway,No,No,Yes,Yes",
  "535,Ballymoghany G.S.,Sligo,No,No,Yes,Yes",
  "330,Ballymore G.S.,Westmeath,No,No,Yes,Yes",
  "3536,Ballymote (Culfadda),Sligo,No,No,Yes,Yes",
  "3136,Ballymote (Lissananny),Sligo,No,No,Yes,Yes",
  "2136,Ballymote (Rathmullen),Sligo,No,No,Yes,Yes",
  "1836,Ballymote (Voc.Sch.),Sligo,No,No,Yes,Yes",
  "1136,Ballymote G.S.,Sligo,No,No,Yes,Yes",
  "5115,Ballymurn (Tilhill),Wexford,No,No,Yes,Yes",
  "730,Ballynacargy G.S.,Westmeath,No,No,Yes,Yes",
  "1730,Ballynacarrigy (Rath Castle),Westmeath,No,No,Yes,Yes",
  "1630,Ballynacarrigy (Rock Brook)Gs,Westmeath,No,No,Yes,Yes",
  "1325,Ballynahinch (For.Stn.),Galway,No,No,Yes,Yes",
  "325,Ballynahinch Castle,Galway,No,No,Yes,Yes",
  "426,Ballynakill Rectory,Galway,No,No,Yes,Yes",
  "2211,Ballyneety G.S.,Limerick,No,No,Yes,Yes",
  "2006,Ballynoe G.S.,Cork,No,No,Yes,Yes",
  "3512,Ballyporeen G.S.,Tipperary,No,No,Yes,Yes",
  "2013,Ballyragget G.S.,Kilkenny,No,No,Yes,Yes",
  "2337,Ballyshannon (Cliff Hse.),Donegal,No,No,Yes,Yes",
  "4737,Ballyshannon (Laheen),Donegal,No,No,Yes,Yes",
  "6112,Ballyshonock Reservoir,Waterford,No,No,Yes,Yes",
  "1914,Ballytore G.S.,Kildare,No,No,Yes,Yes",
  "1235,Ballyvary G.S.,Mayo,No,No,Yes,Yes",
  "1521,Ballyvaughan,Clare,No,No,Yes,Yes",
  "1618,Ballyvaughan (Corkscrew Hill),Clare,No,No,Yes,Yes",
  "1621,Ballyvaughan (Gragan West),Clare,No,No,Yes,Yes",
  "1721,Ballyvaughan (Gregan'S Castle),Clare,No,No,Yes,Yes",
  "2604,Ballyvourney (Clountycarty),Cork,No,No,Yes,Yes",
  "1704,Ballyvourney G.S.,Cork,No,No,Yes,Yes",
  "3314,Ballywilliam G.S.,Wexford,No,No,Yes,Yes",
  "3715,Baltinglass G.S.,Wicklow,No,No,Yes,Yes",
  "1719,Banagher (Canal Hse.),Offaly,No,No,Yes,Yes",
  "6319,Banagher Malting Company,Offaly,No,No,Yes,Yes",
  "4102,Bandon (Coolfadda),Cork,No,No,Yes,Yes",
  "502,Bandon (Floraville),Cork,No,No,Yes,Yes",
  "5102,Bandon (Hillview),Cork,No,No,Yes,Yes",
  "5602,Bandon (The Gully),Cork,No,No,Yes,Yes",
  "1502,Bandon (Voc.Sch.),Cork,No,No,Yes,Yes",
  "1634,Bangor Erris (Kiltane),Mayo,No,No,Yes,Yes",
  "2134,Bangor Erris (Muingnahalloona),Mayo,No,No,Yes,Yes",
  "434,Bangor Erris G.S.,Mayo,No,No,Yes,Yes",
  "3312,Bansha (Chair Hill For.Stn.),Tipperary,No,No,Yes,Yes",
  "7506,Banteer (Glensouth),Cork,No,No,Yes,Yes",
  "2206,Banteer G.S.,Cork,No,No,Yes,Yes",
  "1101,Bantry (Ardnagashel),Cork,No,No,Yes,Yes",
  "2301,Bantry (Donemark),Cork,No,No,Yes,No",
  "1801,Bantry (Dromleigh),Cork,No,No,Yes,Yes",
  "401,Bantry (Drumclugh),Cork,No,No,Yes,Yes",
  "501,Bantry (Glancreagh),Cork,No,No,Yes,Yes",
  "2401,Bantry (Letterlickey),Cork,No,No,Yes,Yes",
  "2101,Bantry (Rooska),Cork,No,No,Yes,Yes",
  "1201,Bantry (St.Joseph'S Hosp.),Cork,No,No,Yes,Yes",
  "301,Bantry (Voc.Sch.),Cork,No,No,Yes,Yes",
  "101,Bantry(The Old Rectory),Cork,No,No,Yes,No",
  "3006,Barna,Kerry,No,No,Yes,Yes",
  "2127,Barnaderg G.S.,Galway,No,No,Yes,Yes",
  "2634,Barnatra (Knocknalower),Mayo,No,No,Yes,Yes",
  "1324,Barndarrig G.S.,Wicklow,No,No,Yes,Yes",
  "2505,Barraduff G.S.,Kerry,No,No,Yes,Yes",
  "7614,Barraghcore House (Goresbridge),Kilkenny,No,No,Yes,No",
  "9123,Barrockstown,Meath,No,No,Yes,Yes",
  "805,Beaufort G.S.,Kerry,No,No,Yes,Yes",
  "131,Beauparc,Meath,No,No,Yes,No",
  "4327,Belclare (Agr.Res.Stn.),Galway,No,No,Yes,Yes",
  "1223,Belgard Castle,Dublin,No,No,Yes,Yes",
  "1234,Bellacorrick (Lachtanvack),Mayo,No,No,Yes,Yes",
  "934,Bellacorrick (Moneynierin),Mayo,No,No,Yes,Yes",
  "1734,Bellacorrick (Nahelly),Mayo,No,No,Yes,Yes",
  "3535,Bellacorrick (Shanvolahan),Mayo,No,No,Yes,Yes",
  "1334,Bellacorrick (Srahnakilly),Mayo,No,No,Yes,Yes",
  "534,Bellacorrick G.S.,Mayo,No,No,Yes,Yes",
  "707,Belle Lake (Filter Stn.),Waterford,No,No,Yes,Yes",
  "6837,Belleek,Unlisted,No,No,Yes,No",
  "1632,Bellewstown,Meath,No,No,Yes,Yes",
  "3322,Belmont Mills,Offaly,No,No,Yes,Yes",
  "822,Belmont O.P.W.,Offaly,No,No,Yes,Yes",
  "1937,Belturbet (Voc.Sch.),Cavan,No,No,Yes,Yes",
  "2137,Benbrack Mtn. (Pottore),Leitrim,No,No,Yes,Yes",
  "2213,Bennettsbridge G.S.,Kilkenny,No,No,Yes,Yes",
  "1619,Birdhill (Parteen Weir),Tipperary,No,No,Yes,Yes",
  "4919,Birr,Offaly,No,Yes,Yes,No",
  "919,Birr (John'S Mall),Offaly,No,No,Yes,Yes",
  "119,Birr Castle,Offaly,No,No,Yes,No",
  "337,Blacklion G.S.,Cavan,No,No,Yes,Yes",
  "8223,Blackrock,Dublin,No,No,Yes,Yes",
  "134,Blacksod Point S.W.S.,Mayo,No,No,Yes,Yes",
  "2522,Blackwater (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "2003,Blackwater Fishery,Kerry,No,No,Yes,Yes",
  "616,Blackwater G.S.,Wexford,No,No,Yes,Yes",
  "8723,Blanchardstown (Auburn Ave),Dublin,No,No,Yes,Yes",
  "2209,Blennerville (Curragraigue),Kerry,No,No,Yes,Yes",
  "5023,Blessington G.S.,Wicklow,No,No,Yes,Yes",
  "5906,Boherboe,Cork,No,No,Yes,Yes",
  "1206,Boherbue G.S.,Cork,No,No,Yes,Yes",
  "735,Bonniconlon G.S.,Mayo,No,No,Yes,Yes",
  "821,Bookeen G.S.,Galway,No,No,Yes,Yes",
  "2322,Boora,Offaly,No,No,Yes,Yes",
  "7414,Borris,Carlow,No,No,Yes,No",
  "2414,Borris G.S.,Carlow,No,No,Yes,Yes",
  "1413,Borris In Ossory G.S.,Laois,No,No,Yes,Yes",
  "519,Borrisokane (Slevyr),Tipperary,No,No,Yes,Yes",
  "419,Borrisokane (Trans.Stn.),Tipperary,No,No,Yes,No",
  "3419,Borrisokane G.S.,Tipperary,No,No,Yes,Yes",
  "2812,Borrisoleigh G.S.,Tipperary,No,No,Yes,Yes",
  "7329,Boyle (Lowpark),Roscommon,No,No,Yes,Yes",
  "1329,Boyle (Rockingham),Roscommon,No,No,Yes,Yes",
  "3529,Boyle (Voc.Sch.),Roscommon,No,No,Yes,Yes",
  "5423,Brannockstown (Sallymount),Kildare,No,No,Yes,Yes",
  "2524,Bray (Avoca Ave.),Wicklow,No,No,Yes,Yes",
  "4224,Bray (Fassaroe),Wicklow,No,No,Yes,No",
  "1424,Bray G.S.,Wicklow,No,No,Yes,Yes",
  "623,Brittas,Dublin,No,No,Yes,Yes",
  "6811,Broadford (Hurdlestown),Clare,No,No,Yes,No",
  "111,Broadford (Woodfield),Clare,No,No,No,Yes",
  "1711,Broadford G.S.,Clare,No,No,Yes,Yes",
  "1710,Brosna,Kerry,No,No,Yes,Yes",
  "1610,Brosna (Mt.Eagle),Kerry,No,No,Yes,Yes",
  "3110,Brosna (Scalp),Kerry,No,No,Yes,Yes",
  "3711,Bruff,Limerick,No,No,Yes,Yes",
  "341,Bunbeg G.S.,Donegal,No,No,Yes,Yes",
  "1915,Bunclody G.S.,Wexford,No,No,Yes,Yes",
  "3315,Bunclody(Carrickduff)G.S.,Carlow,No,No,Yes,Yes",
  "543,Buncrana G.S.,Donegal,No,No,Yes,Yes",
  "143,Buncrana Rectory,Donegal,No,No,Yes,Yes",
  "1740,Bundoran (Magheracar)G.S.,Donegal,No,No,Yes,Yes",
  "340,Bundoran G.S.,Donegal,No,No,Yes,Yes",
  "2434,Bunnahowen (Muingnachree),Mayo,No,No,Yes,Yes",
  "1938,Bush (Voc.Sch.),Louth,No,No,Yes,Yes",
  "1606,Buttevant G.S.,Cork,No,No,Yes,Yes",
  "5902,Caheragh,Cork,No,No,Yes,No",
  "3111,Caherconlish G.S.,Limerick,No,No,Yes,Yes",
  "1112,Cahir (Scartnaglorane For.),Tipperary,No,No,Yes,Yes",
  "412,Cahir Abbey,Tipperary,No,No,Yes,Yes",
  "4812,Cahir Park,Tipperary,No,No,Yes,Yes",
  "4915,Caim (Monglass),Wexford,No,No,Yes,Yes",
  "4313,Callan (Green Street),Kilkenny,No,No,Yes,Yes",
  "4813,Callan (Mallardstown),Kilkenny,No,No,Yes,Yes",
  "2313,Callan (St.Augustine St.),Kilkenny,No,No,Yes,Yes",
  "1409,Camp (Deelis),Kerry,No,No,Yes,Yes",
  "2109,Camp (Glannagalt),Kerry,No,No,Yes,Yes",
  "4805,Camp (Sliabh),Kerry,No,No,Yes,No",
  "209,Camp G.S.,Kerry,No,No,Yes,Yes",
  "3114,Campile G.S.,Wexford,No,No,Yes,Yes",
  "3002,Cape Clear,Cork,No,No,Yes,Yes",
  "1906,Cappagh G.S.,Waterford,No,No,Yes,Yes",
  "3019,Cappamore G.S.,Limerick,No,No,Yes,Yes",
  "4205,Cappanalea Glencar,Kerry,No,No,Yes,Yes",
  "3219,Cappawhite G.S.,Tipperary,No,No,Yes,Yes",
  "1106,Cappoquin (Mt.Melleray),Waterford,No,No,Yes,Yes",
  "3106,Cappoquin Hse.,Waterford,No,No,Yes,Yes",
  "1638,Carlingford G.S.,Louth,No,No,Yes,Yes",
  "4214,Carlow (Agr.Res.Stn.),Carlow,No,No,Yes,Yes",
  "514,Carlow (Browne'S Hill),Carlow,No,No,Yes,Yes",
  "4814,Carlow (Oak Park),Carlow,No,No,Yes,Yes",
  "1214,Carlow (Sugar Factory),Carlow,No,No,Yes,Yes",
  "2114,Carlow (Trans.Stn.),Carlow,No,No,Yes,Yes",
  "1625,Carna (Marine Biology Stn.),Galway,No,No,Yes,Yes",
  "925,Carna G.S.,Galway,No,No,Yes,Yes",
  "245,Carndonagh (Rocksmount),Donegal,No,No,Yes,Yes",
  "3815,Carne(Churchtown),Wexford,No,No,Yes,Yes",
  "1615,Carnew (Voc.Sch.),Wicklow,No,No,Yes,Yes",
  "3615,Carnsore Point,Wexford,No,No,Yes,Yes",
  "725,Carraroe G.S.,Galway,No,No,Yes,Yes",
  "1540,Carrick (Crove),Donegal,No,No,Yes,Yes",
  "740,Carrick G.S.,Donegal,No,No,Yes,Yes",
  "312,Carrick On Suir (Seskin),Waterford,No,No,Yes,Yes",
  "529,Carrick-On-Shannon (Monastery),Leitrim,No,No,Yes,Yes",
  "2729,Carrick-On-Shannon E.S.B.,Roscommon,No,No,Yes,Yes",
  "608,Carrickbyrne G.S.,Wexford,No,No,Yes,Yes",
  "238,Carrickmacross (Voc.Sch.),Monaghan,No,No,Yes,Yes",
  "3411,Carrigaholt G.S.,Clare,No,No,Yes,Yes",
  "3204,Carrigaline G.S.,Cork,No,No,Yes,Yes",
  "1237,Carrigallen G.S.,Leitrim,No,No,Yes,Yes",
  "1344,Carrigart (Drumreen),Donegal,No,No,Yes,Yes",
  "4104,Carrignavar Coll.,Cork,No,No,Yes,Yes",
  "2204,Carrignavar G.S.,Cork,No,No,Yes,Yes",
  "4504,Carrigtuohill (Tibbotstown),Cork,No,No,Yes,Yes",
  "204,Carrigtuohill Rectory,Cork,No,No,Yes,Yes",
  "118,Carron G.S.,Clare,No,No,Yes,Yes",
  "1518,Carron N.S.,Clare,No,No,Yes,Yes",
  "942,Carrowkeel,Donegal,No,No,Yes,Yes",
  "826,Carrowkennedy G.S.,Mayo,No,No,Yes,Yes",
  "7512,Cashel (Ballykelly),Tipperary,No,No,Yes,Yes",
  "2412,Cashel (C.B.S.),Tipperary,No,No,Yes,Yes",
  "8312,Cashel (Castleblake),Tipperary,No,No,Yes,Yes",
  "2927,Castle Hacket,Galway,No,No,Yes,Yes",
  "2735,Castlebar G.S.,Mayo,No,No,Yes,Yes",
  "235,Castlebar Rectory,Mayo,No,No,Yes,Yes",
  "1138,Castlebellingham G.S.,Louth,No,No,Yes,Yes",
  "3238,Castlebellingham Lynns,Louth,No,No,Yes,Yes",
  "838,Castleblaney G.S.,Monaghan,No,No,Yes,Yes",
  "3838,Castleblayney (Carrickaslane),Monaghan,No,No,Yes,Yes",
  "3138,Castleblayney (Drumgriston),Monaghan,No,No,Yes,Yes",
  "3915,Castlebridge (Ballyboggan),Wexford,No,No,Yes,Yes",
  "5215,Castlebridge (Sewage Works),Wexford,No,No,Yes,Yes",
  "1415,Castlebridge G.S.,Wexford,No,No,Yes,Yes",
  "3213,Castlecomer G.S.,Kilkenny,No,No,No,Yes",
  "713,Castlecomer Hse.,Kilkenny,No,No,Yes,Yes",
  "619,Castleconnell Rectory,Limerick,No,No,Yes,No",
  "2014,Castledermot G.S.,Kildare,No,No,Yes,Yes",
  "642,Castlefin G.S.,Donegal,No,No,Yes,Yes",
  "2029,Castleforbes,Longford,No,No,Yes,Yes",
  "1809,Castlegregory Rough Point,Kerry,No,No,Yes,Yes",
  "2005,Castleisland (Glountaine),Kerry,No,No,Yes,Yes",
  "1305,Castleisland (Voc.Sch.),Kerry,No,No,Yes,Yes",
  "2805,Castleisland O.P.W.,Kerry,No,No,Yes,Yes",
  "905,Castlemaine G.S.,Kerry,No,No,Yes,Yes",
  "4604,Castlemartyr (Dower Br.),Cork,No,No,Yes,Yes",
  "6704,Castlemartyr (Killamucky),Cork,No,No,Yes,Yes",
  "2104,Castlemartyr G.S.,Cork,No,No,Yes,Yes",
  "230,Castlepollard (Pakenham Hall),Westmeath,No,No,Yes,Yes",
  "228,Castlerea (Hanly Sch.),Roscommon,No,No,Yes,Yes",
  "601,Castletownbere (Filane West),Cork,No,No,Yes,Yes",
  "1401,Castletownbere (South Drum),Cork,No,No,Yes,Yes",
  "1001,Castletownbere G.S.,Cork,No,No,Yes,Yes",
  "1501,Castletownbere Southdroum Ii,Cork,No,No,Yes,Yes",
  "1922,Castletowngeoghan G.S.,Westmeath,No,No,Yes,Yes",
  "1122,Castletowngeoghan N.S.,Westmeath,No,No,Yes,Yes",
  "6106,Castletownroche (Naglesborough),Cork,No,No,Yes,Yes",
  "602,Castletownshend (Glenbarrahane),Cork,No,No,Yes,Yes",
  "702,Castletownshend (Seafield),Cork,No,No,Yes,Yes",
  "3702,Castletownshend (The Rocket Hous,Cork,No,No,Yes,Yes",
  "1102,Castletownshend G.S.,Cork,No,No,Yes,Yes",
  "2314,Castlewarren (Nat.Sch.),Kilkenny,No,No,Yes,Yes",
  "1337,Cavan (Trans.Stn.),Cavan,No,No,Yes,Yes",
  "4337,Cavan Loreto College,Cavan,No,No,Yes,Yes",
  "8123,Celbridge (Ardrass House),Kildare,No,No,Yes,Yes",
  "4423,Celbridge G.S.,Kildare,No,No,Yes,Yes",
  "635,Charlestown G.S.,Mayo,No,No,Yes,Yes",
  "643,Churchill G.S.,Donegal,No,No,Yes,Yes",
  "808,Churchtown,Wexford,No,No,Yes,Yes",
  "423,Clane,Kildare,No,No,Yes,Yes",
  "5223,Clane G.S.,Kildare,No,No,Yes,Yes",
  "322,Clara (Trans.Stn.),Offaly,No,No,Yes,Yes",
  "933,Clare Island,Mayo,No,No,Yes,Yes",
  "1333,Clare Island Ii,Mayo,No,No,Yes,Yes",
  "6014,Clashganna Mills,Carlow,No,No,Yes,Yes",
  "926,Cleggan,Galway,No,No,Yes,Yes",
  "1226,Cleggan Farm,Galway,No,No,Yes,Yes",
  "126,Clifden (D.E.Schools),Galway,No,No,Yes,Yes",
  "526,Clifden Rectory,Galway,No,No,Yes,Yes",
  "742,Cloghan,Donegal,No,No,Yes,Yes",
  "7812,Clogheen (Castlegrace),Tipperary,No,No,Yes,Yes",
  "1312,Clogheen (Glenleigh),Tipperary,No,No,Yes,Yes",
  "741,Clogher G.S.,Donegal,No,No,Yes,Yes",
  "1438,Clogherhead G.S.,Louth,No,No,Yes,Yes",
  "313,Clonakenny G.S.,Tipperary,No,No,Yes,Yes",
  "1802,Clonakilty (Agri.Coll.),Cork,No,No,Yes,Yes",
  "3302,Clonakilty (Dunowen Hse.),Cork,No,No,Yes,Yes",
  "802,Clonakilty (Shannon Vale),Cork,No,No,Yes,Yes",
  "6002,Clonakilty (Shannon Vale),Cork,No,No,Yes,No",
  "2702,Clonakilty G.S.,Cork,No,No,Yes,Yes",
  "3829,Clonark G.S.,Roscommon,No,No,Yes,Yes",
  "522,Clonaslee W.W.,Laois,No,No,Yes,Yes",
  "2714,Clonbulloge G.S.,Offaly,No,No,Yes,Yes",
  "7023,Clondalkin,Dublin,No,No,Yes,Yes",
  "2437,Clones,Monaghan,No,Yes,Yes,No",
  "716,Clonevan G.S.,Wexford,No,No,Yes,Yes",
  "2323,Clongowes Wood Coll.,Kildare,No,No,Yes,Yes",
  "445,Clonmany (Meendoran Cottage),Donegal,No,No,Yes,Yes",
  "345,Clonmany (Meendoran Lake),Donegal,No,No,Yes,Yes",
  "2112,Clonmel (Ballingarrane),Tipperary,No,No,Yes,Yes",
  "10012,Clonmel (Bruce Villa),Tipperary,No,No,Yes,No",
  "10112,Clonmel (Glenam),Waterford,No,No,Yes,No",
  "8412,Clonmel (Orchardstown),Tipperary,No,No,Yes,Yes",
  "9212,Clonmel Racecourse,Tipperary,No,No,Yes,Yes",
  "831,Clonmellon G.S.,Westmeath,No,No,Yes,Yes",
  "3015,Clonroche,Wexford,No,No,Yes,Yes",
  "1515,Clonroche G.S.,Wexford,No,No,Yes,Yes",
  "1614,Clonsast (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "2235,Cloonacool G.S.,Sligo,No,No,Yes,Yes",
  "1629,Cloondra O.P.W.,Longford,No,No,Yes,Yes",
  "3129,Cloone G.S.,Leitrim,No,No,Yes,Yes",
  "5629,Cloone(Aughnaglace House),Leitrim,No,No,Yes,Yes",
  "1227,Cloonfad G.S.,Roscommon,No,No,Yes,Yes",
  "6629,Cloontuskert,Roscommon,No,No,Yes,Yes",
  "2535,Cloughbrack Far,Mayo,No,No,Yes,Yes",
  "6619,Cloughjordan (Deerpark),Tipperary,No,No,Yes,Yes",
  "1919,Cloughjordan (Modreeny),Tipperary,No,No,Yes,Yes",
  "3519,Cloughjordan G.S.,Tipperary,No,No,Yes,Yes",
  "6737,Cloverhill,Cavan,No,No,Yes,No",
  "4704,Cloyne (Ballymacandrick),Cork,No,No,Yes,Yes",
  "304,Cloyne (The Deanery),Cork,No,No,Yes,Yes",
  "3104,Cloyne G.S.,Cork,No,No,Yes,Yes",
  "1904,Coachford G.S.,Cork,No,No,Yes,Yes",
  "2031,Collon G.S.,Louth,No,No,Yes,Yes",
  "2836,Collooney,Sligo,No,No,Yes,Yes",
  "3727,Cong (Clogher),Galway,No,No,Yes,Yes",
  "627,Cong (For.Stn.),Galway,No,No,Yes,Yes",
  "6127,Cong (The Glebe),Galway,No,No,Yes,No",
  "4906,Conna (Carrigeen Hill),Cork,No,No,Yes,Yes",
  "1125,Connemara (Cashel Bay),Galway,No,No,Yes,Yes",
  "1626,Connemara National Park,Galway,No,No,Yes,Yes",
  "917,Connolly G.S.,Clare,No,No,Yes,Yes",
  "142,Convoy G.S.,Donegal,No,No,Yes,Yes",
  "936,Coolaney G.S.,Sligo,No,No,Yes,Yes",
  "4729,Coolavin,Sligo,No,No,Yes,Yes",
  "6404,Coolea (Milleens),Cork,No,No,Yes,Yes",
  "416,Coolgreany G.S.,Wexford,No,No,Yes,Yes",
  "302,Coolkelure House,Cork,No,No,Yes,Yes",
  "4013,Coon,Kilkenny,No,No,Yes,Yes",
  "3913,Coon (Hill View Hse.),Kilkenny,No,No,Yes,Yes",
  "1113,Coon (Voc.Sch.),Kilkenny,No,No,Yes,Yes",
  "217,Cooraclare G.S.,Clare,No,No,Yes,Yes",
  "2629,Cootehall G.S.,Roscommon,No,No,Yes,Yes",
  "3437,Cootehill (Comp. Sch.),Cavan,No,No,Yes,Yes",
  "4937,Cootehill (Mountain Lodge),Cavan,No,No,Yes,Yes",
  "4837,Cootehill (Vicars Hill),Cavan,No,No,Yes,Yes",
  "2637,Cootehill (Voc.Sch.),Cavan,No,No,Yes,Yes",
  "2113,Corbetstown G.S.,Kilkenny,No,No,Yes,Yes",
  "4204,Cork (Clover Hill),Cork,No,No,Yes,Yes",
  "5504,Cork (Douglas),Cork,No,No,Yes,Yes",
  "5104,Cork (Fota Island),Cork,No,No,Yes,Yes",
  "5904,Cork (Fota Island) Ii,Cork,No,No,Yes,Yes",
  "7704,Cork (Park View),Cork,No,No,Yes,No",
  "404,Cork (Rochelle Schools),Cork,No,No,Yes,Yes",
  "7804,Cork (The Palace),Cork,No,No,Yes,No",
  "904,Cork (Univ.Coll.),Cork,No,No,Yes,Yes",
  "1304,Cork (Univ.Coll.Farm),Cork,No,No,Yes,Yes",
  "4227,Cornamona,Galway,No,No,Yes,Yes",
  "2027,Corofin G.S.,Galway,No,No,Yes,Yes",
  "938,Corrinshegagh G.S.,Monaghan,No,No,Yes,Yes",
  "2025,Costello Fishery Ii,Galway,No,No,Yes,Yes",
  "916,Courtown Harbour G.S.,Wexford,No,No,Yes,Yes",
  "721,Craughwell G.S.,Galway,No,No,Yes,Yes",
  "1644,Creeslough (Ards Road),Donegal,No,No,Yes,Yes",
  "1628,Creggs G.S.,Galway,No,No,Yes,Yes",
  "3329,Croghan G.S.,Roscommon,No,No,Yes,Yes",
  "1404,Crookstown G.S.,Cork,No,No,Yes,Yes",
  "3211,Croom (Voc.Sch.),Limerick,No,No,Yes,Yes",
  "1831,Crossakiel G.S.,Meath,No,No,Yes,Yes",
  "637,Crossdoney (Kevit Castle),Cavan,No,No,Yes,Yes",
  "3504,Crosshaven G.S.,Cork,No,No,Yes,Yes",
  "1635,Crossmolina G.S.,Mayo,No,No,Yes,Yes",
  "2118,Crusheen (Caherphuca),Clare,No,No,Yes,Yes",
  "818,Crusheen G.S.,Clare,No,No,Yes,Yes",
  "413,Cuffesgrange G.S.,Kilkenny,No,No,Yes,Yes",
  "5614,Curragh Racecourse,Kildare,No,No,Yes,Yes",
  "1633,Curraun,Mayo,No,No,Yes,Yes",
  "3123,Currough No.1,Wicklow,No,No,Yes,Yes",
  "2935,Curry G.S.,Sligo,No,No,Yes,Yes",
  "1714,Daingean G.S.,Offaly,No,No,Yes,Yes",
  "1523,Dalkey (Moytura),Dublin,No,No,Yes,Yes",
  "3423,Dalkey (Torca Hill),Dublin,No,No,Yes,Yes",
  "3024,Deerpark Powerscourt,Wicklow,No,No,Yes,Yes",
  "1724,Delgany (Goodbrook),Wicklow,No,No,Yes,Yes",
  "626,Delphi Lodge,Mayo,No,No,Yes,Yes",
  "731,Delvin G.S.,Westmeath,No,No,Yes,Yes",
  "2622,Derrinlough (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "5029,Derrycashel,Roscommon,No,No,Yes,Yes",
  "6529,Derrycolumb,Longford,No,No,Yes,Yes",
  "6219,Derrymount,Tipperary,No,No,Yes,Yes",
  "6519,Derrymount Ii,Tipperary,No,No,Yes,Yes",
  "103,Derrynane Abbey,Kerry,No,No,Yes,Yes",
  "2326,Dhulough,Mayo,No,No,Yes,Yes",
  "4305,Dingle (Milltown),Kerry,No,No,Yes,Yes",
  "2405,Dingle G.S.,Kerry,No,No,Yes,Yes",
  "2219,Dolla G.S.,Tipperary,No,No,Yes,Yes",
  "1715,Donard G.S.,Wicklow,No,No,Yes,Yes",
  "440,Donegal (Cullionboy W.W.),Donegal,No,No,Yes,Yes",
  "540,Donegal (Dist.Hosp.),Donegal,No,No,Yes,Yes",
  "1706,Doneraile G.S.,Cork,No,No,Yes,Yes",
  "941,Doochary (Cummeen),Donegal,No,No,Yes,Yes",
  "117,Doolin G.S.,Clare,No,No,Yes,Yes",
  "1217,Doonbeg,Clare,No,No,Yes,Yes",
  "1917,Doonbeg (Mcgrath'S Point),Clare,No,No,Yes,Yes",
  "717,Doonbeg G.S.,Clare,No,No,Yes,Yes",
  "504,Douglas Rectory,Cork,No,No,Yes,Yes",
  "1012,Drangan,Tipperary,No,No,Yes,Yes",
  "1602,Drimoleague G.S.,Cork,No,No,Yes,Yes",
  "2902,Drinagh (Co-Op.Ltd.),Cork,No,No,Yes,Yes",
  "2202,Drinagh G.S.,Cork,No,No,Yes,Yes",
  "3831,Drogheda (Killineer),Louth,No,No,Yes,Yes",
  "2131,Drogheda (Trans.Stn.),Louth,No,No,Yes,Yes",
  "4231,Drogheda Saint Olivers,Louth,No,No,Yes,No",
  "536,Dromahair,Leitrim,No,No,Yes,Yes",
  "2418,Dromoland Golf Club,Clare,No,No,Yes,Yes",
  "736,Dromore West G.S.,Sligo,No,No,Yes,Yes",
  "4627,Drum West,Galway,No,No,Yes,Yes",
  "1212,Drumbane G.S.,Tipperary,No,No,Yes,Yes",
  "3736,Drumcliffe (Cullaghbeg),Sligo,No,No,Yes,Yes",
  "711,Drumcollogher G.S.,Limerick,No,No,Yes,Yes",
  "1542,Drumkeen(Legland),Donegal,No,No,Yes,Yes",
  "3929,Drumkeeran (Voc.Sch.),Leitrim,No,No,Yes,Yes",
  "6229,Drumkeeran Vocational School Ii,Leitrim,No,No,Yes,Yes",
  "3029,Drumlish G.S.,Longford,No,No,Yes,Yes",
  "4023,Dublin (Arus An Uachtarain),Dublin,No,No,Yes,Yes",
  "5723,Dublin (Ballsbridge),Dublin,No,No,Yes,Yes",
  "5923,Dublin (Ballymun Ave.),Dublin,No,No,Yes,Yes",
  "9523,Dublin (Blackrock College),Dublin,No,No,Yes,No",
  "1423,Dublin (Bonham St.),Dublin,No,No,Yes,Yes",
  "2423,Dublin (Clontarf),Dublin,No,No,Yes,Yes",
  "6423,Dublin (Coolock Chanel Coll.),Dublin,No,No,Yes,Yes",
  "8023,Dublin (Dundrum),Dublin,No,No,Yes,Yes",
  "10123,Dublin (Fitzwilliam Square),Dublin,No,No,Yes,Yes",
  "1323,Dublin (Kenilworth Sq.),Dublin,No,No,Yes,Yes",
  "1123,Dublin (Leeson St.),Dublin,No,No,Yes,Yes",
  "1623,Dublin (Marrowbone Lane),Dublin,No,No,Yes,Yes",
  "9823,Dublin (Merrion Square),Dublin,No,No,Yes,No",
  "1723,Dublin (Phoenix Park),Dublin,No,No,Yes,Yes",
  "2823,Dublin (Rathfarnham Castle),Dublin,No,No,Yes,Yes",
  "7123,Dublin (St.Paul'S Coll.),Dublin,No,No,Yes,Yes",
  "6523,Dublin (Thorndale Hse.),Dublin,No,No,Yes,Yes",
  "2123,Dublin (Trinity Coll.),Dublin,No,No,Yes,Yes",
  "4123,Dublin (Upr.O'Connell St.),Dublin,No,No,Yes,Yes",
  "2132,Dublin Airport Ii,Dublin,No,No,Yes,No",
  "150,Dublin Airport-Check,Dublin,No,No,No,Yes",
  "7823,Dublin(Pembroke Road),Dublin,No,No,Yes,Yes",
  "9723,Dublin-Navan_road,Dublin,No,No,Yes,Yes",
  "1032,Duleek G.S.,Meath,No,No,Yes,Yes",
  "2223,Dun Laoghaire (Harbour Yd.),Dublin,No,No,Yes,Yes",
  "2023,Dun Laoghaire (People'S Park),Dublin,No,No,Yes,Yes",
  "6223,Dun Laoghaire (Rosmeen Gdns.),Dublin,No,No,Yes,Yes",
  "4623,Dunboyne G.S.,Meath,No,No,Yes,Yes",
  "708,Duncannon G.S.,Wexford,No,No,Yes,Yes",
  "538,Dundalk (Annaskeagh W.W.),Louth,No,No,Yes,Yes",
  "2538,Dundalk (Castletown Mt.),Louth,No,No,Yes,Yes",
  "2338,Dundalk (Heynestown Rectory),Louth,No,No,Yes,Yes",
  "3738,Dundalk (Knockbridge),Louth,No,No,Yes,Yes",
  "2438,Dundalk (Mt.Pleasant),Louth,No,No,Yes,Yes",
  "138,Dundalk (Soldier'S Point),Louth,No,No,Yes,Yes",
  "9023,Dundrum (Dromartin),Dublin,No,No,Yes,Yes",
  "8012,Dundrum (Garryduff),Tipperary,No,No,Yes,Yes",
  "6212,Dundrum (Kilpatrick),Tipperary,No,No,Yes,Yes",
  "6612,Dundrum (Knockavilla),Tipperary,No,No,Yes,Yes",
  "6512,Dundrum (Stook W.W.),Tipperary,No,No,Yes,Yes",
  "3112,Dundrum G.S.,Tipperary,No,No,Yes,Yes",
  "144,Dunfanaghy (St.Patrick'S),Donegal,No,No,Yes,Yes",
  "644,Dunfanaghy G.S.,Donegal,No,No,Yes,Yes",
  "807,Dungarvan (Agr.Res.Stn.),Waterford,No,No,Yes,Yes",
  "2007,Dungarvan (Clonea),Waterford,No,No,Yes,Yes",
  "1607,Dungarvan (Oldcote),Waterford,No,No,Yes,Yes",
  "307,Dungarvan G.S.,Waterford,No,No,Yes,Yes",
  "4804,Dungourney (Ballyeightragh),Cork,No,No,Yes,Yes",
  "140,Dunkineely Rectory,Donegal,No,No,Yes,Yes",
  "1538,Dunleer G.S.,Louth,No,No,Yes,Yes",
  "541,Dunlewy,Donegal,No,No,Yes,Yes",
  "244,Dunlewy (Meenagoppagh),Donegal,No,No,Yes,Yes",
  "6102,Dunmanway,Cork,No,No,Yes,No",
  "2402,Dunmanway (Inchanadreen),Cork,No,No,Yes,Yes",
  "5302,Dunmanway (Keelaraheen),Cork,No,No,Yes,Yes",
  "1402,Dunmanway G.S.,Cork,No,No,Yes,Yes",
  "107,Dunmore East O.P.W.,Waterford,No,No,Yes,Yes",
  "1327,Dunmore G.S.,Galway,No,No,Yes,Yes",
  "3731,Dunsany (Grange),Meath,No,No,Yes,Yes",
  "431,Dunsany Castle,Meath,No,No,Yes,Yes",
  "1331,Dunshaughlin G.S.,Meath,No,No,Yes,Yes",
  "1713,Durrow G.S.,Laois,No,No,Yes,Yes",
  "801,Durrus G.S.,Cork,No,No,Yes,Yes",
  "9923,Eadestown-Carters_hill,Kildare,No,No,Yes,Yes",
  "836,Easkey G.S.,Sligo,No,No,Yes,Yes",
  "1514,Edenderry (The Tunnel),Offaly,No,No,Yes,Yes",
  "314,Edenderry (Tubberdaly),Offaly,No,No,Yes,Yes",
  "3231,Edenderry G.S.,Offaly,No,No,Yes,Yes",
  "630,Edgeworthstown G.S.,Longford,No,No,Yes,Yes",
  "5729,Elphin,Roscommon,No,No,Yes,Yes",
  "3429,Elphin G.S.,Roscommon,No,No,Yes,Yes",
  "3311,Emly G.S.,Tipperary,No,No,Yes,Yes",
  "4914,Emo Court,Laois,No,No,Yes,Yes",
  "239,Emyvale (Drumfurrer),Monaghan,No,No,Yes,Yes",
  "339,Emyvale G.S.,Monaghan,No,No,Yes,Yes",
  "331,Enfield (Summerhill),Meath,No,No,Yes,Yes",
  "1231,Enfield G.S.,Meath,No,No,Yes,Yes",
  "218,Ennis Cappalea,Clare,No,No,Yes,Yes",
  "618,Ennis G.S.,Clare,No,No,Yes,Yes",
  "1118,Ennis Gortnaganniv,Clare,No,No,Yes,Yes",
  "318,Ennis Knockatunna,Clare,No,No,Yes,Yes",
  "4035,Enniscoe,Mayo,No,No,Yes,Yes",
  "5635,Enniscoe,Mayo,No,No,Yes,No",
  "6315,Enniscorthy (Ballyhighland),Wexford,No,No,Yes,No",
  "3515,Enniscorthy (Edermine),Wexford,No,No,No,Yes",
  "5915,Enniscorthy (Enniscorthy Rectory,Wexford,No,No,Yes,No",
  "6015,Enniscorthy (Monart Rectory),Wexford,No,No,Yes,No",
  "6115,Enniscorthy (Monksgrange),Wexford,No,No,Yes,No",
  "6215,Enniscorthy (Summerville),Wexford,No,No,Yes,No",
  "1015,Enniscorthy (Voc.Sch.),Wexford,No,No,Yes,Yes",
  "2715,Enniscorthy (Woodbrook),Wexford,No,No,Yes,Yes",
  "835,Enniscrone G.S.,Sligo,No,No,Yes,Yes",
  "2224,Enniskerry (Ballybrew),Wicklow,No,No,Yes,Yes",
  "2424,Enniskerry (Ballyman Hse.),Wicklow,No,No,Yes,Yes",
  "524,Enniskerry (Ballyorney),Wicklow,No,No,Yes,Yes",
  "2324,Enniskerry (Kilmalin),Wicklow,No,No,Yes,Yes",
  "1517,Ennistymon,Clare,No,No,Yes,Yes",
  "1717,Ennistymon (Ballymacraven),Clare,No,No,Yes,Yes",
  "2317,Ennistymon House,Clare,No,No,Yes,No",
  "1826,Erriff Fisheries,Mayo,No,No,Yes,Yes",
  "1303,Eyeries G.S.,Cork,No,No,Yes,Yes",
  "2819,Eyrecourt G.S.,Galway,No,No,Yes,Yes",
  "8512,Faithlegg (Golf Club),Waterford,No,No,Yes,Yes",
  "744,Falcarragh G.S.,Donegal,No,No,Yes,Yes",
  "221,Fanore G.S.,Clare,No,No,Yes,Yes",
  "804,Farmer'S Cross (Cork Apt.Site),Cork,No,No,Yes,Yes",
  "1129,Farnaught G.S.,Leitrim,No,No,Yes,Yes",
  "2205,Farranfore (Clounlea),Kerry,No,No,Yes,Yes",
  "5005,Farranfore (Kilfelim),Kerry,No,No,Yes,No",
  "4405,Farranfore (Knockaderry),Kerry,No,No,Yes,Yes",
  "2105,Farranfore (Scartaglin),Kerry,No,No,Yes,Yes",
  "1005,Farranfore G.S.,Kerry,No,No,Yes,Yes",
  "719,Feakle Flagmount,Clare,No,No,Yes,Yes",
  "2419,Feakle G.S.,Clare,No,No,Yes,Yes",
  "811,Fedamore G.S.,Limerick,No,No,Yes,Yes",
  "3837,Fenagh (Foxfield N.S.),Leitrim,No,No,Yes,Yes",
  "609,Fenit G.S.,Kerry,No,No,Yes,Yes",
  "1707,Fenor Tramore,Waterford,No,No,Yes,Yes",
  "1022,Ferbane (Lumcloon Bridge),Offaly,No,No,No,Yes",
  "1822,Ferbane G.S.,Offaly,No,No,Yes,Yes",
  "4806,Fermoy (Coolnakilla),Cork,No,No,Yes,Yes",
  "3606,Fermoy (Moore Park),Cork,No,No,Yes,Yes",
  "2606,Fermoy G.S.,Cork,No,No,Yes,Yes",
  "2315,Ferns,Wexford,No,No,Yes,Yes",
  "4315,Ferns Ii,Wexford,No,No,Yes,Yes",
  "4012,Fethard G.S.,Tipperary,No,No,Yes,Yes",
  "408,Fethard On Sea G.S.,Wexford,No,No,Yes,Yes",
  "1330,Finea (Maughera Hatcheries),Cavan,No,No,Yes,Yes",
  "530,Finea G.S.,Cavan,No,No,Yes,Yes",
  "842,Fintown,Donegal,No,No,Yes,Yes",
  "1442,Fintown (Lake View),Donegal,No,No,Yes,Yes",
  "335,Foxford (Coolcronan),Mayo,No,No,Yes,Yes",
  "5335,Foxford (Davitt Street),Mayo,No,No,Yes,Yes",
  "3235,Foxford (Ummoon),Mayo,No,No,Yes,Yes",
  "2135,Foxford G.S.,Mayo,No,No,Yes,Yes",
  "124,Foxrock (Clarebeg),Dublin,No,No,Yes,Yes",
  "211,Foynes (Coolnavee),Limerick,No,No,Yes,Yes",
  "311,Foynes (Voc.Sch.),Limerick,No,No,Yes,No",
  "611,Foynes Airport,Limerick,No,Yes,Yes,Yes",
  "1229,Frenchpark (Corran Hse.),Roscommon,No,No,Yes,Yes",
  "813,Freshford (St.Josephs Coll.),Kilkenny,No,No,Yes,Yes",
  "1640,Frosses (Cronagass),Donegal,No,No,Yes,Yes",
  "2240,Frosses (Meenagran),Donegal,No,No,Yes,Yes",
  "2325,Furbo,Galway,No,No,Yes,Yes",
  "3212,Galbally G.S.,Limerick,No,No,Yes,Yes",
  "3206,Galtee Mountains,Tipperary,No,No,Yes,Yes",
  "7606,Galtee W.W. (Loughananna),Limerick,No,No,Yes,Yes",
  "3427,Galway (Ballybaan Trans.Stn.),Galway,No,No,Yes,Yes",
  "1525,Galway (Colaiste Einde),Galway,No,No,Yes,Yes",
  "227,Galway (Grammar Sch.),Galway,No,No,Yes,Yes",
  "3627,Galway (The Fishery),Galway,No,No,Yes,Yes",
  "727,Galway (Trans.Stn.),Galway,No,No,Yes,Yes",
  "3927,Galway (Univ.Coll.),Galway,No,No,Yes,Yes",
  "5327,Galway Racecourse,Galway,No,No,Yes,Yes",
  "2021,Galway S.W.S.,Galway,No,Yes,Yes,Yes",
  "2232,Garristown (Tobergregan),Dublin,No,No,Yes,Yes",
  "932,Garristown G.S.,Dublin,No,No,Yes,Yes",
  "6914,Garryhill (Milltown),Carlow,No,No,Yes,Yes",
  "3422,Geashill,Offaly,No,No,Yes,Yes",
  "1434,Geesala,Mayo,No,No,Yes,Yes",
  "2034,Geesala Peat Power Ltd.,Mayo,No,No,Yes,Yes",
  "1029,Geevagh G.S.,Sligo,No,No,Yes,Yes",
  "902,Glandore Rectory,Cork,No,No,Yes,Yes",
  "3404,Glanmire (Northesk),Cork,No,No,Yes,Yes",
  "2306,Glantaine G.S.,Cork,No,No,Yes,Yes",
  "2529,Glasson G.S.,Westmeath,No,No,Yes,Yes",
  "1134,Glenamoy,Mayo,No,No,Yes,Yes",
  "734,Glenamoy G.S.,Mayo,No,No,Yes,Yes",
  "5523,Glenasmole (Castlekelly),Dublin,No,No,Yes,Yes",
  "5105,Glenbeigh,Kerry,No,No,Yes,Yes",
  "1805,Glenbeigh G.S.,Kerry,No,No,Yes,Yes",
  "2106,Glencairn (St.Mary'S Abbey),Waterford,No,No,Yes,Yes",
  "1441,Glencolumbkille (Cashel),Donegal,No,No,Yes,Yes",
  "1741,Glencolumbkille (Drimroe),Donegal,No,No,Yes,Yes",
  "641,Glencolumbkille G.S.,Donegal,No,No,Yes,Yes",
  "3424,Glencree (Aurora),Wicklow,No,No,Yes,Yes",
  "1624,Glencullen (Tibradden),Dublin,No,No,Yes,Yes",
  "2320,Glendalough,Wicklow,No,No,Yes,Yes",
  "320,Glendalough (For.Stn.),Wicklow,No,No,Yes,Yes",
  "420,Glendalough For.(Laragh),Wicklow,No,No,Yes,Yes",
  "1537,Glenfarne G.S.,Leitrim,No,No,Yes,Yes",
  "1701,Glengarriff (Rossdoon),Cork,No,No,Yes,Yes",
  "329,Glengevlin G.S.,Cavan,No,No,Yes,Yes",
  "533,Glenisland G.S.,Mayo,No,No,Yes,Yes",
  "220,Glenmalure (For.Stn.),Wicklow,No,No,Yes,Yes",
  "1120,Glenmalure For.(Kirikee),Wicklow,No,No,Yes,Yes",
  "914,Glenmore (Railway Stn),Kilkenny,No,No,Yes,Yes",
  "1114,Glenmore (Rathinure),Kilkenny,No,No,Yes,Yes",
  "1419,Glenstal Priory,Limerick,No,No,Yes,Yes",
  "2541,Glentornan,Donegal,No,No,Yes,Yes",
  "1534,Glenturk,Mayo,No,No,Yes,Yes",
  "1244,Glenveagh,Donegal,No,No,Yes,Yes",
  "7206,Glenville (Glenasack),Cork,No,No,Yes,Yes",
  "2406,Glenville G.S.,Cork,No,No,Yes,Yes",
  "2011,Glin G.S.,Limerick,No,No,Yes,Yes",
  "1014,Glynn G.S.,Carlow,No,No,Yes,Yes",
  "116,Gorey (Courtown House),Wexford,No,No,Yes,Yes",
  "1316,Gorey (Knockmullen),Wexford,No,No,Yes,Yes",
  "216,Gorey (Ram'S Gate),Wexford,No,No,Yes,Yes",
  "1216,Gorey (Treatment Works),Wexford,No,No,Yes,Yes",
  "1916,Gorey (Wells),Wexford,No,No,Yes,No",
  "816,Gorey G.S.,Wexford,No,No,Yes,Yes",
  "1432,Gormanston,Meath,No,No,Yes,Yes",
  "1421,Gort (Derrybrien),Galway,No,No,Yes,Yes",
  "421,Gort G.S.,Galway,No,No,Yes,Yes",
  "2740,Gortnaleck,Sligo,No,No,Yes,Yes",
  "2704,Gouganebarra,Cork,No,No,Yes,Yes",
  "528,Gowla (Exp.Stn.),Galway,No,No,Yes,Yes",
  "1737,Gowna (Sallaghan Bridge),Cavan,No,No,Yes,Yes",
  "3614,Graiguenamanagh,Carlow,No,No,Yes,Yes",
  "123,Granabeg,Wicklow,No,No,Yes,No",
  "1030,Granard G.S.,Longford,No,No,Yes,Yes",
  "1830,Granard Springstown,Longford,No,No,Yes,Yes",
  "1007,Grange (Ballylangadon),Waterford,No,No,Yes,Yes",
  "6614,Grange Con,Wicklow,No,No,Yes,Yes",
  "640,Grange G.S.,Sligo,No,No,Yes,Yes",
  "338,Greenore,Louth,No,No,Yes,Yes",
  "4324,Greystones (Burnaby Lodge),Wicklow,No,No,Yes,No",
  "3724,Greystones (Charlesland G.C.),Wicklow,No,No,Yes,Yes",
  "724,Greystones (Inglefield),Wicklow,No,No,Yes,Yes",
  "424,Greystones (Mt.Offaly),Wicklow,No,No,Yes,Yes",
  "4424,Greystones (Rathdown Hse.),Wicklow,No,No,Yes,No",
  "4619,Gurteen (Agr.Coll.),Tipperary,No,No,Yes,Yes",
  "527,Gurteen G.S.,Galway,No,No,Yes,Yes",
  "1236,Gurteen G.S.,Sligo,No,No,Yes,Yes",
  "1341,Gweedore (Gen.Stn.),Donegal,No,No,Yes,Yes",
  "241,Gweedore (Meenacuing),Donegal,No,No,Yes,Yes",
  "141,Gweedore E.S.B.(Clady),Donegal,No,No,Yes,Yes",
  "1738,Hackballscross G.S.,Louth,No,No,Yes,Yes",
  "115,Hacketstown Rectory,Carlow,No,No,Yes,Yes",
  "4511,Herbertstown (Agr.Res.Stn.),Limerick,No,No,Yes,Yes",
  "912,Hollyford G.S.,Tipperary,No,No,Yes,Yes",
  "315,Hollyfort G.S.,Wexford,No,No,Yes,Yes",
  "1527,Hollymount G.S.,Mayo,No,No,Yes,Yes",
  "5123,Hollywood G.S.,Wicklow,No,No,Yes,Yes",
  "2244,Horn Head,Donegal,No,No,Yes,No",
  "4111,Hospital (Voc.Sch.),Limerick,No,No,Yes,Yes",
  "6023,Howth (D.C.),Dublin,No,No,Yes,Yes",
  "3023,Howth (Danesfort),Dublin,No,No,Yes,Yes",
  "2623,Howth Castle,Dublin,No,No,Yes,Yes",
  "2613,Inistioge G.S.,Kilkenny,No,No,Yes,Yes",
  "1002,Innishannon G.S.,Cork,No,No,Yes,Yes",
  "3802,Innishannonn (Skevenish),Cork,No,No,Yes,Yes",
  "1038,Inniskeen G.S.,Monaghan,No,No,Yes,Yes",
  "2534,Inver,Mayo,No,No,Yes,Yes",
  "2840,Inver,Donegal,No,No,Yes,Yes",
  "425,Inverin G.S.,Galway,No,No,Yes,Yes",
  "475,Johnstown Castle,Wexford,No,No,No,Yes",
  "915,Johnstown Castle,Wexford,No,No,Yes,Yes",
  "3013,Johnstown G.S.,Kilkenny,No,No,Yes,Yes",
  "1132,Julianstown G.S.,Meath,No,No,Yes,Yes",
  "106,Kanturk (Castlecor),Cork,No,No,Yes,Yes",
  "2129,Keadue G.S.,Roscommon,No,No,Yes,Yes",
  "901,Kealkil G.S.,Cork,No,No,Yes,Yes",
  "2001,Kealkill East,Cork,No,No,Yes,Yes",
  "1301,Kealkill(Maughanaclea),Cork,No,No,Yes,Yes",
  "2234,Keel (Sandy Banks),Mayo,No,No,Yes,Yes",
  "834,Keel G.S.,Mayo,No,No,Yes,Yes",
  "931,Kells (Headfort),Meath,No,No,Yes,Yes",
  "4029,Kenagh (Derraghan),Longford,No,No,Yes,Yes",
  "5129,Kenagh (Lough Bannow),Longford,No,No,Yes,Yes",
  "5429,Kenagh Begnagh,Longford,No,No,Yes,Yes",
  "2829,Kenagh G.S.,Longford,No,No,Yes,Yes",
  "1503,Kenmare (Doon),Kerry,No,No,Yes,Yes",
  "303,Kenmare (Dromore Castle),Kerry,No,No,Yes,Yes",
  "203,Kenmare (Sheen Falls),Kerry,No,No,Yes,Yes",
  "503,Kenmare (Voc.Sch.),Kerry,No,No,Yes,Yes",
  "2144,Kerrykeel (Shore Road),Donegal,No,No,Yes,Yes",
  "1044,Kerrykeel G.S.,Donegal,No,No,Yes,Yes",
  "2022,Kilbeggan G.S.,Westmeath,No,No,Yes,Yes",
  "7106,Kilbeheny (Ballinatona),Limerick,No,No,Yes,Yes",
  "3514,Kilberry,Kildare,No,No,Yes,Yes",
  "2502,Kilbrittain G.S.,Cork,No,No,Yes,Yes",
  "2140,Kilcar (For.Stn.),Donegal,No,No,Yes,Yes",
  "2421,Kilchreest G.S.,Galway,No,No,Yes,Yes",
  "3523,Kilcock G.S.,Kildare,No,No,Yes,Yes",
  "621,Kilcolgan G.S.,Galway,No,No,Yes,Yes",
  "1827,Kilconly G.S.,Galway,No,No,Yes,Yes",
  "1028,Kilconnel G.S.,Galway,No,No,Yes,Yes",
  "3028,Kilconnel Rectory,Galway,No,No,Yes,No",
  "2624,Kilcoole,Wicklow,No,No,Yes,Yes",
  "1522,Kilcormac G.S.,Offaly,No,No,Yes,Yes",
  "1601,Kilcrohane (Rosskerrig),Cork,No,No,Yes,Yes",
  "701,Kilcrohane G.S.,Cork,No,No,Yes,Yes",
  "4723,Kilcullen G.S.,Kildare,No,No,Yes,Yes",
  "714,Kildare (St.Brigid'S Deanery),Kildare,No,No,Yes,Yes",
  "3714,Kildare G.S.,Kildare,No,No,Yes,Yes",
  "1516,Kildermot,Wexford,No,No,Yes,Yes",
  "5606,Kildorrery,Cork,No,No,Yes,Yes",
  "4406,Kildorrery G.S.,Cork,No,No,Yes,Yes",
  "1511,Kildysart G.S.,Clare,No,No,Yes,Yes",
  "918,Kilfenora G.S.,Clare,No,No,Yes,Yes",
  "2511,Kilfinane G.S.,Limerick,No,No,Yes,Yes",
  "5411,Kilfinnane Education Centre,Limerick,No,No,Yes,Yes",
  "1003,Kilgarvan,Kerry,No,No,Yes,Yes",
  "517,Kilkee G.S.,Clare,No,No,Yes,Yes",
  "435,Kilkelly,Mayo,No,No,Yes,Yes",
  "3613,Kilkenny,Kilkenny,No,Yes,Yes,Yes",
  "1313,Kilkenny (Co.Hosp.),Kilkenny,No,No,Yes,Yes",
  "5413,Kilkenny (Cramer'S Grove),Kilkenny,No,No,Yes,No",
  "3813,Kilkenny (Lavistown House),Kilkenny,No,No,Yes,Yes",
  "5713,Kilkenny Castle,Kilkenny,No,No,Yes,No",
  "1213,Kilkenny G.S.,Kilkenny,No,No,Yes,Yes",
  "407,Kill G.S.,Waterford,No,No,Yes,Yes",
  "4523,Kill G.S.,Kildare,No,No,Yes,Yes",
  "1535,Killala G.S.,Mayo,No,No,Yes,Yes",
  "319,Killaloe (Ballina),Tipperary,No,No,Yes,Yes",
  "5119,Killaloe O.P.W.,Clare,No,No,Yes,Yes",
  "5515,Killanne (Corrageen),Wexford,No,No,Yes,Yes",
  "236,Killargue G.S.,Leitrim,No,No,Yes,Yes",
  "605,Killarney (B.V.M.Park),Kerry,No,No,Yes,Yes",
  "2905,Killarney (Drom Aulinn),Kerry,No,No,Yes,Yes",
  "3505,Killarney (Farm Centre),Kerry,No,No,Yes,Yes",
  "3005,Killarney (Golf Club),Kerry,No,No,Yes,Yes",
  "3105,Killarney (Gortdromakiery),Kerry,No,No,Yes,Yes",
  "2705,Killarney (Gt.Southern Hotel),Kerry,No,No,Yes,Yes",
  "3405,Killarney (Lissivigeen N.S.),Kerry,No,No,Yes,Yes",
  "1105,Killarney (Muckross For.Stn.),Kerry,No,No,Yes,Yes",
  "505,Killarney (St.Finan'S Hosp.),Kerry,No,No,Yes,Yes",
  "205,Killarney (The Reeks),Kerry,No,No,Yes,Yes",
  "1526,Killary Youth Hostel,Galway,No,No,Yes,Yes",
  "606,Killenagh G.S.,Waterford,No,No,Yes,Yes",
  "6012,Killenaule (Riversdale),Tipperary,No,No,Yes,Yes",
  "3912,Killenaule (Voc.Sch.),Tipperary,No,No,Yes,Yes",
  "137,Killeshandra (Castle Hamilton),Cavan,No,No,No,Yes",
  "437,Killeshandra G.S.,Cavan,No,No,Yes,Yes",
  "4537,Killeshandra Town Lake,Cavan,No,No,Yes,Yes",
  "2919,Killimor G.S.,Galway,No,No,Yes,Yes",
  "723,Killiney (Rathleigh),Dublin,No,No,Yes,Yes",
  "5823,Killiney (Tedburn),Dublin,No,No,Yes,Yes",
  "2605,Killorglin (Voc.Sch.),Kerry,No,No,Yes,Yes",
  "3805,Killorglin V.S. Ii,Kerry,No,No,Yes,Yes",
  "3531,Killucan (Hyde Park),Westmeath,No,No,Yes,Yes",
  "2831,Killucan G.S.,Westmeath,No,No,Yes,Yes",
  "5831,Killucan(Ballyhaw),Westmeath,No,No,Yes,Yes",
  "215,Killurin G.S.,Wexford,No,No,Yes,Yes",
  "1140,Killybegs,Donegal,No,No,Yes,Yes",
  "2940,Killybegs Waterworks,Donegal,No,No,Yes,Yes",
  "4312,Kilmacow G.S.,Kilkenny,No,No,Yes,Yes",
  "743,Kilmacrennan G.S.,Donegal,No,No,Yes,Yes",
  "1412,Kilmacthomas (Ballyshunnock),Waterford,No,No,No,Yes",
  "1927,Kilmaine G.S.,Mayo,No,No,Yes,Yes",
  "1818,Kilmaley A.F.T.,Clare,No,No,Yes,Yes",
  "4311,Kilmallock (L.Gur),Limerick,No,No,Yes,Yes",
  "2411,Kilmallock G.S.,Limerick,No,No,Yes,Yes",
  "1311,Kilmeedy (Heathfield),Limerick,No,No,Yes,Yes",
  "3811,Kilmeedy G.S.,Limerick,No,No,Yes,Yes",
  "2631,Kilmessan G.S.,Meath,No,No,Yes,Yes",
  "1017,Kilmihil (Voc.Sch.),Clare,No,No,Yes,Yes",
  "2713,Kilmoganny G.S.,Kilkenny,No,No,Yes,Yes",
  "508,Kilmore Quay G.S.,Wexford,No,No,Yes,Yes",
  "929,Kilmovee G.S.,Mayo,No,No,Yes,Yes",
  "1016,Kilmuckridge (Morriscastle),Wexford,No,No,Yes,Yes",
  "316,Kilmuckridge (Upton Hydro),Wexford,No,No,Yes,Yes",
  "4437,Kilnaleck (Omard),Cavan,No,No,Yes,Yes",
  "1137,Kilnaleck G.S.,Cavan,No,No,Yes,Yes",
  "1930,Kilnaleck Tullyboy Crosserlough,Cavan,No,No,Yes,Yes",
  "2619,Kilrickle G.S.,Galway,No,No,Yes,Yes",
  "625,Kilronan G.S.,Galway,No,No,Yes,Yes",
  "3911,Kilrush (Dist.Hosp.),Clare,No,No,Yes,Yes",
  "5211,Kilrush Ballynote West,Clare,No,No,Yes,Yes",
  "3712,Kilsheelan G.S.,Tipperary,No,No,Yes,Yes",
  "715,Kiltealy,Wexford,No,No,Yes,Yes",
  "415,Kiltegan G.S.,Wicklow,No,No,Yes,Yes",
  "2035,Kiltimagh G.S.,Mayo,No,No,Yes,Yes",
  "3935,Kiltimagh G.S.Ii,Mayo,No,No,Yes,Yes",
  "1240,Kiltyclogher,Leitrim,No,No,Yes,Yes",
  "2706,Kilworth G.S.,Cork,No,No,Yes,Yes",
  "1744,Kindrum,Donegal,No,No,Yes,Yes",
  "738,Kingscourt G.S.,Cavan,No,No,Yes,Yes",
  "3240,Kinlough (Edenville),Leitrim,No,No,Yes,Yes",
  "1340,Kinlough G.S.,Leitrim,No,No,Yes,Yes",
  "1131,Kinnegad G.S.,Westmeath,No,No,Yes,Yes",
  "5619,Kinnitty Castle,Offaly,No,No,Yes,Yes",
  "2019,Kinnitty G.S.,Offaly,No,No,Yes,Yes",
  "102,Kinsale (Nohoval Rectory),Cork,No,No,Yes,Yes",
  "3502,Kinsale (Rathbeg),Cork,No,No,Yes,Yes",
  "1202,Kinsale (Scilly Hse.),Cork,No,No,Yes,Yes",
  "3102,Kinsale (St.Josephs Convent),Cork,No,No,Yes,Yes",
  "202,Kinsale (Walton Court),Cork,No,No,Yes,Yes",
  "9106,Kinsalebeg-Ferrypoint,Waterford,No,No,Yes,Yes",
  "1232,Kinsaley (Agr.Res.Stn.),Dublin,No,No,Yes,Yes",
  "521,Kinvara G.S.,Galway,No,No,Yes,Yes",
  "6123,Kippure (T.V.Trans.Stn.),Wicklow,No,No,Yes,Yes",
  "911,Knock G.S.,Clare,No,No,Yes,Yes",
  "1935,Knock G.S.,Mayo,No,No,Yes,Yes",
  "1712,Knockaderry Resv.No.1,Waterford,No,No,Yes,Yes",
  "1912,Knockaderry Resv.No.2,Waterford,No,No,Yes,Yes",
  "411,Knocklong (Kilfrush),Limerick,No,No,Yes,Yes",
  "9623,Knocklyon (St.Columcille'S),Dublin,No,No,Yes,Yes",
  "3306,Knockmealdown Mtns. (The Gap),Waterford,No,No,Yes,Yes",
  "2910,Knocknagoshel (Lower Derk),Kerry,No,No,Yes,Yes",
  "910,Knocknagoshel G.S.,Kerry,No,No,Yes,Yes",
  "2926,Kylemore Castle,Galway,No,No,Yes,No",
  "3511,Labasheeda G.S.,Clare,No,No,Yes,Yes",
  "7004,Ladysbridge-Parknahyla,Cork,No,No,Yes,Yes",
  "2327,Laghtgeorge G.S.,Galway,No,No,Yes,Yes",
  "1735,Laherdane G.S.,Mayo,No,No,Yes,Yes",
  "817,Lahinch G.S.,Clare,No,No,Yes,Yes",
  "1023,Lambay Island,Dublin,No,No,Yes,Yes",
  "5529,Lanesboro Cullbeg,Roscommon,No,No,Yes,Yes",
  "2229,Lanesboro O.P.W.,Roscommon,No,No,Yes,Yes",
  "2620,Laragh (Trooperstown),Wicklow,No,No,Yes,Yes",
  "1403,Lauragh G.S.,Kerry,No,No,Yes,Yes",
  "1530,Lavagh (Ballyheelan),Cavan,No,No,Yes,Yes",
  "1932,Laytown (The Ninch),Meath,No,No,Yes,No",
  "1832,Laytown G.S.,Meath,No,No,Yes,Yes",
  "207,Leamybrien G.S.,Waterford,No,No,Yes,Yes",
  "2302,Leap G.S.,Cork,No,No,Yes,Yes",
  "2214,Leighlinbridge G.S.,Carlow,No,No,Yes,Yes",
  "729,Leitrim G.S.,Leitrim,No,No,Yes,Yes",
  "4223,Leixlip (Gen.Stn.),Dublin,No,No,Yes,Yes",
  "2422,Lemanaghan (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "726,Letterfrack G.S.,Galway,No,No,Yes,Yes",
  "1243,Letterkenny (Magherenan),Donegal,No,No,Yes,Yes",
  "443,Letterkenny G.S.,Donegal,No,No,Yes,Yes",
  "825,Lettermore G.S.,Galway,No,No,Yes,Yes",
  "242,Lifford (Dist.Hosp.),Donegal,No,No,Yes,Yes",
  "6911,Limerick (Georges Street),Limerick,No,No,Yes,No",
  "5611,Limerick (Golf Club),Limerick,No,No,Yes,Yes",
  "1011,Limerick (Mulgrave St.),Limerick,No,No,Yes,Yes",
  "2611,Limerick (O'Curry St.)G.S.,Limerick,No,No,Yes,Yes",
  "5011,Limerick (Old Cork Road),Limerick,No,No,Yes,Yes",
  "4411,Limerick (Sexton St.)C.B.S.,Limerick,No,No,Yes,Yes",
  "511,Limerick (The Crescent),Limerick,No,No,Yes,Yes",
  "1018,Lisacasey G.S.,Clare,No,No,Yes,Yes",
  "1617,Lisdoonvarna (Cahermacnaghten),Clare,No,No,Yes,Yes",
  "4702,Lisheen,Cork,No,No,Yes,Yes",
  "8506,Lismore,Waterford,No,No,Yes,Yes",
  "206,Lismore Castle,Waterford,No,No,No,Yes",
  "9506,Lismore Castle,Waterford,No,No,Yes,No",
  "336,Lissadell G.S.,Sligo,No,No,Yes,Yes",
  "2310,Listowel (Grogeen),Kerry,No,No,Yes,Yes",
  "2010,Listowel (Inch),Kerry,No,No,Yes,Yes",
  "1810,Listowel (Rathea),Kerry,No,No,Yes,Yes",
  "2210,Listowel (St.Michael'S Coll.),Kerry,No,No,Yes,Yes",
  "1010,Listowel (Trans.Stn.),Kerry,No,No,Yes,Yes",
  "1110,Listowel G.S.,Kerry,No,No,Yes,Yes",
  "4412,Littleton,Tipperary,No,No,Yes,Yes",
  "1910,Lixnaw G.S.,Kerry,No,No,Yes,Yes",
  "2510,Lixnaw Garrynagore,Kerry,No,No,Yes,Yes",
  "5329,Longford (Knockahaw),Longford,No,No,Yes,Yes",
  "4429,Longford (St.Joseph'S Hospital),Longford,No,No,Yes,Yes",
  "1631,Longwood G.S.,Meath,No,No,Yes,Yes",
  "3319,Lorrha G.S.,Tipperary,No,No,Yes,Yes",
  "7904,Lota Lodge No.1,Cork,No,No,Yes,No",
  "8004,Lota Lodge No.2,Cork,No,No,Yes,No",
  "3236,Lough Arrow,Sligo,No,No,Yes,Yes",
  "1924,Lough Bray Cottage,Wicklow,No,No,Yes,Yes",
  "620,Lough Dan,Wicklow,No,No,Yes,Yes",
  "1820,Lough Dan (Oldbridge),Wicklow,No,No,Yes,Yes",
  "240,Lough Eske (Clogher),Donegal,No,No,Yes,Yes",
  "1940,Lough Eske (Drimnacarry),Donegal,No,No,Yes,Yes",
  "1840,Lough Eske (Edergole),Donegal,No,No,Yes,Yes",
  "2040,Lough Eske (Keadue),Donegal,No,No,Yes,Yes",
  "4037,Lough Gowna (Glenbrook),Cavan,No,No,Yes,Yes",
  "3602,Lough Hyne,Cork,No,No,Yes,Yes",
  "1620,Lough Nahanagan,Wicklow,No,No,Yes,Yes",
  "943,Lough Salt,Donegal,No,No,Yes,Yes",
  "2120,Lough Tay,Wicklow,No,No,Yes,No",
  "1041,Loughanure (Voc.Sch.),Donegal,No,No,Yes,Yes",
  "1021,Loughrea G.S.,Galway,No,No,Yes,Yes",
  "433,Louisburgh (Old Head Hotel),Mayo,No,No,Yes,Yes",
  "226,Louisburgh (Uggool),Mayo,No,No,Yes,Yes",
  "633,Louisburgh G.S.,Mayo,No,No,Yes,Yes",
  "1238,Louth G.S.,Louth,No,No,Yes,Yes",
  "9423,Lucan (Hermitage G.C.),Dublin,No,No,Yes,Yes",
  "7623,Lucan (U.C.D.),Dublin,No,No,Yes,Yes",
  "4823,Lucan G.S.,Dublin,No,No,Yes,Yes",
  "2020,Luggala Gate Lodge,Wicklow,No,No,Yes,Yes",
  "4314,Lullymore (Agr.Res.Stn.),Kildare,No,No,Yes,Yes",
  "2514,Lullymore (Bord Na Mona),Kildare,No,No,Yes,Yes",
  "432,Lusk (Nevitt),Dublin,No,No,Yes,Yes",
  "632,Lusk G.S.,Dublin,No,No,Yes,Yes",
  "1732,Lusk Nevitt Ii,Dublin,No,No,Yes,Yes",
  "1505,Lyranes (Caragh River Area),Kerry,No,No,Yes,Yes",
  "3305,Lyranes-Upper(Caragh Rvr.Area),Kerry,No,No,Yes,Yes",
  "510,Lyreacrumpane,Kerry,No,No,Yes,Yes",
  "2110,Lyreacrumpane (Carrigcannon),Kerry,No,No,Yes,Yes",
  "1510,Lyreacrumpane (Reenagown),Kerry,No,No,Yes,Yes",
  "9620,M.Aughavannagh(Slievemaan For),Wicklow,No,No,Yes,Yes",
  "8820,M.Aughrim (Carrickashane),Wicklow,No,No,Yes,Yes",
  "8920,M.Aughrim (Mucklagh For.),Wicklow,No,No,Yes,Yes",
  "9105,M.Ballaghisheen Gap,Kerry,No,No,Yes,Yes",
  "18723,M.Ballinagee,Wicklow,No,No,Yes,Yes",
  "9812,M.Bansha (Rossadrehid),Tipperary,No,No,Yes,Yes",
  "9815,M.Blackstairs Mountain,Wexford,No,No,Yes,Yes",
  "9914,M.Blackstairs Mtns.(Knockroe),Carlow,No,No,Yes,Yes",
  "19123,M.Brockey Lodge,Wicklow,No,No,Yes,Yes",
  "9602,M.Cape Clear Bird Observations,Cork,No,No,Yes,Yes",
  "9702,M.Coolkelure (Dromdrasdil),Cork,No,No,Yes,Yes",
  "9802,M.Coolkelure (Pig'S Hill),Cork,No,No,Yes,Yes",
  "9603,M.Cummeragh No.6,Kerry,No,No,Yes,Yes",
  "9703,M.Cummeragh No.7,Kerry,No,No,Yes,Yes",
  "9903,M.Cummeragh No.7a,Kerry,No,No,Yes,Yes",
  "9803,M.Cummeragh No.8,Kerry,No,No,Yes,Yes",
  "19223,M.Currough No.2,Wicklow,No,No,Yes,Yes",
  "18823,M.Currough No.2a,Wicklow,No,No,Yes,Yes",
  "9020,M.Djouce Mtn.,Wicklow,No,No,Yes,Yes",
  "9931,M.Donadea Forest,Meath,No,No,Yes,Yes",
  "9938,M.Dundalk (Ballymakellett),Louth,No,No,Yes,Yes",
  "9941,M.Dunlewy (Crystal Rock),Donegal,No,No,Yes,Yes",
  "9915,M.Glen Imaal(Ballinabarny For),Wicklow,No,No,Yes,Yes",
  "9320,M.Glendalough (Lugduff For.),Wicklow,No,No,Yes,Yes",
  "9933,M.Glennamong,Mayo,No,No,Yes,Yes",
  "8705,M.Killarney (Dromdiralough),Kerry,No,No,Yes,Yes",
  "18523,M.Liffey Head,Wicklow,No,No,Yes,Yes",
  "9924,M.Lough Bray (Lower),Wicklow,No,No,Yes,Yes",
  "9120,M.Lough Dan (Scar Mtn.),Wicklow,No,No,Yes,Yes",
  "9840,M.Lough Eske (Brockahy),Donegal,No,No,Yes,Yes",
  "9640,M.Lough Eske (Brockahy) Ii,Donegal,No,No,Yes,Yes",
  "9927,M.Maam (Kilmeelickin),Galway,No,No,Yes,Yes",
  "9906,M.Mallow Forest,Cork,No,No,Yes,Yes",
  "19423,M.Moanbane No.2,Wicklow,No,No,Yes,Yes",
  "9917,M.Mount Callan I,Clare,No,No,Yes,Yes",
  "9740,M.Mountcharles (Munternesse),Donegal,No,No,Yes,Yes",
  "9913,M.Mountrath(Baunreagh For.),Laois,No,No,Yes,Yes",
  "19623,M.Oakwood,Wicklow,No,No,Yes,Yes",
  "18923,M.Oakwood No.2,Wicklow,No,No,Yes,No",
  "9205,M.Oolagh Mtn.,Kerry,No,No,Yes,Yes",
  "9841,M.Owenea (Lough Shivnagh),Donegal,No,No,Yes,Yes",
  "9926,M.Owenglin (Benbaun),Galway,No,No,Yes,Yes",
  "9726,M.Owenglin (Emlaughdauroe),Galway,No,No,Yes,Yes",
  "9826,M.Owenglin (Tievebaun),Galway,No,No,Yes,Yes",
  "9902,M.Schull (Mt.Gabriel),Cork,No,No,Yes,Yes",
  "9929,M.Slieve Anierin,Leitrim,No,No,Yes,Yes",
  "9922,M.Slieve Bloom Mtns.(The Cut),Laois,No,No,Yes,Yes",
  "18623,M.Sorrel Pass(No.2),Wicklow,No,No,Yes,Yes",
  "19823,M.Sorrell Pass,Wicklow,No,No,Yes,Yes",
  "9937,M.Swanlinbar Forest,Cavan,No,No,Yes,Yes",
  "9813,M.Thomastown Forest,Kilkenny,No,No,Yes,Yes",
  "9912,M.Thurles (Knocklough Mtn.),Tipperary,No,No,Yes,Yes",
  "9305,M.Torc Mangerton No.1,Kerry,No,No,Yes,Yes",
  "9405,M.Torc Mangerton No.2,Kerry,No,No,Yes,Yes",
  "8605,M.Torc Mangerton No.2a,Kerry,No,No,Yes,Yes",
  "9905,M.Torc Mangerton No.3,Kerry,No,No,Yes,Yes",
  "9505,M.Torc Mangerton No.4,Kerry,No,No,Yes,Yes",
  "9605,M.Torc Mangerton No.4a,Kerry,No,No,Yes,Yes",
  "9705,M.Torc Mangerton No.5,Kerry,No,No,Yes,Yes",
  "9805,M.Torc Mangerton No.6,Kerry,No,No,Yes,Yes",
  "8805,M.Torc Mangerton No.7,Kerry,No,No,Yes,Yes",
  "19923,M.Wicklow Gap,Wicklow,No,No,Yes,Yes",
  "4027,Maam (Agr.Res.Stn.),Galway,No,No,Yes,Yes",
  "4427,Maam (Agr.Res.Stn.) Ii,Galway,No,No,Yes,Yes",
  "2527,Maam G.S.,Galway,No,No,Yes,Yes",
  "2125,Mace Head,Galway,No,No,Yes,No",
  "4005,Macgillycuddy (L.Eighter),Kerry,No,No,Yes,Yes",
  "2004,Macroom (Glendav Forest),Cork,No,No,Yes,Yes",
  "1604,Macroom G.S.,Cork,No,No,Yes,Yes",
  "2832,Malahide (Seamount),Dublin,No,No,Yes,No",
  "232,Malahide G.S.,Dublin,No,No,Yes,Yes",
  "145,Malin Head S.W.S.(Old Site),Donegal,No,No,Yes,Yes",
  "233,Mallaranny,Mayo,No,No,Yes,Yes",
  "9606,Mallow (Longueville),Cork,No,No,Yes,No",
  "9706,Mallow (Old Dramore),Cork,No,No,Yes,No",
  "6606,Mallow (Sewage Treatment Works),Cork,No,No,Yes,Yes",
  "2906,Mallow (Sugar Factory),Cork,No,No,Yes,Yes",
  "9806,Mallow (Summerhill),Cork,No,No,Yes,No",
  "9206,Mallow(Lavally_lower),Cork,No,No,Yes,Yes",
  "323,Manor Kilbride,Wicklow,No,No,Yes,Yes",
  "1436,Manorhamilton G.S.,Leitrim,No,No,Yes,Yes",
  "636,Markree Castle,Sligo,No,No,Yes,Yes",
  "4335,Massbrook,Mayo,No,No,Yes,Yes",
  "8323,Maynooth,Kildare,No,No,Yes,Yes",
  "5811,Meanus,Limerick,No,No,Yes,Yes",
  "1506,Meelin G.S.,Cork,No,No,Yes,Yes",
  "2938,Mellifont Abbey,Louth,No,No,Yes,Yes",
  "6904,Midleton (Kilva),Cork,No,No,Yes,Yes",
  "4304,Midleton (Templenacarriga),Cork,No,No,Yes,Yes",
  "604,Midleton Rectory,Cork,No,No,Yes,Yes",
  "704,Midleton S.W.S.,Cork,No,No,Yes,Yes",
  "444,Milford (Mulroy Terrace),Donegal,No,No,Yes,Yes",
  "1144,Milford (Voc.Sch.),Donegal,No,No,Yes,Yes",
  "544,Milford G.S.,Donegal,No,No,Yes,Yes",
  "3611,Milford G.S.,Cork,No,No,Yes,Yes",
  "5511,Milford G.S. Ii,Cork,No,No,Yes,Yes",
  "1444,Milford Kilmacrennan Road,Donegal,No,No,Yes,Yes",
  "806,Millstreet Convent,Cork,No,No,Yes,Yes",
  "3506,Millstreet G.S.,Cork,No,No,Yes,Yes",
  "6323,Milltown (Golf Club),Dublin,No,No,Yes,Yes",
  "617,Miltown Malbay G.S.,Clare,No,No,Yes,Yes",
  "7806,Mitchelstowmn (Cork Street),Cork,No,No,Yes,Yes",
  "6706,Mitchelstown (Corracunna),Cork,No,No,Yes,Yes",
  "10006,Mitchelstown Castle,Cork,No,No,Yes,No",
  "4506,Mitchelstown Convent,Cork,No,No,Yes,Yes",
  "1806,Mitchelstown G.S.,Cork,No,No,Yes,Yes",
  "1322,Moate (Coolatore),Westmeath,No,No,Yes,Yes",
  "2122,Moate G.S.,Westmeath,No,No,Yes,Yes",
  "7029,Mohill (Drumcolligan),Leitrim,No,No,Yes,Yes",
  "3229,Mohill (Trans.Stn.),Leitrim,No,No,Yes,Yes",
  "139,Monaghan (St.Patrick'S Coll.),Monaghan,No,No,Yes,Yes",
  "439,Monaghan G.S.,Monaghan,No,No,Yes,Yes",
  "414,Monasterevan (Derrylea),Kildare,No,No,Yes,Yes",
  "2814,Monasterevan G.S.,Kildare,No,No,Yes,Yes",
  "7514,Monasterevin (Moore Abbey Garden,Kildare,No,No,Yes,No",
  "907,Monatray East,Waterford,No,No,Yes,Yes",
  "4119,Moneygall G.S.,Offaly,No,No,Yes,Yes",
  "327,Monivea (For.Stn.),Galway,No,No,Yes,Yes",
  "7912,Mooncoin (Clonmore),Kilkenny,No,No,Yes,Yes",
  "5212,Mooncoin (Silverspring),Kilkenny,No,No,Yes,Yes",
  "2312,Mooncoin (Voc.Sch.),Kilkenny,No,No,Yes,Yes",
  "7114,Moone (Sterrick Hall),Kildare,No,No,Yes,Yes",
  "1928,Mount Bellew (Agr.Coll.),Galway,No,No,Yes,Yes",
  "1828,Mount Bellew (For.Stn.),Galway,No,No,Yes,Yes",
  "128,Mount Bellew N.S.,Galway,No,No,Yes,Yes",
  "1622,Mountbolus G.S.,Offaly,No,No,Yes,Yes",
  "1040,Mountcharles (The Hall),Donegal,No,No,Yes,Yes",
  "840,Mountcharles G.S.,Donegal,No,No,Yes,Yes",
  "4329,Mountdillon,Roscommon,No,No,Yes,Yes",
  "829,Mountemple G.S.,Westmeath,No,No,Yes,Yes",
  "814,Mountmellick (Anngrove),Laois,No,No,Yes,Yes",
  "913,Mountrath (Baunreagh For.),Laois,No,No,Yes,Yes",
  "2519,Mountshannon G.S.,Clare,No,No,Yes,Yes",
  "1426,Moyard,Galway,No,No,Yes,Yes",
  "1126,Moyard (Ballynew),Galway,No,No,Yes,Yes",
  "3227,Moycullen G.S.,Galway,No,No,Yes,Yes",
  "827,Moycullen Hse.,Galway,No,No,Yes,Yes",
  "1428,Moylough G.S.,Galway,No,No,Yes,Yes",
  "2612,Moyne G.S.,Tipperary,No,No,Yes,Yes",
  "1210,Moyvane G.S.,Kerry,No,No,Yes,Yes",
  "1431,Mullagh G.S.,Cavan,No,No,Yes,Yes",
  "4212,Mullinavat G.S.,Kilkenny,No,No,Yes,Yes",
  "122,Mullingar (Ballynegal),Westmeath,No,No,Yes,Yes",
  "1222,Mullingar (Belvedere Hse.),Westmeath,No,No,Yes,Yes",
  "2722,Mullingar (Dalystown N.S.),Westmeath,No,No,Yes,Yes",
  "2222,Mullingar S.W.S.,Westmeath,No,No,Yes,Yes",
  "830,Multyfarnham G.S.,Westmeath,No,No,Yes,Yes",
  "4319,Murroe G.S.,Limerick,No,No,Yes,Yes",
  "7723,Naas (Gowran Grange),Kildare,No,No,Yes,Yes",
  "8923,Naas (Newland North),Kildare,No,No,Yes,Yes",
  "3623,Naas (Trans.Stn.),Kildare,No,No,Yes,Yes",
  "2531,Navan,Meath,No,No,Yes,Yes",
  "4531,Navan (Tara Mines),Meath,No,No,Yes,Yes",
  "4431,Navan Wilkinstown,Meath,No,No,Yes,Yes",
  "7119,Nenagh (Ballygibbon),Tipperary,No,No,Yes,No",
  "219,Nenagh (Castle Lough),Tipperary,No,No,Yes,Yes",
  "7219,Nenagh (Clashnevin),Tipperary,No,No,Yes,No",
  "5819,Nenagh (Connolly Park),Tipperary,No,No,Yes,Yes",
  "5719,Nenagh (Convent Of Mercy),Tipperary,No,No,Yes,Yes",
  "7619,Nenagh (Kilboy),Tipperary,No,No,Yes,No",
  "7319,Nenagh (Nenagh Lodge),Tipperary,No,No,Yes,No",
  "7419,Nenagh (St. Marys Rectory),Tipperary,No,No,Yes,No",
  "3719,Nenagh (Trans.Stn.),Tipperary,No,No,Yes,Yes",
  "7519,Nenagh (Traverston),Tipperary,No,No,Yes,No",
  "5019,Nenagh (Voc.Sch.),Tipperary,No,No,Yes,Yes",
  "321,New Inn G.S.,Galway,No,No,Yes,Yes",
  "3812,New Inn G.S.,Tipperary,No,No,Yes,Yes",
  "1821,New Inn N.S.,Galway,No,No,Yes,Yes",
  "121,New Quay G.S.,Clare,No,No,Yes,Yes",
  "4114,New Ross (Albatros Fertilizers L,Wexford,No,No,Yes,Yes",
  "214,New Ross (Chilcomb Park),Kilkenny,No,No,No,Yes",
  "3214,New Ross (Trans.Stn.),Wexford,No,No,Yes,Yes",
  "3137,Newbliss,Monaghan,No,No,Yes,Yes",
  "3537,Newbliss (Glinch),Monaghan,No,No,Yes,Yes",
  "8523,Newbridge (Old Connell House),Kildare,No,No,Yes,Yes",
  "4923,Newbridge G.S.,Kildare,No,No,Yes,Yes",
  "224,Newcastle (San.),Wicklow,No,No,Yes,Yes",
  "2111,Newcastlewest G.S.,Limerick,No,No,Yes,Yes",
  "1306,Newmarket G.S.,Cork,No,No,Yes,Yes",
  "2218,Newmarket-On-Fergus (Langough),Clare,No,No,Yes,Yes",
  "1918,Newmarket-On-Fergus Latoon,Clare,No,No,Yes,Yes",
  "1833,Newport (Burrishoole Hse.),Mayo,No,No,Yes,No",
  "4719,Newport (Killoscully),Tipperary,No,No,Yes,Yes",
  "733,Newport (Srahmore),Mayo,No,No,Yes,Yes",
  "5419,Newport (Voc.Sch.),Tipperary,No,No,Yes,Yes",
  "1319,Newport G.S.,Tipperary,No,No,Yes,Yes",
  "133,Newport House,Mayo,No,No,Yes,Yes",
  "2929,Newtowncashel G.S.,Longford,No,No,Yes,Yes",
  "843,Newtowncunningham G.S.,Donegal,No,No,Yes,Yes",
  "638,Nobber,Meath,No,No,Yes,Yes",
  "2810,North Kerry Landfill,Kerry,No,No,Yes,Yes",
  "5927,Nuig,Galway,No,No,Yes,No",
  "1931,Oldcastle (G.E.Schools),Meath,No,No,Yes,Yes",
  "2138,Omeath (St.Michaels),Louth,No,No,Yes,Yes",
  "3119,Oola G.S.,Limerick,No,No,Yes,Yes",
  "1405,Oolagh (Caragh River Area),Kerry,No,No,Yes,Yes",
  "5027,Oughterard (Ardnasillagh),Galway,No,No,Yes,Yes",
  "2627,Oughterard G.S.,Galway,No,No,Yes,Yes",
  "516,Oulart G.S.,Wexford,No,No,Yes,Yes",
  "1841,Owenea (Greenans),Donegal,No,No,Yes,Yes",
  "1141,Owenea (Lignagillew),Donegal,No,No,Yes,Yes",
  "1326,Owenglin (Barnanong No.2),Galway,No,No,Yes,Yes",
  "1026,Owenglin (Barnanong),Galway,No,No,Yes,Yes",
  "1115,Oylegate G.S.,Wexford,No,No,Yes,Yes",
  "4419,Pallas G.S.,Limerick,No,No,Yes,Yes",
  "1211,Pallaskenry (Agric.Coll.),Limerick,No,No,Yes,Yes",
  "1627,Partry G.S.,Mayo,No,No,Yes,Yes",
  "3304,Passage West G.S.,Cork,No,No,Yes,Yes",
  "1811,Patrickswell G.S.,Limerick,No,No,Yes,Yes",
  "4714,Paulstown Castle,Kilkenny,No,No,Yes,Yes",
  "2923,Peamount (San.),Dublin,No,No,Yes,Yes",
  "921,Peterswell G.S.,Galway,No,No,Yes,Yes",
  "2537,Pettigo,Donegal,No,No,Yes,Yes",
  "1440,Pettigo (Meensheefin),Donegal,No,No,Yes,Yes",
  "5337,Pettigo (The Cross),Donegal,No,No,Yes,Yes",
  "1512,Piltown (Kildalton Abbey),Kilkenny,No,No,Yes,Yes",
  "2835,Pontoon (Terrybaun),Mayo,No,No,Yes,Yes",
  "1314,Portarlington (Voc.Sch.),Laois,No,No,Yes,Yes",
  "3814,Portarlington G.S.,Laois,No,No,Yes,Yes",
  "4614,Portlaoise (Coolnamona),Laois,No,No,Yes,Yes",
  "2614,Portlaoise Esb Training Centre,Laois,No,No,Yes,Yes",
  "8912,Portlaw (Ballyvallican),Waterford,No,No,Yes,Yes",
  "1612,Portlaw (Mayfield),Waterford,No,No,Yes,Yes",
  "1905,Portmagee G.S.,Kerry,No,No,Yes,Yes",
  "4219,Portroe G.S.,Tipperary,No,No,Yes,Yes",
  "3323,Poulaphuca (Gen.Stn.),Kildare,No,No,Yes,Yes",
  "3819,Puckaun G.S.,Tipperary,No,No,Yes,Yes",
  "8104,Queens College Cork,Cork,No,No,Yes,No",
  "1817,Quilty (Seafield),Clare,No,No,Yes,Yes",
  "317,Quilty G.S.,Clare,No,No,Yes,Yes",
  "1418,Quin G.S.,Clare,No,No,Yes,Yes",
  "1722,Rahan G.S.,Offaly,No,No,Yes,Yes",
  "3113,Railyard G.S.,Kilkenny,No,No,Yes,Yes",
  "243,Ramelton (Lennon Bank),Donegal,No,No,Yes,Yes",
  "1342,Raphoe,Donegal,No,No,Yes,Yes",
  "3914,Rathangan (Ballydermot),Kildare,No,No,Yes,Yes",
  "5814,Rathangan Ballydermot Ii,Kildare,No,No,Yes,Yes",
  "2914,Rathangan G.S.,Kildare,No,No,Yes,Yes",
  "5315,Rathaspick,Wexford,No,No,Yes,Yes",
  "406,Rathcoole G.S.,Cork,No,No,Yes,Yes",
  "4323,Rathcoole G.S.,Dublin,No,No,Yes,Yes",
  "7223,Rathcoole-Saggart,Dublin,No,No,Yes,Yes",
  "2506,Rathcormac G.S.,Cork,No,No,Yes,Yes",
  "213,Rathdowney (Voc.Sch.),Laois,No,No,Yes,Yes",
  "1813,Rathdowney G.S.,Laois,No,No,Yes,Yes",
  "520,Rathdrum (Avondale),Wicklow,No,No,Yes,Yes",
  "1504,Rathduff G.S.,Cork,No,No,Yes,Yes",
  "7423,Rathfarnham (St.Columba Coll.),Dublin,No,No,Yes,Yes",
  "4512,Rathgormack,Waterford,No,No,Yes,Yes",
  "1911,Rathkeale G.S.,Limerick,No,No,Yes,Yes",
  "3706,Rathluirc (For.Stn.),Cork,No,No,Yes,Yes",
  "2711,Rathluirc (Trans.Stn.),Cork,No,No,Yes,Yes",
  "4606,Rathmore Convent,Kerry,No,No,Yes,Yes",
  "906,Rathmore G.S.,Kerry,No,No,Yes,Yes",
  "343,Rathmullen G.S.,Donegal,No,No,Yes,Yes",
  "824,Rathnew (Ballina Park),Wicklow,No,No,Yes,Yes",
  "1224,Rathnew (Clonmannon),Wicklow,No,No,Yes,Yes",
  "2130,Rathowen (Killinagh),Westmeath,No,No,Yes,Yes",
  "930,Rathowen G.S.,Westmeath,No,No,Yes,Yes",
  "2015,Rathvilly G.S.,Carlow,No,No,Yes,Yes",
  "132,Ratoath (Jamestown),Meath,No,No,Yes,Yes",
  "4019,Rearcross G.S.,Tipperary,No,No,Yes,Yes",
  "1825,Recess (Cloonacartan),Galway,No,No,Yes,Yes",
  "125,Recess (Inagh Cross),Galway,No,No,Yes,Yes",
  "1437,Redhills G.S.,Cavan,No,No,Yes,Yes",
  "2231,Rhode G.S.,Offaly,No,No,Yes,Yes",
  "507,Ring G.S.,Waterford,No,No,Yes,Yes",
  "2436,Riverstown,Sligo,No,No,Yes,Yes",
  "3636,Riverstown (Annagh),Sligo,No,No,Yes,Yes",
  "2336,Rock House Rosses Point,Sligo,No,No,Yes,Yes",
  "2410,Rockchapel (Cappaphaudeen),Cork,No,No,Yes,Yes",
  "210,Rockchapel G.S.,Cork,No,No,Yes,Yes",
  "2737,Rockcorry,Monaghan,No,No,Yes,Yes",
  "344,Rosapenna Hotel,Donegal,No,No,Yes,Yes",
  "4529,Roscommon (Voc.Sch.),Roscommon,No,No,Yes,Yes",
  "429,Roscommon G.S.,Roscommon,No,No,Yes,Yes",
  "5219,Roscrea (Fanure),Tipperary,No,No,Yes,Yes",
  "5319,Roscrea (Mt.St.Joseph),Tipperary,No,No,Yes,Yes",
  "2319,Roscrea (Trans.Stn.),Tipperary,No,No,Yes,Yes",
  "225,Rosmuck (Voc.Sch.),Galway,No,No,Yes,Yes",
  "1027,Rosscahil (Killaguile),Galway,No,No,Yes,Yes",
  "1336,Rosses Point G.S.,Sligo,No,No,Yes,Yes",
  "2540,Rossinver,Leitrim,No,No,Yes,Yes",
  "2615,Rosslare,Wexford,No,Yes,Yes,Yes",
  "1215,Rosslare Pier G.S.,Wexford,No,No,Yes,Yes",
  "234,Rossport G.S.,Mayo,No,No,Yes,Yes",
  "6804,Rostellan,Cork,No,No,Yes,Yes",
  "1025,Roundstone G.S.,Galway,No,No,Yes,Yes",
  "1124,Roundwood (Valve Tower),Wicklow,No,No,Yes,Yes",
  "624,Roundwood (Vartry Lodge),Wicklow,No,No,Yes,Yes",
  "10223,Royal Botanic Gardens (Glasnevin,Dublin,No,No,Yes,No",
  "732,Rush G.S.,Dublin,No,No,Yes,Yes",
  "9323,Sallins (Kerdiffstown),Kildare,No,No,Yes,Yes",
  "4519,Scariff G.S.,Clare,No,No,Yes,Yes",
  "1302,Schull G.S.,Cork,No,No,Yes,Yes",
  "3902,Schull White Castle Cottage,Cork,No,No,Yes,Yes",
  "539,Scotstown G.S.,Monaghan,No,No,Yes,Yes",
  "4004,Shanagarry (Imokilly Orchards),Cork,No,No,Yes,Yes",
  "1204,Shanagarry (Kinoith),Cork,No,No,Yes,Yes",
  "1318,Shanaglish G.S.,Galway,No,No,Yes,Yes",
  "4211,Shanagolden (Voc.Sch.),Limerick,No,No,Yes,Yes",
  "3011,Shanagolden G.S.,Limerick,No,No,Yes,Yes",
  "8306,Shanballymore,Cork,No,No,Yes,Yes",
  "2024,Shanganagh,Dublin,No,No,Yes,Yes",
  "324,Shankhill (Sherrington),Dublin,No,No,Yes,Yes",
  "2119,Shannonbridge G.S.,Offaly,No,No,Yes,Yes",
  "837,Shercock G.S.,Cavan,No,No,Yes,Yes",
  "2512,Shevrie G.S.,Tipperary,No,No,Yes,Yes",
  "815,Shillelagh (Coollattin),Wicklow,No,No,Yes,Yes",
  "2215,Shillelagh (Kilquiggan),Wicklow,No,No,Yes,Yes",
  "2515,Shillelagh G.S.,Wicklow,No,No,Yes,Yes",
  "3619,Shinrone G.S.,Offaly,No,No,Yes,Yes",
  "2427,Shrule G.S.,Mayo,No,No,Yes,Yes",
  "1611,Sixmilebridge G.S.,Clare,No,No,Yes,Yes",
  "7212,Skeheenarinky Brackbawn,Tipperary,No,No,Yes,Yes",
  "332,Skerries (Milverton Hall),Dublin,No,No,Yes,Yes",
  "3202,Skibbereen (Voc.Sch.),Cork,No,No,Yes,Yes",
  "2002,Skibbereen G.S.,Cork,No,No,Yes,Yes",
  "1036,Skreen,Sligo,No,No,Yes,Yes",
  "1531,Slane G.S.,Meath,No,No,Yes,Yes",
  "4912,Slievenamon (Glenaskaugh),Tipperary,No,No,Yes,Yes",
  "8812,Slievenamon G.C.,Tipperary,No,No,Yes,Yes",
  "2036,Sligo (110 K.V.Stn.),Sligo,No,No,Yes,Yes",
  "136,Sligo (Ard Na Veagh),Sligo,No,No,Yes,Yes",
  "2536,Sligo (Lisnaburg),Sligo,No,No,Yes,Yes",
  "1536,Sligo (Trans.Stn.),Sligo,No,No,Yes,Yes",
  "2837,Smithboro G.S.,Monaghan,No,No,Yes,Yes",
  "1343,Speenoge (Grianan Estate),Donegal,No,No,Yes,Yes",
  "525,Spiddal G.S.,Galway,No,No,Yes,Yes",
  "1533,Srahmore,Mayo,No,No,Yes,Yes",
  "10323,Stillorgan (Farmleigh),Dublin,No,No,Yes,No",
  "7323,Stillorgan (Park Hse.),Dublin,No,No,Yes,Yes",
  "2723,Stillorgan (Vartry Hse.),Dublin,No,No,Yes,Yes",
  "2413,Stoneyford G.S.,Kilkenny,No,No,Yes,Yes",
  "1807,Stradbally,Waterford,No,No,Yes,Yes",
  "607,Stradbally G.S.,Waterford,No,No,Yes,Yes",
  "3014,Stradbally G.S.,Laois,No,No,Yes,Yes",
  "537,Stradone Park,Cavan,No,No,Yes,Yes",
  "523,Straffan Hse.,Kildare,No,No,Yes,Yes",
  "436,Strandhill G.S.,Sligo,No,No,Yes,Yes",
  "442,Stranorlar (Voc.Sch.),Donegal,No,No,Yes,Yes",
  "229,Strokestown (Castlenode),Roscommon,No,No,Yes,Yes",
  "4829,Strokestown (Elphin St.),Roscommon,No,No,Yes,Yes",
  "4229,Strokestown G.S.,Roscommon,No,No,Yes,Yes",
  "310,Sugar Hill,Limerick,No,No,Yes,Yes",
  "3037,Swanlinbar,Cavan,No,No,Yes,Yes",
  "3835,Swinford (Barnacogue),Mayo,No,No,Yes,Yes",
  "3435,Swinford (Dublin Rd.),Mayo,No,No,Yes,Yes",
  "1135,Swinford (Trans.Stn.),Mayo,No,No,Yes,Yes",
  "4735,Swinford (Water Treatment Plant),Mayo,No,No,Yes,No",
  "1008,Tacumshane,Wexford,No,No,Yes,Yes",
  "6823,Tallaght,Dublin,No,No,Yes,Yes",
  "823,Tallaght (St.Maelruain'S),Dublin,No,No,Yes,Yes",
  "3406,Tallow,Waterford,No,No,Yes,Yes",
  "4611,Tarbert Island,Kerry,No,No,Yes,Yes",
  "1804,Tarelton G.S.,Cork,No,No,Yes,Yes",
  "928,Taughmaconnell G.S.,Roscommon,No,No,Yes,Yes",
  "3919,Templederry G.S.,Tipperary,No,No,Yes,Yes",
  "7712,Templemore (Our Lady'S),Tipperary,No,No,Yes,Yes",
  "2912,Templemore G.S.,Tipperary,No,No,Yes,Yes",
  "812,Templeorum G.S.,Kilkenny,No,No,Yes,Yes",
  "5312,Templetuohy (Bord Na Mona),Tipperary,No,No,Yes,Yes",
  "2712,Templetuohy G.S.,Tipperary,No,No,Yes,Yes",
  "2838,Termonfeckin (An Grianan),Louth,No,No,Yes,Yes",
  "2513,Thomastown (Kilmurry Hse.),Kilkenny,No,No,Yes,Yes",
  "612,Thurles (Holme Lea),Tipperary,No,No,Yes,Yes",
  "712,Thurles (Knocklough Resv.),Tipperary,No,No,Yes,Yes",
  "4712,Thurles (Sugar Factory),Tipperary,No,No,Yes,Yes",
  "6923,Tibradden (Larch Hill),Dublin,No,No,Yes,Yes",
  "531,Timahoe North,Kildare,No,No,Yes,Yes",
  "3331,Timahoe South,Kildare,No,No,Yes,Yes",
  "1902,Timoleague G.S.,Cork,No,No,Yes,Yes",
  "615,Tinahely,Wicklow,No,No,Yes,Yes",
  "512,Tipperary (Ard Na Cree),Tipperary,No,No,Yes,Yes",
  "5412,Tipperary (Bohercrowe),Tipperary,No,No,Yes,Yes",
  "5812,Tipperary (Boston Villa),Tipperary,No,No,No,Yes",
  "2212,Tipperary (Church St.),Tipperary,No,No,Yes,Yes",
  "5612,Tipperary (Michael St.),Tipperary,No,No,Yes,Yes",
  "127,Tourmakeady (Drimbawn House),Mayo,No,No,Yes,Yes",
  "3527,Tourmakeady G.S.,Mayo,No,No,Yes,Yes",
  "1310,Tournafulla G.S.,Limerick,No,No,Yes,Yes",
  "2305,Tralee (Ballydwyer),Kerry,No,No,Yes,Yes",
  "1009,Tralee (Caherweesheen),Kerry,No,No,Yes,Yes",
  "109,Tralee (Clash),Kerry,No,No,Yes,Yes",
  "309,Tralee (Droumavalla),Kerry,No,No,Yes,Yes",
  "1309,Tralee (Lisdara),Kerry,No,No,Yes,Yes",
  "909,Tralee (Oak Park),Kerry,No,No,No,Yes",
  "1709,Tralee (Oakview),Kerry,No,No,Yes,Yes",
  "1109,Tralee (St.John'S Sch.),Kerry,No,No,Yes,Yes",
  "1207,Tramore (Knockanduff),Waterford,No,No,Yes,Yes",
  "3931,Trim (Lackanash),Meath,No,No,Yes,Yes",
  "2331,Trim G.S.,Meath,No,No,Yes,Yes",
  "4931,Trim Golf Club,Meath,No,No,Yes,Yes",
  "1127,Tuam (Airglooney),Galway,No,No,Yes,Yes",
  "6227,Tuam (Gardenfield),Galway,No,No,Yes,No",
  "4727,Tuam Sugar Factory,Galway,No,No,Yes,Yes",
  "819,Tuamgraney (Raheen Hse.),Clare,No,No,Yes,Yes",
  "5519,Tuamgraney (Raheen Nurseries),Clare,No,No,Yes,Yes",
  "4435,Tubbercurry (Bawn House),Sligo,No,No,Yes,Yes",
  "3635,Tubbercurry (Marist Convent),Sligo,No,No,Yes,Yes",
  "935,Tubbercurry G.S.,Sligo,No,No,Yes,Yes",
  "3622,Tullamore (St. Catherines),Offaly,No,No,Yes,No",
  "1422,Tullamore G.S.,Offaly,No,No,Yes,Yes",
  "2822,Tullamore Mucklagh N.S.,Offaly,No,No,Yes,Yes",
  "4413,Tullaroan (Ballybeagh),Kilkenny,No,No,Yes,Yes",
  "513,Tullaroan G.S.,Kilkenny,No,No,Yes,Yes",
  "2813,Tullogher G.S.,Kilkenny,No,No,Yes,Yes",
  "3115,Tullow (Hardymount Hse.),Carlow,No,No,Yes,Yes",
  "515,Tullow (Mt.St.Joseph'S),Carlow,No,No,Yes,Yes",
  "1037,Tullyvin G.S.,Cavan,No,No,Yes,Yes",
  "6537,Tullyvin_(Cornabragher),Cavan,No,No,Yes,Yes",
  "3729,Tulsk G.S.,Roscommon,No,No,Yes,Yes",
  "1520,Turlough Hill,Wicklow,No,No,Yes,Yes",
  "222,Turraun (Bord Na Mona),Offaly,No,No,Yes,Yes",
  "422,Tyrrellspass G.S.,Westmeath,No,No,Yes,Yes",
  "5604,Upton,Cork,No,No,Yes,Yes",
  "1913,Urlingford G.S.,Kilkenny,No,No,Yes,Yes",
  "631,Virginia (For.Stn.),Cavan,No,No,Yes,Yes",
  "5431,Virginia (Murmod),Cavan,No,No,Yes,Yes",
  "3131,Virginia G.S.,Cavan,No,No,Yes,Yes",
  "2931,Warrenstown,Meath,No,No,Yes,Yes",
  "7312,Waterford (Ballindud),Waterford,No,No,Yes,Yes",
  "9712,Waterford (Brook Lodge),Waterford,No,No,Yes,No",
  "5112,Waterford (Faithlegg Hse.),Waterford,No,No,Yes,Yes",
  "112,Waterford (Glenville),Waterford,No,No,Yes,Yes",
  "212,Waterford (Gortmore),Waterford,No,No,No,Yes",
  "10212,Waterford (Gortmore),Waterford,No,No,Yes,No",
  "5712,Waterford (Newtown Sch.),Waterford,No,No,Yes,Yes",
  "1307,Waterford Airport,Waterford,No,No,Yes,Yes",
  "2404,Watergrasshill,Cork,No,No,Yes,Yes",
  "2103,Waterville (Iveragh Lodge),Kerry,No,No,Yes,No",
  "403,Waterville (Voc.Sch.),Kerry,No,No,Yes,Yes",
  "803,Waterville Octive No.10,Kerry,No,No,Yes,Yes",
  "1703,Waterville Octive No.10a,Kerry,No,No,Yes,Yes",
  "1933,Westport (Murrisk Abbey),Mayo,No,No,Yes,No",
  "2033,Westport (St. Helens),Mayo,No,No,Yes,No",
  "1133,Westport Aughagower,Mayo,No,No,Yes,Yes",
  "333,Westport Hse.,Mayo,No,No,Yes,Yes",
  "1315,Wexford (Co.Hall),Wexford,No,No,Yes,Yes",
  "2915,Wexford (Coolree Resv.),Wexford,No,No,Yes,Yes",
  "3215,Wexford (Municipal Bldgs.),Wexford,No,No,Yes,Yes",
  "2815,Wexford (Newbay Hse.),Wexford,No,No,Yes,Yes",
  "3224,Wicklow (Ballinteskin),Wicklow,No,No,Yes,Yes",
  "1524,Wicklow (Carrigbawn),Wicklow,No,No,Yes,Yes",
  "1824,Wicklow (Three Mile Water),Wicklow,No,No,Yes,Yes",
  "924,Wicklow W.W.,Wicklow,No,No,Yes,Yes",
  "4731,Wilkinstown (Ladyrath),Meath,No,No,Yes,Yes",
  "1328,Williamstown G.S.,Galway,No,No,Yes,Yes",
  "1513,Wolfhill G.S.,Laois,No,No,Yes,Yes",
  "1219,Woodford (For.Stn.),Galway,No,No,Yes,Yes",
  "2806,Youghal (Boola W.W.),Waterford,No,No,Yes,Yes",
  "4706,Youghal (Kinsalebeg),Waterford,No,No,Yes,Yes",
  "4206,Youghal (Service Reservoir),Cork,No,No,Yes,Yes",
  "3806,Youghal (St.Raphael'S Hosp.),Cork,No,No,Yes,Yes"
)

##........................................................................................
## 10. Application and testing ----
##........................................................................................

# With RUN_EXAMPLES = FALSE, highlight the desired assignment below,
# including its closing parenthesis, and run it without selecting the outer if.
# With RUN_EXAMPLES = TRUE, Source downloads hourly data for Cork Airport and daily and monthly data for Johnstown Castle 2.

if (RUN_EXAMPLES) {
  Hourly_data <- download_met_data(
    station    = 3904,
    timeline   = "hourly",
    start_date = "2024-11-15",
    end_date   = "2026-04-05"
  )

  Daily_data <- download_met_data(
    station    = 1775,
    timeline   = "daily",
    start_date = "2024-11-15",
    end_date   = "2025-04-05"
  )

  Monthly_data <- download_met_data(
    station    = 1775,
    timeline   = "monthly",
    start_date = "2024-11-15",
    end_date   = "2025-04-05"
  )

  print(head(Hourly_data))
  print(head(Daily_data))
  print(Monthly_data)
  print(attr(Hourly_data, "variables"))
  print(attr(Hourly_data, "data_quality"))
  print(attr(Hourly_data, "metadata"))
}

##........................................................................................
## 11. Optional examples | selected variables and other stations ----
##........................................................................................

# Select only the lines inside this block to run an individual example.
if (FALSE) {
  Selected_data <- download_met_data(
    station    = 1775,
    timeline   = "hourly",
    start_date = "2024-12-20",
    end_date   = "2025-08-01",
    variables  = c("temp", "rain", "rhum", "wdsp")
  )

  Dublin_data <- download_met_data(
    station     = 532,
    timeline    = "hourly",
    start_date  = "2025-01-01",
    end_date    = "2025-01-07",
    variables   = c("ww", "w", "sun", "vis", "clht", "clamt"),
    timeout_sec = 120
  )

  # Download and export in one call. Choose a new filename each time.
  Rainfall <- download_met_data(
    station      = 1775,
    timeline     = "daily",
    start_date   = "2025-01-01",
    end_date     = "2025-12-31",
    variables    = "rain",
    export_excel = file.path(OUTPUT_DIR, "JC_rainfall_2025.xlsx")
  )
}

##........................................................................................
## 12. Save Excel workbooks and preserve research results ----
##........................................................................................

# To run this whole section automatically set BOTH switches in Section 1
# to TRUE and click Source. The script skips existing files.
# Each individual workbook includes Variables, Weather Data, Data Quality and Metadata.
# The combined workbook also has a Data Licence sheet.
# The RDS archive preserves all three data frames and their original attributes.

if (RUN_EXAMPLES && SAVE_EXCEL) {
  if (!requireNamespace("writexl", quietly = TRUE)) stop("Install writexl first.")
  if (!dir.exists(OUTPUT_DIR)) stop("Choose an existing OUTPUT_DIR.")
  Metdata_list <- list(
    "Hourly Data"  = Hourly_data,
    "Daily Data"   = Daily_data,
    "Monthly Data" = Monthly_data
  )

  for (dataset in Metdata_list) {
    frequency <- attr(dataset, "metadata")$timeline
    path <- file.path(OUTPUT_DIR, paste0("Met_", attr(dataset, "metadata")$station_id, "_", frequency, ".xlsx"))
    if (file.exists(path)) message("Skipped existing file: ", path) else write_met_excel(dataset, path)
  }

  combined_path <- file.path(OUTPUT_DIR, "Met_weather_combined.xlsx")
  if (file.exists(combined_path)) {
    message("Skipped existing file: ", combined_path)
  } else {
    credit_table <- data.frame(Field = names(.met5_credit),
                               Value = unlist(.met5_credit, use.names = FALSE))
    writexl::write_xlsx(c(Metdata_list, list("Data Licence" = credit_table)), path = combined_path)
  }

  archive_path <- file.path(OUTPUT_DIR, "Met_weather.rds")
  if (file.exists(archive_path)) {
    message("Skipped existing file: ", archive_path)
  } else {
    saveRDS(Metdata_list, archive_path)
  }
  message("Output folder: ", normalizePath(OUTPUT_DIR, winslash = "/"))
  # Later, restore the original results with the next line.
  # Metdata_list <- readRDS(file.path(OUTPUT_DIR, "Met_weather.rds"))
}

if (!RUN_EXAMPLES) message("Version 5.1.0 loaded. Run an example in Section 10 or call download_met_data().")

