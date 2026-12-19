# ─────────────────────────────────────────────────────────────────────────────
# prior_schedule.R  —  The days worked just BEFORE this schedule starts
#
# The scheduler's boundary rules (no day shift right after a night, no night
# right after a day shift, max 3 nights / 4 work days in a row, nights stacked,
# isolated shifts) all need to know who worked the last few days of the previous
# schedule. Without it, day 1 is treated as if everyone had been off.
#
# SchedulerLP wants:  person -> data.frame(date, type)   type = "day" | "night"
# make_prior_schedule() builds that from either input form below.
# ─────────────────────────────────────────────────────────────────────────────

#' Build SchedulerLP's prior_schedule from one of:
#'
#'  (a) a list keyed by date, typed by hand from the previous schedule:
#'        list("2027-01-28" = list(day = c("Mandie", "Katie", "John"), night = "Radha"),
#'             "2027-01-29" = list(day = c("Maureen", "Hayden", "Todd"), night = "Jamie"),
#'             ...)
#'      `night` may name more than one person (MICU + FC3 nights).
#'  (b) the path to the previous schedule's Excel output (MICU_Schedule_*.xlsx);
#'      the last `n_days` before SCHEDULE_START are read from its Schedule sheet.
#'  (c) NULL - no prior schedule.
#'
#' Names not in STAFF are dropped with a note. Returns NULL when nothing remains.
make_prior_schedule <- function(prior, n_days = 4L) {
  if (is.null(prior)) return(NULL)
  if (is.character(prior) && length(prior) == 1L)
    prior <- prior_from_excel(prior, n_days = n_days)

  rows <- list()
  for (ds in names(prior)) {
    d <- as.Date(ds)
    if (is.na(d)) stop(sprintf("prior: '%s' is not a date (use YYYY-MM-DD)", ds))
    if (d >= SCHEDULE_START)
      stop(sprintf("prior: %s is not before the schedule start (%s)", ds, SCHEDULE_START))
    e <- prior[[ds]]
    for (type in c("day", "night")) {
      who <- trimws(as.character(unlist(e[[type]])))
      who <- who[nzchar(who) & !is.na(who)]
      if (length(who))
        rows[[length(rows) + 1L]] <- data.frame(person = who, date = d, type = type,
                                                stringsAsFactors = FALSE)
    }
  }
  if (!length(rows)) return(NULL)
  df <- do.call(rbind, rows)

  unknown <- setdiff(unique(df$person), STAFF)
  if (length(unknown))
    message("NOTE: prior schedule names not in the request sheet (ignored): ",
            paste(unknown, collapse = ", "))
  df <- df[df$person %in% STAFF, , drop = FALSE]
  dup <- df[duplicated(df[, c("person", "date")]), , drop = FALSE]
  if (nrow(dup))
    stop(sprintf("prior: %s is listed twice on %s", dup$person[1], dup$date[1]))
  if (!nrow(df)) return(NULL)

  message(sprintf("Prior schedule: %d shift(s) on %s – %s",
                  nrow(df), format(min(df$date)), format(max(df$date))))
  out <- split(df[, c("date", "type")], df$person)
  lapply(out, function(x) { rownames(x) <- NULL; x })
}

#' Read the last `n_days` before SCHEDULE_START from a previous schedule's Excel
#' (the Schedule sheet written by build_excel()): D:F day, G night, and if
#' present H:I FC3 day, J FC3 night. Returns the list-by-date form of (a).
prior_from_excel <- function(path, n_days = 4L) {
  if (!file.exists(path)) stop("prior: file not found: ", path)
  s <- openxlsx::read.xlsx(path, sheet = "Schedule", colNames = FALSE,
                           skipEmptyRows = FALSE, skipEmptyCols = FALSE)
  dates <- suppressWarnings(as.Date(as.character(s[[1]]), format = "%m/%d/%y"))
  want  <- seq(SCHEDULE_START - n_days, SCHEDULE_START - 1L, by = "day")
  cell  <- function(r, c) if (c <= ncol(s)) as.character(s[r, c]) else NA_character_
  out <- list()
  for (d in as.list(want)) {
    r <- which(dates == d)
    if (!length(r)) {
      message(sprintf("NOTE: %s not found in %s", format(d), basename(path)))
      next
    }
    r <- r[1L]
    out[[format(d)]] <- list(day   = vapply(c(4L, 5L, 6L, 8L, 9L), function(c) cell(r, c), ""),
                             night = vapply(c(7L, 10L),             function(c) cell(r, c), ""))
  }
  out
}
