# ─────────────────────────────────────────────────────────────────────────────
# improve.R  —  Improve an existing schedule instead of building from scratch
#
#   source("global.R")
#   res  <- readRDS("res_30h.rds")             # a saved run_pipeline() result
#   res2 <- improve_schedule(res, sheet = "2027 Feb1-May9", time_limit = 4*3600)
#   build_excel(res2$sched, res2$time_off, res2$targets, "MICU_FC3_improved.xlsx")
#
# How it works: the existing schedule is handed to the solver twice:
#   1. as the STARTING schedule (so nothing is lost - the solver begins there
#      and only accepts a schedule that scores better under the current rules);
#   2. as a PREFERENCE - every assignment kept earns `keep_bonus`, so a shift
#      moves only when the move improves the schedule by more than that.
# It then reports exactly what moved and how the key measures changed.
#
# Accepts: a run_pipeline() result, a checkpoint (load_checkpoint() / .rds),
# or a path to either.
# ─────────────────────────────────────────────────────────────────────────────

# Rows of the result data frame -> data.frame(person, date, slot)
.schedule_long <- function(df) {
  cols <- intersect(SLOTS, names(df))
  out <- do.call(rbind, lapply(cols, function(sl) {
    v <- df[[sl]]; keep <- !is.na(v) & nzchar(v)
    if (!any(keep)) return(NULL)
    data.frame(person = v[keep], date = as.Date(df$date[keep]), slot = sl,
               stringsAsFactors = FALSE)
  }))
  if (is.null(out))
    out <- data.frame(person = character(), date = as.Date(character()),
                      slot = character(), stringsAsFactors = FALSE)
  out[order(out$date, out$slot), , drop = FALSE]
}

# Key measures of a schedule, computed from its data frame alone (so an old
# result built by older code can be measured the same way as a new one).
schedule_metrics <- function(df) {
  long  <- .schedule_long(df)
  dates <- as.Date(df$date)
  empty <- vapply(intersect(SLOTS, names(df)),
                  function(sl) sum(is.na(df[[sl]]) | !nzchar(df[[sl]])), integer(1L))
  full  <- STAFF[vapply(STAFF, function(p) isTRUE(active_fraction(p) >= 1), logical(1L))]
  per <- t(vapply(STAFF, function(p) {
    mine <- long[long$person == p, , drop = FALSE]
    w  <- sort(unique(as.integer(mine$date)))
    nt <- sort(as.integer(mine$date[mine$slot %in% NIGHT_SLOTS]))
    island <- sum(!((w - 1L) %in% w) & !((w + 1L) %in% w))
    wd <- weekdays(mine$date)
    wknd <- sum(wd %in% c("Saturday", "Sunday")) +
            sum(wd == "Friday" & mine$slot %in% NIGHT_SLOTS)
    if (length(nt)) {
      brk  <- which(diff(nt) != 1L)
      lens <- diff(c(0L, brk, length(nt)))
      st   <- nt[c(1L, brk + 1L)]
      gaps <- diff(st)
    } else { lens <- integer(0); gaps <- integer(0) }
    c(total = nrow(mine), nights = length(nt), weekend = wknd, islands = island,
      n2 = sum(lens == 2L), n3 = sum(lens == 3L), n1 = sum(lens == 1L),
      close8 = sum(gaps < NIGHT_CLOSE_WINDOW), close14 = sum(gaps < NIGHT_GAP_WINDOW))
  }, numeric(9L)))
  rng <- function(col) if (length(full)) diff(range(per[full, col])) else NA
  list(per_person = per,
       summary = c(
         empty_required = sum(empty[intersect(c("APP1", "APP2", "Night", "FC3_Day1", "FC3_Night"),
                                              names(empty))]),
         empty_roaming  = unname(empty["Roaming"]),
         empty_fc3_day2 = unname(empty["FC3_Day2"]),
         total_shifts   = nrow(long),
         islands        = sum(per[, "islands"]),
         night_1s       = sum(per[, "n1"]),
         night_2s       = sum(per[, "n2"]),
         night_3s       = sum(per[, "n3"]),
         night_starts_lt_close = sum(per[, "close8"]),   # < NIGHT_CLOSE_WINDOW days apart
         night_starts_lt_gap   = sum(per[, "close14"]),  # < NIGHT_GAP_WINDOW days apart
         night_spread   = rng("nights"),
         weekend_spread = rng("weekend"),
         total_spread   = rng("total")))
}

improve_schedule <- function(res,
                             sheet         = NULL,
                             time_limit    = SOLVER_TIME_LIMIT,
                             keep_bonus    = 3,
                             refresh_requests = FALSE,
                             path          = TIMEOFF_DEFAULT_SOURCE,
                             verbose       = TRUE) {
  if (is.character(res)) res <- readRDS(res)

  # ── The sheet's configuration (dates, pay periods, teams) ─────────────────
  if (is.null(sheet) && length(TIMEOFF_SHEETS)) sheet <- TIMEOFF_SHEETS[1]
  cfg <- SHEET_CONFIGS[[sheet]]
  if (is.null(cfg)) stop("No SHEET_CONFIGS entry for '", sheet, "'.", call. = FALSE)
  apply_sheet_config(cfg)

  # ── The schedule to start from ────────────────────────────────────────────
  df <- if (!is.null(res$df)) res$df else res$sched$to_dataframe()
  df$date <- as.Date(df$date)
  want <- seq(SCHEDULE_START, SCHEDULE_END, by = "day")
  if (!setequal(df$date, want))
    stop(sprintf("This schedule covers %s to %s, but sheet '%s' is %s to %s.",
                 min(df$date), max(df$date), sheet, SCHEDULE_START, SCHEDULE_END),
         call. = FALSE)
  start <- .schedule_long(df)
  unknown <- setdiff(unique(start$person), STAFF)
  if (length(unknown))
    stop("People in this schedule who are not on the staff list: ",
         paste(unknown, collapse = ", "), call. = FALSE)
  phase <- if (!is.null(res$phase)) as.integer(res$phase)
           else if (identical(res$mode, "green")) 1L else 2L
  start_tier <- res$sched$tier_used$index
  if (is.null(start_tier)) start_tier <- 1L

  # ── Requests and targets: the run's own, unless asked to re-read ─────────
  if (refresh_requests || is.null(res$time_off) || is.null(res$targets)) {
    if (verbose) message("Reading the request sheet...")
    time_off <- parse_time_off(path, sheet = sheet)
    targets  <- compute_targets(time_off)
  } else {
    time_off <- res$time_off
    targets  <- res$targets
  }
  prior_schedule <- res$sched$prior_schedule
  if (is.null(prior_schedule) && !is.null(cfg$prior))
    prior_schedule <- make_prior_schedule(cfg$prior)

  before <- schedule_metrics(df)
  if (verbose)
    message(sprintf(paste0("Improving a %s schedule: %d shifts, starting at tier %d. ",
                           "Each kept shift is worth %g."),
                    if (phase == 1L) "green-only" else "filled",
                    nrow(start), start_tier, keep_bonus))

  # ── Solve from it ─────────────────────────────────────────────────────────
  sched <- SchedulerLP$new(time_off, targets, prior_schedule = prior_schedule)
  dates <- as.Date(sched$dates, origin = "1970-01-01")
  nD <- length(dates); nS <- 4L
  x <- numeric(length(STAFF) * nD * nS)
  pi <- match(start$person, STAFF); di <- match(start$date, dates)
  x[(pi - 1L) * nD * nS + (di - 1L) * nS + SLOT_POS[start$slot]] <- 1
  sched$resume_x <- setNames(list(x), as.character(phase))
  sched$run(phase = phase, pinned = start, pin_mode = "soft",
            pin_bonus = keep_bonus, time_limit = time_limit,
            start_tier = start_tier)

  # ── What changed ──────────────────────────────────────────────────────────
  new_df <- sched$to_dataframe()
  after  <- .schedule_long(new_df)
  key    <- function(d) paste(d$person, d$date, d$slot)
  removed <- start[!(key(start) %in% key(after)), , drop = FALSE]
  added   <- after[!(key(after) %in% key(start)), , drop = FALSE]
  changes <- rbind(
    if (nrow(removed)) data.frame(removed, change = "removed", stringsAsFactors = FALSE),
    if (nrow(added))   data.frame(added,   change = "added",   stringsAsFactors = FALSE))
  if (!is.null(changes)) changes <- changes[order(changes$person, changes$date), ]
  after_m <- schedule_metrics(new_df)
  cmp <- data.frame(before = before$summary, after = after_m$summary)

  if (verbose) {
    message(sprintf("\nKept %d of %d shifts; %d removed, %d added.",
                    nrow(start) - nrow(removed), nrow(start), nrow(removed), nrow(added)))
    print(cmp)
    if (!is.null(changes) && nrow(changes)) {
      message("\nChanges by person:")
      print(changes, row.names = FALSE)
    }
  }

  partial <- (phase == 1L)
  if (verbose) message("Validating...")
  validation <- validate_schedule(sched, time_off, targets, partial = partial)
  if (verbose) print_validation(validation)

  list(sched      = sched,
       time_off   = time_off,
       targets    = targets,
       validation = validation,
       green      = green_summary(sched, time_off, targets, quiet = TRUE),
       holes      = sched$holes_df(),
       mode       = if (phase == 1L) "green" else "fill",
       phase      = phase,
       df         = new_df,
       grid       = sched$to_person_grid(time_off, targets),
       changes    = changes,
       compare    = cmp,
       improved_from = df)
}
