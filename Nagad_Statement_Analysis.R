# ====================================================
# Author: Md Mustain Imtiaz
# GitHub: https://github.com/mustain-imtiaz
# Website: https://www.mustainimtiaz.com
# Copyright (c) 2026 Md Mustain Imtiaz
# Version: 1.0.0
# ====================================================

# NAGAD STATEMENT ANALYSIS
# Revision: 2026-12-26
#
# Purpose
# - Import and validate a supplied account statement.
# - Separate classified incoming and outgoing principal transactions.
# - Produce tables and charts describing transaction patterns and data quality.
# - Preserve source workbooks unchanged and export reviewable results.
#
# Quick start
# 1. Open this file in RStudio.
# 2. Run Section 00 once to initialize progress helpers, then run sections 00-04
#    to install packages, choose a workbook, and prepare the data.
# 3. Run sections 05-19D individually, or run section 20 to export the PDF report.
# 4. Section 17 requires section 08.
# 5. To run all executable sections: source(file.choose(), encoding = "UTF-8").
#
# Analysis population
# - Positive principal candidates with valid dates and IDs are included in charts.
# - Auxiliary, refund, reversal, non-positive, invalid, and ambiguous rows remain
#   in the raw ledger and review exports, not in the principal graphs.
# - Ambiguous repeated IDs are quarantined rather than silently deleted or resolved.
# - Reversal matching uses the source transaction identifiers only.
#
# Outputs and limitations
# - Tables are saved before plot rendering; plot errors are logged separately.
# - XLSX identifiers are text and CSV values contain no spreadsheet formulas.
# - Coverage assumes continuity between known first and last source timestamps.
# - Verified coverage bounds or explicit intervals can be supplied in section 01.
# - Results describe the supplied statement only and do not establish ownership,
#   intent, income, betting activity, automation, or guilt.

# 00. Install and load packages ----

# Progress monitoring settings
show_progress <- TRUE
show_eta <- TRUE
show_processing_speed <- TRUE
progress_refresh_seconds <- 1
save_execution_summary <- TRUE

.execution_monitor_env <- new.env(parent = emptyenv())
.execution_monitor_env$registry <- list()
.execution_monitor_env$current_section <- NULL
.execution_monitor_env$overall_total <- 28L
.execution_monitor_env$overall_completed <- 0L
.execution_monitor_env$completed_sections <- character()
.execution_monitor_env$overall_started <- Sys.time()
.execution_monitor_env$progress_pb <- NULL
.execution_monitor_env$overall_current_section <- "None"
.execution_monitor_env$overall_current_title <- ""

format_duration <- function(seconds) {
  if (length(seconds) != 1L || is.na(seconds) || !is.finite(seconds) ||
      seconds < 0) return("Calculating...")
  total_seconds <- floor(seconds)
  hours <- total_seconds %/% 3600L
  minutes <- (total_seconds %% 3600L) %/% 60L
  seconds_part <- total_seconds %% 60L
  sprintf("%02d:%02d:%02d", hours, minutes, seconds_part)
}

.format_count <- function(x) {
  if (length(x) != 1L || is.na(x)) return("NA")
  format(as.integer(x), big.mark = ",", scientific = FALSE, trim = TRUE)
}

.infer_record_total <- function() {
  if (exists("flows", inherits = TRUE)) {
    value <- tryCatch(nrow(get("flows", inherits = TRUE)), error = function(e) NA_integer_)
    if (is.finite(value) && value >= 0) return(as.integer(value))
  }
  if (exists("tx", inherits = TRUE)) {
    value <- tryCatch(nrow(get("tx", inherits = TRUE)), error = function(e) NA_integer_)
    if (is.finite(value) && value >= 0) return(as.integer(value))
  }
  if (exists("ledger", inherits = TRUE)) {
    value <- tryCatch(nrow(get("ledger", inherits = TRUE)), error = function(e) NA_integer_)
    if (is.finite(value) && value >= 0) return(as.integer(value))
  }
  NA_integer_
}

.print_overall_progress <- function() {
  if (!isTRUE(show_progress)) return(invisible(NULL))
  completed <- .execution_monitor_env$overall_completed
  total <- .execution_monitor_env$overall_total
  pct <- if (total > 0) 100 * completed / total else 0
  elapsed <- as.numeric(difftime(Sys.time(),
                                 .execution_monitor_env$overall_started,
                                 units = "secs"))
  remaining_text <- "Calculating..."
  if (completed >= 3L && completed < total) {
    average_section_time <- elapsed / completed
    remaining_seconds <- average_section_time * (total - completed)
    remaining_text <- format_duration(remaining_seconds)
  }
  cat(sprintf("\r[OVERALL] %d/%d sections (%.1f%%) | elapsed %s",
              completed, total, pct, format_duration(elapsed)))
  if (completed >= 3L && completed < total) {
    cat(sprintf(" | remaining~%s", remaining_text))
  }
  if (nzchar(.execution_monitor_env$overall_current_title)) {
    cat(sprintf(" | current: %s - %s",
                .execution_monitor_env$overall_current_section,
                .execution_monitor_env$overall_current_title))
  }
  flush.console()
}

start_section <- function(section_number, section_title,
                          total_records = NULL, stage = "Started",
                          subsection = FALSE) {
  if (is.null(total_records) || is.na(total_records)) {
    total_records <- .infer_record_total()
  }
  started <- Sys.time()
  pb <- NULL
  if (isTRUE(show_progress) && is.finite(total_records) && total_records > 0) {
    pb <- txtProgressBar(min = 0, max = total_records, style = 3,
                         label = paste0(section_number, ": ", stage))
  }
  ctx <- new.env(parent = emptyenv())
  ctx$number <- as.character(section_number)
  ctx$title <- as.character(section_title)
  ctx$started <- started
  ctx$start_proc <- proc.time()[["elapsed"]]
  ctx$total_records <- as.integer(total_records)
  ctx$processed_records <- 0L
  ctx$stage <- stage
  ctx$status <- "RUNNING"
  ctx$subsection <- isTRUE(subsection)
  ctx$progress_bar <- pb
  ctx$last_refresh <- -Inf
  ctx$error <- NA_character_
  ctx$end_time <- NA
  ctx$elapsed_seconds <- NA_real_

  .execution_monitor_env$registry[[length(.execution_monitor_env$registry) + 1L]] <- ctx
  .execution_monitor_env$current_section <- ctx
  .execution_monitor_env$overall_current_section <- ctx$number
  .execution_monitor_env$overall_current_title <- ctx$title
  if (isTRUE(show_progress)) {
    cat("\n====================================================\n")
    cat(sprintf("SECTION %s | %s\n", ctx$number, toupper(ctx$title)))
    cat("====================================================\n")
    cat(sprintf("Status       : RUNNING\nStage        : %s\n",
                ctx$stage))
    cat(sprintf("Progress     : 0%%\nProcessed    : 0 / %s\n",
                if (is.finite(ctx$total_records))
                  .format_count(ctx$total_records) else "N/A"))
    cat(sprintf("Elapsed      : %s\nRemaining    : Calculating...\n",
                format_duration(0)))
    cat("====================================================\n")
    .print_overall_progress()
    flush.console()
  }
  ctx
}

update_progress <- function(ctx = NULL, processed_records = NULL,
                            total_records = NULL, stage = NULL,
                            estimated = FALSE, force = FALSE) {
  if (is.null(ctx)) ctx <- .execution_monitor_env$current_section
  if (is.null(ctx)) return(invisible(NULL))
  now <- proc.time()[["elapsed"]]
  if (!isTRUE(force) &&
      now - ctx$last_refresh < progress_refresh_seconds) return(invisible(NULL))
  ctx$last_refresh <- now
  if (!is.null(processed_records)) {
    ctx$processed_records <- max(0L, as.integer(processed_records))
  }
  if (!is.null(total_records) && is.finite(total_records)) {
    ctx$total_records <- as.integer(total_records)
  }
  if (!is.null(stage)) ctx$stage <- stage
  elapsed <- as.numeric(difftime(Sys.time(), ctx$started, units = "secs"))
  ctx$elapsed_seconds <- elapsed
  total <- ctx$total_records
  processed <- ctx$processed_records
  percentage <- if (is.finite(total) && total > 0) {
    min(100, 100 * processed / total)
  } else NA_real_
  speed <- if (elapsed > 0 && processed > 0) processed / elapsed else NA_real_
  remaining <- if (is.finite(percentage) && is.finite(speed) && speed > 0 &&
                   total > processed) (total - processed) / speed else NA_real_
  finish_time <- if (is.finite(remaining)) Sys.time() + remaining else NA

  if (!is.null(ctx$progress_bar) && is.finite(processed) &&
      is.finite(total) && total > 0) {
    setTxtProgressBar(ctx$progress_bar, min(processed, total))
  }
  if (!isTRUE(show_progress)) return(invisible(NULL))
  pct_text <- if (is.finite(percentage)) sprintf("%.1f%%", percentage) else "Calculating..."
  processed_text <- if (is.finite(processed)) .format_count(processed) else "0"
  total_text <- if (is.finite(total)) .format_count(total) else "N/A"
  eta_text <- if (show_eta && is.finite(remaining)) format_duration(remaining) else "Calculating..."
  finish_text <- if (show_eta && is.finite(remaining)) format(finish_time, "%H:%M:%S") else "Calculating..."
  speed_text <- if (show_processing_speed && is.finite(speed))
    paste0(format(speed, big.mark = ",", digits = 1, nsmall = 1), " records/sec")
  else "N/A"
  prefix <- if (isTRUE(estimated)) "Estimated " else ""
  cat(sprintf("\r%sStage: %s | %sProgress: %s | Processed: %s / %s | Elapsed: %s | Remaining: %s | Finish: %s | Speed: %s",
              prefix, ctx$stage, "", pct_text, processed_text, total_text,
              format_duration(elapsed), eta_text, finish_text, speed_text))
  flush.console()
  invisible(NULL)
}

finish_section <- function(ctx = NULL, status = "COMPLETED",
                           records_processed = NULL, error_message = NA_character_) {
  if (is.null(ctx)) ctx <- .execution_monitor_env$current_section
  if (is.null(ctx)) return(invisible(NULL))
  if (!is.null(records_processed) && is.finite(records_processed)) {
    ctx$processed_records <- max(0L, as.integer(records_processed))
  } else if (is.finite(ctx$total_records)) {
    ctx$processed_records <- ctx$total_records
  }
  ctx$status <- status
  ctx$error <- if (is.na(error_message)) NA_character_ else as.character(error_message)
  ctx$end_time <- Sys.time()
  ctx$elapsed_seconds <- as.numeric(difftime(ctx$end_time, ctx$started,
                                             units = "secs"))
  if (!is.null(ctx$progress_bar)) {
    if (is.finite(ctx$total_records) && ctx$total_records > 0) {
      setTxtProgressBar(ctx$progress_bar, ctx$total_records)
    }
    close(ctx$progress_bar)
  }
  if (isTRUE(show_progress)) {
    cat("\n")
    if (identical(status, "COMPLETED")) {
      cat(sprintf("[COMPLETED] Section %s - %s\n", ctx$number, ctx$title))
    } else {
      cat(sprintf("[%s] Section %s - %s\n", status, ctx$number, ctx$title))
      if (!is.na(ctx$error)) cat("Error:", ctx$error, "\n")
    }
    cat(sprintf("Progress          : 100%%\nExecution Time    : %s\n",
                format_duration(ctx$elapsed_seconds)))
    cat(sprintf("Records Processed : %s\nCompletion Time   : %s\n",
                if (is.finite(ctx$processed_records))
                  .format_count(ctx$processed_records) else "N/A",
                format(ctx$end_time, "%H:%M:%S")))
  }
  if (!ctx$subsection && identical(status, "COMPLETED")) {
    section_key <- paste0(ctx$number, "|", ctx$title)
    if (!section_key %in% .execution_monitor_env$completed_sections) {
      .execution_monitor_env$completed_sections <- c(
        .execution_monitor_env$completed_sections, section_key)
      .execution_monitor_env$overall_completed <-
        min(.execution_monitor_env$overall_total,
            length(.execution_monitor_env$completed_sections))
    }
  }
  .execution_monitor_env$current_section <- NULL
  .execution_monitor_env$overall_current_section <- "None"
  .execution_monitor_env$overall_current_title <- ""
  .print_overall_progress()
  invisible(ctx)
}

fail_section <- function(ctx = NULL, error_object = NULL) {
  if (is.null(ctx)) ctx <- .execution_monitor_env$current_section
  message_text <- if (is.null(error_object)) "Unknown error" else
    conditionMessage(error_object)
  finish_section(ctx, "FAILED", error_message = message_text)
  invisible(ctx)
}

skip_section <- function(ctx = NULL, reason = "Skipped") {
  if (is.null(ctx)) ctx <- .execution_monitor_env$current_section
  if (is.null(ctx)) return(invisible(NULL))
  finish_section(ctx, "SKIPPED", error_message = reason)
  invisible(ctx)
}

run_section <- function(section_number, section_title, code,
                        total_records = NULL, subsection = FALSE) {
  ctx <- start_section(section_number, section_title, total_records,
                       subsection = subsection)
  result <- tryCatch({
    update_progress(ctx, processed_records = 0,
                    stage = "Preparing input data", estimated = TRUE, force = TRUE)
    value <- eval.parent(substitute(code))
    if (is.finite(ctx$total_records) && ctx$total_records > 0) {
      update_progress(ctx,
                      processed_records = floor(ctx$total_records * 0.90),
                      stage = "Finalizing outputs and exports",
                      estimated = TRUE, force = TRUE)
    } else {
      update_progress(ctx, stage = "Finalizing outputs and exports",
                      estimated = TRUE, force = TRUE)
    }
    finish_section(ctx, "COMPLETED")
    value
  }, error = function(e) {
    fail_section(ctx, e)
    stop(e)
  })
  invisible(result)
}

print_execution_summary <- function() {
  entries <- .execution_monitor_env$registry
  if (!length(entries)) {
    message("No execution timing entries were recorded.")
    return(invisible(NULL))
  }
  rows <- lapply(entries, function(ctx) {
    data.frame(
      Section_Number = ctx$number,
      Section_Name = ctx$title,
      Start_Time = format(ctx$started, "%Y-%m-%d %H:%M:%S"),
      End_Time = if (inherits(ctx$end_time, "POSIXt")) format(ctx$end_time,
                                                              "%Y-%m-%d %H:%M:%S") else NA_character_,
      Execution_Time_Seconds = if (is.finite(ctx$elapsed_seconds))
        ctx$elapsed_seconds else NA_real_,
      Execution_Time_HHMMSS = format_duration(ctx$elapsed_seconds),
      Records_Processed = if (is.finite(ctx$processed_records))
        ctx$processed_records else NA_integer_,
      Execution_Status = ctx$status,
      stringsAsFactors = FALSE)
  })
  summary_table <- do.call(rbind, rows)
  summary_table$Subsection <- vapply(entries,
                                     function(ctx) isTRUE(ctx$subsection),
                                     logical(1))
  total_time <- sum(summary_table$Execution_Time_Seconds[
    !summary_table$Subsection & is.finite(summary_table$Execution_Time_Seconds)])
  summary_table$Percentage_of_Total_Recorded_Time <- rep(NA_real_, nrow(summary_table))
  top_level_rows <- !summary_table$Subsection
  if (total_time > 0) {
    summary_table$Percentage_of_Total_Recorded_Time[top_level_rows] <-
      summary_table$Execution_Time_Seconds[top_level_rows] / total_time * 100
  }
  top_level <- summary_table[!summary_table$Subsection, , drop = FALSE]
  top_level <- top_level[order(-top_level$Execution_Time_Seconds), , drop = FALSE]
  cat("\n========== EXECUTION TIME SUMMARY ==========\n")
  print(summary_table[, setdiff(names(summary_table), "Subsection")],
        row.names = FALSE)
  cat("\nFive slowest top-level sections:\n")
  print(head(top_level[, c("Section_Number", "Section_Name",
                           "Execution_Time_HHMMSS",
                           "Execution_Status")], 5), row.names = FALSE)

  if (isTRUE(save_execution_summary) && exists("output_dir") &&
      nzchar(output_dir) && dir.exists(output_dir)) {
    utils::write.csv(summary_table[, setdiff(names(summary_table), "Subsection")],
                     file.path(output_dir, "Execution_Time_Summary.csv"),
                     row.names = FALSE)
  }
  invisible(summary_table)
}

run_section("00", "Install and load packages", {




# Do this before class while internet access is available.
# Once installed, reading the file and producing the graphs run locally.

if (getRversion() < "4.1.0") {
  stop("Please use R 4.1 or later. RStudio and R are separate installations.")
}

packages <- c("readxl", "dplyr", "tidyr", "ggplot2",
              "lubridate", "stringr", "scales", "openxlsx", "data.table")
missing_packages <- packages[
  !vapply(packages, requireNamespace, quietly = TRUE, FUN.VALUE = logical(1))
]
if (length(missing_packages) > 0) {
  install.packages(missing_packages, repos = "https://cloud.r-project.org")
}
invisible(lapply(packages, library, character.only = TRUE))
if (packageVersion("ggplot2") < "3.4.0") {
  stop("Update ggplot2 before class: install.packages('ggplot2')")
}
if (packageVersion("dplyr") < "1.0.0") {
  stop("Update dplyr before class: install.packages('dplyr')")
}



}, subsection = FALSE)

# 01. Choose a workbook and classroom settings ----
run_section("01", "Choose a workbook and classroom settings", {
# Choose the new file in RStudio; the package installation is reusable.







input_file <- ""
# Leave sheet_name blank to locate one sheet with a supported header.
# If several sheets qualify, enter the required worksheet name locally.
sheet_name <- ""
case_alias <- "Case 2"
case_tz <- "Asia/Dhaka"

# Optional local override. Otherwise use the account header, then a unique
# repeated endpoint if the workbook does not provide an account number.
subject_wallet <- ""

# To change a threshold during teaching, run only the changed assignment
# below and then rerun the relevant analysis section, not all of section 01.

save_outputs <- TRUE
export_excel <- TRUE
save_combined_pdf <- TRUE
top_n <- 15L
small_value_limit_bdt <- 1000
minimum_repeat_records <- 5L
round_unit_bdt <- 1000
large_value_bdt <- 50000
fast_window_minutes <- 30
similar_flow_min_incoming_bdt <- 10000
similar_flow_tolerance <- 0.10  # within +/-10% of incoming principal
if (top_n < 1 || round_unit_bdt <= 0 || fast_window_minutes <= 0 ||
    small_value_limit_bdt <= 0 || large_value_bdt <= 0 ||
    minimum_repeat_records < 1 || similar_flow_tolerance < 0) {
  stop("Review the classroom settings: counts/units must be positive.")
}

# Negative transacted amounts need source-specific interpretation.
# By default they are quarantined, not silently treated as ordinary payments.
include_negative_amounts <- FALSE

# One shared role policy for every analysis section. Type labels can be reviewed
# and overridden EXACTLY by name when a provider-specific definition is verified.
# Example: role_overrides <- c("Verified provider type" = "PRINCIPAL")
role_overrides <- character()
night_amounts <- NULL                  # e.g. c(200, 500), or NULL for all amounts
include_0600 <- TRUE                   # exact 06:00 belongs once to the last bin
min_per_minute <- 3L                  # calendar minute, not rolling 60 seconds
coverage_start <- NULL                # e.g. "2024-09-30 00:00:00"; only if verified
coverage_end <- NULL                  # e.g. "2026-08-19 23:59:59"; only if verified
coverage_intervals <- NULL            # optional data.frame(start=..., end=...) for gaps
if (length(min_per_minute) != 1L || !is.finite(min_per_minute) ||
    min_per_minute < 1 || min_per_minute != floor(min_per_minute)) stop("Invalid min_per_minute.")
if (!is.null(night_amounts) && (!length(night_amounts) || any(!is.finite(night_amounts) | night_amounts <= 0))) {
  stop("night_amounts must be NULL or positive numeric amounts.")
}


if (!nzchar(trimws(input_file))) {
  if (!interactive()) stop("Enter input_file in section 01 before sourcing.")
  message("Select the Excel statement in the file-selection window.")
  input_file <- file.choose()
}
if (!file.exists(input_file)) stop("The selected input file does not exist.")


case_dir <- dirname(input_file)

# TRUE রাখলে আউটপুট ফোল্ডার বাছাইয়ের উইন্ডো খুলবে।
choose_output_folder <- TRUE
output_parent <- case_dir

if (save_outputs && choose_output_folder && interactive()) {
  message("Select the folder for the outputs.")
  picked <- tryCatch(if (.Platform$OS.type == "windows") {
    utils::choose.dir(default = normalizePath(case_dir),
                      caption = "Select output folder")
  } else {
    if (capabilities("tcltk")) tcltk::tk_choose.dir(default = case_dir, caption = "Select output folder") else NA_character_
  }, error = function(e) NA_character_)
  if (length(picked) == 1L && !is.na(picked) && nzchar(picked)) {
    output_parent <- picked
  } else {
    message("No folder selected; using the statement's folder.")
  }
}

output_dir <- tempfile(paste0("Nagad_outputs_", format(Sys.time(), "%Y%m%d_%H%M%S", tz = case_tz), "_"), tmpdir = output_parent)
if (save_outputs) {
  dir.create(output_dir, recursive = TRUE, showWarnings = FALSE)
  if (!dir.exists(output_dir)) stop("Cannot create output folder: ", output_dir)
  message("Outputs will be saved in: ", output_dir)
}


teal <- "#087F85"
navy <- "#173449"
rust <- "#BA613B"
flow_colours <- c(Incoming = teal, Outgoing = rust,
                  "Self/reference" = "#78909C", Unclassified = "#C19542")
bdt_labels <- scales::label_number(accuracy = 1, big.mark = ",")
count_labels <- scales::label_number(accuracy = 1, big.mark = ",")
plots <- list()
tables <- list()
plot_errors <- data.frame(step = character(), stage = character(), message = character())

record_plot_error <- function(step, stage, error) {
  msg <- if (inherits(error, "condition")) conditionMessage(error) else as.character(error)
  plot_errors <<- rbind(plot_errors,
    data.frame(step = step, stage = stage, message = msg, stringsAsFactors = FALSE))
  message("Plot unavailable [", step, "/", stage, "]: ", msg,
          ". Data tables are retained.")
  invisible(NULL)
}

safe_plot <- function(expr, step = "plot") {
  tryCatch(force(expr), error = function(e) {
    record_plot_error(step, "construction", e)
    NULL
  })
}

safe_plot(theme_set(theme_minimal(base_size = 14) +
  theme(plot.title = element_text(face = "bold", colour = navy),
        plot.subtitle = element_text(colour = "#546C79", size = 11),
        plot.caption = element_text(hjust = 0, size = 9, colour = "#546C79"),
        panel.grid.minor = element_blank(), legend.position = "bottom")), "theme_setup")

title_for <- function(text) paste0(case_alias, ": ", text)
empty_plot <- function(title, explanation) {
  safe_plot(ggplot() + annotate("text", x = 0, y = 0, label = explanation,
      colour = navy, size = 5, lineheight = 1.2) +
    xlim(-1, 1) + ylim(-1, 1) + theme_void() + labs(title = title_for(title)), title)
}

export_frame <- function(x) {
  x <- as.data.frame(x)
  for (nm in names(x)) {
    if (inherits(x[[nm]], "POSIXt")) {
      x[[nm]] <- format(x[[nm]], "%Y-%m-%d %H:%M:%OS3", tz = case_tz)
    }
    if (is.factor(x[[nm]])) x[[nm]] <- as.character(x[[nm]])
  }
  x
}

add_text_sheet <- function(wb, name, data) {
  d <- export_frame(data)
  openxlsx::addWorksheet(wb, name)
  openxlsx::writeData(wb, name, d,
    headerStyle = openxlsx::createStyle(textDecoration = "bold", fgFill = "#D9EEF0"),
    withFilter = nrow(d) > 0 && ncol(d) > 0)
  openxlsx::freezePane(wb, name, firstRow = TRUE)
  if (ncol(d)) openxlsx::setColWidths(wb, name, cols = seq_len(ncol(d)), widths = 21)
  id_cols <- which(vapply(d, is.character, logical(1)) &
    grepl("party|sender|receiver|mobile|transaction_id|record_ref|source_", names(d)))
  if (length(id_cols) && nrow(d)) {
    openxlsx::addStyle(wb, name, openxlsx::createStyle(numFmt = "@"),
      rows = seq_len(nrow(d)) + 1L, cols = id_cols, gridExpand = TRUE, stack = TRUE)
  }
  invisible(wb)
}

write_table_outputs <- function(table, file_stem, excel = export_excel) {
  if (!isTRUE(save_outputs)) return(invisible(NULL))
  d <- export_frame(table)
  # Excel is the default table format. Raw identifiers stay character strings.
  if (isTRUE(excel) && nrow(d) <= 1048575L) {
    tryCatch({
      wb <- openxlsx::createWorkbook()
      add_text_sheet(wb, "Data", d)
      openxlsx::saveWorkbook(wb, file.path(output_dir, paste0(file_stem, ".xlsx")), overwrite = TRUE)
    }, error = function(e) message("Excel export failed for ", file_stem,
      ". ", conditionMessage(e)))
  }
  invisible(NULL)
}

write_named_excel_tables <- function(file_stem, sheets) {
  if (!isTRUE(save_outputs) || !isTRUE(export_excel)) return(invisible(NULL))
  tryCatch({
    wb <- openxlsx::createWorkbook()
    for (sheet_name in names(sheets)) {
      add_text_sheet(wb, sheet_name, export_frame(sheets[[sheet_name]]))
    }
    openxlsx::saveWorkbook(wb, file.path(output_dir, paste0(file_stem, ".xlsx")), overwrite = TRUE)
  }, error = function(e) message("Excel export failed for ", file_stem,
    ". ", conditionMessage(e)))
  invisible(NULL)
}

render_plot <- function(plot) {
  if (is.function(plot)) plot()
  else if (inherits(plot, "recordedplot")) grDevices::replayPlot(plot)
  else print(plot)
  invisible(NULL)
}

save_plot_png <- function(plot, file_stem, width = 12, height = 7, dpi = 200) {
  if (!isTRUE(save_outputs) || is.null(plot)) return(invisible(NULL))
  path <- file.path(output_dir, paste0(file_stem, ".png"))
  device <- NULL
  ok <- tryCatch({
    grDevices::png(path, width = width, height = height, units = "in", res = dpi, bg = "white")
    device <- grDevices::dev.cur()
    render_plot(plot)
    TRUE
  }, error = function(e) {
    record_plot_error(file_stem, "PNG", e)
    FALSE
  }, finally = {
    active <- grDevices::dev.list()
    if (!is.null(device) && !is.null(active) && device %in% active) grDevices::dev.off(device)
  })
  if (!ok && file.exists(path)) unlink(path)
  invisible(if (ok) path else NULL)
}

show_step <- function(plot, table, file_stem, width = 12, height = 7, excel_sheets = NULL) {
  tables[[file_stem]] <<- table
  plots[[file_stem]] <<- plot
  # A failed rerun must not leave an older chart beside newly calculated data.
  if (isTRUE(save_outputs)) {
    previous_png <- file.path(output_dir, paste0(file_stem, ".png"))
    if (file.exists(previous_png)) unlink(previous_png)
  }
  # Persist data before any potentially failing plot operation.
  if (is.null(excel_sheets)) {
    write_table_outputs(table, file_stem)
  } else {
    write_named_excel_tables(file_stem, excel_sheets)
  }
  print(tibble::as_tibble(table), n = 20, width = Inf)
  if (!is.null(plot)) {
    tryCatch(render_plot(plot), error = function(e) record_plot_error(file_stem, "preview", e))
    save_plot_png(plot, file_stem, width, height)
  }
  invisible(plot)
}

classify_entry_role <- function(type) {
  key <- toupper(stringr::str_squish(tidyr::replace_na(type, "")))
  role <- ifelse(key == "" | key == "UNSPECIFIED", "REVIEW", "PRINCIPAL")
  role[grepl("\\b(FEES?|CHARGES?|TAX|VAT)\\b", key, perl = TRUE)] <- "FEE/TAX"
  role[grepl("COMMISSION|COMMISION", key)] <- "COMMISSION"
  role[grepl("REVERS|REFUND|CANCEL|VOID|CHARGEBACK", key)] <- "REVERSAL/REFUND"
  if (length(role_overrides)) {
    allowed <- c("PRINCIPAL", "COMMISSION", "FEE/TAX", "REVERSAL/REFUND", "REVIEW")
    if (is.null(names(role_overrides)) || any(!role_overrides %in% allowed)) {
      stop("role_overrides must be a named character vector of supported roles.")
    }
    at <- match(key, toupper(stringr::str_squish(names(role_overrides))))
    hit <- !is.na(at)
    role[hit] <- unname(role_overrides[at[hit]])
  }
  role
}

prepare_eligibility <- function(d) {
  d$entry_role <- classify_entry_role(d$transaction_type)
  d$transaction_id_key <- toupper(trimws(tidyr::replace_na(d$transaction_id, "")))
  id <- d$transaction_id_key
  d$duplicate_id <- id != "" & (duplicated(id) | duplicated(id, fromLast = TRUE))
  principal_ids <- id[d$entry_role == "PRINCIPAL" & id != ""]
  conflict_ids <- unique(principal_ids[duplicated(principal_ids)])
  d$principal_id_conflict <- d$entry_role == "PRINCIPAL" & id %in% conflict_ids
  reversal_ids <- unique(id[d$entry_role == "REVERSAL/REFUND" & id != ""])
  d$linked_reversal <- d$entry_role == "PRINCIPAL" & id != "" & id %in% reversal_ids
  d$parse_usable <- !is.na(d$date_time) & is.finite(d$amount_signed)
  d$eligible_principal <- d$parse_usable & d$amount_signed > 0 & id != "" &
    d$entry_role == "PRINCIPAL" & !d$principal_id_conflict & !d$linked_reversal
  d$usable <- d$eligible_principal
  reason <- rep("", nrow(d))
  flag <- function(condition, label) {
    i <- which(condition)
    reason[i] <<- ifelse(nzchar(reason[i]), paste(reason[i], label, sep = "; "), label)
  }
  # Role-specific vector assignment, without recycling labels across rows.
  i <- which(d$entry_role != "PRINCIPAL")
  reason[i] <- paste0("Role: ", d$entry_role[i])
  flag(is.na(d$date_time), "Unreadable date/time")
  flag(!is.finite(d$amount_signed), "Unreadable/non-finite amount")
  flag(is.finite(d$amount_signed) & d$amount_signed <= 0, "Non-positive amount")
  flag(id == "", "Missing transaction ID")
  flag(d$principal_id_conflict, "Ambiguous repeated principal ID")
  flag(d$linked_reversal, "Principal ID linked to reversal/refund")
  reason[d$eligible_principal] <- "Eligible principal"
  d$eligibility_reason <- reason
  d
}

is_mobile <- function(x) !is.na(x) & grepl("^01[3-9][0-9]{8}$", x)

build_night_coverage <- function(ledger, start = coverage_start, end = coverage_end,
                               intervals = coverage_intervals) {
  empty <- data.frame(calendar_date = as.Date(character()), night = as.Date(character()),
    window_start = as.POSIXct(character(), tz = case_tz),
    window_end = as.POSIXct(character(), tz = case_tz), fully_covered = logical())
  parse_bound <- function(x) {
    if (inherits(x, "POSIXt")) return(as.POSIXct(x))
    if (inherits(x, "Date")) stop("Use complete date-times for coverage, not Date-only bounds.")
    x <- as.character(x)
    if (any(!grepl("^[0-9]{4}-[0-9]{2}-[0-9]{2} [0-9]{2}:[0-9]{2}:[0-9]{2}$", x))) {
      stop("Coverage requires YYYY-MM-DD HH:MM:SS in Asia/Dhaka.")
    }
    z <- as.POSIXct(x, format = "%Y-%m-%d %H:%M:%S", tz = case_tz)
    if (anyNA(z)) stop("Unreadable coverage timestamp.")
    z
  }
  timed <- ledger$date_time[ledger$time_known & !is.na(ledger$date_time)]
  basis <- "Explicit complete coverage intervals"
  if (is.null(intervals)) {
    if (is.null(start) && is.null(end) && !length(timed)) {
      return(list(windows = empty, intervals = data.frame(), basis = "No known-time coverage"))
    }
    if ((!is.null(start) || !is.null(end)) && (is.null(start) || is.null(end))) {
      stop("Supply BOTH coverage_start and coverage_end, or leave both NULL.")
    }
    if (is.null(start)) {
      start <- min(timed); end <- max(timed)
      basis <- "First/last known ledger timestamp; internal continuity assumed; partial boundary nights excluded"
    } else basis <- "User-supplied complete coverage bounds"
    intervals <- data.frame(start = parse_bound(start), end = parse_bound(end))
  } else {
    if (!all(c("start", "end") %in% names(intervals))) stop("Coverage intervals need start/end columns.")
    intervals <- data.frame(start = parse_bound(intervals$start), end = parse_bound(intervals$end))
  }
  if (!nrow(intervals) || any(intervals$end < intervals$start)) stop("Invalid coverage intervals.")
  intervals <- intervals[order(intervals$start, intervals$end), , drop = FALSE]
  merged <- intervals[1, , drop = FALSE]
  if (nrow(intervals) > 1) for (i in 2:nrow(intervals)) {
    k <- nrow(merged)
    if (intervals$start[i] <= merged$end[k]) merged$end[k] <- max(merged$end[k], intervals$end[i])
    else merged <- rbind(merged, intervals[i, , drop = FALSE])
  }
  dates <- seq(as.Date(min(merged$start), tz = case_tz), as.Date(max(merged$end), tz = case_tz), by = "day")
  midnight <- as.POSIXct(as.character(dates), tz = case_tz)
  full <- rep(FALSE, length(dates))
  for (i in seq_len(nrow(merged))) full <- full | (midnight >= merged$start[i] & midnight + 21600 <= merged$end[i])
  windows <- data.frame(calendar_date = dates, night = dates - 1,
    window_start = midnight, window_end = midnight + 21600, fully_covered = full)
  list(windows = windows, intervals = merged, basis = basis)
}

run_information <- function() {
  value <- function(name) if (exists(name, envir = .GlobalEnv)) as.character(get(name, envir = .GlobalEnv)) else "Not prepared"
  data.frame(setting = c("Script version", "Input file", "Worksheet", "Header row", "Timezone",
    "Subject wallet", "Subject method", "Eligible event rule", "Duplicate rule", "Reversal rule", "Night coverage rule"),
    value = c("Nagad adapter 2026-12-23", input_file, value("sheet_name"), value("header_row"), case_tz,
      value("subject_key"), value("subject_method"),
      "APPROVED positive Nagad principal rows with CREDIT/DEBIT and valid date/ID; status/direction exceptions retained for review",
      "Repeated PRINCIPAL IDs quarantined; principal+commission sharing ID is not a principal conflict",
      "Refund/reversal rows excluded; principal rows with the same ID are review-only",
      "Only full 00:00-06:00 windows within declared/inferred continuous coverage; calendar gaps may be supplied explicitly"),
    stringsAsFactors = FALSE)
}


# Preserve identifiers as text; standardise common Bangladesh phone formats.
# Non-phone endpoint labels remain text, rather than becoming invented phones.
normalise_party <- function(x) {
  z <- stringr::str_squish(as.character(x))
  z <- sub("^'", "", z)
  z[z %in% c("", "NA", "N/A")] <- NA_character_
  phone_like <- !is.na(z) & grepl("^\\+?[0-9][0-9 -]*$", z)
  digits <- gsub("[^0-9]", "", z[phone_like])
  digits <- ifelse(grepl("^008801[0-9]{9}$", digits),
                   substring(digits, 5), digits)
  digits <- ifelse(grepl("^8801[0-9]{9}$", digits),
                   substring(digits, 3), digits)
  digits <- ifelse(grepl("^1[0-9]{9}$", digits),
                   paste0("0", digits), digits)
  z[phone_like] <- digits
  toupper(z)
}

# Do not turn blank or unparseable amounts into zero.
parse_money <- function(x) {
  y <- stringr::str_trim(as.character(x))
  y <- stringr::str_replace_all(
    y, stringr::regex("BDT|TK\\.?|,|\\s|\u09f3", ignore_case = TRUE), ""
  )
  y <- sub("^\\((.*)\\)$", "-\\1", y)
  valid <- !is.na(y) & grepl("^[+-]?([0-9]+\\.?[0-9]*|\\.[0-9]+)$", y)
  result <- rep(NA_real_, length(y))
  result[valid] <- suppressWarnings(as.numeric(y[valid]))
  result
}

# The inspected text date format is day-EnglishMonth-year, with AM/PM.
# Also support ISO dates and Excel serial dates without shifting local clocks.
parse_statement_time <- function(x, tz = case_tz) {
  x <- stringr::str_squish(as.character(x))
  serial <- suppressWarnings(as.numeric(x))
  is_serial <- !is.na(serial) & serial > 1 & serial < 100000
  result <- as.POSIXct(rep(NA_real_, length(x)),
                       origin = "1970-01-01", tz = tz)
  if (any(is_serial)) {
    utc_clock <- as.POSIXct(round((serial[is_serial] - 25569) * 86400),
                            origin = "1970-01-01", tz = "UTC")
    result[is_serial] <- lubridate::force_tz(utc_clock, tzone = tz)
  }
  formats <- c("%d-%b-%Y %I:%M:%S %p", "%d-%B-%Y %I:%M:%S %p",
               "%d-%b-%Y %H:%M:%S", "%d-%B-%Y %H:%M:%S",
               "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M",
               "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
               "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M",
               "%d-%b-%Y", "%d-%B-%Y", "%Y-%m-%d", "%d/%m/%Y")
  text_rows <- which(!is_serial & !is.na(x) & nzchar(x))
  if (length(text_rows) > 0) {
    result[text_rows] <- lubridate::parse_date_time(
      x[text_rows], orders = formats, exact = TRUE,
      tz = tz, locale = "C", quiet = TRUE
    )
  }
  result
}

sum_or_na <- function(x) {
  if (all(is.na(x))) NA_real_ else sum(x, na.rm = TRUE)
}

# For EACH receipt, find the first outgoing record STRICTLY LATER in time.
# One outgoing record can follow multiple receipts. This is temporal screening,
# not allocation of the same funds, unique event counting, or proof of layering.
next_outgoing_pairs <- function(incoming, outgoing, window_minutes) {
  empty <- tibble(incoming_row = integer(), outgoing_row = integer(),
                  incoming_time = as.POSIXct(character(), tz = case_tz),
                  outgoing_time = as.POSIXct(character(), tz = case_tz),
                  incoming_bdt = double(), outgoing_bdt = double(),
                  gap_minutes = double(), outgoing_counterparty = character(),
                  records_at_outgoing_time = integer())
  if (nrow(incoming) == 0 || nrow(outgoing) == 0) return(empty)
  incoming <- arrange(incoming, date_time, source_row)
  outgoing <- outgoing |> arrange(date_time, source_row) |>
    group_by(date_time) |>
    mutate(records_at_outgoing_time = n()) |> ungroup()
  next_index <- findInterval(as.numeric(incoming$date_time),
                             as.numeric(outgoing$date_time)) + 1L
  usable <- next_index <= nrow(outgoing)
  if (!any(usable)) return(empty)
  a <- incoming[usable, ]
  b <- outgoing[next_index[usable], ]
  tibble(incoming_row = a$source_row, outgoing_row = b$source_row,
         incoming_time = a$date_time, outgoing_time = b$date_time,
         incoming_bdt = a$amount, outgoing_bdt = b$amount,
         gap_minutes = as.numeric(difftime(b$date_time, a$date_time,
                                           units = "mins")),
         outgoing_counterparty = b$counterparty_code,
         records_at_outgoing_time = b$records_at_outgoing_time) |>
    filter(gap_minutes > 0, gap_minutes <= window_minutes)
}

# Small self-checks using ONLY fabricated inputs.
stopifnot(identical(
  normalise_party(c("+8801712345678", "01712345678", "1712345678")),
  rep("01712345678", 3)
))
stopifnot(identical(parse_money(c("1,234.50", "(50)", "", "not an amount")),
                    c(1234.5, -50, NA_real_, NA_real_)))
test_times <- parse_statement_time(c("01-Jan-2026 12:01:02 AM",
                                     "01-Jan-2026 12:01:02 PM", "25569.5"))
stopifnot(identical(format(test_times, "%H:%M:%S", tz = case_tz),
                    c("00:01:02", "12:01:02", "12:00:00")))
toy_in <- tibble(source_row = c(1L, 2L),
                 date_time = as.POSIXct(c("2026-01-01 09:00:00",
                                          "2026-01-01 10:00:00"), tz = case_tz),
                 amount = c(100, 200), counterparty_code = c("CP001", "CP002"))
toy_out <- tibble(source_row = c(3L, 4L, 5L),
                  date_time = as.POSIXct(c("2026-01-01 09:00:00",
                                           "2026-01-01 09:05:00",
                                           "2026-01-01 10:31:00"), tz = case_tz),
                  amount = c(50, 100, 200),
                  counterparty_code = c("CP003", "CP004", "CP005"))
toy_pairs <- next_outgoing_pairs(toy_in, toy_out, 30)
stopifnot(nrow(toy_pairs) == 1, toy_pairs$outgoing_row == 4L,
          toy_pairs$gap_minutes == 5)
rm(test_times, toy_in, toy_out, toy_pairs)
message("Preparation helpers ready. No statement analysis in this section.")





# Helpers for the two supported header layouts.



# Nagad 12-column helpers: replace the old header-reader helper block.
header_key <- function(x) gsub("[^a-z0-9]", "", tolower(x))

detect_header_row <- function(preview) {
  if (ncol(preview) != 12L || nrow(preview) == 0L) return(NA_integer_)
  expected <- c("sl", "txndate", "txntime", "txnid", "txntype", "txnwith",
    "channel", "reference", "drcr", "amountbdt", "balancebdt", "status")
  hits <- vapply(seq_len(nrow(preview)), function(i) {
    keys <- header_key(as.character(unlist(preview[i, ], use.names = FALSE)))
    keys[is.na(keys)] <- ""
    identical(keys, expected)
  }, logical(1))
  if (any(hits)) which(hits)[1L] else NA_integer_
}

read_statement_preview <- function(path, sheet) {
  readxl::read_excel(path, sheet = sheet, range = "A1:L40", col_names = FALSE,
    col_types = "text", .name_repair = "unique")
}

read_statement_records <- function(path, sheet, heading_row) {
  readxl::read_excel(path, sheet = sheet,
    range = cellranger::cell_limits(c(heading_row, 1), c(NA, 12)),
    col_types = "text", trim_ws = TRUE, .name_repair = "unique")
}

wallets_in_preamble <- function(preview, heading_row) {
  if (heading_row <= 1) return(character())
  lines <- apply(as.matrix(preview[seq_len(heading_row - 1), ]), 1,
    function(z) paste(z[!is.na(z)], collapse = " "))
  lines <- lines[stringr::str_detect(lines,
    stringr::regex("account|wallet|mobile", ignore_case = TRUE))]
  numbers <- unlist(stringr::str_extract_all(lines,
    "(?<![0-9])(?:\\+?8801[0-9]{9}|01[0-9]{9})(?![0-9])"), use.names = FALSE)
  unique(stats::na.omit(normalise_party(numbers)))
}

nagad_clock <- function(date_raw, time_raw) {
  date_part <- as.Date(parse_statement_time(date_raw), tz = case_tz)
  midnight <- as.POSIXct(as.character(date_part), tz = case_tz)
  text <- stringr::str_squish(as.character(time_raw))
  number <- suppressWarnings(as.numeric(text))
  serial <- !is.na(number) & number >= 0 & number < 1
  seconds <- rep(NA_real_, length(text))
  seconds[serial] <- round(number[serial] * 86400, 3)
  at <- which(!serial & !is.na(text) & nzchar(text))
  if (length(at)) {
    parsed <- lubridate::parse_date_time(paste("2000-01-01", text[at]),
      orders = c("%Y-%m-%d %H:%M:%OS", "%Y-%m-%d %H:%M",
        "%Y-%m-%d %I:%M:%OS %p", "%Y-%m-%d %I:%M %p"),
      exact = TRUE, tz = case_tz, locale = "C", quiet = TRUE)
    seconds[at] <- as.numeric(parsed - as.POSIXct("2000-01-01", tz = case_tz), units = "secs")
  }
  known <- is.finite(seconds) & seconds >= 0 & seconds < 86400
  timestamp <- midnight
  timestamp[known] <- midnight[known] + seconds[known]
  list(date_time = timestamp, time_known = known)
}

nagad_eligibility <- function(d) {
  approved <- d$status_key == "APPROVED"
  # Pending/failed IDs must not create false conflicts with approved postings.
  out <- bind_rows(prepare_eligibility(d[approved, , drop = FALSE]),
                   prepare_eligibility(d[!approved, , drop = FALSE])) |>
    arrange(source_row)
  bad_status <- out$status_key != "APPROVED"
  bad_direction <- !out$dr_cr %in% c("CREDIT", "DEBIT")
  out$eligible_principal[bad_status | bad_direction] <- FALSE
  out$usable <- out$eligible_principal
  out$eligibility_reason[bad_status] <- paste0("Status not APPROVED: ", out$status_key[bad_status])
  i <- which(bad_direction)
  out$eligibility_reason[i] <- ifelse(out$eligibility_reason[i] == "Eligible principal",
    "Unrecognised Dr/Cr", paste(out$eligibility_reason[i], "Unrecognised Dr/Cr", sep = "; "))
  id <- out$transaction_id_key
  out$duplicate_id <- id != "" & (duplicated(id) | duplicated(id, fromLast = TRUE))
  out
}








require_prepared <- function() {
  needed <- c("tx", "ledger", "flows", "header_row")
  missing <- needed[!vapply(needed, exists, logical(1), envir = .GlobalEnv)]
  if (length(missing) > 0) {
    stop("Run ALL sections 00-04 first, then run this analysis section.")
  }
  if (!all(c("direction", "counterparty_code", "counterparty_kind") %in% names(tx)) ||
      !"eligible_principal" %in% names(ledger)) {
    stop("Run the ENTIRE section 04 to create direction and counterparty codes.")
  }
}








}, subsection = FALSE)

# 02. Detect the worksheet/header and prepare the fields ----
run_section("02", "Detect the worksheet/header and prepare the fields", {



# The workbook is read only. No transaction values or wallet numbers print here.
# This recognises headings in A:I, with Fee OR Commission in column H.

# Prevent a new import from accidentally using a previous case's flow objects.
stale_case_objects <- intersect(
  c("tx", "ledger", "flows", "daily", "monthly"), ls(envir = .GlobalEnv)
)
if (length(stale_case_objects)) {
  rm(list = stale_case_objects, envir = .GlobalEnv)
}
plots <- list()
tables <- list()

mfs_reader_candidates <- c(
  Sys.getenv("MFS_READER_FILE", unset = ""),
  file.path(getwd(), "MFS_Statement_Reader.R"),
  file.path(dirname(normalizePath(input_file)), "MFS_Statement_Reader.R"),
  "g:/R Program/Bkash Statement Analysis with R/MFS_Statement_Reader.R")
mfs_reader_candidates <- unique(mfs_reader_candidates[nzchar(mfs_reader_candidates)])
mfs_reader_file <- mfs_reader_candidates[file.exists(mfs_reader_candidates)][1]
if (is.na(mfs_reader_file)) {
  stop("MFS_Statement_Reader.R was not found. Set MFS_READER_FILE.")
}
source(mfs_reader_file)

mfs_statement <- mfs_read_statement(
  input_file,
  sheet = if (nzchar(trimws(sheet_name))) sheet_name else NULL,
  case_tz = case_tz,
  subject_wallet = subject_wallet)
if (mfs_statement$format != "nagad") {
  stop("The shared reader selected a ", mfs_statement$format,
       " statement. This Nagad script requires a Nagad 12-column workbook.")
}
sheet_name <- mfs_statement$sheet
header_row <- mfs_statement$header_row
preview <- readxl::read_excel(
  input_file, sheet = sheet_name, range = "A1:L40",
  col_names = FALSE, col_types = "text", .name_repair = "unique")
preamble_wallets <- mfs_preamble_wallets(preview, header_row)
prepared <- mfs_prepare_nagad(
  mfs_statement$raw, header_row, case_tz, subject_wallet, preamble_wallets,
  include_negative_amounts)
raw <- prepared$raw
ledger <- prepared$ledger
tx <- prepared$tx
non_transaction_rows <- prepared$non_transaction_rows
nagad_subject <- prepared$subject_wallet
ledger$source_file <- basename(input_file)
ledger$source_sheet <- sheet_name
ledger$txn_with_key <- normalise_party(ledger$txn_with_raw)
ledger$endpoint_basis <- "Derived from Nagad Dr/Cr and Txn With"
ledger$eligible_principal <- ledger$usable
ledger$eligibility_reason <- ifelse(ledger$usable, "Eligible principal",
                                    "Excluded by shared Nagad reader")
extra_field <- "Separate commission rows"
has_fee <- TRUE
has_commission <- TRUE
if (!nrow(tx)) message("No eligible approved Nagad principal rows; inspect review tables.")
message("Nagad header detected at Excel row ", header_row, ". Run sections 03 and 04 next.")






}, subsection = FALSE)

# 03. Graph the data-quality checks ----
run_section("03", "Graph the data-quality checks", {




# Issue counts overlap. Raw/auxiliary/ambiguous rows remain available for review.
quality <- tibble(
  check = c("Missing/unparsed date", "Missing/unparsed/non-finite amount", "Non-positive amount",
    "Unknown/blank Dr/Cr", "Missing balance", "Missing sender", "Missing receiver",
    "Rows sharing any transaction ID (incl. auxiliary)", "Ambiguous principal-ID rows",
    "Principal linked to reversal/refund ID", "Commission rows", "Fee/tax rows", "Refund/reversal rows",
    "Eligible events without known clock time", "Rows excluded from principal analysis"),
  records = c(sum(is.na(ledger$date_time)), sum(!is.finite(ledger$amount_signed)),
    sum(is.finite(ledger$amount_signed) & ledger$amount_signed <= 0),
    sum(!ledger$dr_cr %in% c("CREDIT", "DEBIT")), sum(is.na(ledger$balance)),
    sum(is.na(ledger$sender_key)), sum(is.na(ledger$receiver_key)), sum(ledger$duplicate_id),
    sum(ledger$principal_id_conflict), sum(ledger$linked_reversal), sum(ledger$entry_role == "COMMISSION"),
    sum(ledger$entry_role == "FEE/TAX"), sum(ledger$entry_role == "REVERSAL/REFUND"),
    sum(ledger$eligible_principal & !ledger$time_known), sum(!ledger$eligible_principal)))
quality <- bind_rows(quality, tibble(
  check = "Status other than APPROVED (excluded)",
  records = sum(ledger$status_key != "APPROVED")
))
role_summary <- ledger |> group_by(entry_role) |>
  summarise(source_records = n(), eligible_records = sum(eligible_principal),
    reported_signed_amount_bdt = sum_or_na(amount_signed), .groups = "drop")
tables[["03_role_summary"]] <- role_summary
write_table_outputs(role_summary, "03_role_summary")
write_table_outputs(ledger, "02_all_source_ledger", excel = FALSE)
write_table_outputs(ledger |> filter(!eligible_principal), "03_excluded_review")
write_table_outputs(non_transaction_rows, "02_non_transaction_rows", excel = FALSE)
p03 <- safe_plot(ggplot(quality, aes(x = reorder(check, records), y = records)) +
  geom_col(fill = teal) + geom_text(aes(label = records), hjust = -0.15, size = 4) +
  coord_flip() + scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
  labs(title = title_for("data-quality and eligibility checks"),
    subtitle = "Issue counts overlap; principal exclusions have separate review tables.",
    x = NULL, y = "Source records"), "03_data_quality")
show_step(p03, quality, "03_data_quality")

}, subsection = FALSE)

# 04. Identify the subject wallet and classify directions ----
run_section("04", "Identify the subject wallet and classify directions", {
# Do NOT infer debit/credit only from the transaction-type label.
# Prefer a locally entered wallet, then one account number in the heading.
# Without either, require one phone-style endpoint in at least 95% of records.
# Otherwise enter subject_wallet locally in 01.
# This is an inference to confirm against the original account documentation.

wallet_candidates <- bind_rows(
  ledger |> select(source_row, wallet = sender_key),
  ledger |> select(source_row, wallet = receiver_key)
) |>
  filter(!is.na(wallet), grepl("^01[0-9]{9}$", wallet)) |>
  distinct(source_row, wallet) |>
  count(wallet, name = "records_present", sort = TRUE) |>
  mutate(coverage = records_present / nrow(ledger))

if (nzchar(trimws(subject_wallet))) {
  subject_key <- normalise_party(subject_wallet)
  if (length(subject_key) != 1 || is.na(subject_key)) {
    stop("Enter one valid subject identifier in section 01.")
  }
  subject_method <- "Locally supplied subject wallet"
} else if (length(preamble_wallets) == 1) {
  subject_key <- preamble_wallets[[1]]
  subject_method <- "Account number read from workbook header; confirm locally"
} else {
  candidates_above_95 <- wallet_candidates |> filter(coverage >= 0.95)
  if (nrow(candidates_above_95) != 1) {
    stop(paste(
      "A unique subject wallet could not be inferred reliably.",
      "Enter the SUBJECT wallet in subject_wallet in section 01,",
      "then rerun section 04. wallet_candidates is available locally for review."
    ))
  }
  subject_key <- candidates_above_95$wallet[[1]]
  subject_method <- "Inferred repeated endpoint; confirm against account record"
}
sender_is_subject <- !is.na(ledger$sender_key) & ledger$sender_key == subject_key
receiver_is_subject <- !is.na(ledger$receiver_key) & ledger$receiver_key == subject_key
if (!any(sender_is_subject | receiver_is_subject)) {
  stop("Subject wallet does not match the retained records. Check section 01.")
}
ledger <- ledger |>
  mutate(direction = case_when(
    receiver_is_subject & !sender_is_subject ~ "Incoming",
    sender_is_subject & !receiver_is_subject ~ "Outgoing",
    sender_is_subject & receiver_is_subject ~ "Self/reference",
    TRUE ~ "Unclassified"),
    counterparty_key = case_when(
      direction == "Incoming" ~ sender_key,
      direction == "Outgoing" ~ receiver_key,
      TRUE ~ NA_character_))

# Preserve full identifiers; distinguish missing identifiers from recorded labels.
ledger$counterparty_code <- ledger$counterparty_key
ledger$counterparty_code[is.na(ledger$counterparty_code)] <- "Unresolved endpoint"
ledger$counterparty_kind <- ifelse(is.na(ledger$counterparty_key), "Unresolved",
  ifelse(is_mobile(ledger$counterparty_key), "Mobile number", "Recorded label/non-mobile ID"))
tx <- ledger |> filter(eligible_principal) |> arrange(date_time, source_row)
flows <- tx |> filter(direction %in% c("Incoming", "Outgoing"))
case_alias <- subject_key
write_table_outputs(ledger, "02_all_source_ledger", excel = FALSE)
write_table_outputs(ledger |> filter(!eligible_principal), "03_excluded_review")
write_table_outputs(run_information(), "Run_Information")

direction_check <- tx |> count(direction, name = "records")
p04 <- safe_plot({
ggplot(direction_check, aes(direction, records, fill = direction)) +
  geom_col() + geom_text(aes(label = records), vjust = -0.3, size = 4) +
  scale_fill_manual(values = flow_colours, guide = "none") +
  scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
  labs(title = title_for("incoming and outgoing classification"),
       subtitle = subject_method, x = NULL, y = "Eligible principal events",
       caption = "Direction is relative to the subject wallet. Review unclassified and self/reference records.")
}, "section_04")
show_step(p04, direction_check, "04_direction_check")


# STARTUP COMPLETE: you may now run sections 05-19D one at a time.




}, subsection = FALSE)

# 05. Compare incoming and outgoing principal ----
run_section("05", "Compare incoming and outgoing principal", {




require_prepared()
# Question: How much principal entered and left the subject wallet?
# These are eligible principal-event totals, NOT income, sales, profit or illicit proceeds.
# Fees and commissions are reported separately, not deducted from principal.
# Commission is not treated as a fee or automatically added to incoming flows.

overview <- tx |> group_by(direction) |>
  summarise(records = n(), principal_bdt = sum(amount),
            reported_fees_bdt = sum_or_na(fee),
            reported_commission_bdt = sum_or_na(commission), .groups = "drop")
p05 <- safe_plot({
ggplot(overview, aes(direction, principal_bdt, fill = direction)) +
  geom_col() + scale_fill_manual(values = flow_colours, guide = "none") +
  scale_y_continuous(labels = bdt_labels) +
  labs(title = title_for("recorded principal by direction"),
       x = NULL, y = "Recorded principal (BDT)",
       caption = "Fees/commissions are separate. Auxiliary, invalid and ambiguous principal-ID rows are excluded; see review tables.")
}, "section_05")
show_step(p05, overview, "05_principal_by_direction")




}, subsection = FALSE)

# 06. Compare transaction types ----
run_section("06", "Compare transaction types", {




require_prepared()
# Question: Which services account for most statement records?

type_mix <- tx |> group_by(transaction_type) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  arrange(desc(records))
type_top <- head(type_mix, top_n)
p06 <- safe_plot({
ggplot(type_top, aes(reorder(transaction_type, records), records)) +
  geom_col(fill = teal) + coord_flip() +
  scale_x_discrete(labels = function(x) stringr::str_wrap(x, width = 30)) +
  labs(title = title_for("most frequent transaction types"),
       subtitle = paste("Top", top_n, "types by source-record count"),
       x = NULL, y = "Records")
}, "section_06")
show_step(p06, type_mix, "06_transaction_types")



}, subsection = FALSE)

# 07. Plot monthly incoming and outgoing principal ----
run_section("07", "Plot monthly incoming and outgoing principal", {






require_prepared()
# Question: Does activity grow, fall or become concentrated in certain months?
# First and last months may be partial. Missing source periods are not proof
# that the customer had no activity outside this workbook.

monthly <- flows |>
  mutate(month = as.Date(lubridate::floor_date(date, unit = "month"))) |>
  group_by(month, direction) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop")
if (nrow(monthly) > 0) {
  monthly <- monthly |> tidyr::complete(
    month = seq(min(month), max(month), by = "month"),
    direction = c("Incoming", "Outgoing"),
    fill = list(records = 0L, principal_bdt = 0))
  p07 <- safe_plot({
ggplot(monthly, aes(month, principal_bdt, fill = direction)) +
    geom_col(position = "dodge") +
    scale_fill_manual(values = flow_colours) +
    scale_x_date(date_breaks = "3 months", date_labels = "%b %Y") +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("monthly principal flows"),
         x = NULL, y = "Recorded principal (BDT)", fill = NULL,
         caption = "Coverage is limited to the supplied statement; boundary months may be partial.")
}, "section_07")
} else p07 <- empty_plot("monthly flows", "No classified incoming/outgoing records.")
show_step(p07, monthly, "07_monthly_flows")






}, subsection = FALSE)

# 08. Plot daily incoming and outgoing principal ----
run_section("08", "Plot daily incoming and outgoing principal", {





require_prepared()
# Question: Which dates deserve a closer look at the underlying records?

daily <- flows |> group_by(date, direction) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop")
if (nrow(daily) > 0) {
  daily <- daily |> tidyr::complete(
    date = seq(min(date), max(date), by = "day"),
    direction = c("Incoming", "Outgoing"),
    fill = list(records = 0L, principal_bdt = 0))
  p08 <- safe_plot({
ggplot(daily, aes(date, principal_bdt, colour = direction)) +
    geom_line(linewidth = 0.7) +
    scale_colour_manual(values = flow_colours) +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("daily principal flows"),
         x = NULL, y = "Recorded principal (BDT)", colour = NULL)
}, "section_08")
} else p08 <- empty_plot("daily flows", "No classified incoming/outgoing records.")
show_step(p08, daily, "08_daily_flows")







}, subsection = FALSE)

# 09. Examine the distribution of payment sizes ----
run_section("09", "Examine the distribution of payment sizes", {








require_prepared()
# Question: Are payment amounts concentrated in a narrow range?
# A log axis helps when a few large amounts compress most of the distribution.
# Zero amounts are excluded from this LOG-AXIS graph, not from the source table.

positive_amounts <- tx |> filter(amount > 0)
size_summary <- positive_amounts |>
  summarise(records = n(),
            minimum_bdt = if (n() > 0) min(amount) else NA_real_,
            median_bdt = if (n() > 0) median(amount) else NA_real_,
            maximum_bdt = if (n() > 0) max(amount) else NA_real_)
if (nrow(positive_amounts) > 0) {
  p09 <- safe_plot({
ggplot(positive_amounts, aes(amount)) +
    geom_histogram(bins = 35, fill = teal, colour = "white") +
    scale_x_log10(labels = bdt_labels) +
    labs(title = title_for("payment-size distribution"),
         x = "Positive recorded amount (BDT, logarithmic axis)",
         y = "Records", caption = "Similar amounts alone do not establish structuring or another offence.")
}, "section_09")
} else p09 <- empty_plot("payment sizes", "No positive amounts to plot.")
show_step(p09, size_summary, "09_amount_distribution")






}, subsection = FALSE)

# 10. Identify the largest incoming counterparties ----
run_section("10", "Identify the largest incoming counterparties", {






require_prepared()
# Question: Which counterparties account for the most incoming principal?
# Recorded identifiers identify endpoints/accounts, not verified individuals.

top_incoming <- flows |> filter(direction == "Incoming") |>
  group_by(counterparty_code) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  arrange(desc(principal_bdt)) |> head(top_n)
if (nrow(top_incoming) > 0) {
  p10 <- safe_plot({
ggplot(top_incoming,
                aes(reorder(counterparty_code, principal_bdt), principal_bdt)) +
    geom_col(fill = teal) + coord_flip() +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("largest incoming counterparties"),
         x = "Counterparty number", y = "Incoming principal (BDT)")
}, "section_10")
} else p10 <- empty_plot("incoming counterparties", "No incoming records.")
show_step(p10, top_incoming, "10_top_incoming_counterparties")







}, subsection = FALSE)

# 11. Identify the largest outgoing counterparties ----
run_section("11", "Identify the largest outgoing counterparties", {








require_prepared()
# Question: To which counterparties did the largest recorded amounts go?

top_outgoing <- flows |> filter(direction == "Outgoing") |>
  group_by(counterparty_code) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  arrange(desc(principal_bdt)) |> head(top_n)
if (nrow(top_outgoing) > 0) {
  p11 <- safe_plot({
ggplot(top_outgoing,
                aes(reorder(counterparty_code, principal_bdt), principal_bdt)) +
    geom_col(fill = rust) + coord_flip() +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("largest outgoing counterparties"),
         x = "Counterparty number", y = "Outgoing principal (BDT)")
}, "section_11")
} else p11 <- empty_plot("outgoing counterparties", "No outgoing records.")
show_step(p11, top_outgoing, "11_top_outgoing_counterparties")




}, subsection = FALSE)

# 12. Screen for repeated small incoming payments ----
run_section("12", "Screen for repeated small incoming payments", {







require_prepared()
# Change the two teaching settings in section 01 and rerun this section.
# Results describe retained records, not proven splitting of larger payments.

small_repeat <- flows |>
  filter(direction == "Incoming", amount > 0,
         amount <= small_value_limit_bdt) |>
  group_by(counterparty_code) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  filter(records >= minimum_repeat_records) |>
  arrange(desc(records)) |> head(top_n)
if (nrow(small_repeat) > 0) {
  p12 <- safe_plot({
ggplot(small_repeat, aes(reorder(counterparty_code, records), records)) +
    geom_col(fill = teal) + coord_flip() +
    labs(title = title_for("repeated small incoming payments"),
         subtitle = paste("Amount <=", small_value_limit_bdt,
                          "BDT; at least", minimum_repeat_records, "records"),
         x = "Counterparty number", y = "Qualifying incoming records",
         caption = "Illustrative classroom settings, not a regulatory reporting threshold.")
}, "section_12")
} else p12 <- empty_plot("repeated small payments",
                         "No records meet the current classroom settings.")
show_step(p12, small_repeat, "12_small_repeated_receipts")





}, subsection = FALSE)

# 13. Make a weekday-by-hour activity heatmap ----
run_section("13", "Make a weekday-by-hour activity heatmap", {





require_prepared()
# Raw counts of ELIGIBLE principal events with known time; not per-night rates.
day_names <- c("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")
stamp <- as.POSIXlt(tx$date_time[tx$time_known], tz = case_tz)
counts <- table(factor((stamp$wday + 6) %% 7 + 1, levels = 1:7, labels = day_names),
  factor(stamp$hour, levels = 0:23))
hourly <- data.frame(weekday = rep(day_names, times = 24), hour = rep(0:23, each = 7), records = as.vector(counts))
# Freeze data and labels in a local environment for later PDF replay.
p13 <- local({
  values <- t(matrix(as.vector(counts), nrow = 7)[7:1, ])
  labels <- rev(day_names); graph_title <- title_for("eligible activity by weekday and hour")
  function() {
    old <- graphics::par(mar = c(5, 4, 4, 1)); on.exit(graphics::par(old), add = TRUE)
    top <- max(values, 1)
    graphics::image(x = 0:23, y = 1:7, z = values, zlim = c(0, top), axes = FALSE,
      col = grDevices::colorRampPalette(c("#EFF7F8", teal))(50),
      xlab = "Hour of day (Asia/Dhaka)", ylab = "", main = graph_title)
    graphics::axis(1, at = 0:23, tick = FALSE, cex.axis = 0.8)
    graphics::axis(2, at = 1:7, labels = labels, las = 1, tick = FALSE)
    graphics::text(x = rep(0:23, times = 7), y = rep(1:7, each = 24), labels = as.vector(values),
      cex = 0.7, col = ifelse(as.vector(values) > top / 2, "white", navy))
  }
})
show_step(p13, hourly, "13_weekday_hour_heatmap")






}, subsection = FALSE)

# 14. Plot the balances recorded in the source ----
run_section("14", "Plot the balances recorded in the source", {





require_prepared()
# These are observed balances, not a reconstructed opening/closing balance.
# Points avoid inventing an order when several records share a timestamp.

balance_points <- ledger |> filter(!is.na(date_time), is.finite(balance)) |>
  select(source_file, source_sheet, source_row, record_ref, date_time, balance, entry_role)
if (nrow(balance_points) > 0) {
  p14 <- safe_plot({
ggplot(balance_points, aes(date_time, balance)) +
    geom_point(colour = teal, alpha = 0.5, size = 1.4) +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("recorded balance observations"),
         x = "Transaction time (Asia/Dhaka)", y = "Source balance (BDT)",
         caption = "Full source-ledger balances, including auxiliary rows; no reconstructed posting order or balance.")
}, "section_14")
} else p14 <- empty_plot("recorded balances", "No parseable source balance values.")
show_step(p14, balance_points, "14_recorded_balances")




}, subsection = FALSE)

# 15. Compare round and other positive payment amounts ----
run_section("15", "Compare round and other positive payment amounts", {






require_prepared()
# Question: How common are exact multiples of a chosen amount unit?

round_amounts <- tx |> filter(amount > 0) |>
  mutate(amount_group = if_else(
    abs(amount / round_unit_bdt - round(amount / round_unit_bdt)) < 1e-7,
    "Exact multiple", "Other amount")) |>
  group_by(amount_group) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop")
other_amount_details <- tx |>
  filter(amount > 0) |>
  mutate(is_round = abs(amount / round_unit_bdt -
    round(amount / round_unit_bdt)) < 1e-7) |>
  filter(!is_round) |>
  group_by(amount) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  arrange(desc(records), desc(amount))
exact_multiple_details <- tx |>
  filter(amount > 0) |>
  mutate(is_round = abs(amount / round_unit_bdt -
    round(amount / round_unit_bdt)) < 1e-7) |>
  filter(is_round) |>
  group_by(amount) |>
  summarise(records = n(), principal_bdt = sum(amount), .groups = "drop") |>
  arrange(desc(records), desc(amount))
if (nrow(round_amounts) > 0) {
  p15 <- safe_plot({
ggplot(round_amounts, aes(amount_group, records)) +
    geom_col(fill = teal) +
    labs(title = title_for("round payment amounts"),
         subtitle = paste("Chosen unit:", round_unit_bdt, "BDT"),
         x = NULL, y = "Positive-amount records",
         caption = "The selected unit is a classroom setting. Round prices/payments may be ordinary.")
}, "section_15")
} else p15 <- empty_plot("round amounts", "No positive amounts to compare.")
tables[["15_round_amounts"]] <- round_amounts
plots[["15_round_amounts"]] <- p15
print(tibble::as_tibble(round_amounts), n = 20, width = Inf)
if (!is.null(p15)) {
  tryCatch(render_plot(p15), error = function(e)
    record_plot_error("15_round_amounts", "preview", e))
  save_plot_png(p15, "15_round_amounts")
}
if (isTRUE(save_outputs) && isTRUE(export_excel)) {
  tryCatch({
    wb <- openxlsx::createWorkbook()
    section15_sheets <- list(
      "Summary" = round_amounts,
      "Exact Multiples" = exact_multiple_details,
      "Other Amounts" = other_amount_details)
    for (sheet_name in names(section15_sheets)) {
      sheet_data <- export_frame(section15_sheets[[sheet_name]])
      add_text_sheet(wb, sheet_name, sheet_data)
      if (ncol(sheet_data)) {
        openxlsx::addStyle(
          wb, sheet_name,
          openxlsx::createStyle(
            halign = "center", valign = "center", wrapText = FALSE),
          rows = seq_len(nrow(sheet_data) + 1L),
          cols = seq_len(ncol(sheet_data)),
          gridExpand = TRUE, stack = TRUE)
        numeric_columns <- intersect(
          c("amount", "principal_bdt", "records"),
          names(sheet_data))
        for (column_name in numeric_columns) {
          column_number <- match(column_name, names(sheet_data))
          number_format <- if (column_name == "records") "#,##0" else "#,##0.00"
          openxlsx::addStyle(
            wb, sheet_name,
            openxlsx::createStyle(
              halign = "center", valign = "center", wrapText = FALSE,
              numFmt = number_format),
            rows = seq_len(nrow(sheet_data) + 1L),
            cols = column_number,
            gridExpand = TRUE, stack = TRUE)
        }
      }
    }
    openxlsx::saveWorkbook(
      wb,
      file.path(output_dir, "15_round_amounts.xlsx"),
      overwrite = TRUE)
  }, error = function(e) message(
    "Excel export failed for 15_round_amounts. ", conditionMessage(e)))
}



}, subsection = FALSE)

# 16. Locate large-value records ----
run_section("16", "Locate large-value records", {





require_prepared()
# Question: When did amounts exceed the chosen review setting?

large_records <- tx |> filter(amount >= large_value_bdt) |>
  select(source_row, record_ref, date_time, transaction_type, direction,
         counterparty_code, amount) |> arrange(desc(amount))
if (nrow(large_records) > 0) {
  p16 <- safe_plot({
ggplot(large_records, aes(date_time, amount, colour = direction)) +
    geom_point(size = 2.5, alpha = 0.75) +
    geom_hline(yintercept = large_value_bdt, linetype = "dashed",
               colour = "#7C8D96") +
    scale_colour_manual(values = flow_colours) +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("large-value records for review"),
         subtitle = paste("Chosen amount >=", large_value_bdt, "BDT"),
         x = "Transaction time (Asia/Dhaka)", y = "Recorded amount (BDT)",
         colour = NULL, caption = "An illustrative review setting, not a legal or regulatory threshold.")
}, "section_16")
} else p16 <- empty_plot("large-value records",
                         "No records exceed the current classroom amount setting.")
show_step(p16, large_records, "16_large_value_records")




}, subsection = FALSE)

# 17. Compare same-day incoming and outgoing totals ----
run_section("17", "Compare same-day incoming and outgoing totals", {





require_prepared()
if (!exists("daily")) stop("Run section 08 before section 17.")
# Run section 08 first: this section uses its completed daily table.
# A near-100% ratio is descriptive, NOT proof that identical funds passed
# through. Opening funds, fees and intraday ordering are not modelled here.

daily_comparison <- daily |>
  select(date, direction, principal_bdt) |>
  tidyr::pivot_wider(names_from = direction, values_from = principal_bdt,
                     values_fill = 0)
if (!"Incoming" %in% names(daily_comparison)) {
  daily_comparison$Incoming <- rep(0, nrow(daily_comparison))
}
if (!"Outgoing" %in% names(daily_comparison)) {
  daily_comparison$Outgoing <- rep(0, nrow(daily_comparison))
}
daily_comparison <- daily_comparison |>
  mutate(out_to_in_ratio = if_else(Incoming > 0, Outgoing / Incoming, NA_real_),
         similar_flows = Incoming >= similar_flow_min_incoming_bdt &
           !is.na(out_to_in_ratio) &
           abs(out_to_in_ratio - 1) <= similar_flow_tolerance,
         review_group = if_else(similar_flows, "Similar daily totals", "Other"))
similar_days <- daily_comparison |> filter(similar_flows) |>
  arrange(desc(Incoming))
if (nrow(daily_comparison) > 0) {
  p17 <- safe_plot({
ggplot(daily_comparison,
                aes(Incoming, Outgoing, colour = review_group)) +
    geom_abline(slope = 1, intercept = 0, linetype = "dashed",
                colour = "#7C8D96") +
    geom_point(alpha = 0.65, size = 2) +
    scale_colour_manual(values = c("Similar daily totals" = rust,
                                   Other = teal)) +
    scale_x_continuous(labels = bdt_labels) +
    scale_y_continuous(labels = bdt_labels) +
    labs(title = title_for("same-day principal flow comparison"),
         x = "Incoming principal (BDT)", y = "Outgoing principal (BDT)",
         colour = NULL,
         caption = "Reference line: equal totals. Fees/opening funds are excluded; no same-funds attribution.")
}, "section_17")
} else p17 <- empty_plot("daily flow comparison", "No classified daily flows.")
show_step(p17, similar_days, "17_similar_daily_flows")




}, subsection = FALSE)

# 18. Find receipts followed quickly by an outgoing payment ----
run_section("18", "Find receipts followed quickly by an outgoing payment", {






require_prepared()
# This searches the FIRST strictly later outgoing record for each receipt.
# It does not search every possible pair or prove the receipt funded the debit.
# Equal timestamps are excluded because their actual sequence is unknown.
# If several debits share the earliest later timestamp, source-row order is a
# deterministic display choice; records_at_outgoing_time flags the ambiguity.

rapid_pairs <- next_outgoing_pairs(
  flows |> filter(direction == "Incoming", time_known),
  flows |> filter(direction == "Outgoing", time_known),
  window_minutes = fast_window_minutes
) |>
  mutate(incoming_record = sprintf("TX%05d", incoming_row - header_row),
         outgoing_record = sprintf("TX%05d", outgoing_row - header_row))
if (nrow(rapid_pairs) > 0) {
  p18 <- safe_plot({
ggplot(rapid_pairs, aes(incoming_time, gap_minutes)) +
    geom_point(colour = teal, alpha = 0.65, size = 2) +
    labs(title = title_for("receipt to next outgoing-record timing"),
         subtitle = paste("First outgoing record within", fast_window_minutes, "minutes"),
         x = "Incoming-record time (Asia/Dhaka)", y = "Elapsed minutes",
         caption = "Temporal proximity only. One outgoing record may follow several receipts.")
}, "section_18")
} else p18 <- empty_plot("rapid outgoing-record screen",
                         "No qualifying sequences under the current time-window setting.")
show_step(p18, rapid_pairs, "18_rapid_next_outgoing_records")




}, subsection = FALSE)

# 19B. Counterparty concentration and two-way activity -----------------------
run_section("19B", "Counterparty concentration and two-way activity", {
# Run after the original preparation step. Does not replace Section 19.
# Assumes one record per transaction, positive principal amounts in BDT,
# and identifiers stored as text so that leading zeros are preserved.
library(dplyr)
library(ggplot2)
require_prepared()

counterparty_insights <- function(flows, wallet, period = "", unknown_codes = c(
    "", "NA", "N/A", "NULL", "UNKNOWN", "MISSING", "UNIDENTIFIED", "NOT AVAILABLE")) {
  tx <- flows |> ungroup() |>
    filter(direction %in% c("Incoming", "Outgoing")) |>
    transmute(id = trimws(as.character(counterparty_code)), direction, amount)
  if (!is.numeric(tx$amount) || any(!is.finite(tx$amount)) || any(tx$amount < 0))
    stop("Check flows$amount. Use finite, non-negative principal amounts in BDT.")
  if (is.numeric(flows$counterparty_code))
    warning("Numeric IDs can lose leading zeros. Check the original text identifiers.")
  tx$id[toupper(tx$id) %in% toupper(unknown_codes)] <- NA_character_
  ni <- sum(tx$direction == "Incoming")
  no <- nrow(tx) - ni
  ti <- sum(tx$amount[tx$direction == "Incoming"])
  to <- sum(tx$amount[tx$direction == "Outgoing"])
  missing_n <- sum(is.na(tx$id))
  missing_bdt <- sum(tx$amount[is.na(tx$id)])
  frac <- function(x, total) if (total > 0) x / total else rep(NA_real_, length(x))
  tab <- tx |> filter(!is.na(id)) |> group_by(counterparty_code = id) |>
    summarise(
      incoming_n = sum(direction == "Incoming"),
      outgoing_n = sum(direction == "Outgoing"),
      incoming_bdt = sum(amount[direction == "Incoming"]),
      outgoing_bdt = sum(amount[direction == "Outgoing"]), .groups = "drop"
    ) |>
    mutate(
      net_received_bdt = incoming_bdt - outgoing_bdt,
      gross_bdt = incoming_bdt + outgoing_bdt,
      two_way = incoming_n > 0 & outgoing_n > 0,
      incoming_value_share = frac(incoming_bdt, ti),
      outgoing_value_share = frac(outgoing_bdt, to),
      incoming_record_share = frac(incoming_n, ni),
      outgoing_record_share = frac(outgoing_n, no),
      avg_received_bdt = incoming_bdt / na_if(incoming_n, 0L),
      avg_sent_bdt = outgoing_bdt / na_if(outgoing_n, 0L)
    )
  rank_side <- function(value, count) {
    ix <- which(count > 0)
    ix <- ix[order(-value[ix], -count[ix], tab$counterparty_code[ix])]
    r <- rep(NA_integer_, length(value))
    r[ix] <- seq_along(ix)
    r
  }
  tab$incoming_rank <- rank_side(tab$incoming_bdt, tab$incoming_n)
  tab$outgoing_rank <- rank_side(tab$outgoing_bdt, tab$outgoing_n)
  tab <- tab |> arrange(desc(gross_bdt), counterparty_code)
  side <- function(r, count, value, share) {
    ix <- which(r <= 10)
    ix <- ix[order(r[ix])]
    n <- length(ix)
    tibble::tibble(id = tab$counterparty_code[ix], both = tab$two_way[ix],
                   count = count[ix], value = value[ix], share = share[ix],
                   y = 45 + ( (n + 1) / 2 - seq_len(n) ) * 5.45,
                   port = 45 + ( (n + 1) / 2 - seq_len(n) ) * 1.55)
  }
  left <- side(tab$incoming_rank, tab$incoming_n, tab$incoming_bdt, tab$incoming_value_share)
  right <- side(tab$outgoing_rank, tab$outgoing_n, tab$outgoing_bdt, tab$outgoing_value_share)
  money <- function(x) formatC(x, format = "f", digits = 0, big.mark = ",")
  pct <- function(x) ifelse(is.na(x), "n/a", sprintf("%.1f%%", x * 100))
  coverage <- function(d, total, k) frac(sum(head(d$value, k)), total)
  totals <- tibble::tibble(
    direction = c("Incoming","Outgoing"), records = c(ni,no), principal_bdt = c(ti,to),
    known_ids = c(sum(tab$incoming_n > 0), sum(tab$outgoing_n > 0)),
    top3_share = c(coverage(left,ti,3), coverage(right,to,3)),
    shown_share = c(coverage(left,ti,10), coverage(right,to,10)),
    unidentified_bdt = c(ti - sum(tab$incoming_bdt), to - sum(tab$outgoing_bdt))
  )
  ink <- "#132E45"; quiet <- "#465F72"; aqua <- "#00786D"; gold <- "#B74A1E"
  purple <- "#6840A1"; rule <- "#D9E2EA"
  txt <- function(x,y,s,size=3.8,col=ink,face="plain",h=0) {
    annotate("text", x=x, y=y, label=s, colour=col, fontface=face, size=size, hjust=h)
  }
  line <- function(x,x2,y,col=rule,w=0.35)
    annotate("segment",x=x,xend=x2,y=y,yend=y,colour=col,linewidth=w)
  title <- "Counterparty flows"
  if (nzchar(period)) title <- paste(title, period, sep = "   /   ")
  p <- ggplot() + theme_void() +
    theme(plot.background=element_rect(fill="white", colour=NA),
          plot.margin=margin(4,4,4,4)) +
    coord_cartesian(xlim=c(0,100), ylim=c(0,100), expand=FALSE) +
    txt(2,96.5,title,7.4,ink,"bold") +
    txt(98,96.5,"Purple dot = activity in both directions",4.1,purple,"bold",1) +
    line(2,98,93.1) +
    txt(2,90,"RECEIVED  /  BDT",3.5,aqua,"bold") +
    txt(27,90,"SENT  /  BDT",3.5,gold,"bold") +
    txt(52,90,"NET RECEIVED  /  BDT",3.5,quiet,"bold") +
    txt(77,90,"TWO-WAY IDENTIFIERS",3.5,purple,"bold") +
    txt(2,85.5,money(ti),6.3,aqua,"bold") +
    txt(27,85.5,money(to),6.3,gold,"bold") +
    txt(52,85.5,money(ti-to),6.3,ink,"bold") +
    txt(77,85.5,paste(money(sum(tab$two_way)), "of", money(nrow(tab))),6.3,purple,"bold") +
    line(2,98,82) +
    annotate("rect", xmin=43.6,xmax=56.4,ymin=35.8,ymax=54.2,fill=ink) +
    txt(50,49.6,"ANALYSED WALLET",3.1,"#C8DDE8","bold",0.5) +
    txt(50,45,as.character(wallet),min(4.5,70/max(1,nchar(as.character(wallet)))),"white","bold",0.5) +
    txt(50,40.7,paste(money(ni+no),"records"),3.5,"white","plain",0.5) +
    scale_linewidth_continuous(range=c(0.4,2.2),guide="none")
  tip <- grid::arrow(length=grid::unit(0.095,"inches"),type="closed")
  for (j in 1:2) {
    incoming <- j == 1
    d <- if (incoming) left else right
    colour <- if (incoming) aqua else gold
    start <- if (incoming) 2 else 64.8
    end <- start + 33.2
    heading <- if (incoming) "Senders" else "Recipients"
    p <- p + txt(start,78.4,paste0(heading,"  /  ",money(totals$known_ids[j])," known IDs"),4.6,colour,"bold") +
      txt(end,78.4,paste0("Top 3   ",pct(totals$top3_share[j])),4.1,colour,"bold",1) +
      txt(start+1.2,73.6,"Number",3.6,quiet,"bold") +
      txt(start+15.4,73.6,"Count",3.6,quiet,"bold",1) +
      txt(start+26.2,73.6,"BDT",3.6,quiet,"bold",1) +
      txt(end,73.6,"Share",3.6,quiet,"bold",1) +
      line(start,end,71.5,colour,0.55) +
      line(start,end,18.5) +
      txt(start,16,paste0("Shown   ",nrow(d)," of ",money(totals$known_ids[j])),3.8,quiet,"bold") +
      txt(end,16,paste(pct(totals$shown_share[j]),"of",if (incoming) "receipts" else "payments"),3.8,colour,"bold",1)
    if (!nrow(d)) {
      p <- p + txt(start+16.6,45,"No identified counterparties",4,quiet,"plain",0.5)
      next
    }
    if (incoming) {
      p <- p + geom_segment(data=d, aes(x=35.8,y=y,xend=43.45,yend=port,linewidth=value),
                            colour=colour,alpha=0.85,arrow=tip)
    } else {
      p <- p + geom_segment(data=d, aes(x=56.4,y=port,xend=64.15,yend=y,linewidth=value),
                            colour=colour,alpha=0.85,arrow=tip)
    }
    for (i in seq_len(nrow(d))) {
      yy <- d$y[i]
      if (i %% 2 == 1)
        p <- p + annotate("rect",xmin=start-0.3,xmax=end+0.3,ymin=yy-2.52,ymax=yy+2.52,fill="#F2F6F9")
      if (d$both[i]) p <- p + annotate("point",x=start+0.42,y=yy,colour=purple,size=2.5)
      p <- p +
        txt(start+1.2,yy,d$id[i],min(3.9,55/max(1,nchar(d$id[i]))),ink,"bold") +
        txt(start+15.4,yy,money(d$count[i]),3.8,ink,"plain",1) +
        txt(start+26.2,yy,money(d$value[i]),min(3.9,58/nchar(money(d$value[i]))),ink,"bold",1) +
        txt(end,yy,pct(d$share[i]),3.8,colour,"bold",1)
    }
  }
  note <- if (missing_n > 0) {
    paste0("Unidentified counterparties account for ",money(missing_n)," records (BDT ",money(missing_bdt),"). Their values stay in the totals and are excluded from the rankings.")
  } else {
    "A purple dot uses the full statement, including reverse activity outside the displayed rows. Two-way activity alone does not establish a return of funds."
  }
  p <- p + line(2,98,12.8) +
    txt(2,10,"Share uses all principal in that direction. Count is the number of transaction records. Amounts are rounded to whole BDT. Thicker arrows show larger totals.",3.55,quiet) +
    txt(2,6.5,note,3.55,quiet) +
    txt(2,3,"Only direct transfers in the supplied data are shown. Net received equals receipts less payments. It is not the closing balance.",3.55,quiet)
  list(plot=p, details=tab, totals=totals)
}

# Optional period label, e.g. period = "01 Jan to 31 Mar 2026".
insights_19b <- counterparty_insights(flows, case_alias, period = "")
review_19b <- insights_19b$details
totals_19b <- insights_19b$totals
two_way_19b <- review_19b |> filter(two_way) |> arrange(desc(gross_bdt))
p19b <- insights_19b$plot
print(totals_19b, width = Inf)
print(head(two_way_19b, 10), width = Inf)
show_step(p19b, review_19b, "19B_counterparty_insights", width = 16, height = 10.5)

# Optional RStudio review commands
# View(two_way_19b)   # Counterparties that sent and received funds
# View(review_19b)    # All identified counterparties, ranked by gross amount
# View(totals_19b)    # Direction totals, coverage and unidentified amounts



}, subsection = FALSE)

# 19A. Monthly amounts by channel for the two most frequent denominations ----
run_section("19A", "Monthly amounts by channel for the two most frequent denominations", {




require_prepared()
# To rank amounts from both directions, set top_from to c("Incoming", "Outgoing").
top_from <- c("Incoming")
top_two <- flows |> filter(direction %in% top_from) |>
  count(amount, name = "times") |> arrange(desc(times), amount) |> head(2)
message("Two most frequent eligible amounts:")
print(as.data.frame(top_two))
top_amounts <- sort(top_two$amount)
amount_names <- if (length(top_amounts)) paste("BDT", prettyNum(top_amounts, big.mark = ",", scientific = FALSE)) else character()
amount_title <- paste(amount_names, collapse = " and ")
amount_colours <- setNames(c(teal, rust)[seq_along(amount_names)], amount_names)
has_word <- function(x, pattern) stringr::str_detect(x, stringr::regex(pattern, ignore_case = TRUE))


channel_data <- flows |> filter(amount %in% top_amounts) |>
  mutate(channel = case_when(
    toupper(stringr::str_squish(tidyr::replace_na(channel_raw, ""))) %in% c("APP", "APPS") ~ "Apps",
    toupper(stringr::str_squish(tidyr::replace_na(channel_raw, ""))) == "USSD" ~ "USSD",
    TRUE ~ "Unmatched"))

channel_audit <- channel_data |> count(transaction_type, direction, channel, name = "records")
tables[["19A_channel_audit"]] <- channel_audit
write_table_outputs(channel_audit, "19A_channel_audit")
matched_channel <- channel_data |> filter(channel %in% c("Apps", "USSD"))
unmatched <- sum(!channel_data$channel %in% c("Apps", "USSD"))
channel_monthly <- tibble(month = as.Date(character()), direction = character(),
  channel = character(), denomination = character(), amount_lakh = double(), records = integer())

if (length(top_amounts) && nrow(matched_channel)) {
  month_list <- seq(lubridate::floor_date(min(tx$date), "month"),
    lubridate::floor_date(max(tx$date), "month"), by = "month")
  date_range <- paste(format(min(tx$date), "%d %B %Y"), "to", format(max(tx$date), "%d %B %Y"))
  channel_monthly <- matched_channel |>
    mutate(month = lubridate::floor_date(date, "month"),
      direction = factor(direction, levels = c("Incoming", "Outgoing"), labels = c("Incoming", "Outgoing")),
      channel = factor(channel, levels = c("Apps", "USSD")),
      denomination = factor(amount, levels = top_amounts, labels = amount_names)) |>
    group_by(month, direction, channel, denomination) |>
    summarise(amount_lakh = sum(amount) / 1e5, records = n(), .groups = "drop") |>
    tidyr::complete(month = month_list, direction, channel, denomination,
      fill = list(amount_lakh = 0, records = 0L)) |>
    group_by(month, direction, channel) |>
    mutate(label_vjust = if_else(rank(amount_lakh, ties.method = "last") == n(), -0.9, 1.8)) |>
    ungroup()
  p19a <- safe_plot(ggplot(channel_monthly, aes(month, amount_lakh, colour = denomination)) +
    geom_line(linewidth = 0.7) + geom_point(size = 2) +
    geom_text(aes(label = sprintf("%.2f", amount_lakh), vjust = label_vjust), size = 2.5, show.legend = FALSE) +
    facet_grid(direction ~ channel) + scale_colour_manual(values = amount_colours, name = "Denomination") +
    scale_x_date(breaks = month_list[seq(1, length(month_list), by = 3)], date_labels = "%b\n%Y") +
    scale_y_continuous(expand = expansion(mult = c(0.12, 0.12))) +
    labs(title = title_for(paste("monthly amounts by channel:", amount_title)),
      subtitle = paste("Eligible principal events |", date_range), x = NULL, y = "Monthly amount (BDT lakh)",
      caption = paste("First/last months may be partial. Unmatched/ambiguous channel records exported separately:", unmatched)) +
    theme(strip.text = element_text(face = "bold"), legend.position = "top"), "19A_apps_ussd_top_two")
} else {
  p19a <- empty_plot("monthly amounts by channel",
    if (!length(top_amounts)) "No eligible events in the selected ranking direction."
    else "No unambiguous Apps/USSD labels for the selected amounts.\nSee the channel-audit table.")
}
show_step(p19a, channel_monthly |> select(-any_of("label_vjust")), "19A_apps_ussd_top_two", width = 16, height = 9)




}, subsection = FALSE)

# 19B. Date and time of the two most frequent incoming denominations ----
run_section("19B", "Date and time of the two most frequent incoming denominations", {






require_prepared()
top_two_in <- flows |> filter(direction == "Incoming") |>
  count(amount, name = "times") |> arrange(desc(times), amount) |> head(2)
message("Two most frequent eligible incoming amounts:")
print(as.data.frame(top_two_in))
in_amounts <- sort(top_two_in$amount)
in_names <- if (length(in_amounts)) paste("BDT", prettyNum(in_amounts, big.mark = ",", scientific = FALSE)) else character()
in_title <- paste(in_names, collapse = " and ")
entries <- flows |> filter(direction == "Incoming", time_known, amount %in% in_amounts) |>
  mutate(hour_of_day = lubridate::hour(date_time) + lubridate::minute(date_time) / 60 + lubridate::second(date_time) / 3600,
    amount_label = factor(amount, levels = in_amounts, labels = in_names)) |>
  select(source_file, source_sheet, source_row, record_ref, transaction_id,
    counterparty_code, transaction_type, date, date_time, amount, hour_of_day, amount_label)
if (nrow(entries)) {
  first_day <- min(tx$date); last_day <- max(tx$date)
  years <- seq.int(as.integer(format(first_day, "%Y")), as.integer(format(last_day, "%Y")))
  middle <- as.Date(c(paste0(years, "-03-01"), paste0(years, "-09-01")))
  middle <- middle[middle > first_day + 45 & middle < last_day - 45]
  x_breaks <- sort(unique(c(first_day, middle, last_day)))
  p19b <- safe_plot(ggplot(entries, aes(date, hour_of_day, colour = amount_label)) +
    geom_point(size = 0.9, alpha = 0.45) + facet_wrap(~amount_label, ncol = 1) +
    scale_colour_manual(values = setNames(c(teal, rust)[seq_along(in_names)], in_names), guide = "none") +
    scale_x_date(breaks = x_breaks, date_labels = "%d %B\n%Y") +
    scale_y_continuous(limits = c(0, 24), breaks = seq(0, 24, by = 3), labels = sprintf("%02d:00", seq(0, 24, by = 3))) +
    labs(title = title_for(paste("when did", in_title, "incoming events occur?")),
      subtitle = "One dot = one eligible incoming event with known time | Auxiliary/review rows excluded",
      x = "Transaction date", y = "Time of day (Bangladesh)", caption = "Overlapping events may appear as a single dot.") +
    theme(strip.text = element_text(face = "bold")), "19B_top_two_date_time")
} else p19b <- empty_plot("top two incoming denominations", "No matching eligible incoming events with known time.")
show_step(p19b, entries, "19B_top_two_date_time", width = 16, height = 9)



}, subsection = FALSE)

# 19C. Which night and hour are busiest? (00:00-06:00) ----
run_section("19C", "Which night and hour are busiest? (00:00-06:00)", {




require_prepared()
# Settings night_amounts / coverage_start / coverage_end / coverage_intervals
# are in section 01. Inferred coverage assumes internal continuity, NOT that
# every gap in an incomplete extract represents zero activity.
night_coverage <- build_night_coverage(ledger)
coverage_windows <- night_coverage$windows
tables[["19C_coverage_windows"]] <- coverage_windows
write_table_outputs(coverage_windows, "19C_coverage_windows")
tables[["19C_coverage_intervals"]] <- night_coverage$intervals
if (ncol(night_coverage$intervals)) write_table_outputs(night_coverage$intervals, "19C_coverage_intervals")
day_names <- c("Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday")
day_of <- function(d) day_names[(as.POSIXlt(d)$wday + 6) %% 7 + 1]
hour_names <- sprintf("%02d-%02d", 0:5, 1:6)
covered_dates <- coverage_windows$calendar_date[coverage_windows$fully_covered]
covered_nights <- covered_dates - 1
night_count <- table(factor(day_of(covered_nights), levels = day_names))
events <- flows |> filter(time_known)
if (!is.null(night_amounts)) events <- events |> filter(amount %in% night_amounts)
clock <- as.POSIXlt(events$date_time, tz = case_tz)
seconds <- clock$hour * 3600 + clock$min * 60 + clock$sec
within_clock <- if (include_0600) seconds <= 21600 else seconds < 21600
events <- events[within_clock & events$date %in% covered_dates, , drop = FALSE]
clock <- as.POSIXlt(events$date_time, tz = case_tz)
events$night <- events$date - 1
events$hour_bin <- hour_names[pmin(clock$hour, 5L) + 1L]
events$weekday <- day_of(events$night)
night_table <- expand.grid(weekday = day_names, hour_bin = hour_names,
  direction = c("Incoming", "Outgoing"), stringsAsFactors = FALSE) |>
  left_join(count(events, weekday, hour_bin, direction, name = "records"),
    by = c("weekday", "hour_bin", "direction")) |>
  mutate(records = tidyr::replace_na(records, 0L),
    covered_nights = as.integer(night_count[weekday]),
    mean_per_night = if_else(covered_nights > 0, records / covered_nights, NA_real_))
day_labels <- paste0(day_names, " (n=", as.integer(night_count), ")")
night_table$day_label <- factor(day_labels[match(night_table$weekday, day_names)], levels = rev(day_labels))
top_value <- max(c(night_table$mean_per_night, 0.1), na.rm = TRUE)
if (length(covered_dates)) {
  p19c <- safe_plot(ggplot(night_table, aes(hour_bin, day_label)) +
    geom_tile(aes(fill = mean_per_night), colour = "white") +
    geom_text(aes(label = if_else(is.na(mean_per_night), "NA", sprintf("%.1f", mean_per_night))), size = 3.6) +
    facet_wrap(~direction) +
    scale_fill_gradient(low = "#FFF5E6", high = "#E07B3F", na.value = "#D1D5DB",
      limits = c(0, top_value), breaks = seq(0, top_value, length.out = 5),
      labels = function(x) sprintf("%.2f", x), name = "Mean count per covered night") +
    guides(fill = guide_colourbar(barwidth = grid::unit(6, "cm"),
      barheight = grid::unit(0.45, "cm"), title.position = "top")) +
    labs(title = title_for("which night and hour are busiest?"),
      subtitle = paste("Eligible principal events with known times |",
        if (is.null(night_amounts)) "All amounts" else paste("BDT", paste(night_amounts, collapse = ", "))),
      x = "Hour (Asia/Dhaka)", y = NULL,
      caption = paste0("Saturday 01:00 belongs to Friday night. NA = no full covered nights.\n",
        if (include_0600) "Exact 06:00 is included once in the last bin. " else "06:00 is excluded. ",
        "Coverage: ", night_coverage$basis)) +
    theme(panel.grid = element_blank(), strip.text = element_text(face = "bold")), "19C_busiest_night_hour")
} else p19c <- empty_plot("busiest night and hour",
  "No full 00:00-06:00 window within the available coverage.\nSet verified complete coverage bounds in section 01 if available.")
show_step(p19c, night_table |> select(direction, weekday, hour_bin, records, covered_nights, mean_per_night),
  "19C_busiest_night_hour", width = 12, height = 7)






}, subsection = FALSE)

# 19D. Minutes with two or more transactions: Excel report and charts ----
run_section("19D", "Minutes with two or more transactions: Excel report and charts", {


# 19D.1 Prepare busy-minute data only ----



# Run sections 00-04 first before running this analysis section.
# Run this block once before any chart. Rerun after changing data/min_per_minute.
# This block creates no charts and exports no files.
require_prepared()
# This is a CALENDAR-minute screen, not a rolling 60-second count.
# Only valid Bangladesh mobile identifiers are included; System and other
# recorded labels/non-mobile IDs are excluded from every mobile burst output.
# Repeated principal IDs are in the review ledger; nothing is deduplicated here.
eligible_timed <- flows |> filter(time_known, is_mobile(counterparty_key)) |>
  mutate(minute_key = format(date_time, "%Y-%m-%d %H:%M", tz = case_tz))
minute_counts <- eligible_timed |> count(minute_key, name = "transactions")
events <- eligible_timed |> group_by(minute_key) |>
  filter(n() >= min_per_minute) |> ungroup() |> arrange(date_time, source_row) |>
  mutate(serial = row_number(), window_no = match(minute_key, unique(minute_key)),
    day = format(date_time, "%Y-%m-%d", tz = case_tz),
    time = format(date_time, "%H:%M:%S", tz = case_tz),
    hour_of_day = lubridate::hour(date_time) + lubridate::minute(date_time) / 60)

windows <- events |> group_by(window_no) |>
  summarise(date = first(day),
    minute_window = paste0(substr(first(minute_key), 12, 16), ":00 - ", substr(first(minute_key), 12, 16), ":59"),
    transactions = n(), incoming = sum(direction == "Incoming"), outgoing = sum(direction == "Outgoing"),
    incoming_bdt = sum(amount[direction == "Incoming"]), outgoing_bdt = sum(amount[direction == "Outgoing"]),
    distinct_mobile_numbers = n_distinct(counterparty_key[is_mobile(counterparty_key)]),
    distinct_recorded_endpoints = n_distinct(counterparty_key[!is.na(counterparty_key) & nzchar(counterparty_key)]),
    numbers_in_time_order = paste(time, counterparty_code, collapse = "; "), .groups = "drop")
detail <- events |> transmute(serial, window_no, date = day, time,
  counterparty_identifier = counterparty_code,
  mobile_number = if_else(is_mobile(counterparty_key), counterparty_key, NA_character_),
  counterparty_kind, direction, transaction_type, amount_bdt = amount,
  transaction_id, record_ref, source_file, source_sheet, source_row)
numbers <- events |> group_by(counterparty_code) |>
  summarise(counterparty_kind = first(counterparty_kind), busy_minutes = n_distinct(window_no), transactions = n(),
    incoming = sum(direction == "Incoming"), outgoing = sum(direction == "Outgoing"), total_bdt = sum(amount),
    first_seen = paste(first(day), first(time)), last_seen = paste(last(day), last(time)), .groups = "drop") |>
  arrange(desc(busy_minutes), desc(transactions), counterparty_code)
points <- events |> group_by(window_no) |>
  summarise(date = as.Date(first(day)), hour_of_day = first(hour_of_day), transactions = n(),
    mix = if (all(direction == "Incoming")) "Incoming only" else if (all(direction == "Outgoing")) "Outgoing only" else "Both",
    .groups = "drop")
busy_summary <- data.frame(
  metric = c("Eligible mobile principal events with known time", "Minimum mobile events per calendar minute",
    "Busy calendar minutes", "Unique mobile source events in busy minutes", "Percent of mobile timed events in busy minutes",
    "Peak calendar-minute count", "Rows with ambiguous principal ID (excluded for review)",
    "Non-mobile/System events excluded"),
  value = c(nrow(eligible_timed), min_per_minute, nrow(windows), nrow(events),
    if (nrow(eligible_timed)) 100 * nrow(events) / nrow(eligible_timed) else NA_real_,
    max(c(0L, minute_counts$transactions)), sum(ledger$principal_id_conflict),
    sum(flows$time_known & !is_mobile(flows$counterparty_key), na.rm = TRUE)))

busy19d <- list(
  data = list(eligible_timed = eligible_timed, minute_counts = minute_counts,
    events = events, windows = windows, detail = detail, numbers = numbers,
    points = points, busy_summary = busy_summary),
  input_file = input_file, subject_key = subject_key, sheet_name = sheet_name,
  case_tz = case_tz, min_per_minute = min_per_minute,
  chart_files = list(), chart3_height = 7
)
busy19d_stems <- c("19D_busy_minutes_timeline", "19D_busy_minute_numbers",
                  "19D_busiest_minute_flow")
for (stem in busy19d_stems) plots[[stem]] <- NULL

restore_busy19d <- function() {
  if (!exists("busy19d", envir = .GlobalEnv)) stop("Run the complete 19D.1 block first.")
  for (key in c("input_file", "subject_key", "sheet_name", "case_tz", "min_per_minute")) {
    if (!identical(get(key, envir = .GlobalEnv), busy19d[[key]])) {
      stop("Case/settings changed. Rerun 19D.1 before running a chart.")
    }
  }
  list2env(busy19d$data, envir = .GlobalEnv)
  invisible(NULL)
}
message("19D.1 ready: ", nrow(windows), " busy mobile minutes; ", nrow(events),
        " mobile events. Non-mobile/System events excluded.",
        " Run ONE complete chart block: 19D.2, 19D.3 or 19D.4.")




# 19D.2 Chart 1 only: busy-minute timeline ----




restore_busy19d()
if (nrow(events)) {
  chart1 <- safe_plot(ggplot(points, aes(date, hour_of_day, size = transactions, colour = mix)) +
    geom_point(alpha = 0.55) + scale_colour_manual(values = c("Incoming only" = teal, "Outgoing only" = rust, Both = "#6A4C93")) +
    scale_size_area(max_size = 7) + scale_y_continuous(limits = c(0, 24), breaks = seq(0, 24, by = 3),
      labels = sprintf("%02d:00", seq(0, 24, by = 3))) +
    labs(title = title_for("when did busy calendar minutes occur?"),
      subtitle = paste("One dot = one calendar minute with at least", min_per_minute, "eligible mobile events"),
      x = "Date", y = "Time of day (Asia/Dhaka)", colour = NULL, size = "Events"), "19D_busy_minutes_timeline")
} else {
  chart1 <- empty_plot("busy calendar minutes", "No minutes meet the current setting.")
}
show_step(chart1, points, "19D_busy_minutes_timeline")
picture <- file.path(output_dir, "19D_busy_minutes_timeline.png")
busy19d$chart_files[["19D_busy_minutes_timeline"]] <-
  if (isTRUE(save_outputs) && file.exists(picture)) picture else NULL


# 19D.3 Chart 2 only: most frequent counterparties ----





restore_busy19d()
  top_numbers <- numbers |> filter(counterparty_kind == "Mobile number") |>
    arrange(desc(transactions), counterparty_code) |> head(top_n)
  bar_totals <- events |> filter(counterparty_code %in% top_numbers$counterparty_code) |>
    count(counterparty_code, name = "total")
  bars <- events |> filter(counterparty_code %in% top_numbers$counterparty_code) |>
    count(counterparty_code, direction, name = "records") |>
    mutate(counterparty_code = factor(
      counterparty_code,
      levels = bar_totals$counterparty_code[order(bar_totals$total)]))
  bar_totals <- bar_totals |>
    mutate(counterparty_code = factor(counterparty_code, levels = levels(bars$counterparty_code)))
  if (nrow(bars)) {
    chart2 <- safe_plot(ggplot(bars, aes(counterparty_code, records, fill = direction)) +
    geom_col() +
    geom_text(data = bar_totals, aes(x = counterparty_code, y = total, label = total),
      inherit.aes = FALSE, hjust = -0.15, colour = navy, size = 3.5) +
    coord_flip() + scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
    scale_fill_manual(values = flow_colours) +
    labs(title = title_for("counterparties seen most often in busy minutes"),
      x = "Recorded counterparty identifier", y = "Eligible events in busy minutes", fill = NULL), "19D_busy_minute_numbers")
  } else {
    chart2 <- empty_plot("busy-minute counterparties", "No recorded counterparty identifiers to rank.")
  }

show_step(chart2, numbers, "19D_busy_minute_numbers")
picture <- file.path(output_dir, "19D_busy_minute_numbers.png")
busy19d$chart_files[["19D_busy_minute_numbers"]] <-
  if (isTRUE(save_outputs) && file.exists(picture)) picture else NULL




# 19D.4 Chart 3 only: events in the busiest minute ----






restore_busy19d()
chart3_height <- 7
if (nrow(events)) {
  busiest <- windows$window_no[which.max(windows$transactions)]
  busiest_total <- windows$transactions[match(busiest, windows$window_no)]
  busiest_events <- events |> filter(window_no == busiest)
  event_chunks <- split(busiest_events,
    ceiling(seq_len(nrow(busiest_events)) / 10L))
  chart3_height <- 7
  chunk_plots <- lapply(seq_along(event_chunks), function(chunk_number) {
    one <- event_chunks[[chunk_number]] |>
      mutate(row = rev(row_number()),
        from_x = if_else(direction == "Incoming", 0.02, 0.98),
        to_x = if_else(direction == "Incoming", 0.98, 0.02),
        text = paste0(time, "   BDT ", format(amount, big.mark = ",", trim = TRUE)))
    ggplot(one) +
      geom_segment(aes(x = from_x, xend = to_x, y = row, yend = row, colour = direction),
        linewidth = 0.9,
        arrow = grid::arrow(length = grid::unit(0.12, "inches"), type = "closed")) +
      geom_text(aes(0.5, row, label = text), vjust = -0.6, size = 3.5) +
      geom_text(aes(-0.02, row, label = counterparty_code), hjust = 1, size = 3.8) +
      annotate("text", x = 1.02, y = (nrow(one) + 1) / 2,
        label = case_alias, hjust = 0, fontface = "bold", colour = navy) +
      scale_colour_manual(values = flow_colours) +
      scale_x_continuous(limits = c(-0.35, 1.35)) +
      scale_y_continuous(limits = c(0.5, nrow(one) + 0.8)) +
      theme_void() +
      theme(legend.position = "bottom", plot.title = element_text(face = "bold"),
        plot.margin = margin(8, 20, 8, 20)) +
      labs(title = title_for("recorded events in the busiest calendar minute"),
        subtitle = paste0(one$day[1], ", ", substr(one$time[1], 1, 5),
          " | Page ", chunk_number, " of ", length(event_chunks),
          " | ", busiest_total, " eligible mobile events"),
        colour = NULL,
        caption = "Arrow towards wallet = incoming.")
  })
  chart3 <- safe_plot(chunk_plots[[1L]], "19D_busiest_minute_flow")
} else {
  chart3 <- empty_plot("busiest-minute events", "No qualifying busy minute.")
}
show_step(chart3,
  detail |> filter(window_no == if (nrow(windows))
    windows$window_no[which.max(windows$transactions)] else NA_integer_),
  "19D_busiest_minute_flow", height = chart3_height)
busy19d$chart3_height <- chart3_height
if (nrow(events) && exists("chunk_plots")) {
  for (chunk_number in seq_along(chunk_plots)) {
    page_file <- file.path(output_dir,
      sprintf("19D_busiest_minute_flow_%02d.png", chunk_number))
    tryCatch(
      grDevices::png(page_file, width = 12, height = 7, units = "in",
        res = 200, bg = "white"),
      error = function(e) NULL)
    tryCatch({
      print(chunk_plots[[chunk_number]])
      grDevices::dev.off()
    }, error = function(e) {
      active_devices <- grDevices::dev.list()
      if (length(active_devices)) grDevices::dev.off()
      record_plot_error(
        sprintf("19D_busiest_minute_flow_%02d", chunk_number),
        "PNG", e)
    })
  }
  message("Saved ", length(chunk_plots),
    " busiest-minute image page(s), 10 events per page.")
}
picture <- file.path(output_dir, "19D_busiest_minute_flow.png")
busy19d$chart_files[["19D_busiest_minute_flow"]] <-
  if (isTRUE(save_outputs) && file.exists(picture)) picture else NULL





# 19D.5 Optional: combined Excel report, without drawing charts ----




# Run after 19D.1. Embeds ONLY charts actually run since the latest 19D.1.
# Run again after another chart if you want to update the combined workbook.
restore_busy19d()
for (item in list(list(name = "19D_summary", data = busy_summary), list(name = "19D_busy_minutes", data = windows),
                 list(name = "19D_transactions", data = detail), list(name = "19D_counterparties", data = numbers))) {
  tables[[item$name]] <- item$data
  write_table_outputs(item$data, item$name, excel = FALSE)
}

# Save the workbook BEFORE constructing or rendering any chart.
busy_workbook <- NULL
excel_file <- if (save_outputs && export_excel) file.path(output_dir, "19D_busy_minutes_report.xlsx") else NULL
make_busy_workbook <- function() {
  wb <- openxlsx::createWorkbook()
  add_text_sheet(wb, "Summary", busy_summary)
  add_text_sheet(wb, "Busy minutes", windows)
  add_text_sheet(wb, "Transactions", detail)
  add_text_sheet(wb, "Counterparties", numbers)
  add_text_sheet(wb, "Run information", run_information())
  add_text_sheet(wb, "ID review", ledger |> filter(principal_id_conflict | linked_reversal) |>
    select(source_file, source_sheet, source_row, record_ref, transaction_id,
      transaction_type, sender_raw, receiver_raw, date_raw, amount_raw, eligibility_reason))
  openxlsx::addWorksheet(wb, "Charts")
  openxlsx::writeData(wb, "Charts", "Data tables are saved first. Charts are added when rendering succeeds.")
  wb
}
if (!is.null(excel_file)) {
  busy_workbook <- tryCatch({
    openxlsx::saveWorkbook(make_busy_workbook(), excel_file, overwrite = TRUE)
    message("Excel data saved: ", excel_file)
    TRUE
  }, error = function(e) {
    message("Busy-minute Excel export failed: ", conditionMessage(e))
    NULL
  })
}


if (!is.null(busy_workbook) && length(busy19d$chart_files)) {
  tryCatch({
    chart_workbook <- make_busy_workbook()
    heights <- c("19D_busy_minutes_timeline" = 7,
      "19D_busy_minute_numbers" = 7,
      "19D_busiest_minute_flow" = busy19d$chart3_height)
    next_row <- 3L
    images_added <- 0L
    for (stem in names(busy19d$chart_files)) {
      picture <- busy19d$chart_files[[stem]]
      if (file.exists(picture)) {
        height <- unname(heights[[stem]])
        openxlsx::insertImage(chart_workbook, "Charts", picture,
          width = 12, height = height, startRow = next_row, dpi = 200)
        next_row <- next_row + ceiling(height * 5) + 3L
        images_added <- images_added + 1L
      }
    }
    if (images_added) openxlsx::saveWorkbook(chart_workbook, excel_file, overwrite = TRUE)
    message("Combined Excel updated with ", images_added, " chart(s): ", excel_file)
  }, error = function(e) message("Chart embedding failed; the saved data workbook remains available: ", conditionMessage(e)))
}








}, subsection = FALSE)

# 19E. Outgoing burst minutes: minimum two mobile outgoing transactions ----
run_section("19E", "Outgoing burst minutes: minimum two mobile outgoing transactions", {




require_prepared()
outgoing_min_per_minute <- 2L

# A burst minute contains at least two eligible outgoing mobile transactions
# in the same calendar minute. It does not use a rolling 60-second window.
outgoing_timed <- flows |>
  filter(time_known, direction == "Outgoing", is_mobile(counterparty_key)) |>
  mutate(minute_key = format(date_time, "%Y-%m-%d %H:%M", tz = case_tz))

outgoing_minute_counts <- outgoing_timed |>
  count(minute_key, name = "outgoing_transactions")

outgoing_events <- outgoing_timed |>
  group_by(minute_key) |>
  filter(n() >= outgoing_min_per_minute) |>
  ungroup() |>
  arrange(date_time, source_row) |>
  mutate(serial = row_number(),
    window_no = match(minute_key, unique(minute_key)),
    day = format(date_time, "%Y-%m-%d", tz = case_tz),
    time = format(date_time, "%H:%M:%S", tz = case_tz),
    hour_of_day = lubridate::hour(date_time) +
      lubridate::minute(date_time) / 60)

outgoing_windows <- outgoing_events |>
  group_by(window_no) |>
  summarise(
    date = first(day),
    minute_window = paste0(
      substr(first(minute_key), 12, 16), ":00 - ",
      substr(first(minute_key), 12, 16), ":59"),
    outgoing_transactions = n(),
    outgoing_bdt = sum(amount),
    distinct_mobile_numbers = n_distinct(counterparty_key),
    numbers_in_time_order = paste(time, counterparty_code, collapse = "; "),
    .groups = "drop")

outgoing_detail <- outgoing_events |>
  transmute(serial, window_no, date = day, time,
    counterparty_identifier = counterparty_code,
    mobile_number = counterparty_key,
    counterparty_kind, direction, transaction_type,
    amount_bdt = amount, transaction_id, record_ref,
    source_file, source_sheet, source_row)

outgoing_numbers <- outgoing_events |>
  group_by(counterparty_code) |>
  summarise(
    counterparty_kind = first(counterparty_kind),
    busy_minutes = n_distinct(window_no),
    outgoing_transactions = n(),
    outgoing_bdt = sum(amount),
    first_seen = paste(first(day), first(time)),
    last_seen = paste(last(day), last(time)),
    .groups = "drop") |>
  arrange(desc(busy_minutes), desc(outgoing_transactions), counterparty_code)

outgoing_points <- outgoing_events |>
  group_by(window_no) |>
  summarise(date = as.Date(first(day)),
    hour_of_day = first(hour_of_day),
    outgoing_transactions = n(),
    .groups = "drop")

outgoing_summary <- data.frame(
  metric = c(
    "Eligible outgoing mobile events with known time",
    "Minimum outgoing events per calendar minute",
    "Outgoing burst calendar minutes",
    "Unique outgoing source events in burst minutes",
    "Percent of outgoing timed events in burst minutes",
    "Peak outgoing calendar-minute count",
    "Non-mobile/System outgoing events excluded"),
  value = c(
    nrow(outgoing_timed),
    outgoing_min_per_minute,
    nrow(outgoing_windows),
    nrow(outgoing_events),
    if (nrow(outgoing_timed)) 100 * nrow(outgoing_events) / nrow(outgoing_timed) else NA_real_,
    max(c(0L, outgoing_minute_counts$outgoing_transactions)),
    sum(flows$time_known & flows$direction == "Outgoing" &
      !is_mobile(flows$counterparty_key), na.rm = TRUE)))

outgoing19e <- list(
  data = list(
    outgoing_timed = outgoing_timed,
    outgoing_minute_counts = outgoing_minute_counts,
    outgoing_events = outgoing_events,
    outgoing_windows = outgoing_windows,
    outgoing_detail = outgoing_detail,
    outgoing_numbers = outgoing_numbers,
    outgoing_points = outgoing_points,
    outgoing_summary = outgoing_summary),
  input_file = input_file,
  subject_key = subject_key,
  sheet_name = sheet_name,
  case_tz = case_tz,
  outgoing_min_per_minute = outgoing_min_per_minute)

restore_outgoing19e <- function() {
  if (!exists("outgoing19e", envir = .GlobalEnv)) {
    stop("Run the complete 19E block first.")
  }
  list2env(outgoing19e$data, envir = .GlobalEnv)
  invisible(NULL)
}

if (nrow(outgoing_events)) {
  p19e_timeline <- safe_plot(
    ggplot(outgoing_points,
      aes(date, hour_of_day, size = outgoing_transactions)) +
      geom_point(colour = rust, alpha = 0.65) +
      scale_size_area(max_size = 9) +
      scale_y_continuous(limits = c(0, 24), breaks = seq(0, 24, by = 3),
        labels = sprintf("%02d:00", seq(0, 24, by = 3))) +
      labs(title = title_for("when did outgoing burst minutes occur?"),
        subtitle = paste("One dot = one calendar minute with at least",
          outgoing_min_per_minute, "eligible mobile outgoing transactions"),
        x = "Date", y = "Time of day (Asia/Dhaka)",
        size = "Outgoing events"),
    "19E_outgoing_burst_timeline")
} else {
  p19e_timeline <- empty_plot("outgoing burst minutes",
    "No minutes meet the outgoing burst threshold.")
}
show_step(p19e_timeline, outgoing_points, "19E_outgoing_burst_timeline")

if (nrow(outgoing_numbers)) {
  top_outgoing_numbers <- outgoing_numbers |> head(top_n)
  outgoing_bars <- outgoing_events |>
    filter(counterparty_code %in% top_outgoing_numbers$counterparty_code) |>
    count(counterparty_code, name = "outgoing_transactions")
  outgoing_bar_totals <- outgoing_numbers |>
    filter(counterparty_code %in% top_outgoing_numbers$counterparty_code)
  outgoing_bar_totals$counterparty_code <- factor(
    outgoing_bar_totals$counterparty_code,
    levels = outgoing_bar_totals$counterparty_code[
      order(outgoing_bar_totals$outgoing_transactions)])
  p19e_numbers <- safe_plot(
    ggplot(outgoing_bars,
      aes(reorder(counterparty_code, outgoing_transactions, sum),
        outgoing_transactions)) +
      geom_col(fill = rust) +
      geom_text(aes(label = outgoing_transactions),
        hjust = -0.15, colour = navy, size = 3.5) +
      coord_flip() +
      scale_y_continuous(expand = expansion(mult = c(0, 0.15))) +
      labs(title = title_for("outgoing counterparties in burst minutes"),
        x = "Recorded mobile identifier",
        y = "Eligible outgoing events"),
    "19E_outgoing_burst_numbers")
} else {
  p19e_numbers <- empty_plot("outgoing burst counterparties",
    "No qualifying outgoing mobile counterparties.")
}
show_step(p19e_numbers, outgoing_numbers, "19E_outgoing_burst_numbers")

outgoing19e_pages <- character()
if (nrow(outgoing_events)) {
  busiest_outgoing_window <- outgoing_windows$window_no[
    which.max(outgoing_windows$outgoing_transactions)]
  busiest_outgoing_total <- outgoing_windows$outgoing_transactions[
    match(busiest_outgoing_window, outgoing_windows$window_no)]
  busiest_outgoing_events <- outgoing_events |>
    filter(window_no == busiest_outgoing_window)
  outgoing_chunks <- split(
    busiest_outgoing_events,
    ceiling(seq_len(nrow(busiest_outgoing_events)) / 10L))

  for (chunk_number in seq_along(outgoing_chunks)) {
    one <- outgoing_chunks[[chunk_number]] |>
      mutate(
        row = rev(row_number()),
        from_x = 0.98,
        to_x = 0.02,
        text = paste0(time, "   BDT ",
          format(amount, big.mark = ",", trim = TRUE)))

    p19e_chunk <- ggplot(one) +
      geom_segment(aes(x = from_x, xend = to_x, y = row, yend = row),
        colour = rust, linewidth = 0.9,
        arrow = grid::arrow(length = grid::unit(0.12, "inches"),
          type = "closed")) +
      geom_text(aes(0.5, row, label = text),
        vjust = -0.6, size = 3.5) +
      geom_text(aes(-0.02, row, label = counterparty_code),
        hjust = 1, size = 3.8) +
      annotate("text", x = 1.02, y = (nrow(one) + 1) / 2,
        label = case_alias, hjust = 0, fontface = "bold",
        colour = navy) +
      scale_x_continuous(limits = c(-0.35, 1.35)) +
      scale_y_continuous(limits = c(0.5, nrow(one) + 0.8)) +
      theme_void() +
      theme(plot.title = element_text(face = "bold"),
        plot.margin = margin(8, 20, 8, 20)) +
      labs(title = title_for("outgoing events in the busiest calendar minute"),
        subtitle = paste0(
          one$day[1], ", ", substr(one$time[1], 1, 5),
          " | Page ", chunk_number, " of ", length(outgoing_chunks),
          " | ", busiest_outgoing_total, " eligible mobile outgoing events"),
        caption = "Arrow from wallet = outgoing. Equal-time source-row order is display order.")

    page_file <- file.path(output_dir,
      sprintf("19E_busiest_outgoing_minute_%02d.png", chunk_number))
    tryCatch({
      grDevices::png(page_file, width = 12, height = 7,
        units = "in", res = 200, bg = "white")
      print(p19e_chunk)
      grDevices::dev.off()
      outgoing19e_pages <- c(outgoing19e_pages, page_file)
    }, error = function(e) {
      active_devices <- grDevices::dev.list()
      if (length(active_devices)) grDevices::dev.off()
      record_plot_error(
        sprintf("19E_busiest_outgoing_minute_%02d", chunk_number),
        "PNG", e)
    })
  }
}

outgoing_busiest_table <- outgoing_detail |>
  filter(window_no == if (nrow(outgoing_windows))
    outgoing_windows$window_no[
      which.max(outgoing_windows$outgoing_transactions)]
    else NA_integer_)
show_step(
  if (nrow(outgoing_events))
    safe_plot(ggplot(outgoing_detail |>
        filter(window_no == outgoing_windows$window_no[
          which.max(outgoing_windows$outgoing_transactions)]) |>
        mutate(event_row = seq_len(n())) ,
      aes(event_row, amount_bdt)) +
      geom_col(fill = rust) +
      scale_y_continuous(labels = bdt_labels) +
      labs(title = title_for("amounts in the busiest outgoing minute"),
        x = "Event order", y = "Outgoing principal (BDT)"),
      "19E_busiest_outgoing_minute")
  else empty_plot("busiest outgoing minute",
    "No outgoing minute meets the threshold."),
  outgoing_busiest_table,
  "19E_busiest_outgoing_minute",
  height = 7)

if (isTRUE(save_outputs) && isTRUE(export_excel)) {
  tryCatch({
    outgoing_workbook <- openxlsx::createWorkbook()
    outgoing_sheets <- list(
      "Summary" = outgoing_summary,
      "Burst minutes" = outgoing_windows,
      "Transactions" = outgoing_detail,
      "Counterparties" = outgoing_numbers,
      "Run information" = run_information())
    for (sheet_name in names(outgoing_sheets)) {
      sheet_data <- export_frame(outgoing_sheets[[sheet_name]])
      add_text_sheet(outgoing_workbook, sheet_name, sheet_data)
      if (ncol(sheet_data)) {
        openxlsx::addStyle(
          outgoing_workbook, sheet_name,
          openxlsx::createStyle(
            halign = "center", valign = "center", wrapText = FALSE),
          rows = seq_len(nrow(sheet_data) + 1L),
          cols = seq_len(ncol(sheet_data)),
          gridExpand = TRUE, stack = TRUE)
        numeric_columns <- intersect(
          c("outgoing_transactions", "outgoing_bdt", "amount_bdt",
            "outgoing_bdt", "value", "outgoing_transactions"),
          names(sheet_data))
        for (column_name in unique(numeric_columns)) {
          column_number <- match(column_name, names(sheet_data))
          number_format <- if (grepl("transactions|^value$", column_name))
            "#,##0" else "#,##0.00"
          openxlsx::addStyle(
            outgoing_workbook, sheet_name,
            openxlsx::createStyle(
              halign = "center", valign = "center", wrapText = FALSE,
              numFmt = number_format),
            rows = seq_len(nrow(sheet_data) + 1L),
            cols = column_number,
            gridExpand = TRUE, stack = TRUE)
        }
      }
    }
    openxlsx::saveWorkbook(
      outgoing_workbook,
      file.path(output_dir, "19E_outgoing_burst_report.xlsx"),
      overwrite = TRUE)
    message("Outgoing burst Excel saved: ",
      file.path(output_dir, "19E_outgoing_burst_report.xlsx"))
  }, error = function(e) message(
    "Outgoing burst Excel export failed: ", conditionMessage(e)))
}

message("19E ready: ", nrow(outgoing_windows),
  " outgoing burst minutes with at least ",
  outgoing_min_per_minute, " mobile outgoing transactions.")


}, subsection = FALSE)

# 19F. Burst-minute month and hour map ----
run_section("19F", "Burst-minute month and hour map", {




require_prepared()

# Enter the minimum calendar-minute event count in the popup.
# The default is 10 when no number is entered.
burst_map_min_transactions <- 10L
if (interactive()) {
  entered_burst_min <- tryCatch({
    if (.Platform$OS.type == "windows") {
      utils::winDialogString(
        "Minimum burst transactions per minute",
        as.character(burst_map_min_transactions))
    } else if (capabilities("tcltk")) {
      tcltk::tkmessageBox(
        type = "ok", message = "Enter the minimum number in RStudio.")
      readline("Minimum transactions per calendar minute [10]: ")
    } else {
      readline("Minimum transactions per calendar minute [10]: ")
    }
  }, error = function(e) "")
  if (nzchar(trimws(entered_burst_min))) {
    parsed_burst_min <- suppressWarnings(as.integer(trimws(entered_burst_min)))
    if (!is.na(parsed_burst_min) && parsed_burst_min >= 1L &&
        parsed_burst_min == suppressWarnings(as.numeric(trimws(entered_burst_min)))) {
      burst_map_min_transactions <- parsed_burst_min
    } else {
      message("Invalid burst threshold; using 10 transactions.")
      burst_map_min_transactions <- 10L
    }
  }
}

burst_map_events <- flows |>
  filter(time_known, is_mobile(counterparty_key)) |>
  mutate(minute_key = format(date_time, "%Y-%m-%d %H:%M", tz = case_tz),
    month = lubridate::floor_date(date_time, "month"),
    hour_of_day = lubridate::hour(date_time) +
      lubridate::minute(date_time) / 60)

burst_map_counts <- burst_map_events |>
  count(minute_key, name = "transactions")

burst_map_windows <- burst_map_events |>
  group_by(minute_key) |>
  filter(n() >= burst_map_min_transactions) |>
  summarise(
    date_time = first(date_time),
    month = first(lubridate::floor_date(date_time, "month")),
    hour_of_day = first(lubridate::hour(date_time) +
      lubridate::minute(date_time) / 60),
    transactions = n(),
    incoming = sum(direction == "Incoming"),
    outgoing = sum(direction == "Outgoing"),
    incoming_bdt = sum(amount[direction == "Incoming"]),
    outgoing_bdt = sum(amount[direction == "Outgoing"]),
    total_bdt = sum(amount),
    distinct_mobile_numbers = n_distinct(counterparty_key),
    mix = if (all(direction == "Incoming")) "Incoming only"
      else if (all(direction == "Outgoing")) "Outgoing only"
      else "Both",
    .groups = "drop") |>
  arrange(date_time) |>
  mutate(month = as.Date(month))

burst_map_detail <- burst_map_events |>
  filter(minute_key %in% burst_map_windows$minute_key) |>
  transmute(
    minute_key, date = format(date_time, "%Y-%m-%d", tz = case_tz),
    time = format(date_time, "%H:%M:%S", tz = case_tz),
    mobile_number = counterparty_key,
    counterparty_identifier = counterparty_code,
    counterparty_kind, direction, transaction_type,
    amount_bdt = amount, transaction_id, record_ref,
    source_file, source_sheet, source_row)

burst_map_numbers <- burst_map_detail |>
  group_by(mobile_number) |>
  summarise(
    burst_minutes = n_distinct(minute_key),
    transactions = n(),
    incoming = sum(direction == "Incoming"),
    outgoing = sum(direction == "Outgoing"),
    total_bdt = sum(amount_bdt),
    .groups = "drop") |>
  arrange(desc(transactions), desc(total_bdt), mobile_number)

if (nrow(burst_map_windows)) {
  month_limits <- range(burst_map_windows$month)
  month_breaks <- seq(min(burst_map_windows$month),
    max(burst_map_windows$month), by = "month")

  p19f <- safe_plot(
    ggplot(burst_map_windows,
      aes(month, hour_of_day,
        size = total_bdt, colour = mix)) +
      geom_point(alpha = 0.68) +
      scale_size_area(name = "Total principal (BDT)",
        max_size = 11,
        labels = scales::label_number(big.mark = ",", accuracy = 1)) +
      scale_colour_manual(values = c(
        "Incoming only" = teal,
        "Outgoing only" = rust,
        "Both" = "#6A4C93"),
        name = NULL) +
      scale_x_date(
        breaks = month_breaks,
        date_labels = "%b\n%Y",
        limits = month_limits,
        expand = expansion(mult = c(0.02, 0.02))) +
      scale_y_continuous(
        limits = c(0, 24),
        breaks = 0:24,
        labels = function(x) sprintf("%02d:00", x),
        expand = expansion(mult = c(0.01, 0.01))) +
      labs(
        title = title_for("burst transactions by month and hour"),
        subtitle = paste(
          "Mobile events | Calendar-minute threshold:",
          burst_map_min_transactions, "transactions"),
        x = "Month", y = "Time of day (Asia/Dhaka)",
        caption = "Dot size represents total principal in that calendar minute; dot colour shows direction mix.") +
      theme(
        panel.grid.major = element_line(colour = "#DDE5E8"),
        panel.grid.minor = element_blank()),
    "19F_burst_month_hour_map")
} else {
  p19f <- empty_plot(
    "burst transactions by month and hour",
    paste("No calendar minute contains",
      burst_map_min_transactions, "or more mobile transactions."))
}

show_step(p19f, burst_map_windows,
  "19F_burst_month_hour_map", width = 16, height = 9)

if (isTRUE(save_outputs) && isTRUE(export_excel)) {
  tryCatch({
    burst_workbook <- openxlsx::createWorkbook()
    burst_sheets <- list(
      "Summary" = data.frame(
        metric = c(
          "Minimum transactions per calendar minute",
          "Burst calendar minutes",
          "Transactions in burst minutes",
          "Incoming transactions",
          "Outgoing transactions",
          "Total principal in burst minutes"),
        value = c(
          burst_map_min_transactions,
          nrow(burst_map_windows),
          sum(burst_map_windows$transactions),
          sum(burst_map_windows$incoming),
          sum(burst_map_windows$outgoing),
          sum(burst_map_windows$total_bdt))),
      "Burst minutes" = burst_map_windows,
      "Transactions" = burst_map_detail,
      "Mobile numbers" = burst_map_numbers,
      "Run information" = run_information())

    for (sheet_name in names(burst_sheets)) {
      sheet_data <- export_frame(burst_sheets[[sheet_name]])
      add_text_sheet(burst_workbook, sheet_name, sheet_data)
      if (ncol(sheet_data)) {
        openxlsx::addStyle(
          burst_workbook, sheet_name,
          openxlsx::createStyle(
            halign = "center", valign = "center", wrapText = FALSE),
          rows = seq_len(nrow(sheet_data) + 1L),
          cols = seq_len(ncol(sheet_data)),
          gridExpand = TRUE, stack = TRUE)
      }
    }
    openxlsx::saveWorkbook(
      burst_workbook,
      file.path(output_dir, "19F_burst_month_hour_report.xlsx"),
      overwrite = TRUE)
    message("Burst month-hour Excel saved: ",
      file.path(output_dir, "19F_burst_month_hour_report.xlsx"))
  }, error = function(e) message(
    "Burst month-hour Excel export failed: ", conditionMessage(e)))
}


}, subsection = FALSE)

# 20. Rapid Fund Movement Analysis (RFMA) ----------------------------------
run_section("20", "Rapid Fund Movement Analysis (RFMA)", {

rfma_windows_seconds <- c(60, 300, 1800, 3600)
rfma_window_labels <- c("60 seconds", "5 minutes", "30 minutes", "60 minutes")
rfma_rapid_window_seconds <- 300
rfma_opening_balance_bdt <- 0
rfma_opening_timestamp <- if (exists("ledger") && nrow(ledger) > 0 &&
                              any(!is.na(ledger$date_time))) {
  min(ledger$date_time[!is.na(ledger$date_time)]) - lubridate::seconds(1)
} else NA

rfma_require_time <- function() {
  if (!exists("flows") || nrow(flows) == 0) stop("RFMA requires a non-empty prepared flows dataset.")
  required <- c("direction", "date_time", "amount", "source_row", "counterparty_code")
  missing <- setdiff(required, names(flows))
  if (length(missing)) stop("RFMA missing required columns: ", paste(missing, collapse = ", "))
}

rfma_require_time()
rfma_subsection_time <- function(label, expr) {
  started <- proc.time()[["elapsed"]]
  message("RFMA - ", label, " started.")
  value <- eval.parent(substitute(expr))
  elapsed <- proc.time()[["elapsed"]] - started
  message("RFMA - ", label, " completed in ", sprintf("%.3f", elapsed), " seconds.")
  value
}

rfma_progress_bar <- function(total, label) {
  invisible(NULL)
}

rfma_progress_update <- function(pb, processed, total, started, label) {
  update_progress(processed_records = processed, total_records = total,
                  stage = label, estimated = FALSE)
}

rfma_benchmark_result <- rfma_subsection_time("10,000-transaction benchmark", {
  n <- 5000L
  benchmark_dt <- data.table(
    direction = rep(c("Incoming", "Outgoing"), each = n),
    date_time = as.POSIXct("2026-01-01", tz = case_tz) +
      (0:(2L * n - 1L)),
    amount = rep(100, 2L * n),
    source_row = seq_len(2L * n),
    record_ref = paste0("TEST", seq_len(2L * n)),
    counterparty_code = rep(c("S0001", "R0001"), 2L * n))
  benchmark_started <- proc.time()[["elapsed"]]
  benchmark_dt <- benchmark_dt[
    order(date_time, source_row)]
  benchmark_rem <- rep(0, n + n + 1L)
  benchmark_sender <- character(n + n + 1L)
  benchmark_tid <- character(n + n + 1L)
  benchmark_head <- 1L
  benchmark_tail <- 0L
  benchmark_allocated <- 0
  for (i in seq_len(nrow(benchmark_dt))) {
    r <- benchmark_dt[i]
    if (r$direction == "Incoming") {
      benchmark_tail <- benchmark_tail + 1L
      benchmark_rem[benchmark_tail] <- r$amount
      benchmark_sender[benchmark_tail] <- r$counterparty_code
      benchmark_tid[benchmark_tail] <- r$record_ref
    } else {
      benchmark_need <- r$amount
      while (benchmark_need > 1e-10 && benchmark_head <= benchmark_tail) {
        benchmark_take <- min(benchmark_need, benchmark_rem[benchmark_head])
        benchmark_need <- benchmark_need - benchmark_take
        benchmark_rem[benchmark_head] <- benchmark_rem[benchmark_head] - benchmark_take
        benchmark_allocated <- benchmark_allocated + benchmark_take
        if (benchmark_rem[benchmark_head] <= 1e-10) benchmark_head <- benchmark_head + 1L
      }
    }
  }
  benchmark_elapsed <- proc.time()[["elapsed"]] - benchmark_started
  message("RFMA benchmark allocated BDT ", format(benchmark_allocated, big.mark = ","),
          " in ", sprintf("%.3f", benchmark_elapsed), " seconds.")
  benchmark_elapsed
})

rfma_matching <- rfma_subsection_time("FIFO matching", {
  dt <- data.table::as.data.table(flows)
  dt[, date_time := as.POSIXct(date_time, tz = case_tz)]
  dt[, amount := as.numeric(amount)]
  dt[, source_row := as.integer(source_row)]
  dt[, counterparty_code := as.character(counterparty_code)]
  if (!"record_ref" %in% names(dt)) dt[, record_ref := paste0("TX", source_row)]
  dt[, record_ref := as.character(record_ref)]
  dt <- dt[direction %in% c("Incoming", "Outgoing") &
           !is.na(date_time) & is.finite(amount) & amount > 0]
  data.table::setorderv(dt, c("date_time", "source_row"))

  incoming_count <- sum(dt$direction == "Incoming")
  lot_capacity <- incoming_count + 1L
  lot_remaining <- numeric(lot_capacity)
  lot_original <- numeric(lot_capacity)
  lot_time <- numeric(lot_capacity)
  lot_sender <- character(lot_capacity)
  lot_id <- character(lot_capacity)
  lot_source <- integer(lot_capacity)
  lot_in_cohort <- logical(lot_capacity)

  n <- nrow(dt)
  head <- 1L
  tail <- 0L

  statement_end <- if (n > 0) as.numeric(max(dt$date_time)) else NA_real_
  cohort_cutoff <- if (is.finite(statement_end)) statement_end - 3600 else NA_real_
  eligible_opening <- is.finite(rfma_opening_balance_bdt) &&
                      rfma_opening_balance_bdt > 0

  if (eligible_opening) {
    opening_time <- if (is.na(rfma_opening_timestamp)) {
      if (n > 0) as.numeric(min(dt$date_time)) - 1 else statement_end - 1
    } else as.numeric(rfma_opening_timestamp)
    tail <- tail + 1L
    lot_remaining[tail] <- rfma_opening_balance_bdt
    lot_original[tail] <- rfma_opening_balance_bdt
    lot_time[tail] <- opening_time
    lot_sender[tail] <- "OPENING_BALANCE"
    lot_id[tail] <- "OPENING_BALANCE"
    lot_source[tail] <- NA_integer_
    lot_in_cohort[tail] <- FALSE
  }

  eligible_incoming_amount <- if (n > 0) {
    sum(dt$amount[dt$direction == "Incoming" &
                  as.numeric(dt$date_time) <= cohort_cutoff])
  } else 0
  matched_fifo_total <- 0

  matched_by_window <- numeric(length(rfma_windows_seconds))
  incoming_unique <- lapply(seq_along(rfma_windows_seconds), function(z) new.env(hash = TRUE))
  outgoing_unique <- lapply(seq_along(rfma_windows_seconds), function(z) new.env(hash = TRUE))
  recipient_amount <- new.env(hash = TRUE)
  recipient_count <- new.env(hash = TRUE)

  pb <- rfma_progress_bar(n, "Processing FIFO transactions")
  started <- proc.time()[["elapsed"]]
  cat("\nFIFO processing: 0 of ", format(n, big.mark = ","), "\n", sep = "")

  for (i in seq_len(n)) {
    row <- dt[i]
    row_time <- as.numeric(row$date_time)
    if (row$direction == "Incoming") {
      tail <- tail + 1L
      lot_remaining[tail] <- row$amount
      lot_original[tail] <- row$amount
      lot_time[tail] <- row_time
      lot_sender[tail] <- row$counterparty_code
      lot_id[tail] <- row$record_ref
      lot_source[tail] <- row$source_row
      lot_in_cohort[tail] <- is.finite(cohort_cutoff) &&
                            row_time <= cohort_cutoff
    } else {
      need <- row$amount
      while (need > 1e-10 && head <= tail) {
        available <- lot_remaining[head]
        if (available <= 1e-10) {
          head <- head + 1L
          next
        }
        take <- if (need < available) need else available
        need <- need - take
        lot_remaining[head] <- available - take
        matched_fifo_total <- matched_fifo_total + take

        holding_seconds <- row_time - lot_time[head]
        if (!is.finite(holding_seconds) || holding_seconds < 0) holding_seconds <- 0
        eligible_allocation <- lot_in_cohort[head]

        if (eligible_allocation) {
          for (w in seq_along(rfma_windows_seconds)) {
            if (holding_seconds <= rfma_windows_seconds[w]) {
              matched_by_window[w] <- matched_by_window[w] + take

              incoming_key <- lot_id[head]
              if (!nzchar(incoming_key)) incoming_key <- as.character(lot_source[head])
              if (!exists(incoming_key, incoming_unique[[w]], inherits = FALSE)) {
                assign(incoming_key, TRUE, incoming_unique[[w]])
              }

              outgoing_key <- row$record_ref
              if (!nzchar(outgoing_key)) outgoing_key <- paste0("TX", row$source_row)
              if (!exists(outgoing_key, outgoing_unique[[w]], inherits = FALSE)) {
                assign(outgoing_key, TRUE, outgoing_unique[[w]])
              }

              if (w == 2L) {
                recipient_key <- row$counterparty_code
                if (!nzchar(recipient_key)) recipient_key <- "Unresolved endpoint"
                if (exists(recipient_key, recipient_amount, inherits = FALSE)) {
                  recipient_amount[[recipient_key]] <- recipient_amount[[recipient_key]] + take
                  recipient_count[[recipient_key]] <-
                    as.integer(recipient_count[[recipient_key]] + 1L)
                } else {
                  assign(recipient_key, take, recipient_amount)
                  assign(recipient_key, 1L, recipient_count)
                }
              }
            }
          }
        }

        if (lot_remaining[head] <= 1e-10) head <- head + 1L
      }
    }

    if (i %% 1000L == 0L || i == n) {
      rfma_progress_update(pb, i, n, started, "FIFO transactions")
    }
  }
  if (!is.null(pb)) {
    setTxtProgressBar(pb, n)
    close(pb)
  }
  cat("\nFIFO matching completed: ", format(n, big.mark = ","), " transactions processed.\n", sep = "")

  unmatched_incoming <- max(eligible_incoming_amount -
                            sum(matched_by_window[length(matched_by_window)]), 0)
  total_outgoing <- sum(dt$amount[dt$direction == "Outgoing"])
  unmatched_outgoing <- max(total_outgoing -
                            matched_fifo_total, 0)

  reconciliation <- data.table(
    metric = c(
      "Eligible incoming principal",
      "All FIFO matched principal",
      "60-minute cohort matched principal",
      "Unmatched incoming principal",
      "Opening balance lot",
      "Total outgoing principal",
      "Unmatched outgoing principal",
      "Double-allocation validation"),
    amount_bdt = c(
      eligible_incoming_amount,
      matched_fifo_total,
      sum(matched_by_window[length(matched_by_window)]),
      unmatched_incoming,
      rfma_opening_balance_bdt,
      total_outgoing,
      unmatched_outgoing,
      if (sum(matched_by_window[length(matched_by_window)]) <=
          eligible_incoming_amount) 1 else -1))

  recipient_keys <- ls(recipient_amount, all.names = TRUE)
  if (length(recipient_keys) > 0) {
    recipient_table <- data.table(
      recipient_account_number = recipient_keys,
      rapid_transferred_amount_bdt = vapply(recipient_keys,
        function(k) recipient_amount[[k]], numeric(1)),
      distinct_outgoing_transactions = vapply(recipient_keys,
        function(k) as.integer(recipient_count[[k]]), integer(1)))
    setorderv(recipient_table,
              c("rapid_transferred_amount_bdt", "recipient_account_number"),
              order = c(-1, 1))
  } else {
    recipient_table <- data.table(
      recipient_account_number = character(),
      rapid_transferred_amount_bdt = numeric(),
      distinct_outgoing_transactions = integer())
  }

  distinct_in <- integer(length(rfma_windows_seconds))
  distinct_out <- integer(length(rfma_windows_seconds))
  for (w in seq_along(rfma_windows_seconds)) {
    distinct_in[w] <- length(ls(incoming_unique[[w]], all.names = TRUE))
    distinct_out[w] <- length(ls(outgoing_unique[[w]], all.names = TRUE))
  }

  list(
    dt = dt,
    matched_by_window = matched_by_window,
    distinct_incoming = distinct_in,
    distinct_outgoing = distinct_out,
    recipient_table = recipient_table,
    reconciliation = reconciliation,
    eligible_incoming_amount = eligible_incoming_amount,
    unmatched_incoming = unmatched_incoming,
    unmatched_outgoing = unmatched_outgoing,
    cohort_cutoff = cohort_cutoff,
    benchmark_elapsed = rfma_benchmark_result)
})

dt_rfma <- rfma_matching$dt
matched_by_window <- rfma_matching$matched_by_window

rfma_summary <- data.table(
  time_window = rfma_window_labels,
  window_seconds = rfma_windows_seconds,
  eligible_incoming_amount_bdt = rfma_matching$eligible_incoming_amount,
  matched_outgoing_amount_bdt = matched_by_window,
  rapid_fund_movement_percentage =
    if (rfma_matching$eligible_incoming_amount > 0)
      pmin(matched_by_window / rfma_matching$eligible_incoming_amount * 100, 100)
    else rep(0, length(matched_by_window)),
  remaining_unmatched_percentage =
    pmax(100 - matched_by_window / max(rfma_matching$eligible_incoming_amount, 1) * 100, 0),
  distinct_incoming_transactions = rfma_matching$distinct_incoming,
  distinct_outgoing_transactions = rfma_matching$distinct_outgoing)
rfma_summary[, rapid_fund_movement_percentage :=
              cummax(rapid_fund_movement_percentage)]
rfma_summary[, remaining_unmatched_percentage :=
              pmax(100 - rapid_fund_movement_percentage, 0)]

excluded_cohort <- dt_rfma[direction == "Incoming" &
                           as.numeric(date_time) > rfma_matching$cohort_cutoff]
rfma_reconciliation <- rbind(
  rfma_matching$reconciliation,
  data.table(metric = "Excluded end-of-cohort incoming records",
             amount_bdt = nrow(excluded_cohort)),
  data.table(metric = "Excluded end-of-cohort incoming amount",
             amount_bdt = sum(excluded_cohort$amount)))

p20a <- if (nrow(rfma_summary) > 0) safe_plot({
  ggplot(rfma_summary,
         aes(factor(time_window, levels = rfma_window_labels),
             rapid_fund_movement_percentage)) +
    geom_col(fill = teal, width = 0.68) +
    geom_line(aes(group = 1), colour = rust, linewidth = 1.1) +
    geom_point(colour = rust, size = 3) +
    geom_text(aes(label = paste0(sprintf("%.1f", rapid_fund_movement_percentage), "%")),
              vjust = -0.7, size = 3.5, colour = navy) +
    scale_y_continuous(labels = function(x) paste0(x, "%"),
                       limits = c(0, 105),
                       expand = expansion(mult = c(0, 0.02))) +
    labs(title = title_for("cumulative rapid fund movement"),
         subtitle = "Rolling elapsed-time windows; complete 60-minute incoming cohort",
         x = NULL,
         y = "Percentage of eligible incoming principal",
         caption = "FIFO allocations are inferred, not confirmed fund tracing.") +
    theme_minimal(base_size = 11) +
    theme(legend.position = "none",
          panel.grid.major.x = element_blank())
}, "20A_rapid_movement_summary") else empty_plot(
  "rapid fund movement", "No eligible incoming transactions.")
show_step(p20a, rfma_summary,
          "20A_rapid_movement_summary", width = 16, height = 9)

rfma_recipients <- rfma_matching$recipient_table
if (nrow(rfma_recipients)) {
  rapid_total <- sum(rfma_recipients$rapid_transferred_amount_bdt)
  rfma_recipients[, percentage_of_rapid_total :=
                    rapid_transferred_amount_bdt / max(rapid_total, 1) * 100]
  recipient_total_outgoing <- dt_rfma[
    direction == "Outgoing",
    .(recipient_total_bdt = sum(amount)),
    by = .(recipient_account_number = counterparty_code)]
  rfma_recipients <- merge(rfma_recipients, recipient_total_outgoing,
                           by = "recipient_account_number", all.x = TRUE)
  rfma_recipients[, percentage_of_recipient_outgoing :=
                    rapid_transferred_amount_bdt /
                    pmax(recipient_total_bdt, 1) * 100]
  incoming_ids <- unique(dt_rfma[direction == "Incoming", counterparty_code])
  outgoing_ids <- unique(dt_rfma[direction == "Outgoing", counterparty_code])
  rfma_recipients[, two_way_activity :=
                    recipient_account_number %in%
                    intersect(incoming_ids, outgoing_ids)]
  setorderv(rfma_recipients,
            c("rapid_transferred_amount_bdt", "recipient_account_number"),
            order = c(-1, 1))
  rfma_recipients <- rfma_recipients[seq_len(min(.N, 20))]
}

p20d <- if (nrow(rfma_recipients)) safe_plot({
  ggplot(rfma_recipients,
         aes(reorder(recipient_account_number, rapid_transferred_amount_bdt),
             rapid_transferred_amount_bdt, fill = two_way_activity)) +
    geom_col(width = 0.68) +
    geom_text(aes(label = paste0(formatC(rapid_transferred_amount_bdt,
                                         format = "f", digits = 0,
                                         big.mark = ","),
                                 " BDT | ",
                                 sprintf("%.1f%%", percentage_of_rapid_total))),
              hjust = -0.05, size = 3) +
    coord_flip() +
    scale_fill_manual(values = c(`FALSE` = rust, `TRUE` = "#6840A1"),
                      name = "Two-way") +
    scale_y_continuous(labels = bdt_labels,
                       expand = expansion(mult = c(0, 0.22))) +
    labs(title = title_for("top 20 rapid fund recipients"),
         subtitle = "FIFO allocations held 5 minutes or less",
         x = NULL,
         y = "Rapidly transferred principal (BDT)",
         caption = "Purple recipients also appear as incoming counterparties.") +
    theme_minimal(base_size = 11)
}, "20D_rapid_recipients") else empty_plot(
  "rapid fund recipients",
  "No FIFO allocations met the 5-minute rapid-transfer window.")
show_step(p20d, rfma_recipients,
          "20D_top_20_rapid_recipients", width = 16, height = 10)

if (isTRUE(save_outputs) && isTRUE(export_excel)) {
  tryCatch({
    rfma_summary_wb <- openxlsx::createWorkbook()
    add_text_sheet(rfma_summary_wb, "Rapid Summary",
                   export_frame(rfma_summary))
    add_text_sheet(rfma_summary_wb, "Reconciliation",
                   export_frame(rfma_reconciliation))
    add_text_sheet(rfma_summary_wb, "Excluded Cohort",
                   export_frame(excluded_cohort[
                     , .(date_time, source_row, record_ref,
                         counterparty_code, direction, amount)]))
    openxlsx::saveWorkbook(rfma_summary_wb,
      file.path(output_dir, "20A_RFMA_Summary.xlsx"), overwrite = TRUE)

    rfma_recipient_wb <- openxlsx::createWorkbook()
    add_text_sheet(rfma_recipient_wb, "Top 20 Recipients",
                   export_frame(rfma_recipients))
    openxlsx::saveWorkbook(rfma_recipient_wb,
      file.path(output_dir, "20D_Rapid_Recipients.xlsx"), overwrite = TRUE)
  }, error = function(e) {
    message("RFMA Excel export failed: ", conditionMessage(e))
  })
}

message("RFMA - 20A and 20D completed.")
message("RFMA benchmark time: ",
        sprintf("%.3f", rfma_matching$benchmark_elapsed), " seconds.")

message("19F ready: ", nrow(burst_map_windows),
  " burst minutes at a threshold of ",
  burst_map_min_transactions, " transactions.")


}, subsection = FALSE)

# 20. Optional: combine the graphs already demonstrated into a PDF ----
run_section("20", "Optional: combine the graphs already demonstrated into a PDF", {




# Set save_combined_pdf in section 01; save_outputs=FALSE prevents ALL exports.
if (save_outputs && save_combined_pdf && length(plots)) {
  local({
    grDevices::pdf(file.path(output_dir, "Nagad_class_graphs.pdf"), width = 12, height = 7, onefile = TRUE)
    device <- grDevices::dev.cur()
    on.exit({
      active <- grDevices::dev.list()
      if (!is.null(active) && device %in% active) grDevices::dev.off(device)
    }, add = TRUE)
    for (nm in names(plots)) tryCatch(render_plot(plots[[nm]]),
      error = function(e) record_plot_error(nm, "PDF", e))
  })
}
if (save_outputs) {
  writeLines(capture.output(sessionInfo()), file.path(output_dir, "R_session_information.txt"))
  write_table_outputs(run_information(), "Run_Information")
  if (nrow(plot_errors)) write_table_outputs(plot_errors, "Plot_Error_Log")
  message("Outputs: ", normalizePath(output_dir, winslash = "/"))
}
message("Analysis sections completed. Review data-quality, excluded-record and coverage tables before interpretation.")

# PACKAGE DOCUMENTATION
# https://readxl.tidyverse.org/reference/read_excel.html
# https://lubridate.tidyverse.org/reference/parse_date_time.html
# https://ycphs.github.io/openxlsx/reference/writeData.html
# https://ggplot2.tidyverse.org/reference/ggsave.html
# CSV preserves raw identifier strings; choose Text when importing it into Excel.
# The accompanying XLSX tables store identifiers as text without formulas.
# This script reads the supported statement layouts; verify the importer before using a new format.
# Raw ledger and excluded records are retained for review; eligible totals may
# differ from gross source-row totals because auxiliary/ambiguous rows are excluded.
# Endpoint links, speed, night activity and amounts are descriptive indicators.
# They do not by themselves establish betting, automation or individual participation.
}, subsection = FALSE)


# Overall execution summary
print_execution_summary()

