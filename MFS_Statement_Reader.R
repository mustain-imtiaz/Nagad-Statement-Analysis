# Shared bKash/Nagad statement reader
# All identifiers are preserved as text and downstream fields use canonical names.

mfs_header_key <- function(x) gsub("[^a-z0-9]", "", tolower(x))

mfs_normalise_party <- function(x) {
  z <- stringr::str_squish(as.character(x))
  z <- sub("^'", "", z)
  z[z == ""] <- NA_character_
  digits <- grepl("^[0-9]+$", tidyr::replace_na(z, ""))
  z[digits] <- sub("^8801", "01", z[digits])
  z
}

mfs_parse_money <- function(x) {
  y <- stringr::str_trim(as.character(x))
  y[y == ""] <- NA_character_
  negative <- grepl("^\\s*-", y)
  y <- stringr::str_replace_all(y, "[^0-9.]", "")
  value <- suppressWarnings(as.numeric(y))
  value[negative] <- -abs(value[negative])
  value
}

mfs_parse_bkash_time <- function(x, tz) {
  x <- stringr::str_squish(as.character(x))
  serial <- suppressWarnings(as.numeric(x))
  serial_usable <- !is.na(serial) & serial > 0
  result <- rep(as.POSIXct(NA, tz = tz), length(x))
  if (any(serial_usable)) {
    result[serial_usable] <- as.POSIXct(
      (serial[serial_usable] - 25569) * 86400,
      origin = "1970-01-01", tz = "UTC")
    attr(result[serial_usable], "tzone") <- tz
  }
  text_at <- which(!serial_usable & !is.na(x) & nzchar(x))
  if (length(text_at)) {
    parsed <- lubridate::parse_date_time(
      x[text_at],
      orders = c("%d-%b-%Y %I:%M:%S %p", "%d-%B-%Y %I:%M:%S %p",
                 "%d-%b-%Y %H:%M:%S", "%d-%B-%Y %H:%M:%S",
                 "%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M",
                 "%d/%m/%Y %H:%M:%S", "%d/%m/%Y %H:%M",
                 "%d-%m-%Y %H:%M:%S", "%d-%m-%Y %H:%M",
                 "%d-%b-%Y %H:%M", "%d-%b-%Y"),
      tz = tz, locale = "C", exact = TRUE, quiet = TRUE)
    result[text_at] <- parsed
  }
  result
}

mfs_parse_nagad_time <- function(date_raw, time_raw, tz) {
  date_text <- as.character(date_raw)
  date_serial <- suppressWarnings(as.numeric(date_text))
  date_time <- rep(as.POSIXct(NA, tz = tz), length(date_text))
  serial_at <- which(!is.na(date_serial) & date_serial > 0)
  if (length(serial_at)) {
    date_time[serial_at] <- as.POSIXct(
      (date_serial[serial_at] - 25569) * 86400,
      origin = "1970-01-01", tz = "UTC")
    attr(date_time[serial_at], "tzone") <- tz
  }
  text_at <- which(is.na(date_serial) & !is.na(date_text) & nzchar(date_text))
  if (length(text_at)) {
    date_time[text_at] <- lubridate::parse_date_time(
      date_text[text_at],
      orders = c("%d-%b-%Y", "%d-%B-%Y", "%Y-%m-%d",
                 "%d/%m/%Y", "%d-%m-%Y"),
      tz = tz, locale = "C", exact = TRUE, quiet = TRUE)
  }
  date_part <- as.Date(date_time, tz = tz)
  time_text <- stringr::str_squish(as.character(time_raw))
  time_number <- suppressWarnings(as.numeric(time_text))
  seconds <- rep(NA_real_, length(time_text))
  serial_time <- !is.na(time_number) & time_number >= 0 & time_number < 1
  seconds[serial_time] <- round(time_number[serial_time] * 86400, 3)
  text_time <- which(!serial_time & !is.na(time_text) & nzchar(time_text))
  if (length(text_time)) {
    parsed <- lubridate::parse_date_time(
      paste("2000-01-01", time_text[text_time]),
      orders = c("%Y-%m-%d %H:%M:%OS", "%Y-%m-%d %H:%M",
                 "%Y-%m-%d %I:%M:%OS %p", "%Y-%m-%d %I:%M %p"),
      exact = TRUE, tz = tz, locale = "C", quiet = TRUE)
    seconds[text_time] <- as.numeric(
      parsed - as.POSIXct("2000-01-01", tz = tz), units = "secs")
  }
  known <- !is.na(date_part) & is.finite(seconds) & seconds >= 0 & seconds < 86400
  result <- as.POSIXct(rep(NA_real_, length(date_part)), origin = "1970-01-01", tz = tz)
  result[known] <- as.POSIXct(date_part[known], tz = tz) + seconds[known]
  list(date_time = result, time_known = known)
}

mfs_detect_format <- function(preview) {
  bkash <- c("sl", "transactionid", "transactiondate", "transactiontype",
             "sender", "receiver", "transactedamountinbdt")
  nagad <- c("sl", "txndate", "txntime", "txnid", "txntype", "txnwith",
             "channel", "reference", "drcr", "amountbdt", "balancebdt", "status")
  if (nrow(preview) == 0) return(NA_character_)
  keys <- vapply(seq_len(nrow(preview)), function(i) {
    paste(mfs_header_key(as.character(unlist(preview[i, ], use.names = FALSE))),
          collapse = "|")
  }, character(1))
  first <- which(vapply(seq_len(nrow(preview)), function(i) {
    row_keys <- mfs_header_key(as.character(unlist(preview[i, ], use.names = FALSE)))
    row_keys[is.na(row_keys)] <- ""
    length(row_keys) >= 9 &&
      identical(row_keys[1:7], bkash) &&
      row_keys[8] %in% c("feeinbdt", "commissioninbdt") &&
      identical(row_keys[9], "balanceinbdt")
  }, logical(1)))[1]
  if (!is.na(first) && ncol(preview) >= 9) {
    return(paste0("bkash|", first))
  }
  nagad_row <- which(keys == paste(nagad, collapse = "|"))[1]
  if (!is.na(nagad_row) && ncol(preview) >= 12) {
    return(paste0("nagad|", nagad_row))
  }
  NA_character_
}

mfs_read_bkash <- function(path, sheet, header_row, case_tz, extra_header) {
  raw <- readxl::read_excel(path, sheet = sheet,
    range = cellranger::cell_limits(c(header_row, 1), c(NA, 9)),
    col_types = "text", trim_ws = TRUE, .name_repair = "unique")
  names(raw) <- c("serial_no", "transaction_id", "date_raw", "transaction_type",
                  "sender_raw", "receiver_raw", "amount_raw", "extra_raw",
                  "balance_raw")
  raw$source_row <- seq_len(nrow(raw)) + header_row
  raw$format <- "bKash"
  raw$fee_raw <- if (mfs_header_key(extra_header) == "feeinbdt") raw$extra_raw else rep(NA_character_, nrow(raw))
  raw$commission_raw <- if (mfs_header_key(extra_header) == "commissioninbdt") raw$extra_raw else rep(NA_character_, nrow(raw))
  raw
}

mfs_read_nagad <- function(path, sheet, header_row, case_tz,
                           subject_wallet = "") {
  raw <- readxl::read_excel(path, sheet = sheet,
    range = cellranger::cell_limits(c(header_row, 1), c(NA, 12)),
    col_types = "text", trim_ws = TRUE, .name_repair = "unique")
  names(raw) <- c("serial_no", "txn_date_raw", "txn_time_raw", "transaction_id",
                  "transaction_type", "txn_with_raw", "channel_raw",
                  "reference_raw", "dr_cr_raw", "amount_raw",
                  "balance_raw", "status_raw")
  raw$source_row <- seq_len(nrow(raw)) + header_row
  raw$format <- "Nagad"
  raw
}

mfs_read_statement <- function(path, sheet = NULL, case_tz = "Asia/Dhaka",
                               subject_wallet = "") {
  workbook_sheets <- readxl::excel_sheets(path)
  selected_sheet <- sheet
  detected_format <- NA_character_
  header_row <- NA_integer_

  if (is.null(selected_sheet) || !nzchar(trimws(selected_sheet))) {
    matches <- list()
    for (sheet_name in workbook_sheets) {
      preview <- readxl::read_excel(path, sheet = sheet_name,
        range = "A1:L40", col_names = FALSE, col_types = "text",
        .name_repair = "unique")
      detection <- mfs_detect_format(preview)
      if (!is.na(detection)) matches[[length(matches) + 1L]] <- list(
        sheet = sheet_name, preview = preview, detection = detection)
    }
    if (length(matches) != 1) {
      stop("Expected exactly one supported bKash or Nagad sheet; found ",
           length(matches), ".")
    }
    selected_sheet <- matches[[1]]$sheet
    detected_format <- strsplit(matches[[1]]$detection, "\\|", fixed = FALSE)[[1]][1]
    header_row <- as.integer(strsplit(matches[[1]]$detection, "\\|",
                                      fixed = FALSE)[[1]][2])
  } else {
    if (!selected_sheet %in% workbook_sheets) stop("Selected sheet was not found.")
    preview <- readxl::read_excel(path, sheet = selected_sheet,
      range = "A1:L40", col_names = FALSE, col_types = "text",
      .name_repair = "unique")
    detection <- mfs_detect_format(preview)
    if (is.na(detection)) stop("No supported bKash or Nagad header found.")
    detected_format <- strsplit(detection, "\\|", fixed = FALSE)[[1]][1]
    header_row <- as.integer(strsplit(detection, "\\|", fixed = FALSE)[[1]][2])
  }

  if (detected_format == "bkash") {
    preview <- readxl::read_excel(path, sheet = selected_sheet,
      range = "A1:I40", col_names = FALSE, col_types = "text",
      .name_repair = "unique")
    extra_header <- preview[[8]][header_row]
    raw <- mfs_read_bkash(path, selected_sheet, header_row, case_tz, extra_header)
  } else {
    raw <- mfs_read_nagad(path, selected_sheet, header_row, case_tz)
  }
  list(format = detected_format, sheet = selected_sheet, header_row = header_row,
       raw = raw)
}

mfs_preamble_wallets <- function(preview, header_row) {
  if (header_row <= 1) return(character())
  lines <- apply(as.matrix(preview[seq_len(header_row - 1), ]), 1,
                 function(z) paste(z[!is.na(z)], collapse = " "))
  lines <- lines[stringr::str_detect(
    lines, stringr::regex("account|wallet|mobile", ignore_case = TRUE))]
  matches <- unlist(stringr::str_extract_all(
    lines,
    "(?<![0-9])(?:\\+?8801[0-9]{9}|01[0-9]{9})(?![0-9])"),
    use.names = FALSE)
  unique(stats::na.omit(mfs_normalise_party(matches)))
}

mfs_prepare_bkash <- function(raw, header_row, case_tz,
                              include_negative = FALSE) {
  transaction_id <- raw[["transaction_id"]]
  serial_no <- raw[["serial_no"]]
  row_is_candidate <- (
    !is.na(transaction_id) & nzchar(trimws(transaction_id)) |
      !is.na(serial_no) & grepl("^[0-9]+(\\.0+)?$", serial_no)
  ) & mfs_header_key(ifelse(is.na(transaction_id), "", transaction_id)) != "transactionid"
  raw_df <- as.data.frame(raw)
  non_transaction_rows <- raw_df[!row_is_candidate, , drop = FALSE]
  ledger <- raw_df[row_is_candidate, , drop = FALSE]
  if (!nrow(ledger)) stop("No candidate bKash transaction rows found.")
  ledger <- dplyr::mutate(
    ledger,
    record_ref = sprintf("TX%05d", source_row - header_row),
    date_time = mfs_parse_bkash_time(date_raw, case_tz),
    date = as.Date(date_time, tz = case_tz),
    sender_key = mfs_normalise_party(sender_raw),
    receiver_key = mfs_normalise_party(receiver_raw),
    amount_signed = mfs_parse_money(amount_raw),
    amount = abs(amount_signed),
    fee = mfs_parse_money(fee_raw),
    commission = mfs_parse_money(commission_raw),
    balance = mfs_parse_money(balance_raw),
    transaction_type = dplyr::if_else(
      is.na(transaction_type) | trimws(transaction_type) == "",
      "Unspecified", stringr::str_squish(transaction_type)),
    time_known = !is.na(date_time))
  id_nonblank <- !is.na(ledger$transaction_id) & nzchar(ledger$transaction_id)
  ledger$duplicate_id <- id_nonblank &
    (duplicated(ledger$transaction_id) | duplicated(ledger$transaction_id, fromLast = TRUE))
  ledger$usable <- !is.na(ledger$date_time) & !is.na(ledger$amount_signed) &
    (ledger$amount_signed >= 0 | include_negative)
  tx <- ledger |> dplyr::filter(usable) |> dplyr::arrange(date_time, source_row)
  list(raw = raw, ledger = ledger, tx = tx,
       non_transaction_rows = non_transaction_rows)
}

mfs_prepare_nagad <- function(raw, header_row, case_tz,
                              subject_wallet = "", preamble_wallets = character(),
                              include_negative = FALSE) {
  if (nzchar(trimws(subject_wallet))) {
    subject <- mfs_normalise_party(subject_wallet)
    if (length(subject) != 1L || is.na(subject) ||
        !grepl("^01[0-9]{9}$", subject)) stop("Enter one valid subject Nagad wallet.")
  } else if (length(preamble_wallets) == 1L) {
    subject <- preamble_wallets[[1]]
  } else {
    stop("A unique Nagad mobile number was not found. Set subject_wallet.")
  }
  transaction_id <- raw[["transaction_id"]]
  serial_no <- raw[["serial_no"]]
  row_is_candidate <- (
    !is.na(transaction_id) & nzchar(trimws(transaction_id)) |
      !is.na(serial_no) & grepl("^[0-9]+(\\.0+)?$", serial_no)
  ) & mfs_header_key(ifelse(is.na(transaction_id), "", transaction_id)) != "txnid"
  raw_df <- as.data.frame(raw)
  non_transaction_rows <- raw_df[!row_is_candidate, , drop = FALSE]
  ledger <- raw_df[row_is_candidate, , drop = FALSE]
  if (!nrow(ledger)) stop("No candidate Nagad transaction rows found.")
  clock <- mfs_parse_nagad_time(ledger$txn_date_raw, ledger$txn_time_raw, case_tz)
  ledger <- dplyr::mutate(
    ledger,
    record_ref = sprintf("TX%05d", source_row - header_row),
    date_raw = paste(txn_date_raw, txn_time_raw),
    date_time = clock$date_time,
    time_known = clock$time_known,
    date = as.Date(date_time, tz = case_tz),
    dr_cr = toupper(stringr::str_squish(tidyr::replace_na(dr_cr_raw, ""))),
    status_key = toupper(stringr::str_squish(tidyr::replace_na(status_raw, ""))),
    sender_raw = dplyr::case_when(
      dr_cr == "CREDIT" ~ txn_with_raw,
      dr_cr == "DEBIT" ~ subject,
      TRUE ~ NA_character_),
    receiver_raw = dplyr::case_when(
      dr_cr == "CREDIT" ~ subject,
      dr_cr == "DEBIT" ~ txn_with_raw,
      TRUE ~ NA_character_),
    sender_key = mfs_normalise_party(sender_raw),
    receiver_key = mfs_normalise_party(receiver_raw),
    amount_signed = mfs_parse_money(amount_raw),
    amount = abs(amount_signed),
    balance = mfs_parse_money(balance_raw),
    transaction_type = dplyr::if_else(
      is.na(transaction_type) | trimws(transaction_type) == "",
      "Unspecified", stringr::str_squish(transaction_type)),
    fee_raw = NA_character_,
    commission_raw = NA_character_)
  role_key <- toupper(stringr::str_squish(ledger$transaction_type))
  fee_hit <- grepl("\\b(FEE|FEES|CHARGE|CHARGES|TAX|VAT)\\b", role_key)
  commission_hit <- grepl("COMMISSION|COMMISION", role_key)
  ledger$fee_raw[fee_hit] <- ledger$amount_raw[fee_hit]
  ledger$commission_raw[commission_hit] <- ledger$amount_raw[commission_hit]
  ledger$fee <- mfs_parse_money(ledger$fee_raw)
  ledger$commission <- mfs_parse_money(ledger$commission_raw)
  id_nonblank <- !is.na(ledger$transaction_id) & nzchar(ledger$transaction_id)
  ledger$duplicate_id <- id_nonblank &
    (duplicated(ledger$transaction_id) | duplicated(ledger$transaction_id, fromLast = TRUE))
  ledger$usable <- status_key_is <- ledger$status_key == "APPROVED" &
    ledger$dr_cr %in% c("CREDIT", "DEBIT") &
    !is.na(ledger$date_time) & !is.na(ledger$amount_signed) &
    (ledger$amount_signed >= 0 | include_negative)
  ledger$subject_wallet <- subject
  tx <- ledger |> dplyr::filter(usable) |> dplyr::arrange(date_time, source_row)
  list(raw = raw, ledger = ledger, tx = tx,
       non_transaction_rows = non_transaction_rows,
       subject_wallet = subject)
}
