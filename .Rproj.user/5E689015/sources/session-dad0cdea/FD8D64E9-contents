# tabel_gen.R — формирование табеля по составу подразделения и выгрузка в xlsx
# Нужны: tabel_core.R, tabel_io.R (cell, nz, employee_results, check_tabel, tabel_view), staff.R (days_ru)

# Записать значение в «ячейку» (строка r, колонка c — номера); пусто -> NA
set_cell <- function(df, r, c, v) {
  v <- trimws(as.character(v))
  df[as.character(r), int2col(c)] <- if (is.na(v) || !nzchar(v)) NA_character_ else v
  df
}

valid_hours <- function(x) valid_day_value(x) && norm_code(x) != "В"

# ---- Новый табель на месяц по составу подразделения ----
# Возвращает объект того же вида, что read_tabel(): df (ячейки), lay, rows, names, ...
new_tabel <- function(staff, year, month, six_day = TRUE) {
  if (is.na(year) || is.na(month) || year < 1900 || year > 2100) stop("Укажите месяц и год.")
  n     <- days_in_month(year, month)
  first <- as.Date(sprintf("%d-%02d-01", year, month)); last <- first + n - 1
  act   <- staff[staff$hire <= last & (is.na(staff$fire) | staff$fire >= first), , drop = FALSE]
  if (!nrow(act)) stop("В выбранном месяце в составе нет работающих сотрудников.")

  day_cols  <- setNames(c(5:19, if (n > 15) 21:(5 + n)), seq_len(n))   # колонка 20 = «Итого 1–15»
  first_tot <- 20L; month_tot <- 6L + n
  nr <- 12 + 2 * nrow(act); nc <- month_tot
  df <- as.data.frame(matrix(NA_character_, nr, nc), stringsAsFactors = FALSE)
  rownames(df) <- as.character(seq_len(nr)); colnames(df) <- int2col(seq_len(nc))

  for (d in seq_len(n)) df <- set_cell(df, 11, day_cols[[d]], as.character(d))
  df <- set_cell(df, 11, first_tot, "Итого дней (часов) явок (неявок) с 1 по 15")
  df <- set_cell(df, 11, month_tot, "Всего дней (часов) явок (неявок) за месяц")

  rows <- 13 + 2 * (seq_len(nrow(act)) - 1)
  for (k in seq_len(nrow(act))) {
    emp <- list(hire = act$hire[k], fire = act$fire[k],
                schedule = unlist(act[k, days_ru], use.names = FALSE), vacations = act$vacations[k])
    row <- build_month(emp, year, month, six_day = six_day)           # может вызвать stop() при ошибке в отпусках
    r <- rows[k]
    df <- set_cell(df, r, 2, act$name[k])
    for (d in seq_len(n)) {
      df <- set_cell(df, r,     day_cols[[d]], row$hours[d])
      df <- set_cell(df, r + 1, day_cols[[d]], row$code[d])
    }
  }
  list(path = NULL, df = df, lay = list(day_cols = day_cols, first_tot = first_tot, month_tot = month_tot),
       rows = rows, names = act$name, n_days = n, half = FALSE, ambiguous = 0L,
       month = month, year = year, six_day = six_day)
}

# ---- Автозаполнение итогов (в памяти) ----
fill_totals <- function(t) {
  res <- employee_results(t)
  for (k in seq_along(t$rows)) {
    r <- t$rows[k]; o <- res[[k]]
    t$df <- set_cell(t$df, r,     t$lay$first_tot, o$first_time)
    t$df <- set_cell(t$df, r + 1, t$lay$first_tot, o$first_stats)
    t$df <- set_cell(t$df, r,     t$lay$month_tot, o$total_time)
    t$df <- set_cell(t$df, r + 1, t$lay$month_tot, o$total_stats)
  }
  t
}

# ---- Выгрузка в xlsx (дни 1–15, «Итого 1–15», дни 16.., «Всего за месяц») ----
# errors — результат check_tabel(); такие ячейки итогов заливаются жёлтым
write_tabel_sheet <- function(wb, sheet, t, errors = NULL, period_label = "") {
  n <- t$n_days; lay <- t$lay; df <- t$df
  d1 <- 1:15; d2 <- if (n > 15) 16:n else integer(0)
  hdr <- c("Фамилия, имя, отчество", "Строка", as.character(d1), "Итого с 1 по 15", as.character(d2), "Всего за месяц")
  day_val <- function(rr, d) nz(cell(df, rr, lay$day_cols[[d]]))
  m <- do.call(rbind, lapply(seq_along(t$rows), function(k) {
    r <- t$rows[k]
    line <- function(rr, nm, type) c(nm, type,
      vapply(d1, function(d) day_val(rr, d), ""), nz(cell(df, rr, lay$first_tot)),
      vapply(d2, function(d) day_val(rr, d), ""), nz(cell(df, rr, lay$month_tot)))
    rbind(line(r, t$names[k], "часы"), line(r + 1, "", "коды"))
  }))
  out <- as.data.frame(m, stringsAsFactors = FALSE); names(out) <- hdr
  nc <- ncol(out)

  wb <- wb_add_data(wb, sheet = sheet, x = "Табель учёта рабочего времени", start_row = 1, start_col = 1, col_names = FALSE)
  wb <- wb_add_data(wb, sheet = sheet, x = period_label, start_row = 2, start_col = 1, col_names = FALSE)
  wb <- wb_add_data(wb, sheet = sheet, x = out, start_row = 4, start_col = 1, col_names = TRUE)

  wb <- tryCatch({                                   # оформление не должно ронять выгрузку
    w <- rep(5, nc); w[1] <- 30; w[2] <- 7; w[18] <- 16; w[nc] <- 18
    wb_set_col_widths(wb, sheet = sheet, cols = seq_len(nc), widths = w)
  }, error = function(e) wb)
  wb <- tryCatch(                                    # сетка: внешняя рамка и линии между ячейками
    wb_add_border(wb, sheet = sheet, dims = paste0("A4:", int2col(nc), 4 + nrow(out)),
                  top_border = "thin", bottom_border = "thin", left_border = "thin", right_border = "thin",
                  inner_hgrid = "thin", inner_vgrid = "thin"),
    error = function(e) wb)

  if (!is.null(errors) && nrow(errors) > 0) for (i in seq_len(nrow(errors))) {
    k <- (errors$r[i] - 13) %/% 2 + 1; ic <- (errors$r[i] - 13) %% 2
    xr  <- 5 + 2 * (k - 1) + ic
    col <- if (grepl("^first", errors$field[i])) 18 else nc
    wb <- wb_add_fill(wb, sheet = sheet, dims = paste0(int2col(col), xr), color = wb_color(hex = "FFFFFF00"))
  }
  wb
}

export_xlsx <- function(t, path, errors = NULL, period_label = "") {
  wb <- wb_workbook()
  wb <- wb_add_worksheet(wb, "стр.1")
  wb <- write_tabel_sheet(wb, 1, t, errors, period_label)
  wb_save(wb, path, overwrite = TRUE)
}

# Несколько табелей в одном файле: по листу на табель (лист называется «2026-12»)
export_xlsx_multi <- function(tabs, path, period_labels) {
  wb <- wb_workbook()
  for (i in seq_along(tabs)) {
    wb <- wb_add_worksheet(wb, sprintf("%d-%02d", tabs[[i]]$year, tabs[[i]]$month))
    wb <- write_tabel_sheet(wb, i, tabs[[i]], NULL, period_labels[i])
  }
  wb_save(wb, path, overwrite = TRUE)
}
