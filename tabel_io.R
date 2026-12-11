# tabel_io.R — чтение и запись xlsx-табелей (нужен tabel_core.R и пакет openxlsx2)
library(openxlsx2)

nz <- function(v) ifelse(is.na(v), "", v)

# значение ячейки (строка r, колонка c — номера) как текст; пусто -> NA
cell <- function(df, r, c) {
  i <- match(as.character(r), rownames(df)); j <- match(int2col(c), colnames(df))
  if (is.na(i) || is.na(j)) return(NA_character_)
  v <- df[i, j]
  if (length(v) == 0 || is.na(v)) return(NA_character_)
  v <- trimws(as.character(v)); if (v == "") NA_character_ else v
}

# ---- Поиск колонок по строке 11 (раскладка зависит от длины месяца) ----
detect_layout <- function(df) {
  cols <- 30:180
  lab <- vapply(cols, function(c) cell(df, 11, c), "")
  is_day <- grepl("^[0-9]+$", lab)
  list(day_cols  = setNames(cols[is_day], lab[is_day]),          # имя = номер дня
       first_tot = cols[which(grepl("^Итого", lab))[1]],
       month_tot = cols[which(grepl("^Всего", lab))[1]])
}

# ---- Строки сотрудников: пары (часы, коды) с 13-й строки ----
find_employees <- function(df, first_row = 13, last_row = 70) {
  has_id <- function(r) {
    b <- cell(df, r, 2)
    b_ok <- !is.na(b) && !grepl("Ответственный|Исполнитель", b)
    b_ok || !is.na(cell(df, r, 14)) || !is.na(cell(df, r, 26))
  }
  rows <- integer(0); r <- first_row
  while (r < last_row && has_id(r)) { rows <- c(rows, r); r <- r + 2 }
  rows
}

emp_name <- function(df, r) {
  b <- cell(df, r, 2)
  if (!is.na(b)) return(b)
  paste0("№ ", nz(cell(df, r, 14)), " (", nz(cell(df, r, 26)), ")")   # в сентябрьском примере ФИО пустые
}

sheet_row <- function(df, lay, r) {
  g <- function(rr) unname(vapply(lay$day_cols, function(c) nz(cell(df, rr, c)), ""))
  data.frame(day = seq_along(lay$day_cols), hours = g(r), code = g(r + 1), stringsAsFactors = FALSE)
}

# ---- Загрузка табеля ----
read_tabel <- function(path) {
  wb <- wb_load(path)
  df <- wb_to_df(wb, sheet = 1, dims = "A1:FZ80", col_names = FALSE, convert = FALSE,
                 skip_empty_rows = FALSE, skip_empty_cols = FALSE)
  lay <- detect_layout(df)
  if (length(lay$day_cols) < 28 || is.na(lay$first_tot) || is.na(lay$month_tot))
    stop("Не удалось распознать структуру табеля: в строке 11 не найдены числа месяца и заголовки «Итого» / «Всего».")
  rows <- find_employees(df)
  if (!length(rows)) stop("В табеле не найдено ни одного сотрудника (ожидаются строки, начиная с 13-й).")
  late <- lay$day_cols[as.integer(names(lay$day_cols)) > 15]
  filled2 <- any(vapply(rows, function(r)
    any(vapply(late, function(c) !is.na(cell(df, r, c)) || !is.na(cell(df, r + 1, c)), TRUE)), TRUE))
  amb <- sum(vapply(rows, function(r)
    sum(vapply(lay$day_cols, function(c) ambiguous_time(cell(df, r, c)), TRUE)), 0))
  gen <- c("января","февраля","марта","апреля","мая","июня","июля","августа","сентября","октября","ноября","декабря")
  mon <- match(tolower(nz(cell(df, 4, 78))), gen)                       # месяц из шапки табеля (BZ4)
  yr  <- suppressWarnings(as.integer(paste0(nz(cell(df, 4, 97)), nz(cell(df, 4, 101)))))  # "20"+"26" (CS4, CW4)
  list(path = path, df = df, lay = lay, rows = rows, month = mon, year = yr,
       names = vapply(rows, function(r) emp_name(df, r), ""),
       n_days = length(lay$day_cols), half = !filled2, ambiguous = amb)
}

# ---- Расчёт итогов по всем сотрудникам ----
has_time <- function(row, idx) any(!is.na(vapply(row$hours[idx], time_to_min, integer(1))))

tidy_time <- function(x) sub(",00$", "", x)           # целые часы без ",00", как в примерах

employee_results <- function(t) {
  lapply(t$rows, function(r) {
    row <- sheet_row(t$df, t$lay, r)
    s <- summarize_row(row)
    i1 <- seq_len(min(15, nrow(row)))
    out <- list(first_time  = if (has_time(row, i1)) tidy_time(s$first$time) else " ",
                first_stats = if (nzchar(s$first$stats)) s$first$stats else " ")
    if (!t$half)
      out <- c(out, list(total_time  = if (has_time(row, seq_len(nrow(row)))) tidy_time(s$total$time) else " ",
                         total_stats = if (nzchar(s$total$stats)) s$total$stats else " "))
    out
  })
}

totals_table <- function(t) {
  res <- employee_results(t)
  get <- function(f) vapply(res, function(o) if (is.null(o[[f]])) "—" else o[[f]], "")
  data.frame("Сотрудник" = t$names, "Часы 1–15" = get("first_time"), "Дни/коды 1–15" = get("first_stats"),
             "Часы за месяц" = get("total_time"), "Дни/коды за месяц" = get("total_stats"),
             check.names = FALSE)
}

# ---- Сравнение с итогами, записанными в файле ----
stats_key <- function(x) {                       # порядок и пробелы в "О-4, Ф-10" не важны
  x <- nz(x); p <- trimws(unlist(strsplit(norm_code(x), ",", fixed = TRUE)))
  paste(sort(p[nzchar(p)]), collapse = ", ")
}

check_tabel <- function(t) {
  res <- employee_results(t); lay <- t$lay; out <- NULL
  for (k in seq_along(t$rows)) {
    r <- t$rows[k]
    g <- list(first_time  = nz(cell(t$df, r, lay$first_tot)),
              first_stats = stats_key(cell(t$df, r + 1, lay$first_tot)),
              total_time  = nz(cell(t$df, r, lay$month_tot)),
              total_stats = stats_key(cell(t$df, r + 1, lay$month_tot)))
    e <- res[[k]]
    e$first_stats <- stats_key(e$first_stats)
    if (!t$half) e$total_stats <- stats_key(e$total_stats)
    d <- compare_totals(g, e, who = t$names[k])
    if (!is.null(d)) {
      d$r <- r + as.integer(grepl("stats", d$field))
      d$c <- ifelse(grepl("^first", d$field), lay$first_tot, lay$month_tot)
      out <- rbind(out, d)
    }
  }
  out
}

# ---- Режим 1: записать итоги в копию файла ----
write_totals <- function(t, out_path) {
  wb <- wb_load(t$path); res <- employee_results(t); lay <- t$lay
  for (k in seq_along(t$rows)) {
    r <- t$rows[k]; o <- res[[k]]
    wb <- wb_add_data(wb, sheet = 1, x = o$first_time,  start_col = lay$first_tot, start_row = r,     col_names = FALSE)
    wb <- wb_add_data(wb, sheet = 1, x = o$first_stats, start_col = lay$first_tot, start_row = r + 1, col_names = FALSE)
    if (!t$half) {
      wb <- wb_add_data(wb, sheet = 1, x = o$total_time,  start_col = lay$month_tot, start_row = r,     col_names = FALSE)
      wb <- wb_add_data(wb, sheet = 1, x = o$total_stats, start_col = lay$month_tot, start_row = r + 1, col_names = FALSE)
    }
  }
  wb_save(wb, out_path, overwrite = TRUE)
}

# ---- Режим 2: копия файла с жёлтой заливкой ошибочных итогов ----
write_marked <- function(t, out_path) {
  wb <- wb_load(t$path); er <- check_tabel(t)
  if (!is.null(er) && nrow(er) > 0) for (i in seq_len(nrow(er))) {
    w <- 7                                                     # итоги объединены на 7 колонок (CQ:CW, FJ:FP)
    dims <- paste0(int2col(er$c[i]), er$r[i], ":", int2col(er$c[i] + w - 1), er$r[i])
    wb <- wb_add_fill(wb, sheet = 1, dims = dims, color = wb_color(hex = "FFFFFF00"))
  }
  wb_save(wb, out_path, overwrite = TRUE)
}

# ---- Таблица для просмотра в интерфейсе ----
tabel_view <- function(t) {
  df <- t$df; lay <- t$lay
  mk <- function(k, rr, type) c(t$names[k], type,
      unname(vapply(lay$day_cols, function(c) nz(cell(df, rr, c)), "")),
      nz(cell(df, rr, lay$first_tot)), nz(cell(df, rr, lay$month_tot)))
  m <- do.call(rbind, lapply(seq_along(t$rows), function(k)
    rbind(mk(k, t$rows[k], "часы"), mk(k, t$rows[k] + 1, "коды"))))
  m <- as.data.frame(m, stringsAsFactors = FALSE)
  colnames(m) <- c("Сотрудник", "Тип", names(lay$day_cols), "Итого 1–15", "Итого за месяц")
  m
}
