# tabel_core.R — ядро расчётов табеля (без интерфейса), подключается из app.R через source()

# ---- Время: "7,15" / "7.15" / 7.15 -> минуты (целая часть = часы, дробная = минуты) ----
time_to_min <- function(x) {
  x <- gsub(",", ".", trimws(as.character(x)), fixed = TRUE)
  if (length(x) != 1 || is.na(x) || !grepl("^[0-9]+(\\.[0-9]*)?$", x)) return(NA_integer_)
  p <- strsplit(x, ".", fixed = TRUE)[[1]]
  h <- as.integer(p[1])
  m <- if (length(p) > 1 && nzchar(p[2])) as.integer(p[2]) else 0L
  h * 60L + m     # цифры после разделителя = минуты как есть: "6.3" -> 6 ч 3 мин (так в примере: 78,33)
}

# Числовая ячейка 6.30 в Excel хранится как 6.3 — "30" или "3" минут, не отличить.
# Эти ячейки стоит показывать пользователю предупреждением.
ambiguous_time <- function(x) {
  x <- gsub(",", ".", trimws(as.character(x)), fixed = TRUE)
  grepl("^[0-9]+\\.[1-9]$", x)
}

# Коды в файлах смешивают латиницу и кириллицу ('O' отпуска в примере — латинская). Приводим к кириллице.
norm_code <- function(x) {
  x <- trimws(as.character(x)); x[is.na(x)] <- ""
  chartr("ABCEHKMOPTX", "АВСЕНКМОРТХ", toupper(x))
}
min_to_str <- function(m) sprintf("%d,%02d", m %/% 60L, m %% 60L)

sum_times <- function(v) {          # правильное суммирование: отдельно часы и минуты
  m <- vapply(v, time_to_min, integer(1))
  min_to_str(sum(m, na.rm = TRUE))
}

# ---- Отпуска: "01.07-14.07, 10.05-23.05" ----
parse_vacations <- function(s, year) {
  s <- trimws(as.character(s))
  if (is.na(s) || s == "")
    return(list(ok = TRUE, from = as.Date(character()), to = as.Date(character())))
  parts <- trimws(strsplit(s, ",", fixed = TRUE)[[1]])
  if (!all(grepl("^[0-9]{2}\\.[0-9]{2}-[0-9]{2}\\.[0-9]{2}$", parts)))
    return(list(ok = FALSE, msg = "Формат: dd.mm-dd.mm[, dd.mm-dd.mm]"))
  f <- as.Date(paste0(substr(parts, 1, 5), ".", year), "%d.%m.%Y")
  t <- as.Date(paste0(substr(parts, 7, 11), ".", year), "%d.%m.%Y")
  if (anyNA(f) || anyNA(t) || any(t < f))
    return(list(ok = FALSE, msg = "Несуществующая дата или конец периода раньше начала"))
  list(ok = TRUE, from = f, to = t)
}

# ---- Праздники РФ (фиксированные даты; при необходимости дополните переносами) ----
ru_holidays <- function(year) {
  md <- c("01-01","01-02","01-03","01-04","01-05","01-06","01-07","01-08",
          "02-23","03-08","05-01","05-09","06-12","11-04")
  as.Date(paste0(year, "-", md))
}

days_in_month <- function(year, month) {
  first <- as.Date(sprintf("%d-%02d-01", year, month))
  as.integer(format(seq(first, by = "month", length.out = 2)[2] - 1, "%d"))
}

# ---- Строка табеля сотрудника за месяц ----
# emp: список(hire = Date, fire = Date или NA, schedule = вектор из 7 значений Пн..Вс ("8,00" или "В"),
#             vacations = строка)
# Приоритет: " " -> О -> праздник/выходной (5- или 6-дн. неделя) -> расписание
build_month <- function(emp, year, month, six_day = FALSE, holidays = ru_holidays(year)) {
  n    <- days_in_month(year, month)
  days <- seq(as.Date(sprintf("%d-%02d-01", year, month)), by = "day", length.out = n)
  wd   <- ((as.POSIXlt(days)$wday + 6) %% 7) + 1          # 1 = Пн ... 7 = Вс
  vac  <- parse_vacations(emp$vacations, year)
  if (!vac$ok) stop(vac$msg)
  code <- rep("", n); hrs <- rep("", n)
  for (i in seq_len(n)) {
    d <- days[i]
    if (d < emp$hire || (!is.na(emp$fire) && d > emp$fire)) { code[i] <- " "; next }
    if (any(d >= vac$from & d <= vac$to))                  { code[i] <- "О"; next }
    s <- trimws(as.character(emp$schedule[wd[i]]))
    off <- d %in% holidays || wd[i] == 7 || (!six_day && wd[i] == 6)
    if (off || toupper(s) %in% c("В", "")) code[i] <- "В"
    else { code[i] <- "Ф"; hrs[i] <- gsub(".", ",", s, fixed = TRUE) }
  }
  data.frame(day = seq_len(n), hours = hrs, code = code, stringsAsFactors = FALSE)
}

# ---- Итоги за период: дни явок, время, статистика "s - n, s - n" ----
summarize_period <- function(row, idx) {
  cd <- norm_code(row$code[idx]); h <- row$hours[idx]
  worked <- cd[!(cd %in% c("В", ""))]
  tb <- table(worked)
  list(days  = length(worked),
       time  = sum_times(h),
       stats = paste(sprintf("%s-%d", names(tb), as.integer(tb)), collapse = ", "))  # как в примере: "Ф-10, О-4"
}
summarize_row <- function(row) {
  n <- nrow(row)
  list(first = summarize_period(row, seq_len(min(15, n))),
       total = summarize_period(row, seq_len(n)))
}

# ---- Проверка: сравнение заданных итогов с эталонными ----
norm <- function(x) chartr("ABCEHKMOPTX", "АВСЕНКМОРТХ",
                           gsub("\\s+", "", gsub(".", ",", trimws(as.character(x)), fixed = TRUE)))
same_value <- function(field, a, b) {              # время сравниваем в минутах: "80" == "80,00"
  if (grepl("time", field)) {
    ma <- time_to_min(a); mb <- time_to_min(b)
    if (!is.na(ma) && !is.na(mb)) return(ma == mb)
  }
  norm(a) == norm(b)
}
compare_totals <- function(given, computed, who = "") {
  fields <- intersect(names(given), names(computed))
  bad <- Filter(function(f) !same_value(f, given[[f]], computed[[f]]), fields)
  if (!length(bad)) return(NULL)
  data.frame(employee = who, field = unlist(bad),
             given = vapply(bad, function(f) as.character(given[[f]]), ""),
             expected = vapply(bad, function(f) as.character(computed[[f]]), ""),
             row.names = NULL)
}
