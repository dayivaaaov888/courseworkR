# staff.R — состав подразделения: хранение, проверка ввода, вывод (нужен tabel_core.R)

days_ru    <- c("Пн", "Вт", "Ср", "Чт", "Пт", "Сб", "Вс")
staff_file <- "data/staff.rds"

empty_staff <- function() {
  df <- data.frame(name = character(), position = character(),
                   hire = as.Date(character()), fire = as.Date(character()),
                   vacations = character(), stringsAsFactors = FALSE)
  for (d in days_ru) df[[d]] <- character()
  df
}

load_staff <- function() if (file.exists(staff_file)) readRDS(staff_file) else empty_staff()

save_staff <- function(df) {
  dir.create(dirname(staff_file), showWarnings = FALSE)
  saveRDS(df, staff_file)
}

# Значение дня недели: "В" или время Ч,ММ ("8,00", "7.15") либо целые часы ("8")
valid_day_value <- function(x) {
  x <- trimws(as.character(x))
  if (!length(x) || is.na(x) || x == "") return(FALSE)
  if (norm_code(x) == "В") return(TRUE)
  if (grepl("^[0-9]{1,2}$", x)) return(as.integer(x) <= 24)
  if (grepl("^[0-9]{1,2}[,.][0-9]{2}$", x)) {
    p <- strsplit(gsub(",", ".", x, fixed = TRUE), ".", fixed = TRUE)[[1]]
    return(as.integer(p[1]) <= 24 && as.integer(p[2]) < 60)
  }
  FALSE
}
norm_day <- function(x) {
  x <- trimws(x)
  if (norm_code(x) == "В") "В" else gsub(".", ",", x, fixed = TRUE)
}

# NULL, если всё верно, иначе текст ошибки
validate_employee <- function(name, position, hire, schedule, vacations) {
  if (!nzchar(trimws(name))) return("Укажите ФИО.")
  if (is.null(hire) || length(hire) == 0 || is.na(hire)) return("Укажите дату приёма.")
  bad <- which(!vapply(schedule, valid_day_value, TRUE))
  if (length(bad))
    return(paste0("Неверное значение в днях: ", paste(days_ru[bad], collapse = ", "),
                  ". Нужен формат Ч,ММ (например 8,00 или 7,15) либо В."))
  v <- parse_vacations(vacations, 2024)        # 2024 — високосный, чтобы принимать 29.02
  if (!v$ok) return(paste0("Отпуска: ", v$msg))
  NULL
}

# Таблица для показа в интерфейсе
staff_view <- function(df) {
  fmt <- function(d) ifelse(is.na(d), "", format(d, "%d.%m.%Y"))
  out <- data.frame("ФИО" = df$name, "Должность" = df$position, "Дата приёма" = fmt(df$hire),
                    check.names = FALSE, stringsAsFactors = FALSE)
  for (d in days_ru) out[[d]] <- df[[d]]
  out[["Отпуска"]] <- df$vacations
  out[["Статус"]]  <- ifelse(is.na(df$fire), "работает", paste0("уволен ", fmt(df$fire)))
  out
}
