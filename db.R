# db.R — «БД табелей»: сохранённые табели лежат файлами data/db/tabel_ГГГГ_ММ.rds
# (нужны cell из tabel_io.R)
db_dir <- "data/db"

db_save <- function(t) {
  dir.create(db_dir, recursive = TRUE, showWarnings = FALSE)
  f <- file.path(db_dir, sprintf("tabel_%d_%02d.rds", t$year, t$month))
  existed <- file.exists(f)
  saveRDS(list(t = t, saved = Sys.time()), f)         # один табель на месяц: повторное сохранение перезаписывает
  existed
}

# Таблица-список для интерфейса (NULL, если БД пуста), новые месяцы сверху
db_list <- function() {
  files <- list.files(db_dir, pattern = "^tabel_[0-9]+_[0-9]+\\.rds$", full.names = TRUE)
  rows <- lapply(files, function(f) tryCatch({
    e <- readRDS(f); t <- e$t
    filled <- any(!is.na(vapply(t$rows, function(r) cell(t$df, r, t$lay$first_tot), "")))
    data.frame(file = f, year = t$year, month = t$month, n_emp = length(t$rows), n_days = t$n_days,
               filled = filled, saved = e$saved, stringsAsFactors = FALSE)
  }, error = function(e) NULL))
  d <- do.call(rbind, rows)
  if (is.null(d) || !nrow(d)) return(NULL)
  d[order(-d$year, -d$month), ]
}
