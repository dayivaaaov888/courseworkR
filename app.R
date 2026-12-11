# app.R — веб-приложение «Табель учёта рабочего времени» (R + Shiny)
library(shiny)
library(bslib)
library(DT)
library(openxlsx2)

source("tabel_core.R", encoding = "UTF-8")
source("tabel_io.R",   encoding = "UTF-8")
source("staff.R",      encoding = "UTF-8")
source("tabel_gen.R",  encoding = "UTF-8")
source("db.R",         encoding = "UTF-8")

ru_months <- c("январь", "февраль", "март", "апрель", "май", "июнь",
               "июль", "август", "сентябрь", "октябрь", "ноябрь", "декабрь")

field_labels <- c(first_time = "Часы 1–15", first_stats = "Дни/коды 1–15",
                  total_time = "Часы за месяц", total_stats = "Дни/коды за месяц")

# Русские подписи таблиц DT («Показано с … по … из …», «Назад / Вперёд»)
dt_ru <- list(
  info = "Показано с _START_ по _END_ из _TOTAL_ записей",
  infoEmpty = "Записей нет", infoFiltered = "(отобрано из _MAX_)",
  emptyTable = "В таблице нет данных", zeroRecords = "Ничего не найдено",
  lengthMenu = "Показывать по _MENU_", search = "Поиск:",
  paginate = list(first = "Первая", last = "Последняя", previous = "Назад", `next` = "Вперёд"))

dt_opts <- function(..., empty = NULL) {
  o <- list(...)
  lang <- dt_ru
  if (!is.null(empty)) lang$emptyTable <- empty
  o$language <- lang
  o
}

soon <- function(text) card(card_body(p(text), p(class = "text-muted", "Эта вкладка будет добавлена на следующем шаге.")))

ui <- page_navbar(
  title = "Табель учёта рабочего времени",
  fillable = FALSE,
  theme = bs_theme(version = 5, bootswatch = "flatly", primary = "#1F4E79"),

  nav_panel("Состав подразделения",
    card(fill = FALSE, card_header("Сотрудники подразделения"),
         DTOutput("staff_tbl"),
         card_footer(class = "text-muted small",
                     "Ячейки можно править двойным щелчком: ФИО, должность, график Пн–Вс (Ч,ММ или В), отпуска.")),
    layout_columns(col_widths = c(8, 4),
      card(card_header("Добавить сотрудника"),
           layout_columns(col_widths = c(6, 6),
                          textInput("emp_name", "ФИО", width = "100%"),
                          textInput("emp_pos", "Должность / ставка", width = "100%")),
           dateInput("emp_hire", "Дата приёма", value = Sys.Date(), format = "dd.mm.yyyy",
                     language = "ru", weekstart = 1),
           p(class = "fw-semibold mb-1", "График по дням недели (Ч,ММ или В)"),
           div(class = "d-flex gap-2",
               lapply(seq_along(days_ru), function(i)
                 div(class = "flex-fill",
                     textInput(paste0("sch_", i), days_ru[i], value = if (i <= 5) "8,00" else "В", width = "100%")))),
           textInput("emp_vac", "Отпуска на год: dd.mm-dd.mm[, dd.mm-dd.mm]", width = "100%",
                     placeholder = "например: 10.05-23.05, 05.10-18.10; пусто — без отпуска"),
           actionButton("add_emp", "Добавить сотрудника", class = "btn-primary")),
      card(card_header("Исключение из состава (увольнение / перевод)"),
           selectInput("fire_emp", "Сотрудник", choices = NULL, width = "100%"),
           dateInput("fire_date", "Последний рабочий день", value = Sys.Date(), format = "dd.mm.yyyy",
                     language = "ru", weekstart = 1),
           actionButton("fire_btn", "Исключить из состава", class = "btn-outline-danger")))),
  nav_panel("Редактирование и расчёт табеля",
    layout_sidebar(
      fillable = FALSE,
      sidebar = sidebar(width = 320,
        selectInput("month2", "Месяц", choices = setNames(1:12, ru_months),
                    selected = as.integer(format(Sys.Date(), "%m"))),
        numericInput("year2", "Год", value = as.integer(format(Sys.Date(), "%Y")), min = 1900, max = 2100, step = 1),
        radioButtons("week2", "Рабочая неделя", choices = c("6 дней" = "6", "5 дней" = "5"), selected = "6", inline = TRUE),
        actionButton("gen2", "Сформировать табель по составу", class = "btn-primary w-100"),
        hr(),
        actionButton("calc2", "Автозаполнить итоги", class = "btn-outline-primary w-100"),
        actionButton("check2", "Проверить табель", class = "btn-outline-primary w-100 mt-2"),
        actionButton("save2", "Сохранить в БД табелей", class = "btn-success w-100 mt-2"),
        hr(),
        downloadButton("dl2_filled", "Скачать заполненный .xlsx", class = "w-100"),
        downloadButton("dl2_marked", "Скачать с подсветкой ошибок", class = "w-100 mt-2")
      ),
      uiOutput("msg2"),
      card(card_header("Табель за выбранный месяц"), DTOutput("tab2_tbl"),
           card_footer(class = "text-muted small",
                       "Ячейки дней можно править двойным щелчком: в строке «часы» — Ч,ММ, в строке «коды» — Ф, В, О и т. п. Итоги заполняются кнопкой.")),
      card(card_header("Результат проверки"), uiOutput("check_msg2"), DTOutput("check_out2"))
    )),
  nav_panel("БД табелей",
    card(fill = FALSE, card_header("Сохранённые табели"),
         DTOutput("db_tbl"),
         card_footer(
           div(class = "d-flex gap-2",
               downloadButton("dl3", "Скачать выбранные .xlsx"),
               actionButton("del3", "Удалить выбранные", class = "btn-outline-danger")),
           p(class = "text-muted small mb-0 mt-2",
             "Выберите строки щелчком. Несколько табелей выгружаются одним файлом, по листу на табель."))),
    card(fill = FALSE, card_header("Просмотр выбранного табеля"),
         uiOutput("db_view_msg"), DTOutput("db_view"))),

  nav_panel("Обработка произвольного табеля",
    layout_sidebar(
      fillable = FALSE,
      sidebar = sidebar(width = 320,
        fileInput("file4", "Файл табеля (.xlsx)", accept = ".xlsx", buttonLabel = "Выбрать…", placeholder = "файл не выбран"),
        selectInput("month4", "Месяц", choices = setNames(1:12, ru_months),
                    selected = as.integer(format(Sys.Date(), "%m"))),
        numericInput("year4", "Год", value = as.integer(format(Sys.Date(), "%Y")), min = 1900, max = 2100, step = 1),
        hr(),
        actionButton("calc4",  "Рассчитать итоги", class = "btn-primary w-100"),
        actionButton("check4", "Проверить табель", class = "btn-outline-primary w-100 mt-2"),
        hr(),
        downloadButton("dl_filled", "Скачать заполненный .xlsx", class = "w-100"),
        downloadButton("dl_marked", "Скачать с подсветкой ошибок", class = "w-100 mt-2")
      ),
      uiOutput("msg4"),
      card(card_header("Загруженный табель"), DTOutput("view4")),
      card(card_header("Рассчитанные итоги"), DTOutput("calc_out")),
      card(card_header("Результат проверки"), uiOutput("check_msg"), DTOutput("check_out"))
    )),

  nav_panel("Помощь",
    card(card_body(
      h4("Для чего приложение"),
      p("Автоматически считает и проверяет итоги табеля учёта рабочего времени (форма ОКУД 0504421) в файлах .xlsx."),
      h4("Вкладки"),
      tags$ul(
        tags$li(strong("Состав подразделения"), " — сотрудники, их графики и отпуска."),
        tags$li(strong("Редактирование и расчёт табеля"), " — табель за месяц, ручные правки, автозаполнение."),
        tags$li(strong("БД табелей"), " — сохранённые табели."),
        tags$li(strong("Обработка произвольного табеля"), " — загрузите .xlsx, нажмите «Рассчитать итоги» или «Проверить табель» и скачайте результат.")),
      h4("Коды"),
      tags$ul(tags$li("Ф — явка (рабочий день)"), tags$li("В — выходной"), tags$li("О — отпуск"),
              tags$li("пустая ячейка — не состоял в трудовых отношениях; возможны и другие коды")),
      h4("Время"),
      p("Формат Ч,ММ: «7,15» — 7 часов 15 минут (разделитель — запятая или точка). Часы и минуты суммируются отдельно, каждые 60 минут переходят в час."),
      h4("Отпуска"),
      p("Формат dd.mm-dd.mm[, dd.mm-dd.mm]. Пусто — без отпуска; «01.07-14.07»; «10.05-23.05, 05.10-18.10»."),
      h4("Итоговые столбцы"),
      p("Дни по кодам выводятся как «Ф-10, О-4»: считаются все коды, кроме «В» и пустых ячеек.")
    ))),

  nav_panel("О программе",
    card(card_body(
      h4("О разработчике"),
      p("ФИО: Давыдов И. А."), p("Группа: ББ-407, СибГУТИ"),
      p("Контакты: davydov604@gmail.com"),
      if (file.exists("www/gargamel.jpg")) img(src = "gargamel.jpg", style = "max-width:200px;border-radius:8px;"),
      h4("Технологии"),
      p("R, Shiny, bslib (оформление), DT (интерактивные таблицы), openxlsx2 (чтение и запись xlsx).")
    )))
)

server <- function(input, output, session) {

  # ---------------- Вкладка «Состав подразделения» ----------------
  staff <- reactiveVal(load_staff())
  observeEvent(staff(), save_staff(staff()), ignoreInit = TRUE)

  output$staff_tbl <- renderDT({
    datatable(staff_view(staff()), rownames = FALSE, selection = "none",
              editable = list(target = "cell"),
              options = dt_opts(scrollX = TRUE, dom = "tip", pageLength = 15, ordering = FALSE,
                             empty = "Список пуст — добавьте сотрудника в форме ниже"))
  })

  observe({                                   # список работающих для формы исключения
    s <- staff(); act <- which(is.na(s$fire))
    updateSelectInput(session, "fire_emp", choices = setNames(as.character(act), s$name[act]))
  })

  observeEvent(input$add_emp, {
    sched <- vapply(seq_along(days_ru), function(i) trimws(input[[paste0("sch_", i)]]), "")
    err <- validate_employee(input$emp_name, input$emp_pos, input$emp_hire, sched, input$emp_vac)
    s <- staff()
    if (is.null(err) && any(s$name == trimws(input$emp_name) & is.na(s$fire)))
      err <- "Сотрудник с таким ФИО уже есть в составе."
    if (!is.null(err)) { showNotification(err, type = "error", duration = 8); return() }
    new <- data.frame(name = trimws(input$emp_name), position = trimws(input$emp_pos),
                      hire = input$emp_hire, fire = as.Date(NA), vacations = trimws(input$emp_vac),
                      stringsAsFactors = FALSE)
    for (i in seq_along(days_ru)) new[[days_ru[i]]] <- norm_day(sched[i])
    staff(rbind(s, new))
    updateTextInput(session, "emp_name", value = "")
    updateTextInput(session, "emp_pos", value = "")
    updateTextInput(session, "emp_vac", value = "")
    showNotification("Сотрудник добавлен.", type = "message")
  })

  observeEvent(input$fire_btn, {
    s <- staff(); i <- suppressWarnings(as.integer(input$fire_emp)); d <- input$fire_date
    if (is.na(i) || i > nrow(s)) { showNotification("Выберите сотрудника.", type = "error"); return() }
    if (is.null(d) || is.na(d))  { showNotification("Укажите последний рабочий день.", type = "error"); return() }
    if (d < s$hire[i]) {
      showNotification("Последний день не может быть раньше даты приёма.", type = "error", duration = 8); return()
    }
    s$fire[i] <- d
    staff(s)
    showNotification(paste0(s$name[i], ": последний рабочий день ", format(d, "%d.%m.%Y"), "."), type = "message")
  })

  observeEvent(input$staff_tbl_cell_edit, {   # правка ячейки в таблице
    info <- input$staff_tbl_cell_edit
    i <- info$row; j <- info$col + 1; v <- trimws(as.character(info$value))
    s <- staff(); err <- NULL
    if (j == 3 || j == 12) {
      err <- "Дату приёма и статус в таблице менять нельзя: статус меняется формой «Исключение из состава»."
    } else if (j == 1) {
      if (!nzchar(v)) err <- "ФИО не может быть пустым." else s$name[i] <- v
    } else if (j == 2) {
      s$position[i] <- v
    } else if (j >= 4 && j <= 10) {
      if (!valid_day_value(v)) err <- "Нужен формат Ч,ММ (8,00; 7,15) либо В." else s[[days_ru[j - 3]]][i] <- norm_day(v)
    } else if (j == 11) {
      pv <- parse_vacations(v, 2024)
      if (!pv$ok) err <- paste0("Отпуска: ", pv$msg) else s$vacations[i] <- v
    }
    if (!is.null(err)) {
      showNotification(err, type = "error", duration = 8)
      replaceData(dataTableProxy("staff_tbl"), staff_view(staff()), rownames = FALSE, resetPaging = FALSE)
    } else staff(s)
  })

  # ---------------- Вкладка «Редактирование и расчёт табеля» ----------------
  cur_tab <- reactiveVal(NULL)      # текущий табель
  check2  <- reactiveVal(NULL)
  period2 <- function(t) paste0("за ", ru_months[t$month], " ", t$year, " г.")

  observeEvent(input$gen2, {
    t <- tryCatch(new_tabel(staff(), as.integer(input$year2), as.integer(input$month2),
                            six_day = input$week2 == "6"),
                  error = function(e) { showNotification(conditionMessage(e), type = "error", duration = 10); NULL })
    if (!is.null(t)) { cur_tab(t); check2(NULL) }
  })

  output$msg2 <- renderUI({
    t <- cur_tab()
    if (is.null(t))
      return(div(class = "alert alert-secondary", "Выберите месяц и нажмите «Сформировать табель по составу»."))
    div(class = "alert alert-info",
        sprintf("Табель %s: сотрудников %d, дней %d, рабочая неделя %s дн.",
                period2(t), length(t$rows), t$n_days, if (t$six_day) "6" else "5"))
  })

  output$tab2_tbl <- renderDT({
    t <- req(cur_tab())
    datatable(tabel_view(t), rownames = FALSE, selection = "none", editable = list(target = "cell"),
              options = dt_opts(scrollX = TRUE, pageLength = 20, ordering = FALSE, dom = "tip"))
  })

  observeEvent(input$tab2_tbl_cell_edit, {            # ручная правка ячейки дня
    t <- req(cur_tab()); info <- input$tab2_tbl_cell_edit
    i <- info$row; j <- info$col + 1; v <- trimws(as.character(info$value)); n <- t$n_days
    k <- (i + 1) %/% 2; is_code <- (i %% 2 == 0); err <- NULL
    if (j < 3 || j > 2 + n) {
      err <- "Править можно только ячейки дней. Итоги заполняются кнопкой «Автозаполнить итоги»."
    } else if (!is_code && nzchar(v) && !valid_hours(v)) {
      err <- "В строке часов нужен формат Ч,ММ (например 8,00 или 7,15)."
    } else {
      r <- t$rows[k] + as.integer(is_code)
      newv <- if (is_code) norm_code(v) else gsub(".", ",", v, fixed = TRUE)
      t$df <- set_cell(t$df, r, t$lay$day_cols[[j - 2]], newv)
      cur_tab(t)
    }
    if (!is.null(err)) {
      showNotification(err, type = "error", duration = 8)
      replaceData(dataTableProxy("tab2_tbl"), tabel_view(t), rownames = FALSE, resetPaging = FALSE)
    }
  })

  observeEvent(input$calc2, { cur_tab(fill_totals(req(cur_tab()))); check2(NULL) })

  observeEvent(input$check2, {
    er <- check_tabel(req(cur_tab()))
    check2(if (is.null(er)) data.frame() else er)
  })
  output$check_msg2 <- renderUI({
    er <- check2(); if (is.null(er)) return(p(class = "text-muted", "Нажмите «Проверить табель»."))
    if (nrow(er) == 0) div(class = "alert alert-success", "Расхождений не найдено.")
    else div(class = "alert alert-danger", sprintf("Найдено расхождений: %d.", nrow(er)))
  })
  output$check_out2 <- renderDT({
    er <- req(check2()); req(nrow(er) > 0)
    datatable(data.frame("Сотрудник" = er$employee, "Поле" = unname(field_labels[er$field]),
                         "В табеле" = er$given, "Должно быть" = er$expected, check.names = FALSE),
              rownames = FALSE, selection = "none", options = dt_opts(dom = "tip"))
  })

  output$dl2_filled <- downloadHandler(
    filename = function() { t <- req(cur_tab()); sprintf("tabel_%d_%02d.xlsx", t$year, t$month) },
    content  = function(file) { t <- fill_totals(req(cur_tab())); export_xlsx(t, file, period_label = period2(t)) })
  output$dl2_marked <- downloadHandler(
    filename = function() { t <- req(cur_tab()); sprintf("tabel_oshibki_%d_%02d.xlsx", t$year, t$month) },
    content  = function(file) { t <- req(cur_tab()); export_xlsx(t, file, errors = check_tabel(t), period_label = period2(t)) })

  observeEvent(input$save2, {                         # сохранить текущий табель в БД
    t <- req(cur_tab())
    existed <- db_save(t)
    db_ver(db_ver() + 1)
    showNotification(sprintf("Табель %s %s%s.", period2(t), if (existed) "перезаписан в БД" else "сохранён в БД",
                             if (any(is.na(vapply(t$rows, function(r) cell(t$df, r, t$lay$first_tot), "")))) " (итоги не заполнены)" else ""),
                     type = "message")
  })

  # ---------------- Вкладка «БД табелей» ----------------
  db_ver <- reactiveVal(0)
  db <- reactive({ db_ver(); db_list() })

  output$db_tbl <- renderDT({
    d <- db()
    shown <- if (is.null(d)) data.frame("Период" = character(), "Сотрудников" = integer(), "Дней" = integer(),
                                        "Итоги" = character(), "Сохранён" = character(), check.names = FALSE)
             else data.frame("Период" = paste(ru_months[d$month], d$year), "Сотрудников" = d$n_emp, "Дней" = d$n_days,
                             "Итоги" = ifelse(d$filled, "заполнены", "не заполнены"),
                             "Сохранён" = format(d$saved, "%d.%m.%Y %H:%M"), check.names = FALSE)
    datatable(shown, rownames = FALSE, selection = "multiple",
              options = dt_opts(dom = "tip", ordering = FALSE,
                             empty = "Сохранённых табелей пока нет — сформируйте табель и нажмите «Сохранить в БД табелей»"))
  })

  selected_tabs <- reactive({
    d <- db(); idx <- input$db_tbl_rows_selected
    req(!is.null(d), length(idx) > 0)
    lapply(d$file[idx], function(f) readRDS(f)$t)
  })

  output$db_view_msg <- renderUI({
    if (length(input$db_tbl_rows_selected) == 1) NULL
    else p(class = "text-muted", "Выберите один табель в списке выше, чтобы просмотреть его.")
  })
  output$db_view <- renderDT({
    req(length(input$db_tbl_rows_selected) == 1)
    datatable(tabel_view(selected_tabs()[[1]]), rownames = FALSE, selection = "none",
              options = dt_opts(scrollX = TRUE, pageLength = 20, ordering = FALSE, dom = "tip"))
  })

  observeEvent(input$del3, {
    n <- length(input$db_tbl_rows_selected)
    if (n == 0) { showNotification("Выберите табели для удаления.", type = "error"); return() }
    showModal(modalDialog(title = "Удалить выбранные табели?", sprintf("Будет удалено табелей: %d.", n),
                          footer = tagList(modalButton("Отмена"),
                                           actionButton("del3_ok", "Удалить", class = "btn-danger"))))
  })
  observeEvent(input$del3_ok, {
    d <- db(); idx <- input$db_tbl_rows_selected
    if (!is.null(d) && length(idx)) file.remove(d$file[idx])
    db_ver(db_ver() + 1); removeModal()
  })

  output$dl3 <- downloadHandler(
    filename = function() {
      d <- db(); idx <- input$db_tbl_rows_selected; req(!is.null(d), length(idx) > 0)
      if (length(idx) == 1) sprintf("tabel_%d_%02d.xlsx", d$year[idx], d$month[idx]) else "tabeli.xlsx"
    },
    content = function(file) {
      tabs <- selected_tabs()
      export_xlsx_multi(tabs, file, vapply(tabs, function(t) period2(t), ""))
    })

  # ---------------- Вкладка «Обработка произвольного табеля» ----------------
  tab <- reactive({
    req(input$file4)
    tryCatch(read_tabel(input$file4$datapath),
             error = function(e) { showNotification(conditionMessage(e), type = "error", duration = 10); NULL })
  })

  observeEvent(tab(), {                      # месяц и год подставляются из шапки файла
    t <- tab()
    if (!is.na(t$month)) updateSelectInput(session, "month4", selected = t$month)
    if (!is.na(t$year))  updateNumericInput(session, "year4", value = t$year)
  })

  calc_res  <- reactiveVal(NULL)
  check_res <- reactiveVal(NULL)
  observeEvent(input$file4, { calc_res(NULL); check_res(NULL) })

  output$msg4 <- renderUI({
    t <- req(tab())
    mism <- t$n_days != days_in_month(input$year4, as.integer(input$month4))
    tagList(
      div(class = "alert alert-info",
          sprintf("Сотрудников: %d. Дней в табеле: %d. Заполнено: %s.", length(t$rows), t$n_days,
                  if (t$half) "первая половина месяца" else "весь месяц")),
      if (mism) div(class = "alert alert-warning",
          sprintf("Выбранный месяц (%s %d) имеет %d дн., а в файле %d.", ru_months[as.integer(input$month4)],
                  input$year4, days_in_month(input$year4, as.integer(input$month4)), t$n_days)),
      if (t$ambiguous > 0) div(class = "alert alert-warning",
          sprintf("Ячеек с одной цифрой минут: %d (например «6.3»). Считаются как 3 минуты; если имелось в виду 6,30 — проверьте вручную.", t$ambiguous))
    )
  })

  output$view4 <- renderDT({
    datatable(tabel_view(req(tab())), rownames = FALSE, selection = "none",
              options = dt_opts(scrollX = TRUE, pageLength = 20, ordering = FALSE, dom = "tip"))
  })

  observeEvent(input$calc4, { calc_res(totals_table(req(tab()))) })
  output$calc_out <- renderDT({
    datatable(req(calc_res()), rownames = FALSE, selection = "none", options = dt_opts(dom = "t", scrollX = TRUE))
  })

  observeEvent(input$check4, {
    er <- check_tabel(req(tab()))
    check_res(if (is.null(er)) data.frame() else er)
  })
  output$check_msg <- renderUI({
    er <- check_res(); if (is.null(er)) return(p(class = "text-muted", "Нажмите «Проверить табель»."))
    if (nrow(er) == 0) div(class = "alert alert-success", "Расхождений не найдено.")
    else div(class = "alert alert-danger", sprintf("Найдено расхождений: %d.", nrow(er)))
  })
  output$check_out <- renderDT({
    er <- req(check_res()); req(nrow(er) > 0)
    lbl <- c(first_time = "Часы 1–15", first_stats = "Дни/коды 1–15",
             total_time = "Часы за месяц", total_stats = "Дни/коды за месяц")
    datatable(data.frame("Сотрудник" = er$employee, "Поле" = unname(lbl[er$field]),
                         "В файле" = er$given, "Должно быть" = er$expected, check.names = FALSE),
              rownames = FALSE, selection = "none", options = dt_opts(dom = "tip"))
  })

  output$dl_filled <- downloadHandler(
    filename = function() paste0("zapolnen_", input$file4$name),
    content  = function(file) write_totals(req(tab()), file))
  output$dl_marked <- downloadHandler(
    filename = function() paste0("oshibki_", input$file4$name),
    content  = function(file) write_marked(req(tab()), file))
}

shinyApp(ui, server)
