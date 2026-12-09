#*############################################################################################

## TITLE: TPERP Interpretive Contacts Data Entry & Summary Dashboard
## AUTHOR: T. Katayama
## DATE CREATED: Dec 2026
## LAST MODIFIED: Dec 2026

## PURPOSE: Enter volunteer interpretive-contact counts from paper data sheets, append them
##          to a master Excel workbook, and keep Monthly / Quarterly / Yearly summary tabs
##          up to date.

#*############################################################################################
# Run this script from the main project folder (open the .Rproj, or setwd() to the folder that
# contains this script) so the "data/..." paths below resolve.
getwd()
#setwd("C:/Users/<you>/Documents/Projects/R/TPERP-Interpretive-Contacts-Data-Entry")

library(shiny)
library(openxlsx)

#*############################################################################################
# SETTINGS -- edit here
#*############################################################################################

DATA_DIR       <- "data"
MASTER_FILE    <- file.path(DATA_DIR, "TPERP_Interpretive_Contacts_Master.xlsx")
VOLUNTEER_FILE <- file.path(DATA_DIR, "TPERP_VIP_Name_List.xlsx")  # first column = names

# Count columns on the paper data sheet, in order. Add/remove/rename here and the input
# boxes, Excel columns and summaries all follow.
COUNT_COLUMNS <- c("Rover", "Table", "Zone 1", "Zone 1/2", "Zone 2", "Zone 2/3")

# FALSE = calendar quarters/years (Q1 = Jan-Mar).
# TRUE  = federal fiscal year (FY starts Oct 1; Q1 = Oct-Dec, FY2027 = Oct 2026 - Sep 2027).
USE_FISCAL_YEAR <- FALSE

NAME_COL  <- "Full Name (Last Name, First Name)"
DATE_COL  <- "Date"
TOTAL_COL <- "Total Contacts"
STAMP_COL <- "Entered On"
DATA_COLUMNS <- c(NAME_COL, DATE_COL, COUNT_COLUMNS, TOTAL_COL, STAMP_COL)

#*############################################################################################
# HELPER FUNCTIONS
#*############################################################################################

if (!dir.exists(DATA_DIR)) dir.create(DATA_DIR)

# Serve the www/ folder (background image) at /assets, however the script is launched
BACKGROUND_IMAGE   <- "background_ducks.webp"   # file inside www/
BACKGROUND_OPACITY <- 0.15                      # 0 = invisible, 1 = fully opaque
if (dir.exists("www")) addResourcePath("assets", normalizePath("www"))

# Turn a column label like "Zone 1/2" into a safe Shiny input id ("cnt_Zone_1_2")
count_id <- function(col) paste0("cnt_", gsub("[^A-Za-z0-9]+", "_", col))

empty_data <- function() {
  df <- data.frame(matrix(nrow = 0, ncol = length(DATA_COLUMNS)), check.names = FALSE)
  names(df) <- DATA_COLUMNS
  df[[NAME_COL]]  <- character()
  df[[DATE_COL]]  <- as.Date(character())
  for (col in c(COUNT_COLUMNS, TOTAL_COL)) df[[col]] <- numeric()
  df[[STAMP_COL]] <- character()
  df
}

# Excel dates can come back as Date, numeric serials, or text -- normalise to Date
as_date_any <- function(x) {
  if (inherits(x, "Date")) return(x)
  if (is.numeric(x)) return(as.Date(x, origin = "1899-12-30"))
  x <- as.character(x)
  out <- as.Date(x, format = "%Y-%m-%d")
  miss <- is.na(out) & !is.na(x)
  out[miss] <- as.Date(x[miss], format = "%m/%d/%Y")
  miss <- is.na(out) & grepl("^[0-9.]+$", x)
  out[miss] <- as.Date(as.numeric(x[miss]), origin = "1899-12-30")
  out
}

load_volunteers <- function() {
  path <- VOLUNTEER_FILE
  if (!file.exists(path)) {
    # Fall back to any "*Name_List*.xlsx" in the data folder (e.g. a re-dated export)
    hits <- list.files(DATA_DIR, pattern = "Name_List.*\\.xlsx$", full.names = TRUE,
                       ignore.case = TRUE)
    hits <- hits[!grepl("^~\\$", basename(hits))]   # skip Excel lock files
    if (length(hits) == 0) return(character())
    path <- hits[which.max(file.mtime(hits))]
  }
  raw <- read.xlsx(path, sheet = 1, colNames = FALSE)
  names_vec <- trimws(as.character(raw[[1]]))
  names_vec <- names_vec[!is.na(names_vec) & names_vec != "" &
                           !tolower(names_vec) %in% c("volunteer", "volunteers", "name", "full name")]
  sort(unique(names_vec))
}

load_master <- function() {
  if (!file.exists(MASTER_FILE)) return(empty_data())
  df <- read.xlsx(MASTER_FILE, sheet = "Data", detectDates = TRUE,
                  check.names = FALSE, sep.names = " ")
  if (is.null(df) || nrow(df) == 0) return(empty_data())
  for (col in setdiff(DATA_COLUMNS, names(df))) df[[col]] <- NA   # tolerate new columns
  df <- df[, DATA_COLUMNS]
  df[[NAME_COL]] <- as.character(df[[NAME_COL]])
  df[[DATE_COL]] <- as_date_any(df[[DATE_COL]])
  for (col in COUNT_COLUMNS) df[[col]] <- suppressWarnings(as.numeric(df[[col]]))
  df[[TOTAL_COL]] <- rowSums(df[COUNT_COLUMNS], na.rm = TRUE)
  df[[STAMP_COL]] <- as.character(df[[STAMP_COL]])
  df
}

# Add Month / Quarter / Year period labels used for grouping
add_periods <- function(df) {
  d   <- df[[DATE_COL]]
  yr  <- as.integer(format(d, "%Y"))
  mon <- as.integer(format(d, "%m"))
  if (USE_FISCAL_YEAR) {
    fy <- ifelse(mon >= 10, yr + 1L, yr)
    fq <- ((mon - 10) %% 12) %/% 3 + 1
    df$.Year    <- paste0("FY", fy)
    df$.Quarter <- paste0("FY", fy, " Q", fq)
  } else {
    df$.Year    <- as.character(yr)
    df$.Quarter <- paste0(yr, " Q", (mon - 1) %/% 3 + 1)
  }
  df$.MonthKey <- format(d, "%Y-%m")
  df
}

# Totals per period: number of entries, unique volunteers, and each count column summed
summarise_by <- function(df, period_col, label) {
  if (nrow(df) == 0) return(data.frame(Message = "No data yet"))
  df <- add_periods(df)
  groups  <- split(df, df[[period_col]])
  rows <- lapply(names(groups), function(g) {
    sub <- groups[[g]]
    out <- data.frame(Period = g,
                      Entries = nrow(sub),
                      Volunteers = length(unique(sub[[NAME_COL]])),
                      check.names = FALSE, stringsAsFactors = FALSE)
    for (col in c(COUNT_COLUMNS, TOTAL_COL)) out[[col]] <- as.integer(round(sum(sub[[col]], na.rm = TRUE)))
    out
  })
  out <- do.call(rbind, rows)
  out <- out[order(out$Period, decreasing = TRUE), , drop = FALSE]  # newest first
  if (period_col == ".MonthKey") {
    out$Period <- format(as.Date(paste0(out$Period, "-01")), "%B %Y")
  }
  names(out)[1] <- label
  rownames(out) <- NULL
  out
}

monthly_summary   <- function(df) summarise_by(df, ".MonthKey", "Month")
quarterly_summary <- function(df) summarise_by(df, ".Quarter",  "Quarter")
yearly_summary    <- function(df) summarise_by(df, ".Year",     "Year")

# Totals per volunteer per year (handy for recognition / hours reports)
volunteer_summary <- function(df) {
  if (nrow(df) == 0) return(data.frame(Message = "No data yet"))
  df <- add_periods(df)
  key <- paste(df$.Year, df[[NAME_COL]], sep = "\r")
  groups <- split(df, key)
  rows <- lapply(groups, function(sub) {
    out <- data.frame(Year = sub$.Year[1], Volunteer = sub[[NAME_COL]][1],
                      Entries = nrow(sub), check.names = FALSE, stringsAsFactors = FALSE)
    for (col in c(COUNT_COLUMNS, TOTAL_COL)) out[[col]] <- as.integer(round(sum(sub[[col]], na.rm = TRUE)))
    out
  })
  out <- do.call(rbind, rows)
  out <- out[order(-xtfrm(out$Year), out$Volunteer), , drop = FALSE]
  rownames(out) <- NULL
  out
}

# Write the whole workbook. Writes to a temp file first, then replaces the master, so a
# failure (e.g. the file is open in Excel) never leaves a half-written master behind.
save_master <- function(df) {
  df <- df[order(df[[DATE_COL]], df[[STAMP_COL]]), , drop = FALSE]
  wb <- createWorkbook()
  hdr <- createStyle(textDecoration = "bold", fgFill = "#DDEBF7", border = "bottom")
  sheets <- list(
    Data              = df,
    Monthly_Summary   = monthly_summary(df),
    Quarterly_Summary = quarterly_summary(df),
    Yearly_Summary    = yearly_summary(df),
    Volunteer_Summary = volunteer_summary(df)
  )
  for (nm in names(sheets)) {
    addWorksheet(wb, nm)
    writeData(wb, nm, sheets[[nm]], headerStyle = hdr)
    freezePane(wb, nm, firstRow = TRUE)
    setColWidths(wb, nm, cols = seq_along(sheets[[nm]]), widths = "auto")
  }
  addStyle(wb, "Data", createStyle(numFmt = "mm/dd/yyyy"),
           rows = seq_len(nrow(df)) + 1, cols = which(names(df) == DATE_COL), gridExpand = TRUE)

  tmp <- tempfile(fileext = ".xlsx", tmpdir = DATA_DIR)
  on.exit(if (file.exists(tmp)) file.remove(tmp), add = TRUE)
  saveWorkbook(wb, tmp, overwrite = TRUE)
  if (file.exists(MASTER_FILE) && !file.remove(MASTER_FILE)) {
    stop("Could not overwrite the master Excel file. Is it open in Excel? Close it and try again.")
  }
  if (!file.rename(tmp, MASTER_FILE)) stop("Could not write the master Excel file.")
  invisible(df)
}

# Format a data frame for on-screen display (dates as mm/dd/yyyy)
display_df <- function(df) {
  if (nrow(df) == 0) return(data.frame(Message = "No entries yet"))
  if (DATE_COL %in% names(df)) df[[DATE_COL]] <- format(df[[DATE_COL]], "%m/%d/%Y")
  for (col in intersect(c(COUNT_COLUMNS, TOTAL_COL), names(df))) {
    df[[col]] <- as.integer(round(df[[col]]))
  }
  df
}

#*############################################################################################
# UI
#*############################################################################################

count_inputs <- lapply(COUNT_COLUMNS, function(col) {
  div(class = "count-box",
      numericInput(count_id(col), paste0(col, ":"), value = NA, min = 0, step = 1))
})

ui <- fluidPage(
  tags$head(tags$style(HTML(paste0("
    body::before {
      content: ''; position: fixed; inset: 0; z-index: -1; pointer-events: none;
      background: url('assets/", BACKGROUND_IMAGE, "') center center / contain no-repeat;
      opacity: ", BACKGROUND_OPACITY, ";
    }
    body { background-color: #ffffff; }
    .well { background-color: rgba(245, 245, 245, 0.85); }
    .count-box { display: inline-block; width: 31%; margin-right: 1%; vertical-align: top; }
    .count-box .form-group { margin-bottom: 8px; }
    #status { font-weight: bold; font-size: 15px; }
    .status-ok { color: #2e7d32; } .status-warn { color: #b26a00; } .status-err { color: #c62828; }
    .selectize-dropdown-content { max-height: 320px; }
  "))),
  # After each submit, jump the cursor back to the name box for the next paper row
  tags$script(HTML("
    Shiny.addCustomMessageHandler('focusName', function(x) {
      setTimeout(function() {
        var s = $('#volunteer')[0];
        if (s && s.selectize) { s.selectize.focus(); }
      }, 150);
    });
  "))),

  titlePanel("TPERP Interpretive Contacts Data Entry"),

  sidebarLayout(
    sidebarPanel(
      width = 4,
      selectizeInput(
        "volunteer", "Full Name (Last Name, First Name):",
        choices = NULL,
        options = list(
          placeholder = "Start typing a last or first name...",
          searchField = "label",
          searchConjunction = "and",   # "smi jo" matches "Smith, John"
          maxOptions = 200,
          openOnFocus = TRUE,
          selectOnTab = TRUE
        )
      ),
      helpText("Type any part of a first or last name, then press Enter/Tab to pick it."),

      dateInput("date", "Date:", value = Sys.Date(), format = "mm/dd/yyyy"),
      helpText("The date stays set between entries so a whole sheet can be entered quickly."),

      tags$label("Contact Counts (blank = 0):"),
      div(count_inputs),
      htmlOutput("runningTotal"),
      br(),

      actionButton("submit", "Submit Entry", class = "btn-primary", icon = icon("check")),
      actionButton("clear",  "Clear Form", icon = icon("eraser")),
      br(), br(),
      actionButton("removeLast", "Delete Last Row", class = "btn-danger", icon = icon("trash"))
    ),

    mainPanel(
      width = 8,
      uiOutput("status"),
      tabsetPanel(
        id = "tabs",
        tabPanel("Data Entry",
                 h4("Last 5 Entries in Master File (newest first):"),
                 tableOutput("recentTable"),
                 hr(),
                 h4("Entered This Session (newest first):"),
                 tableOutput("sessionTable")),
        tabPanel("Monthly Summary",   br(), tableOutput("monthlyTable")),
        tabPanel("Quarterly Summary",
                 br(),
                 helpText(if (USE_FISCAL_YEAR) "Federal fiscal quarters (Q1 = Oct-Dec)."
                          else "Calendar quarters (Q1 = Jan-Mar)."),
                 tableOutput("quarterlyTable")),
        tabPanel("Yearly Summary",    br(), tableOutput("yearlyTable")),
        tabPanel("Volunteer Summary",
                 br(),
                 selectizeInput("volFilter", "Show volunteer:", choices = NULL,
                                options = list(placeholder = "All volunteers")),
                 tableOutput("volunteerTable")),
        tabPanel("All Data",          br(), tableOutput("allTable"))
      )
    )
  )
)

#*############################################################################################
# SERVER
#*############################################################################################

server <- function(input, output, session) {

  volunteers <- load_volunteers()
  data       <- reactiveVal(load_master())
  session_n  <- reactiveVal(0)           # rows added during this session
  status     <- reactiveVal(list(msg = "", cls = "status-ok"))

  set_status <- function(msg, cls = "status-ok") status(list(msg = msg, cls = cls))

  updateSelectizeInput(session, "volunteer", choices = c("", volunteers),
                       selected = "", server = FALSE)
  updateSelectizeInput(session, "volFilter", choices = c("", volunteers), selected = "")

  if (length(volunteers) == 0) {
    set_status(paste0("No volunteer name list found. Put the name list Excel file at '",
                      VOLUNTEER_FILE, "' and restart the app."), "status-err")
  } else {
    set_status(sprintf("Loaded %d volunteers and %d existing entries.",
                       length(volunteers), nrow(isolate(data()))))
  }

  output$status <- renderUI({
    s <- status()
    div(id = "status", class = s$cls, s$msg)
  })

  count_values <- reactive({
    vals <- vapply(COUNT_COLUMNS, function(col) {
      v <- input[[count_id(col)]]
      if (is.null(v) || is.na(v)) 0 else v
    }, numeric(1))
    vals
  })

  output$runningTotal <- renderUI({
    tags$b(paste("Total Contacts:", sum(count_values())))
  })

  reset_form <- function(keep_date = TRUE) {
    updateSelectizeInput(session, "volunteer", selected = "")
    for (col in COUNT_COLUMNS) updateNumericInput(session, count_id(col), value = NA)
    if (!keep_date) updateDateInput(session, "date", value = Sys.Date())
    session$sendCustomMessage("focusName", TRUE)
  }

  # ---- Submit -------------------------------------------------------------------------------
  observeEvent(input$submit, {
    vals <- count_values()

    if (is.null(input$volunteer) || input$volunteer == "") {
      return(set_status("Submission blocked: select a volunteer name.", "status-err"))
    }
    entry_date <- tryCatch(as.Date(input$date), error = function(e) as.Date(NA))
    if (length(entry_date) == 0 || is.na(entry_date)) {
      return(set_status("Submission blocked: enter a valid date.", "status-err"))
    }
    if (entry_date > Sys.Date()) {
      return(set_status("Submission blocked: the date is in the future.", "status-err"))
    }
    if (any(vals < 0) || any(vals != round(vals))) {
      return(set_status("Submission blocked: counts must be whole numbers, 0 or greater.",
                        "status-err"))
    }
    if (sum(vals) == 0) {
      return(set_status("Submission blocked: all counts are 0 / blank. Enter at least one count.",
                        "status-err"))
    }

    new_row <- empty_data()[1, ]
    new_row[[NAME_COL]]  <- input$volunteer
    new_row[[DATE_COL]]  <- entry_date
    for (col in COUNT_COLUMNS) new_row[[col]] <- vals[[col]]
    new_row[[TOTAL_COL]] <- sum(vals)
    new_row[[STAMP_COL]] <- format(Sys.time(), "%Y-%m-%d %H:%M:%S")

    current <- data()
    dup <- any(current[[NAME_COL]] == input$volunteer & current[[DATE_COL]] == entry_date,
               na.rm = TRUE)
    updated <- rbind(current, new_row)

    tryCatch({
      updated <- save_master(updated)     # only update the app once the file saved OK
      data(updated)
      session_n(session_n() + 1)
      msg <- sprintf("Saved: %s, %s, %d contacts.", input$volunteer,
                     format(entry_date, "%m/%d/%Y"), as.integer(sum(vals)))
      if (dup) {
        set_status(paste(msg, "NOTE: this volunteer already had an entry on this date --",
                         "check it isn't a duplicate (use Delete Last Row if it is)."),
                   "status-warn")
      } else {
        set_status(msg)
      }
      reset_form(keep_date = TRUE)
    }, error = function(e) {
      set_status(paste("NOT SAVED:", conditionMessage(e)), "status-err")
    })
  })

  observeEvent(input$clear, {
    reset_form(keep_date = TRUE)
    set_status("Form cleared.")
  })

  # ---- Delete last row (with confirmation) ---------------------------------------------------
  # "Last row" = the most recently entered row (by Entered On time stamp).
  last_row_index <- function(df) {
    if (nrow(df) == 0) return(NA_integer_)
    stamps <- df[[STAMP_COL]]
    stamps[is.na(stamps)] <- ""
    which(stamps == max(stamps))[sum(stamps == max(stamps))]
  }

  observeEvent(input$removeLast, {
    df <- data()
    if (nrow(df) == 0) return(set_status("No entries to delete.", "status-warn"))
    i <- last_row_index(df)
    showModal(modalDialog(
      title = "Delete this row?",
      p("This permanently removes the most recently entered row from the master Excel file:"),
      tableOutput("toDelete"),
      footer = tagList(modalButton("Cancel"),
                       actionButton("confirmDelete", "Delete", class = "btn-danger")),
      easyClose = TRUE
    ))
    output$toDelete <- renderTable(display_df(df[i, , drop = FALSE]), rownames = FALSE)
  })

  observeEvent(input$confirmDelete, {
    removeModal()
    df <- data()
    if (nrow(df) == 0) return(set_status("No entries to delete.", "status-warn"))
    i <- last_row_index(df)
    gone <- df[i, ]
    updated <- df[-i, , drop = FALSE]
    tryCatch({
      updated <- save_master(updated)
      data(updated)
      if (session_n() > 0) session_n(session_n() - 1)
      set_status(sprintf("Deleted: %s, %s, %d contacts.", gone[[NAME_COL]],
                         format(gone[[DATE_COL]], "%m/%d/%Y"), as.integer(gone[[TOTAL_COL]])),
                 "status-warn")
    }, error = function(e) {
      set_status(paste("NOT DELETED:", conditionMessage(e)), "status-err")
    })
  })

  # ---- Tables -------------------------------------------------------------------------------
  newest_first <- function(df) {
    stamps <- df[[STAMP_COL]]; stamps[is.na(stamps)] <- ""
    df[order(stamps, seq_len(nrow(df)), decreasing = TRUE), , drop = FALSE]
  }

  output$recentTable <- renderTable({
    display_df(head(newest_first(data()), 5))
  }, rownames = FALSE, striped = TRUE)

  output$sessionTable <- renderTable({
    n <- session_n()
    if (n == 0) return(data.frame(Message = "Nothing entered yet this session"))
    display_df(head(newest_first(data()), n))
  }, rownames = FALSE, striped = TRUE)

  output$monthlyTable   <- renderTable(monthly_summary(data()),   rownames = FALSE, striped = TRUE)
  output$quarterlyTable <- renderTable(quarterly_summary(data()), rownames = FALSE, striped = TRUE)
  output$yearlyTable    <- renderTable(yearly_summary(data()),    rownames = FALSE, striped = TRUE)

  output$volunteerTable <- renderTable({
    out <- volunteer_summary(data())
    if (!is.null(input$volFilter) && input$volFilter != "" && "Volunteer" %in% names(out)) {
      out <- out[out$Volunteer == input$volFilter, , drop = FALSE]
      if (nrow(out) == 0) return(data.frame(Message = "No entries for this volunteer yet"))
    }
    out
  }, rownames = FALSE, striped = TRUE)

  output$allTable <- renderTable(display_df(newest_first(data())), rownames = FALSE, striped = TRUE)
}

# Run application
shinyApp(ui = ui, server = server)
