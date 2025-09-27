# ------------------------------------------------------------
# IPPT Results for Officers — Shiny App
# ------------------------------------------------------------
# Packages
library(shiny)
library(DT)
library(readxl)
library(writexl)
library(dplyr)
library(stringr)
library(tidyr)
library(ggplot2)
library(plotly)
library(fmsb)      # (kept in deps; unused now but harmless)
library(rlang)

# ------------------------------------------------------------
# Config / Helpers
# ------------------------------------------------------------

# Expected columns (must not change)
EXPECTED_COLS <- c(
  "Officers Name", "Year Age", "Age", "2025 Ippt Status",
  "Ippt FY 2017", "Ippt FY 2018", "Ippt FY 2019", "Ippt FY 2020", "Ippt FY 2021"
)

# Normalise FY result spellings to a fixed set (for 2017–2021 cells)
normalise_fy_result <- function(x) {
  x <- str_trim(as.character(x))
  x <- na_if(x, "")
  x <- str_to_title(x)
  
  # Common typos/variants → canonical
  x <- str_replace_all(x, c(
    "^Sliver$"   = "Silver",
    "^Tranfer$"  = "Transferred",
    "^Transfer$" = "Transferred",
    "^Medical$"  = "Exempted"   # treat 'Medical' as Exempted for FY cells
  ))
  
  allowed <- c("Failed","Passed","Silver","Gold","Transferred","Exempted","Resigned")
  x[!is.na(x) & !x %in% allowed] <- NA
  x
}

# Keep a separate normaliser for the 2025 overall status
normalise_overall_status <- function(x) {
  x0 <- trimws(as.character(x))
  xU <- toupper(x0)
  # Map common variants
  xU <- dplyr::recode(xU,
                      "IPPT/SPFT" = "IPPT/SPFT",
                      "SPFT/IPPT" = "IPPT/SPFT",
                      .default = xU
  )
  # Allowed (case as you want to display)
  allowed <- c("IPPT","SPFT","AAFT","MEDICAL","IPPT/SPFT","EXEMPTED")
  xU[!nzchar(xU)] <- NA
  xU[!is.na(xU) & !xU %in% allowed] <- NA
  # Display with nice casing for MEDICAL/EXEMPTED
  dplyr::recode(xU,
                "MEDICAL" = "Medical",
                "EXEMPTED" = "Exempted",
                .default = xU
  )
}

# Score mapping (kept if you later re-enable radar or derived metrics)
SCORE_MAP <- c("Failed"=1, "Passed"=2, "Silver"=3, "Gold"=4,
               "Transferred"=2, "Exempted"=2, "Resigned"=1)

status_to_score <- function(x) unname(SCORE_MAP[as.character(x)])

# Palette for categorical FY results (heatmap & bar & badges)
STATUS_LEVELS <- c("Failed","Passed","Silver","Gold","Transferred","Exempted","Resigned")
STATUS_COLORS  <- c(
  "Failed"      = "#c62828",
  "Passed"      = "#2e7d32",
  "Silver"      = "#9e9e9e",
  "Gold"        = "#f9a825",
  "Transferred" = "#6d4c41",
  "Exempted"    = "#1565c0",
  "Resigned"    = "#6a1b9a"
)

# Helper to render a colored badge for FY result values
badge_tag <- function(value) {
  val <- as.character(value)
  if (is.na(val) || !nzchar(val) || is.null(STATUS_COLORS[[val]])) {
    return(tags$span(class = "chip chip-na", "NA"))
  }
  tags$span(class = "chip", style = paste0("background:", STATUS_COLORS[[val]], ";"),
            val)
}

# Load a default dataset (bundled with the app or swap path as needed)
load_default_data <- function() {
  # Try to read from an included template if available; fallback: read from working dir
  path_candidates <- c("IPPT Template.xlsx", "Ippt data 30 august.xlsx")
  existing <- path_candidates[file.exists(path_candidates)]
  if (length(existing) == 0) {
    # If nothing found, create a tiny example frame (empty but structured)
    tibble(
      `Officers Name` = character(0),
      `Year Age` = integer(0),
      Age = integer(0),
      `2025 Ippt Status` = character(0),
      `Ippt FY 2017` = character(0),
      `Ippt FY 2018` = character(0),
      `Ippt FY 2019` = character(0),
      `Ippt FY 2020` = character(0),
      `Ippt FY 2021` = character(0)
    )
  } else {
    readxl::read_excel(existing[1])
  }
}

validate_structure <- function(df) {
  identical(colnames(df), EXPECTED_COLS)
}

# --------- Header normalisation + separate 2025 status handling ----------
clean_ippt_df <- function(df) {
  # Standardise incoming column names first
  nm  <- names(df)
  nm  <- gsub("\\s+", " ", trimws(nm))   # collapse multiple spaces
  low <- tolower(nm)
  
  # Canonical map (what the app expects)
  canon <- setNames(EXPECTED_COLS, tolower(EXPECTED_COLS))
  
  # Alternate spellings seen in sheets (case/space insensitive)
  alt_map <- c(
    "ippt fy2017" = "Ippt FY 2017",
    "ippt fy2018" = "Ippt FY 2018",
    "ippt fy2019" = "Ippt FY 2019",
    "ippt fy2020" = "Ippt FY 2020",
    "ippt fy2021" = "Ippt FY 2021",
    "ippt fy 2017" = "Ippt FY 2017",
    "ippt fy 2018" = "Ippt FY 2018",
    "ippt fy 2019" = "Ippt FY 2019",
    "ippt fy 2020" = "Ippt FY 2020",
    "ippt fy 2021" = "Ippt FY 2021",
    "officers name" = "Officers Name",
    "year age" = "Year Age",
    "age" = "Age",
    "2025 ippt status" = "2025 Ippt Status"
  )
  
  new_names <- mapply(function(orig, key) {
    if (key %in% names(canon)) return(canon[[key]])
    if (key %in% names(alt_map)) return(alt_map[[key]])
    orig
  }, orig = nm, key = low, USE.NAMES = FALSE)
  
  names(df) <- new_names
  
  # Ensure correct columns in the expected order; coerce missing cols if needed
  df <- df %>% dplyr::select(any_of(EXPECTED_COLS))
  missing_cols <- setdiff(EXPECTED_COLS, names(df))
  if (length(missing_cols) > 0) {
    for (mc in missing_cols) df[[mc]] <- NA
    df <- df %>% dplyr::select(all_of(EXPECTED_COLS))
  }
  
  # Normalise FY result columns
  fy_cols <- grep("^Ippt FY ", names(df), value = TRUE)
  for (cname in fy_cols) df[[cname]] <- normalise_fy_result(df[[cname]])
  
  # Normalise 2025 overall status SEPARATELY (preserve categories like IPPT/SPFT, AAFT, etc.)
  df[["2025 Ippt Status"]] <- normalise_overall_status(df[["2025 Ippt Status"]])
  
  # Coerce types
  if ("Age" %in% names(df)) suppressWarnings(df$Age <- as.integer(df$Age))
  df
}

# ------------------------------------------------------------
# UI
# ------------------------------------------------------------
ui <- fluidPage(
  tags$head(
    tags$style(HTML(
      "
      .app-title-wrapper { margin-top: 10px; margin-bottom: 8px; display:flex; align-items:center; gap:16px; }
      .app-title-input input { font-size: 22px; font-weight: 700; width: 600px; }
      .app-title { font-size: 28px; font-weight: 800; margin: 0; }
      .above-plot { font-size: 16px; margin-bottom: 6px; font-weight: 600; }
      .note-text { color:#666; font-size: 12px; }

      .card {
        border: 1px solid #e0e0e0;
        border-radius: 12px;
        padding: 18px 20px;
        box-shadow: 0 2px 10px rgba(0,0,0,0.06);
        background: #fff;
        max-width: 900px;
      }
      .kv { display:flex; gap:8px; align-items:center; margin: 4px 0 10px 0; }
      .kv label { width: 180px; font-weight: 700; }
      .chips-grid { display: grid; grid-template-columns: 220px 1fr; row-gap: 10px; align-items:center; }
      .chip {
        display:inline-block; color:#fff; padding:4px 10px; border-radius:9999px;
        font-weight:700; font-size: 14px; letter-spacing: 0.2px;
      }
      .chip-na { background:#bdbdbd; color:#fff; }
      "
    ))
  ),
  
  # Title row (editable text box + live title)
  div(class="app-title-wrapper",
      textInput("app_title_input", NULL, value = "IPPT Results for Officers",
                placeholder = "Enter dashboard title...", width = "600px"),
      uiOutput("app_title_live")
  ),
  
  tabsetPanel(id = "tabs",
              # ---------------- Tab 1: Data Table ----------------
              tabPanel(
                title = "Data Table",
                br(),
                fluidRow(
                  column(6,
                         h4("Template"),
                         div(class="note-text",
                             "Download the template (same structure as the data). You may add rows but ",
                             strong("must not add/remove/rename columns"), "."),
                         downloadButton("download_template", "Download Template (.xlsx)")
                  ),
                  column(6,
                         h4("Upload"),
                         fileInput("upload_file", "Upload Edited Template (.xlsx)", accept = c(".xlsx")),
                         div(class="note-text",
                             "Tip: If your upload has extra/missing columns, it will be rejected.")
                  )
                ),
                hr(),
                h4("Current Data"),
                div(class="note-text", "You can also add a blank row below (columns are fixed)."),
                actionButton("add_row", "Add Blank Row"),
                br(), br(),
                DTOutput("table")
              ),
              
              # ---------------- Tab 2: Officer Details (replaces Radar) ----------------
              tabPanel(
                title = "Officer Details",
                br(),
                fluidRow(
                  column(6,
                         selectizeInput("detail_officer", "Select or type OFFICER NAME:",
                                        choices = NULL, multiple = FALSE,
                                        options = list(placeholder = "Start typing a name..."))
                  )
                ),
                uiOutput("officer_card")
              ),
              
              # ---------------- Tab 3: Bar Chart ----------------
              tabPanel(
                title = "Bar Chart",
                br(),
                fluidRow(
                  column(6,
                         selectizeInput("bar_years", "Choose Year(s):", choices = c("IPPT FY2017","IPPT FY2018","IPPT FY2019","IPPT FY2020","IPPT FY2021"),
                                        multiple = TRUE, selected = c("IPPT FY2017","IPPT FY2018"))
                  )
                ),
                plotlyOutput("bar_plot", height = "520px")
              ),
              
              # ---------------- Tab 4: Interactive Heatmap ----------------
              tabPanel(
                title = "Interactive Heatmap",
                br(),
                fluidRow(
                  column(4,
                         selectizeInput("hm_officers", "Filter by Officer(s):", choices = NULL, multiple = TRUE)
                  ),
                  column(4,
                         sliderInput("hm_age", "Filter by Age:", min = 18, max = 70, value = c(20, 60), step = 1)
                  ),
                  column(4,
                         selectInput("hm_status2025", "Filter by 2025 Status:",
                                     choices = c("All", "IPPT","SPFT","AAFT","Medical","IPPT/SPFT","Exempted"),
                                     selected = "All")
                  )
                ),
                plotlyOutput("heatmap_plot", height = "700px")
              )
  )
)

# ------------------------------------------------------------
# SERVER
# ------------------------------------------------------------
server <- function(input, output, session) {
  
  # Live title mirror
  output$app_title_live <- renderUI({
    h1(class = "app-title", input$app_title_input)
  })
  
  # Base data (start from default, then user can upload)
  data_rv <- reactiveVal({
    clean_ippt_df(load_default_data())
  })
  
  # Update officer choices (where needed) whenever data changes
  observe({
    df <- data_rv()
    officers <- unique(df$`Officers Name`)
    updateSelectInput(session, "hm_officers", choices = officers)
    updateSelectInput(session, "detail_officer", choices = officers)
  })
  
  # Download template (write current data as xlsx)
  output$download_template <- downloadHandler(
    filename = function() paste0("IPPT_Template_", format(Sys.time(), "%Y%m%d_%H%M"), ".xlsx"),
    content = function(file) {
      writexl::write_xlsx(data_rv(), path = file)
    }
  )
  
  # Upload handling (must match expected columns exactly)
  observeEvent(input$upload_file, {
    req(input$upload_file)
    df_try <- try(readxl::read_excel(input$upload_file$datapath), silent = TRUE)
    if (inherits(df_try, "try-error")) {
      showNotification("Could not read the uploaded file. Please upload a valid .xlsx template.", type="error")
      return()
    }
    df_try <- clean_ippt_df(df_try)
    if (!validate_structure(df_try)) {
      showNotification("Upload rejected: column structure does not match the template. Do not add/remove/rename columns.", type="error", duration = 7)
      return()
    }
    data_rv(df_try)
    showNotification("Upload successful. Data refreshed.", type="message")
  })
  
  # Add blank row (columns fixed)
  observeEvent(input$add_row, {
    df <- data_rv()
    blank <- as.list(rep(NA, length(EXPECTED_COLS)))
    names(blank) <- EXPECTED_COLS
    blank[["Age"]] <- NA_integer_
    df2 <- bind_rows(df, as_tibble(blank))
    data_rv(df2)
  })
  
  # Data table (view only; structure locked)
  output$table <- renderDT({
    datatable(
      data_rv(),
      rownames = FALSE,
      extensions = c("Buttons","Scroller"),
      options = list(
        dom = "Bfrtip",
        buttons = c("copy","csv","excel"),
        scrollX = TRUE,
        deferRender = TRUE,
        scroller = TRUE,
        pageLength = 25
      )
    )
  })
  
  # ---------------- Officer Details Card ----------------
  output$officer_card <- renderUI({
    df <- data_rv()
    req(nrow(df) > 0)
    
    # pick first officer by default if none selected yet
    officer_name <- input$detail_officer
    if (is.null(officer_name) || officer_name == "") {
      officer_name <- df$`Officers Name`[1]
    }
    
    row <- df %>% dplyr::filter(`Officers Name` == officer_name) %>% dplyr::slice(1)
    validate(need(nrow(row) == 1, "Please select an OFFICER NAME."))
    
    status2025 <- row$`2025 Ippt Status`[1]
    
    # FY chips
    fy2017 <- badge_tag(row$`Ippt FY 2017`[1])
    fy2018 <- badge_tag(row$`Ippt FY 2018`[1])
    fy2019 <- badge_tag(row$`Ippt FY 2019`[1])
    fy2020 <- badge_tag(row$`Ippt FY 2020`[1])
    fy2021 <- badge_tag(row$`Ippt FY 2021`[1])
    
    tags$div(class="card",
             tags$div(class="kv",
                      tags$label("OFFICER NAME :"), tags$div(tags$strong(officer_name))
             ),
             tags$div(class="kv",
                      tags$label("IPPT STATUS (2025) :"),
                      tags$div(tags$strong(ifelse(is.na(status2025) | !nzchar(status2025), "—", status2025)))
             ),
             tags$hr(),
             tags$div(class="chips-grid",
                      tags$div(tags$strong("IPPT FY2017")), tags$div(fy2017),
                      tags$div(tags$strong("IPPT FY2018")), tags$div(fy2018),
                      tags$div(tags$strong("IPPT FY2019")), tags$div(fy2019),
                      tags$div(tags$strong("IPPT FY2020")), tags$div(fy2020),
                      tags$div(tags$strong("IPPT FY2021")), tags$div(fy2021)
             )
    )
  })
  
  # ---------------- Bar Chart ----------------
  output$bar_plot <- renderPlotly({
    df <- data_rv()
    req(nrow(df) > 0)
    yrs <- input$bar_years
    validate(need(length(yrs) >= 1, "Choose at least one year."))
    
    # Map UI labels to column names
    label_to_col <- c(
      "IPPT FY2017"="Ippt FY 2017", "IPPT FY2018"="Ippt FY 2018", "IPPT FY2019"="Ippt FY 2019",
      "IPPT FY2020"="Ippt FY 2020", "IPPT FY2021"="Ippt FY 2021"
    )
    use_cols <- label_to_col[yrs]
    long <- df %>%
      select(all_of(use_cols)) %>%
      pivot_longer(everything(), names_to = "Year", values_to = "Result") %>%
      mutate(Year = str_replace(Year, "Ippt FY ", "FY"),
             Result = factor(normalise_fy_result(Result), levels = STATUS_LEVELS))
    
    counts <- long %>%
      group_by(Year, Result) %>%
      summarise(n = n(), .groups = "drop")
    
    p <- ggplot(counts, aes(x = Result, y = n, fill = Result)) +
      geom_col() +
      facet_wrap(~ Year, nrow = 1, scales = "free_y") +
      scale_fill_manual(values = STATUS_COLORS, drop = FALSE) +
      labs(x = "Result", y = "Count", title = "Distribution of IPPT Results by Year") +
      theme_minimal(base_size = 13) +
      theme(legend.position = "none",
            axis.text.x = element_text(angle = 30, hjust = 1))
    
    ggplotly(p)
  })
  
  # ---------------- Interactive Heatmap ----------------
  output$heatmap_plot <- renderPlotly({
    df <- data_rv()
    req(nrow(df) > 0)
    
    # Filters
    if (!is.null(input$hm_officers) && length(input$hm_officers) > 0) {
      df <- df %>% filter(`Officers Name` %in% input$hm_officers)
    }
    df <- df %>% filter(is.na(Age) | (Age >= input$hm_age[1] & Age <= input$hm_age[2]))
    if (!is.null(input$hm_status2025) && input$hm_status2025 != "All") {
      df <- df %>% filter(`2025 Ippt Status` == input$hm_status2025)
    }
    
    validate(need(nrow(df) > 0, "No rows after filters."))
    
    hm_long <- df %>%
      select(`Officers Name`, `Ippt FY 2017`, `Ippt FY 2018`, `Ippt FY 2019`, `Ippt FY 2020`, `Ippt FY 2021`) %>%
      pivot_longer(-`Officers Name`, names_to = "Year", values_to = "Result") %>%
      mutate(
        Year = str_replace(Year, "Ippt FY ", "FY"),
        Result = factor(normalise_fy_result(Result), levels = STATUS_LEVELS)
      )
    
    # To keep officer order stable/alphabetical
    hm_long$`Officers Name` <- factor(hm_long$`Officers Name`, levels = sort(unique(hm_long$`Officers Name`)))
    
    p <- ggplot(hm_long, aes(x = Year, y = `Officers Name`, fill = Result, text = paste0(
      "Officer: ", `Officers Name`, "<br>",
      "Year: ", Year, "<br>",
      "Result: ", ifelse(is.na(Result), "NA", as.character(Result))
    ))) +
      geom_tile(color = "white") +
      scale_fill_manual(values = STATUS_COLORS, drop = FALSE, na.value = "grey90") +
      labs(x = NULL, y = NULL, title = "IPPT Results Heatmap (2017–2021)") +
      theme_minimal(base_size = 13) +
      theme(panel.grid = element_blank(),
            axis.text.x = element_text(size = 12),
            axis.text.y = element_text(size = 11))
    
    ggplotly(p, tooltip = "text")
  })
}

shinyApp(ui, server)
