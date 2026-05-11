################################################################################
#  MASI 20 — Macro Data Fetcher                                                #
#  Fetches: Brent (CL=F), VIX (^VIX), S&P 500 (^GSPC),                       #
#           US 30-Year Yield (^TYX), Nikkei 225 (^N225)                        #
#  Output : macro_data.csv  (written to the prediction folder)                 #
#  Author : Omar B. / MASI 20 Pipeline v3                                      #
################################################################################

# ── 0. Dependencies ────────────────────────────────────────────────────────────
if (!requireNamespace("quantmod", quietly = TRUE)) install.packages("quantmod")
if (!requireNamespace("xts",      quietly = TRUE)) install.packages("xts")
if (!requireNamespace("zoo",      quietly = TRUE)) install.packages("zoo")

library(quantmod)
library(xts)
library(zoo)

# ── 1. Configuration ───────────────────────────────────────────────────────────
OUT_DIR    <- "C:/Users/omarb/Downloads/prediction"
OUT_FILE   <- file.path(OUT_DIR, "macro_data.csv")

START_DATE <- "2019-01-01"          # adjust to match your MASI 20 history
END_DATE   <- Sys.Date()

TICKERS <- c(
  Brent   = "CL=F",    # Brent Crude Futures (front-month)
  VIX     = "^VIX",    # CBOE Volatility Index
  SP500   = "^GSPC",   # S&P 500
  US_30Y  = "^TYX",    # US 30-Year Treasury Yield (x10 = bp)
  Nikkei  = "^N225"    # Nikkei 225  <- Time-Zone Alpha feature
)

# ── 2. Helper — safe single-ticker download ────────────────────────────────────
safe_getSymbols <- function(ticker, from, to) {
  tryCatch({
    raw <- getSymbols(
      ticker,
      src          = "yahoo",
      from         = from,
      to           = to,
      auto.assign  = FALSE,   # CRITICAL: never pollute global env
      return.class = "xts"
    )
    # Keep only the Adjusted Close (col 6) or Close (col 4) as fallback
    adj_col <- paste0(gsub("[^A-Za-z0-9]", ".", ticker), ".Adjusted")
    cls_col <- paste0(gsub("[^A-Za-z0-9]", ".", ticker), ".Close")

    if (adj_col %in% colnames(raw)) {
      out <- raw[, adj_col]
    } else if (cls_col %in% colnames(raw)) {
      out <- raw[, cls_col]
    } else {
      out <- raw[, ncol(raw)]   # last column as last resort
    }

    colnames(out) <- ticker
    message(sprintf("  [OK]  %-10s -- %d rows", ticker, nrow(out)))
    return(out)

  }, error = function(e) {
    warning(sprintf("  [FAIL] %s : %s", ticker, conditionMessage(e)))
    return(NULL)
  })
}

# ── 3. Download all tickers ────────────────────────────────────────────────────
message("\n-- Downloading macro series -----------------------------------------------")

series_list <- vector("list", length(TICKERS))
names(series_list) <- names(TICKERS)

for (nm in names(TICKERS)) {
  series_list[[nm]] <- safe_getSymbols(TICKERS[nm], from = START_DATE, to = END_DATE)
  Sys.sleep(0.4)   # polite pause -- avoids Yahoo rate-limit (429)
}

# Drop any failed downloads
series_list <- Filter(Negate(is.null), series_list)

if (length(series_list) == 0) stop("All downloads failed. Check internet / ticker symbols.")

# ── 4. Merge on trading-day intersection ───────────────────────────────────────
message("\n-- Merging on common trading days ------------------------------------------")

merged_xts <- Reduce(function(a, b) merge(a, b, join = "inner"), series_list)

# Rename columns to friendly names (Brent, VIX, SP500, US_30Y, Nikkei)
colnames(merged_xts) <- names(series_list)

message(sprintf("  Merged shape: %d rows x %d cols", nrow(merged_xts), ncol(merged_xts)))
message(sprintf("  Date range  : %s -> %s",
                format(start(merged_xts)), format(end(merged_xts))))

# ── 5. Forward-fill any remaining NA gaps (weekends already removed by 'inner')
merged_xts <- na.locf(merged_xts, na.rm = TRUE)

# ── 6. Convert to data.frame and write CSV ─────────────────────────────────────
message("\n-- Writing output ----------------------------------------------------------")

df_out <- data.frame(
  Date = as.Date(index(merged_xts)),
  coredata(merged_xts),
  stringsAsFactors = FALSE
)

# Enforce correct column order expected by the Python pipeline
df_out <- df_out[, c("Date", "Brent", "VIX", "SP500", "US_30Y", "Nikkei")]

if (!dir.exists(OUT_DIR)) dir.create(OUT_DIR, recursive = TRUE)

write.csv(df_out, file = OUT_FILE, row.names = FALSE, quote = FALSE)

message(sprintf("  Saved -> %s", OUT_FILE))
message(sprintf("  Rows  : %d", nrow(df_out)))
message(sprintf("  Cols  : %s", paste(colnames(df_out), collapse = ", ")))

# ── 7. Quick sanity preview ────────────────────────────────────────────────────
message("\n-- Last 5 rows -------------------------------------------------------------")
print(tail(df_out, 5))

message("\n-- NA summary --------------------------------------------------------------")
print(colSums(is.na(df_out)))

message("\nDone. Run the Python pipeline next.\n")
