import pandas as pd
import yfinance as yf
from openpyxl import Workbook
from openpyxl.chart import LineChart, Reference
from openpyxl.utils.dataframe import dataframe_to_rows
import numpy as np
import os

root_folder = r"C:\Users\user\Downloads\kpi"
timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
file_path = rf"{root_folder}\ETF_analysis_{timestamp}.xlsx"

tickers = [
    'SPY', 'VOO', 'QQQ', 'TQQQ','IWM','IVV','XLF','XRT','XOP','XBI','XME',
    'SCHG','VUG','IVW','VOOG','IWY','MGK','IWF','SPYG','NULG',
    'EWZ','INDA','VNM','ENZL','FXI','EWH'
]

start_date = '1900-01-01'
end_date = '2025-09-21'

# --- Download adjusted close data ---
df = yf.download(tickers, start=start_date, end=end_date, interval='1d', auto_adjust=True)

# --- Use Close only ---
if isinstance(df.columns, pd.MultiIndex):
    df = df["Close"]
else:
    df = df[["Close"]]

# --- Daily returns for vol ---
daily_returns = df.pct_change()

# --- Resample to month-end ---
monthly_prices = df.resample('M').last()
monthly_returns = monthly_prices.pct_change()

wb = Workbook()
ws_charts = wb.active
ws_charts.title = "Charts"

# --- KPI Calculation (aligned with Python B) ---
def calculate_kpis(returns_daily, returns_monthly, prices, risk_free=0.04):
    kpi = {}
    for col in returns_daily.columns:
        series_daily = returns_daily[col].dropna()
        series_monthly = returns_monthly[col].dropna()
        if series_daily.empty or series_monthly.empty:
            kpi[col] = {
                "Earliest Date": np.nan,
                "CAGR (%)": np.nan,
                "Volatility (%)": np.nan,
                "Sortino": np.nan,
            }
            continue

        earliest_date = prices[col].first_valid_index()

        # CAGR (same as Python B)
        start_price = float(prices[col].dropna().iloc[0])
        end_price = float(prices[col].dropna().iloc[-1])
        total_years = (prices[col].dropna().index[-1] - prices[col].dropna().index[0]).days / 365.25
        cagr = (end_price / start_price) ** (1 / total_years) - 1 if total_years > 0 else np.nan

        # Annualized volatility (daily returns, √252)
        vol = series_daily.std() * np.sqrt(252)

        # Sortino Ratio (monthly, same as Python B)
        target = risk_free / 12
        downside_returns = series_monthly[series_monthly < target]
        downside_deviation = np.sqrt(np.mean((downside_returns - target)**2)) if len(downside_returns) > 0 else np.nan
        sortino = (series_monthly.mean() - target) / downside_deviation if downside_deviation and downside_deviation > 0 else np.nan

        kpi[col] = {
            "Earliest Date": earliest_date.strftime("%Y-%m-%d") if earliest_date else np.nan,
            "CAGR (%)": cagr * 100,
            "Volatility (%)": vol * 100,
            "Sortino": sortino,
        }

    return pd.DataFrame(kpi).T

# --- Calculate KPI ---
kpi_df = calculate_kpis(daily_returns, monthly_returns, monthly_prices)

# --- KPI Sheet ---
ws2 = wb.create_sheet(title="KPI")
kpi_reset = kpi_df.reset_index().rename(columns={"index": "Ticker"})
for r in dataframe_to_rows(kpi_reset, index=False, header=True):
    ws2.append(r)

# --- Create main chart sheet ---
ws_charts = wb.active
ws_charts.title = "Charts"

start_year = pd.to_datetime(start_date).year
end_year = pd.to_datetime(end_date).year

for i, year in enumerate(range(end_year, start_year - 1, -1)):
    ws_data = wb.create_sheet(title=f"Data_{year}")
    
    # --- Recalculate cumulative returns as if bought at start of this year ---
    subset_prices = monthly_prices[monthly_prices.index.year >= year].copy()
    subset_returns = subset_prices.pct_change()
    cum_subset = (1 + subset_returns).cumprod() - 1
    cum_subset.iloc[0] = 0
    cum_subset = cum_subset * 100

    # 寫入 Excel (data sheet)
    cum_reset = cum_subset.reset_index()
    cum_reset['Date'] = cum_reset['Date'].dt.strftime('%Y-%m-%d')
    for r in dataframe_to_rows(cum_reset, index=False, header=True):
        ws_data.append(r)
    
    # --- Chart ---
    chart = LineChart()
    chart.title = f"Cumulative Returns Since {year}"
    chart.y_axis.title = "Cumulative Return (%)"
    chart.x_axis.title = "Month"
    
    # X-axis (dates)
    cats = Reference(ws_data, min_col=1, min_row=2, max_row=ws_data.max_row)
    
    # Add each ETF column as a separate series
    for col in range(2, ws_data.max_column + 1):
        data = Reference(ws_data, min_col=col, min_row=1, max_row=ws_data.max_row)
        chart.add_data(data, titles_from_data=True)
    
    chart.set_categories(cats)
    chart.height = 10
    chart.width = 20
    
    row_offset = 22 * i + 1
    ws_charts.add_chart(chart, f"A{row_offset}")

# --- Save Excel ---
timestamp = pd.Timestamp.now().strftime("%Y%m%d_%H%M%S")
wb.save(fr"{root_folder}\ETF_analysis_{timestamp}.xlsx")
os.startfile(fr"{root_folder}\ETF_analysis_{timestamp}.xlsx")
print("Excel file saved with separate cumulative returns charts per start year.")
