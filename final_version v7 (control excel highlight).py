# !pip install yfinance openpyxl
# pip install --upgrade yfinance

import pandas as pd
import yfinance as yf
from openpyxl import Workbook
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.styles import PatternFill
from datetime import datetime
import numpy as np

pd.options.mode.chained_assignment = None
timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")

# tickers = ['SPY']
tickers = ['SPY', 'VOO', 'QQQ', 'TQQQ']
root_folder = r"C:\Users\user\Downloads\kpi"

Z_80 = 1.28  # 80% confidence interval
holding_periods = [3, 5, 10]  # years

for stock_name in tickers:
    print(f"Processing {stock_name}...")

    df = yf.download(stock_name, start='1900-01-01', end='2025-09-21', interval='1d')
    
    if df.empty:
        print(f"Download failed for {stock_name}. Skipping...")
        continue

    # Flatten MultiIndex columns if necessary
    if isinstance(df.columns, pd.MultiIndex):
        df.columns = ['_'.join(col).strip() if isinstance(col, tuple) else col for col in df.columns]

    # Find the Close column dynamically
    close_col = [col for col in df.columns if 'Close' in col][0]

    # Keep only Close column and reset index
    df = df[[close_col]].reset_index()
    df.rename(columns={close_col: 'Close'}, inplace=True)

    # --- NEW: convert Date column to generic YYYY-MM-DD ---
    df['Date'] = pd.to_datetime(df['Date']).dt.strftime('%Y-%m-%d')
    
    # --- Earliest available data ---
    earliest_date = df['Date'].iloc[0]

    # --- For calculations, use a datetime-indexed copy ---
    df_calc = df.copy()
    df_calc['Date'] = pd.to_datetime(df_calc['Date'])
    df_calc.set_index('Date', inplace=True)

    # --- 計算每日報酬率 ---
    df_calc['daily_return'] = df_calc['Close'].pct_change()
    
    # --- Monthly return: only last trading day of each month ---
    monthly_group = df_calc['Close'].groupby(df_calc.index.to_period('M'))
    monthly_last_idx = monthly_group.apply(lambda x: x.last_valid_index())
    monthly_last_prices = df_calc['Close'].loc[monthly_last_idx]
    monthly_return = monthly_last_prices.pct_change()
    
    df_calc['monthly_return'] = np.nan
    df_calc.loc[monthly_last_idx, 'monthly_return'] = monthly_return.values
    
    # --- Yearly return: only last trading day of each year ---
    yearly_group = df_calc['Close'].groupby(df_calc.index.to_period('Y'))
    yearly_last_idx = yearly_group.apply(lambda x: x.last_valid_index())
    yearly_last_prices = df_calc['Close'].loc[yearly_last_idx]
    yearly_return = yearly_last_prices.pct_change()
    
    df_calc['yearly_return'] = np.nan
    df_calc.loc[yearly_last_idx, 'yearly_return'] = yearly_return.values
    
    # --- 3-year return: only last trading day of each 3-year period ---
    three_year_group = df_calc['Close'].groupby((df_calc.index.year // 3) * 3)
    three_year_last_idx = three_year_group.apply(lambda x: x.last_valid_index())
    three_year_last_prices = df_calc['Close'].loc[three_year_last_idx]
    three_year_return = three_year_last_prices.pct_change()
    
    df_calc['3year_return'] = np.nan
    df_calc.loc[three_year_last_idx, '3year_return'] = three_year_return.values

    # --- Annualized return (CAGR) ---
    start_price = float(df_calc['Close'].iloc[0])
    end_price = float(df_calc['Close'].iloc[-1])
    total_years = (df_calc.index[-1] - df_calc.index[0]).days / 365.25
    cagr = (end_price / start_price) ** (1 / total_years) - 1

    # --- Average & standard deviation returns ---
    average_monthly_return = df_calc['monthly_return'].mean()
    std_monthly_return = df_calc['monthly_return'].std()
    average_yearly_return = df_calc['yearly_return'].mean()
    std_yearly_return = df_calc['daily_return'].std() * (252 ** 0.5)

    # --- 80% confidence intervals ---
    monthly_CI_low = average_monthly_return - Z_80 * std_monthly_return
    monthly_CI_high = average_monthly_return + Z_80 * std_monthly_return
    yearly_CI_low = average_yearly_return - Z_80 * std_yearly_return
    yearly_CI_high = average_yearly_return + Z_80 * std_yearly_return

    # --- Monthly / yearly stats ---
    monthly_maximum_gain = df_calc['monthly_return'].max()
    monthly_maximum_gain_date = df_calc['monthly_return'].idxmax().strftime('%Y-%m-%d')
    proportion_greater_than_30 = (df_calc.loc[df_calc['monthly_return'].notna(), 'monthly_return'] > 0.025).mean()

    yearly_maximum_gain = df_calc['yearly_return'].max()
    yearly_maximum_gain_date = df_calc['yearly_return'].idxmax().strftime('%Y-%m-%d')
    proportion_yearly_greater_than_30 = (df_calc.loc[df_calc['yearly_return'].notna(), 'yearly_return'] > 0.3).mean()

    monthly_maximum_drawdown = df_calc['monthly_return'].min()
    monthly_maximum_drawdown_date = df_calc['monthly_return'].idxmin().strftime('%Y-%m-%d')
    proportion_less_than_30 = (df_calc.loc[df_calc['monthly_return'].notna(), 'monthly_return'] < -0.30).mean()

    yearly_maximum_drawdown = df_calc['yearly_return'].min()
    yearly_maximum_drawdown_date = df_calc['yearly_return'].idxmin().strftime('%Y-%m-%d')
    proportion_yearly_less_than_30 = (df_calc.loc[df_calc['yearly_return'].notna(), 'yearly_return'] < -0.30).mean()

    # --- Sortino Ratio (monthly) ---
    target = 0.04 / 12  # 4% annual -> monthly
    downside_returns = df_calc['monthly_return'][df_calc['monthly_return'] < target]
    downside_deviation = np.sqrt(np.mean((downside_returns - target)**2))
    sortino_ratio = (average_monthly_return - target) / downside_deviation

    # --- Multi-year holding analysis ---
    multi_year_stats = []
    for years in holding_periods:
        n = int(years * 12)
        df_monthly = df_calc['Close'].resample('M').last()
        if len(df_monthly) < n + 1:
            multi_year_stats.append([f"Holding {years} years", "Insufficient data", "", ""])
            continue
        returns_list = []
        for i in range(len(df_monthly) - n):
            start = df_monthly.iloc[i]
            end = df_monthly.iloc[i + n]
            r = (end / start) ** (1 / years) - 1
            returns_list.append(r)
        returns_array = np.array(returns_list)
        avg_r = returns_array.mean()
        std_r = returns_array.std()
        ci_low = avg_r - Z_80 * std_r
        ci_high = avg_r + Z_80 * std_r
        multi_year_stats.append([f"Holding {years} years", f"{avg_r*100:.1f}%", f"{std_r*100:.1f}%", f"{ci_low*100:.1f}% ~ {ci_high*100:.1f}%"])

    # --- Create Excel workbook ---
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"

    # --- Earliest data at top ---
    ws.append([f"Earliest available data for {stock_name}: {earliest_date}"])
    ws.append([])

    summary_data = [
        ["CAGR (annualized return)", f"{cagr * 100:.1f}%"],
        ["average annual return (mean)", f"{average_yearly_return * 100:.1f}%"],
        ["annualized sd", f"{std_yearly_return * 100:.1f}%"],
        ["80% CI of yearly return", f"{yearly_CI_low*100:.1f}% ~ {yearly_CI_high*100:.1f}%"],
        ["average monthly return", f"{average_monthly_return * 100:.1f}%"],
        ["monthly sd", f"{std_monthly_return * 100:.1f}%"],
        ["80% CI of monthly return", f"{monthly_CI_low*100:.1f}% ~ {monthly_CI_high*100:.1f}%"],
        ["monthly maximum gain", f"{round(monthly_maximum_gain * 100)}% on {monthly_maximum_gain_date}"],
        ["Proportion of Months with >30% Gain", f"{proportion_greater_than_30:.1%}"],
        ["Yearly Maximum Gain", f"{round(yearly_maximum_gain * 100)}% on {yearly_maximum_gain_date}"],
        ["Proportion of Years with >30% Gain", f"{proportion_yearly_greater_than_30:.2%}"],
        ["Monthly Maximum Drawdown", f"{monthly_maximum_drawdown * 100:.2f}% on {monthly_maximum_drawdown_date}"],
        ["Proportion of Months with >30% Loss", f"{proportion_less_than_30:.1%}"],
        ["Yearly Maximum Loss", f"{round(yearly_maximum_drawdown * 100)}% on {yearly_maximum_drawdown_date}"],
        ["Proportion of Years with >30% Loss", f"{proportion_yearly_less_than_30:.1%}"],
        ["Sortino Ratio", f"{sortino_ratio:.2f}"]
    ]
    for row in summary_data:
        ws.append(row)
    ws.append([])

    # --- Multi-year holding summary ---
    ws.append(["Holding Period", "Average Annualized Return", "SD", "80% CI"])
    for row in multi_year_stats:
        ws.append(row)
    ws.append([])

    # --- 1-month, 1-year, 3-year investment analyses ---
    for period_name, col_name, threshold in [('1 month', 'monthly_return', 0.04/12),
                                             ('1 year', 'yearly_return', 0.04),
                                             ('3 year', '3year_return', 0.04*3)]:
        df_calc[f'return_class_{period_name.replace(" ", "_")}'] = df_calc[col_name].apply(lambda x: 1 if pd.notna(x) and x >= threshold else (-1 if pd.notna(x) else np.nan))
        counts = df_calc[f'return_class_{period_name.replace(" ", "_")}'].value_counts().sort_index(ascending=False)
        total = counts.sum()
        proportions = counts / total
        result_df = pd.DataFrame({
            f'invest {period_name}, earn money?': counts.index,
            'count': counts.values,
            'Proportion': (proportions * 100).round(1).astype(str) + '%'
        })
        total_row = pd.DataFrame({f'invest {period_name}, earn money?': ['Total'], 'count': [total], 'Proportion': ['']})
        result_df = pd.concat([result_df, total_row], ignore_index=True)
        for r in dataframe_to_rows(result_df, index=False, header=True):
            ws.append(r)
        ws.append([])

    # --- Pivot table on new sheet ---
    ws_pivot = wb.create_sheet(title="Pivot Table (1=1%)")
    df_calc['Year'] = df_calc.index.year
    df_calc_reset = df_calc.reset_index()  # Date becomes a column
    
    first_working_days = df_calc_reset.groupby('Year').first().reset_index()
    
    pivot_data = []
    for start_date in first_working_days['Date']:
        row = [start_date.strftime('%Y-%m-%d')]
        start_price = float(first_working_days[first_working_days['Date'] == start_date]['Close'].values[0])
        
        for end_date in first_working_days['Date']:
            if end_date >= start_date:  # 只計算起始日 <= 結束日
                end_price = float(first_working_days[first_working_days['Date'] == end_date]['Close'].values[0])
                return_percentage = ((end_price - start_price) / start_price) * 100
            else:
                return_percentage = np.nan  # 或 0、''，根據你喜好
            row.append(return_percentage)
        
        pivot_data.append(row)
    
    columns = ['Y: Start Date, X: End Date'] + [date.strftime('%Y-%m-%d') for date in first_working_days['Date']]
    pivot_df = pd.DataFrame(pivot_data, columns=columns)
    
    # Write pivot table and highlight cells >0
    for r_idx, r in enumerate(dataframe_to_rows(pivot_df, index=False, header=True), 1):
        ws_pivot.append(r)
        if r_idx > 1:  # skip header
            for c_idx, val in enumerate(r[1:], 2):  # skip first column
                if isinstance(val, (int, float)) and val > 0:
                    ws_pivot.cell(row=r_idx, column=c_idx).fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")

    # --- Raw data sheet ---
    ws_raw = wb.create_sheet(title=stock_name)
    for r in dataframe_to_rows(df_calc, index=True, header=True):
        ws_raw.append(r)

    # --- Save workbook ---
    wb.save(rf"{root_folder}\{stock_name}_kpi_summary_{timestamp}.xlsx")
    print(f"{stock_name} summary saved.\n")

print("All tickers processed successfully.")
