import yfinance as yf
import pandas as pd

# 1. Create the Apple ticker object
ticker = yf.Ticker("AAPL")

# 2. Get Annual Financial Statements
income_annual = ticker.financials
balance_annual = ticker.balance_sheet
cashflow_annual = ticker.cashflow

# 3. Get Quarterly Financial Statements
income_quarterly = ticker.quarterly_financials
balance_quarterly = ticker.quarterly_balance_sheet
cashflow_quarterly = ticker.quarterly_cashflow

# 4. Company info
info = ticker.info

# 5. Save everything to Excel
with pd.ExcelWriter("Apple_Financials.xlsx", engine="openpyxl") as writer:
    income_annual.to_excel(writer, sheet_name="Income_Annual")
    balance_annual.to_excel(writer, sheet_name="Balance_Annual")
    cashflow_annual.to_excel(writer, sheet_name="CashFlow_Annual")
    
    income_quarterly.to_excel(writer, sheet_name="Income_Quarterly")
    balance_quarterly.to_excel(writer, sheet_name="Balance_Quarterly")
    cashflow_quarterly.to_excel(writer, sheet_name="CashFlow_Quarterly")
    
    pd.DataFrame([info]).T.to_excel(writer, sheet_name="Company_Info")

print("✅ Success! File 'Apple_Financials.xlsx' has been created.")
