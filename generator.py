import yfinance as yf
import datetime as dt
import numpy as np
import pandas as pd
from openpyxl import load_workbook

# Please, enter the ticker and paths to template and output files
company_ticker = "AAPL"                                      # company's ticker
path = r"D:\DCFdataimport\template.xlsx"                   # path to the template file
output_path = rf"D:\DCFdataimport\{company_ticker}.xlsx"   # path to the output file

# code
def normalize(df):
    df.columns = df.columns.year
    return df

def inverse(df):
    df = ((df/(10**6)).iloc[:4]).iloc[::-1]
    return df

wb = load_workbook(path)
defined = wb.defined_names

def get_cell(name):
    sheet_name, address = list(wb.defined_names[name].destinations)[0]
    cell = wb[sheet_name][address]
    return cell

ticker = yf.Ticker(company_ticker)

income = normalize(ticker.income_stmt)
balance = normalize(ticker.balance_sheet)
cashflow = normalize(ticker.cash_flow)

def get_row(df, name, default=0):
    if name in df.index:
        return inverse(df.loc[name])
    else:
        print(f"WARNING: cannot find {name} in comapny's financial statements, setting {name} to 0")
        return inverse(pd.Series(default, index=df.columns))

reve = get_row(income, "Operating Revenue")
cogs = get_row(income, "Cost Of Revenue")
opex = get_row(income, "Operating Expense")
da = get_row(cashflow, "Depreciation And Amortization")
inventory = get_row(balance, "Inventory")
receivables = get_row(balance, "Accounts Receivable")
payables = get_row(balance, "Accounts Payable")
capex = get_row(cashflow, "Capital Expenditure")
etr = get_row(income, "Tax Provision") / get_row(income, "Pretax Income")

get_cell("company_name").value = ticker.info["shortName"]
get_cell("company_ticker").value = company_ticker
get_cell("company_info").value = ticker.info["longBusinessSummary"]
get_cell("date").value = dt.datetime.today().date()
get_cell("beta").value = ticker.info["beta"]
get_cell("no_shares").value = ticker.fast_info["shares"] / (10**6)
get_cell("share_price").value = ticker.fast_info["previousClose"]
get_cell("rf").value = yf.Ticker("^TNX").fast_info["last_price"] / 100
get_cell("last_fy").value = reve.index[-1]
get_cell("total_debt").value = balance.loc["Total Debt"].iloc[0] / (10**6)
get_cell("cash").value = balance.loc["Cash Cash Equivalents And Short Term Investments"].iloc[0] / (10**6)
get_cell("etr").value = etr.mean()

positions = {
    "reve": reve,
    "cogs": cogs,
    "opex": opex,
    "da": da,
    "inventory": inventory,
    "receivables": receivables,
    "payables": payables,
    "capex": capex
}

for key, position in positions.items():
    for i in range(4):
        get_cell(key).offset(column=i).value = position.iloc[i]

wb.save(output_path)
