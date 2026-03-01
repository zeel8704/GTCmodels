import streamlit as st
import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from io import BytesIO
from datetime import datetime

BASE_URL = "https://financialmodelingprep.com/stable"

FONT_BLUE = Font(color="0000FF", name="Arial", size=10)
FONT_BLACK = Font(color="000000", name="Arial", size=10)
FONT_BOLD = Font(bold=True, name="Arial", size=10)

NUM_FORMAT_CURRENCY = '#,##0_);(#,##0)'
NUM_FORMAT_PERCENT = '0.0%'

BORDER_TOP = Border(top=Side(style='thin', color='000000'))
BORDER_TOP_BOTTOM_DOUBLE = Border(top=Side(style='thin', color='000000'), bottom=Side(style='double', color='000000'))

INCOME_STRUCTURE = [
    ("Revenue", "revenue"),
    ("Cost of Revenue", "costOfRevenue"),
    ("Gross Profit", "grossProfit"),
    ("", None),
    ("Operating Expenses", None),
    ("SG&A", "sellingGeneralAdministrativeExpenses"),
    ("R&D", "researchAndDevelopmentExpenses"),
    ("Depreciation & Amortization", "depreciationAndAmortization"),
    ("", None),
    ("Operating Income (EBIT)", "operatingIncome"),
    ("", None),
    ("Interest Expense", "interestExpense"),
    ("Pre-Tax Income (EBT)", "incomeBeforeTax"),
    ("Income Tax Expense", "incomeTaxExpense"),
    ("Net Income", "netIncome")
]

BALANCE_STRUCTURE = [
    ("ASSETS", None),
    ("Cash & Equivalents", "cashAndCashEquivalents"),
    ("Accounts Receivable", "netReceivables"),
    ("Inventory", "inventory"),
    ("Other Current Assets", "otherCurrentAssets_plug"),
    ("Total Current Assets", "totalCurrentAssets"),
    ("", None),
    ("Property Plant & Equipment", "propertyPlantEquipmentNet"),
    ("Other Non-Current Assets", "otherNonCurrentAssets_plug"),
    ("Total Non-Current Assets", "totalNonCurrentAssets"),
    ("Total Assets", "totalAssets"),
    ("", None),
    ("LIABILITIES", None),
    ("Accounts Payable", "accountPayables"),
    ("Short-Term Debt", "shortTermDebt"),
    ("Other Current Liabilities", "otherCurrentLiabilities_plug"),
    ("Total Current Liabilities", "totalCurrentLiabilities"),
    ("Long-Term Debt", "longTermDebt"),
    ("Other Non-Current Liabilities", "otherNonCurrentLiabilities_plug"),
    ("Total Liabilities", "totalLiabilities"),
    ("", None),
    ("EQUITY", None),
    ("Common Stock", "commonStock"),
    ("Retained Earnings", "retainedEarnings"),
    ("Minority Interest", "minorityInterest"),
    ("Other Equity", "otherequity_plug"),
    ("Total Equity", "totalEquity"),
    ("Total Liabilities & Equity", None)
]

CASHFLOW_STRUCTURE = [
    ("OPERATING ACTIVITIES", None),
    ("Net Income", "netIncome"),
    ("Depreciation & Amortization", "depreciationAndAmortization"),
    ("Change in Working Capital", "changeInWorkingCapital"),
    ("Net Cash from Operations", "netCashProvidedByOperatingActivities"),
    ("", None),
    ("INVESTING ACTIVITIES", None),
    ("Capital Expenditure", "capitalExpenditure"),
    ("Net Cash from Investing", "netCashUsedForInvestingActivities"),
    ("", None),
    ("FINANCING ACTIVITIES", None),
    ("Debt Issued / Repaid", "netDebtIssuance"),
    ("Dividends Paid", "dividendsPaid"),
    ("Net Cash from Financing", "netCashUsedProvidedByFinancingActivities"),
    ("", None),
    ("Net Change in Cash", "netChangeInCash")
]

SUBTOTALS = [
    "Gross Profit", "Total Current Assets", "Total Non-Current Assets", 
    "Total Current Liabilities", "Total Liabilities", 
    "Operating Income (EBIT)", "Pre-Tax Income (EBT)", 
    "Net Cash from Operations", "Net Cash from Investing", "Net Cash from Financing"
]

BOTTOM_LINES = [
    "Net Income", "Total Assets", "Total Equity", "Total Liabilities & Equity", "Net Change in Cash"
]

class ModelBuilder:
    def __init__(self, ticker, api_key):
        self.ticker = ticker
        self.api_key = api_key
        self.income = []
        self.balance = []
        self.cashflow = []
        self.profile = {}
        self.hist_years = []
        self.company = ticker
        self.currency = "USD"
        
        self.row_map = {
            "Assumptions": {},
            "Income Statement": {},
            "Balance Sheet": {},
            "Cash Flow": {}
        }
    
    def fetch_data(self):
        def _fetch(ep):
            r = requests.get(f"{BASE_URL}/{ep}", params={"symbol": self.ticker, "apikey": self.api_key, "limit": 4, "period": "annual"})
            return r.json() if r.status_code == 200 else []
            
        self.income = _fetch("income-statement")
        self.balance = _fetch("balance-sheet-statement")
        self.cashflow = _fetch("cash-flow-statement")
        
        pr = requests.get(f"{BASE_URL}/profile", params={"symbol": self.ticker, "apikey": self.api_key})
        self.profile = pr.json()[0] if pr.status_code == 200 and pr.json() else {}
        self.company = self.profile.get("companyName", self.ticker)
        self.currency = self.profile.get("currency", "USD")
        
        self.income = sorted(self.income, key=lambda x: x.get("date", ""))
        self.balance = sorted(self.balance, key=lambda x: x.get("date", ""))
        self.cashflow = sorted(self.cashflow, key=lambda x: x.get("date", ""))
        
        if len(self.income) >= 3:
            self.income = self.income[-3:]
        if len(self.balance) >= 3:
            self.balance = self.balance[-3:]
        if len(self.cashflow) >= 3:
            self.cashflow = self.cashflow[-3:]

        self.hist_years = [d["date"][:4] for d in self.income] if self.income else []

    def _get_val(self, data_list, year_idx, key):
        if year_idx >= len(data_list): return 0
        if key == "otherequity_plug":
            te = data_list[year_idx].get("totalEquity", 0) or 0
            cs = data_list[year_idx].get("commonStock", 0) or 0
            re = data_list[year_idx].get("retainedEarnings", 0) or 0
            mi = data_list[year_idx].get("minorityInterest", 0) or 0
            val = te - cs - re - mi
        elif key == "otherCurrentAssets_plug":
            tca = data_list[year_idx].get("totalCurrentAssets", 0) or 0
            cce = data_list[year_idx].get("cashAndCashEquivalents", 0) or 0
            ar = data_list[year_idx].get("netReceivables", 0) or 0
            inv = data_list[year_idx].get("inventory", 0) or 0
            val = tca - cce - ar - inv
        elif key == "otherNonCurrentAssets_plug":
            tnca = data_list[year_idx].get("totalNonCurrentAssets", 0) or 0
            ppe = data_list[year_idx].get("propertyPlantEquipmentNet", 0) or 0
            val = tnca - ppe
        elif key == "otherCurrentLiabilities_plug":
            tcl = data_list[year_idx].get("totalCurrentLiabilities", 0) or 0
            ap = data_list[year_idx].get("accountPayables", 0) or 0
            std = data_list[year_idx].get("shortTermDebt", 0) or 0
            val = tcl - ap - std
        elif key == "otherNonCurrentLiabilities_plug":
            tl = data_list[year_idx].get("totalLiabilities", 0) or 0
            tcl = data_list[year_idx].get("totalCurrentLiabilities", 0) or 0
            ltd = data_list[year_idx].get("longTermDebt", 0) or 0
            val = tl - tcl - ltd
        else:
            val = data_list[year_idx].get(key, 0)
            
        if val is None: val = 0
        if isinstance(val, (int, float)):
            return val / 1_000_000
        return 0

    def apply_standard_styles(self, ws):
        ws.sheet_view.showGridLines = False
        ws.sheet_view.zoomScale = 85
        
        header_fill = PatternFill("solid", fgColor="DDDDDD")
        forecast_fill = PatternFill("solid", fgColor="D9E1F2")
        
        num_hist = len(self.hist_years)
        sep_col = 2 + num_hist
        fcst_start = sep_col + 1
        fcst_end = fcst_start + 4
        
        ws.column_dimensions['A'].width = 30
        for c in range(2, fcst_end + 1):
            letter = get_column_letter(c)
            ws.column_dimensions[letter].width = 15
            
        ws.column_dimensions[get_column_letter(sep_col)].width = 2
        
        for col in range(2, fcst_end + 1):
            if col == sep_col: continue
            cell = ws.cell(row=3, column=col)
            cell.font = FONT_BOLD
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")
            if col >= fcst_start:
                for r in range(4, ws.max_row + 1):
                    ws.cell(row=r, column=col).fill = forecast_fill
                    
        ws.freeze_panes = "B4"

    def apply_borders(self, ws, sheet_key):
        num_hist = len(self.hist_years)
        sep_col = 2 + num_hist
        fcst_end = sep_col + 5
        
        for name, row_idx in self.row_map[sheet_key].items():
            if name in SUBTOTALS:
                for c in range(2, fcst_end + 1):
                    if c != sep_col:
                        ws.cell(row=row_idx, column=c).border = BORDER_TOP
            elif name in BOTTOM_LINES:
                for c in range(2, fcst_end + 1):
                    if c != sep_col:
                        ws.cell(row=row_idx, column=c).border = BORDER_TOP_BOTTOM_DOUBLE

    def write_headers(self, ws, title_desc=""):
        ws["A1"] = self.company
        ws["A1"].font = Font(size=14, bold=True)
        ws["A2"] = f"All figures in {self.currency} millions {title_desc}"
        ws["A2"].font = Font(italic=True)
        
        headers = ["Line Item"] + self.hist_years + [""] + ["1", "2", "3", "4", "5"]
        if ws.title == "Assumptions":
            headers[0] = "Driver"
        
        ws.append([])
        ws.append([])
        ws.append(headers)

    def ref(self, sheet, name, c_idx):
        row = self.row_map[sheet].get(name, 1)
        col = 2 + c_idx
        if c_idx >= len(self.hist_years):
            col += 1
        letter = get_column_letter(col)
        if " " in sheet:
            return f"'{sheet}'!{letter}{row}"
        return f"{sheet}!{letter}{row}"
        
    def lref(self, sheet, name, c_idx):
        row = self.row_map[sheet].get(name, 1)
        col = 2 + c_idx
        if c_idx >= len(self.hist_years):
            col += 1
        return f"{get_column_letter(col)}{row}"

    def build_historical(self, ws, sheet_name, structure, raw_data):
        self.write_headers(ws)
        for name, key in structure:
            if not name:
                ws.append([])
                continue
            
            if not key and name != "Total Liabilities & Equity":
                ws.append([name] + [None]*(len(self.hist_years) + 6))
                row_idx = ws.max_row
                ws.cell(row=row_idx, column=1).font = FONT_BOLD
                self.row_map[sheet_name][name] = row_idx
                continue
                
            row = [name]
            for i in range(len(self.hist_years)):
                if name == "Total Liabilities & Equity" and sheet_name == "Balance Sheet":
                    tl_r = self.row_map[sheet_name].get("Total Liabilities", 0)
                    te_r = self.row_map[sheet_name].get("Total Equity", 0)
                    if tl_r and te_r:
                        c_letter = get_column_letter(2+i)
                        row.append(f"={c_letter}{tl_r}+{c_letter}{te_r}")
                    else:
                        row.append(0)
                else:
                    row.append(self._get_val(raw_data, i, key))
            row.append("")
            row.extend([None] * 5)
            ws.append(row)
            
            row_idx = ws.max_row
            self.row_map[sheet_name][name] = row_idx
            
            for i in range(len(self.hist_years)):
                cell = ws.cell(row=row_idx, column=2+i)
                cell.font = FONT_BLUE
                cell.number_format = NUM_FORMAT_CURRENCY

    def build_assumptions(self, ws):
        self.write_headers(ws, "(Forecast Inputs Editable)")
        sheet_name = "Assumptions"
        
        def add_driver(name, formula_tpl, is_percent=True):
            row_idx = ws.max_row + 1
            ws.append([name] + [None]*(len(self.hist_years) + 6))
            self.row_map[sheet_name][name] = row_idx
            
            for i in range(len(self.hist_years)):
                cell = ws.cell(row=row_idx, column=2+i)
                cell.number_format = NUM_FORMAT_PERCENT if is_percent else NUM_FORMAT_CURRENCY
                if i == 0 and ("{prior" in formula_tpl):
                    cell.value = "N/A"
                    cell.font = FONT_BLACK
                else:
                    f = formula_tpl.format(
                        curr_rev=self.ref("Income Statement", "Revenue", i),
                        prior_rev=self.ref("Income Statement", "Revenue", i-1),
                        curr_gp=self.ref("Income Statement", "Gross Profit", i),
                        curr_sga=self.ref("Income Statement", "SG&A", i),
                        curr_rd=self.ref("Income Statement", "R&D", i),
                        curr_da=self.ref("Income Statement", "Depreciation & Amortization", i),
                        curr_tax=self.ref("Income Statement", "Income Tax Expense", i),
                        curr_ebt=self.ref("Income Statement", "Pre-Tax Income (EBT)", i),
                        curr_ar=self.ref("Balance Sheet", "Accounts Receivable", i),
                        curr_inv=self.ref("Balance Sheet", "Inventory", i),
                        curr_cor=self.ref("Income Statement", "Cost of Revenue", i),
                        curr_ap=self.ref("Balance Sheet", "Accounts Payable", i),
                        curr_cx=self.ref("Cash Flow", "Capital Expenditure", i),
                        curr_div=self.ref("Cash Flow", "Dividends Paid", i),
                        curr_ni=self.ref("Income Statement", "Net Income", i)
                    )
                    cell.value = f'=IFERROR({f}, 0)'
                    cell.font = FONT_BLACK
            
            fcst_start = 2 + len(self.hist_years) + 1
            for i in range(5):
                cell = ws.cell(row=row_idx, column=fcst_start+i)
                cell.number_format = NUM_FORMAT_PERCENT if is_percent else NUM_FORMAT_CURRENCY
                prev_col_letter = get_column_letter(fcst_start + i - 1)
                cell.value = f"={prev_col_letter}{row_idx}"
                cell.font = FONT_BLUE
                
        ws.append(["INCOME STATEMENT DRIVERS"])
        ws.cell(row=ws.max_row, column=1).font = FONT_BOLD
        add_driver("Revenue Growth", "({curr_rev}/{prior_rev})-1", True)
        add_driver("Gross Margin", "{curr_gp}/{curr_rev}", True)
        add_driver("SG&A % Revenue", "{curr_sga}/{curr_rev}", True)
        add_driver("R&D % Revenue", "{curr_rd}/{curr_rev}", True)
        add_driver("Depreciation % Revenue", "{curr_da}/{curr_rev}", True)
        add_driver("Tax Rate", "{curr_tax}/{curr_ebt}", True)
        
        ws.append([])
        ws.append(["WORKING CAPITAL DRIVERS"])
        ws.cell(row=ws.max_row, column=1).font = FONT_BOLD
        add_driver("DSO (Days)", "({curr_ar}/{curr_rev})*365", False)
        add_driver("DIO (Days)", "({curr_inv}/{curr_cor})*365", False)
        add_driver("DPO (Days)", "({curr_ap}/{curr_cor})*365", False)
        
        ws.append([])
        ws.append(["CAPITAL STRUCTURE DRIVERS"])
        ws.cell(row=ws.max_row, column=1).font = FONT_BOLD
        add_driver("Capex % Revenue", "{curr_cx}/{curr_rev}", True)
        add_driver("Dividend % Net Income", "{curr_div}/{curr_ni}", True)
        
        ws.append([])
        ws.append(["DEBT DRIVERS"])
        ws.cell(row=ws.max_row, column=1).font = FONT_BOLD
        row_idx = ws.max_row + 1
        ws.append(["Interest Rate %"] + [None]*(len(self.hist_years) + 6))
        self.row_map[sheet_name]["Interest Rate %"] = row_idx
        for i in range(len(self.hist_years)):
            cell = ws.cell(row=row_idx, column=2+i)
            cell.value = 0.05
            cell.font = FONT_BLUE
            cell.number_format = NUM_FORMAT_PERCENT
        fcst_start = 2 + len(self.hist_years) + 1
        for i in range(5):
            cell = ws.cell(row=row_idx, column=fcst_start+i)
            cell.number_format = NUM_FORMAT_PERCENT
            prev_col_letter = get_column_letter(fcst_start + i - 1)
            cell.value = f"={prev_col_letter}{row_idx}"
            cell.font = FONT_BLUE

    def build_forecast_is(self, ws):
        sheet = "Income Statement"
        num_hist = len(self.hist_years)
        for offset in range(num_hist, num_hist + 5):
            def set_f(name, formula):
                cell = ws[self.lref(sheet, name, offset)]
                cell.value = "=" + formula
                cell.font = FONT_BLACK
                cell.number_format = NUM_FORMAT_CURRENCY
                
            rv_prior = self.lref(sheet, "Revenue", offset-1)
            rg_assump = self.ref("Assumptions", "Revenue Growth", offset)
            set_f("Revenue", f"{rv_prior}*(1+{rg_assump})")
            
            gm_assump = self.ref("Assumptions", "Gross Margin", offset)
            rv_curr = self.lref(sheet, "Revenue", offset)
            set_f("Gross Profit", f"{rv_curr}*{gm_assump}")
            
            gp_curr = self.lref(sheet, "Gross Profit", offset)
            set_f("Cost of Revenue", f"{rv_curr}-{gp_curr}")
            
            sga_assump = self.ref("Assumptions", "SG&A % Revenue", offset)
            set_f("SG&A", f"{rv_curr}*{sga_assump}")
            
            rd_assump = self.ref("Assumptions", "R&D % Revenue", offset)
            set_f("R&D", f"{rv_curr}*{rd_assump}")
            
            da_assump = self.ref("Assumptions", "Depreciation % Revenue", offset)
            set_f("Depreciation & Amortization", f"{rv_curr}*{da_assump}")
            
            cor = self.lref(sheet, "Cost of Revenue", offset)
            sga = self.lref(sheet, "SG&A", offset)
            rd = self.lref(sheet, "R&D", offset)
            da = self.lref(sheet, "Depreciation & Amortization", offset)
            set_f("Operating Income (EBIT)", f"{gp_curr}-{sga}-{rd}-{da}")
            
            std_prior = self.ref("Balance Sheet", "Short-Term Debt", offset-1)
            ltd_prior = self.ref("Balance Sheet", "Long-Term Debt", offset-1)
            int_rate = self.ref("Assumptions", "Interest Rate %", offset)
            set_f("Interest Expense", f"({std_prior}+{ltd_prior})*{int_rate}")
            
            ebit = self.lref(sheet, "Operating Income (EBIT)", offset)
            int_exp = self.lref(sheet, "Interest Expense", offset)
            set_f("Pre-Tax Income (EBT)", f"{ebit}-{int_exp}")
            
            ebt = self.lref(sheet, "Pre-Tax Income (EBT)", offset)
            tax_rate = self.ref("Assumptions", "Tax Rate", offset)
            set_f("Income Tax Expense", f"{ebt}*{tax_rate}")
            
            tax = self.lref(sheet, "Income Tax Expense", offset)
            set_f("Net Income", f"{ebt}-{tax}")

    def build_forecast_bs(self, ws):
        sheet = "Balance Sheet"
        num_hist = len(self.hist_years)
        for offset in range(num_hist, num_hist + 5):
            def set_f(name, formula):
                cell = ws[self.lref(sheet, name, offset)]
                cell.value = "=" + formula
                cell.font = FONT_BLACK
                cell.number_format = NUM_FORMAT_CURRENCY
                
            rv_curr = self.ref("Income Statement", "Revenue", offset)
            cor_curr = self.ref("Income Statement", "Cost of Revenue", offset)
            dso = self.ref("Assumptions", "DSO (Days)", offset)
            dio = self.ref("Assumptions", "DIO (Days)", offset)
            dpo = self.ref("Assumptions", "DPO (Days)", offset)
            
            set_f("Accounts Receivable", f"({rv_curr}*{dso})/365")
            set_f("Inventory", f"({cor_curr}*{dio})/365")
            
            cash_prior = self.lref(sheet, "Cash & Equivalents", offset-1)
            net_change = self.ref("Cash Flow", "Net Change in Cash", offset)
            set_f("Cash & Equivalents", f"{cash_prior}+{net_change}")
            
            oca_prior = self.lref(sheet, "Other Current Assets", offset-1)
            set_f("Other Current Assets", f"{oca_prior}")

            cce = self.lref(sheet, "Cash & Equivalents", offset)
            ar = self.lref(sheet, "Accounts Receivable", offset)
            inv = self.lref(sheet, "Inventory", offset)
            oca = self.lref(sheet, "Other Current Assets", offset)
            set_f("Total Current Assets", f"{cce}+{ar}+{inv}+{oca}")
            
            ppe_prior = self.lref(sheet, "Property Plant & Equipment", offset-1)
            capex = self.ref("Cash Flow", "Capital Expenditure", offset)
            da = self.ref("Income Statement", "Depreciation & Amortization", offset)
            set_f("Property Plant & Equipment", f"{ppe_prior}+{capex}-{da}")
            
            onca_prior = self.lref(sheet, "Other Non-Current Assets", offset-1)
            set_f("Other Non-Current Assets", f"{onca_prior}")

            ppe = self.lref(sheet, "Property Plant & Equipment", offset)
            onca = self.lref(sheet, "Other Non-Current Assets", offset)
            set_f("Total Non-Current Assets", f"{ppe}+{onca}")
            
            tca = self.lref(sheet, "Total Current Assets", offset)
            tnca = self.lref(sheet, "Total Non-Current Assets", offset)
            set_f("Total Assets", f"{tca}+{tnca}")
            
            set_f("Accounts Payable", f"({cor_curr}*{dpo})/365")
            
            std_prior = self.lref(sheet, "Short-Term Debt", offset-1)
            set_f("Short-Term Debt", f"{std_prior}")
            
            ltd_prior = self.lref(sheet, "Long-Term Debt", offset-1)
            debt_issue = self.ref("Cash Flow", "Debt Issued / Repaid", offset)
            set_f("Long-Term Debt", f"{ltd_prior}+{debt_issue}")
            
            ocl_prior = self.lref(sheet, "Other Current Liabilities", offset-1)
            set_f("Other Current Liabilities", f"{ocl_prior}")

            ap = self.lref(sheet, "Accounts Payable", offset)
            std = self.lref(sheet, "Short-Term Debt", offset)
            ocl = self.lref(sheet, "Other Current Liabilities", offset)
            set_f("Total Current Liabilities", f"{ap}+{std}+{ocl}")
            
            oncl_prior = self.lref(sheet, "Other Non-Current Liabilities", offset-1)
            set_f("Other Non-Current Liabilities", f"{oncl_prior}")
            
            tcl = self.lref(sheet, "Total Current Liabilities", offset)
            ltd = self.lref(sheet, "Long-Term Debt", offset)
            oncl = self.lref(sheet, "Other Non-Current Liabilities", offset)
            set_f("Total Liabilities", f"{tcl}+{ltd}+{oncl}")
            
            cs_prior = self.lref(sheet, "Common Stock", offset-1)
            set_f("Common Stock", f"{cs_prior}")
            
            mi_prior = self.lref(sheet, "Minority Interest", offset-1)
            set_f("Minority Interest", f"{mi_prior}")
            
            re_prior = self.lref(sheet, "Retained Earnings", offset-1)
            ni = self.ref("Income Statement", "Net Income", offset)
            div = self.ref("Cash Flow", "Dividends Paid", offset)
            set_f("Retained Earnings", f"{re_prior}+{ni}+{div}")
            
            oe_prior = self.lref(sheet, "Other Equity", offset-1)
            set_f("Other Equity", f"{oe_prior}")

            cs = self.lref(sheet, "Common Stock", offset)
            re = self.lref(sheet, "Retained Earnings", offset)
            mi = self.lref(sheet, "Minority Interest", offset)
            oe = self.lref(sheet, "Other Equity", offset)
            set_f("Total Equity", f"{cs}+{re}+{mi}+{oe}")
            
            tl = self.lref(sheet, "Total Liabilities", offset)
            te = self.lref(sheet, "Total Equity", offset)
            set_f("Total Liabilities & Equity", f"{tl}+{te}")

    def build_forecast_cf(self, ws):
        sheet = "Cash Flow"
        num_hist = len(self.hist_years)
        for offset in range(num_hist, num_hist + 5):
            def set_f(name, formula):
                cell = ws[self.lref(sheet, name, offset)]
                cell.value = "=" + formula
                cell.font = FONT_BLACK
                cell.number_format = NUM_FORMAT_CURRENCY
                
            ni = self.ref("Income Statement", "Net Income", offset)
            set_f("Net Income", f"{ni}")
            
            da = self.ref("Income Statement", "Depreciation & Amortization", offset)
            set_f("Depreciation & Amortization", f"{da}")
            
            ar_curr = self.ref("Balance Sheet", "Accounts Receivable", offset)
            ar_prior = self.ref("Balance Sheet", "Accounts Receivable", offset-1)
            inv_curr = self.ref("Balance Sheet", "Inventory", offset)
            inv_prior = self.ref("Balance Sheet", "Inventory", offset-1)
            ap_curr = self.ref("Balance Sheet", "Accounts Payable", offset)
            ap_prior = self.ref("Balance Sheet", "Accounts Payable", offset-1)
            
            set_f("Change in Working Capital", f"({ar_prior}-{ar_curr})+({inv_prior}-{inv_curr})+({ap_curr}-{ap_prior})")
            
            cf_ni = self.lref(sheet, "Net Income", offset)
            cf_da = self.lref(sheet, "Depreciation & Amortization", offset)
            cf_wc = self.lref(sheet, "Change in Working Capital", offset)
            set_f("Net Cash from Operations", f"{cf_ni}+{cf_da}+{cf_wc}")
            
            rev = self.ref("Income Statement", "Revenue", offset)
            capex_pct = self.ref("Assumptions", "Capex % Revenue", offset)
            set_f("Capital Expenditure", f"{rev}*{capex_pct}")
            
            cx = self.lref(sheet, "Capital Expenditure", offset)
            set_f("Net Cash from Investing", f"-{cx}")
            
            set_f("Debt Issued / Repaid", "0")
            
            div_pct = self.ref("Assumptions", "Dividend % Net Income", offset)
            set_f("Dividends Paid", f"{ni}*{div_pct}")
            
            debt = self.lref(sheet, "Debt Issued / Repaid", offset)
            div = self.lref(sheet, "Dividends Paid", offset)
            set_f("Net Cash from Financing", f"{debt}+{div}")

            cf_oper = self.lref(sheet, "Net Cash from Operations", offset)
            cf_inv = self.lref(sheet, "Net Cash from Investing", offset)
            cf_fin = self.lref(sheet, "Net Cash from Financing", offset)
            set_f("Net Change in Cash", f"{cf_oper}+{cf_inv}+{cf_fin}")

    def add_balance_check(self, ws):
        ws.append([])
        ws.append(["Balance Check"])
        row = ws.max_row
        ws.cell(row=row, column=1).font = FONT_BOLD
        
        red_fill = PatternFill("solid", fgColor="FFC7CE")
        dxf = DifferentialStyle(fill=red_fill)
        
        fcst_end = 2 + len(self.hist_years) + 5
        sep_col = 2 + len(self.hist_years)
        
        for c in range(2, fcst_end + 1):
            if c == sep_col: continue
            letter = get_column_letter(c)
            
            assets_r = self.row_map["Balance Sheet"].get("Total Assets", 0)
            le_r = self.row_map["Balance Sheet"].get("Total Liabilities & Equity", 0)
            
            if assets_r and le_r:
                cell = ws.cell(row=row, column=c)
                cell.value = f"={letter}{assets_r}-{letter}{le_r}"
                cell.number_format = NUM_FORMAT_CURRENCY
                cell.font = FONT_BLACK
                
                rule = Rule(type="expression", dxf=dxf)
                rule.formula = [f"{letter}{row}<>0"]
                ws.conditional_formatting.add(f"{letter}{row}", rule)

# ==============================
# STREAMLIT UI
# ==============================

st.set_page_config(page_title="IB Model Generator", layout="wide")
st.title("🏦 Institutional 3-Statement Model Generator")

ticker_input = st.text_input("Enter a single ticker", "AAPL").strip().upper()
api_key_input = st.text_input("Enter your FMP API Key", type="password").strip()

if st.button("Generate Model"):
    if not api_key_input:
        st.error("Please enter your FMP API Key.")
    elif ticker_input:
        with st.spinner("Building model..."):
            builder = ModelBuilder(ticker_input, api_key_input)
            builder.fetch_data()
            
            if builder.income and builder.balance and builder.cashflow:
                wb = Workbook()
                wb.remove(wb.active)
                
                ws_assump = wb.create_sheet("Assumptions")
                ws_is = wb.create_sheet("Income Statement")
                ws_bs = wb.create_sheet("Balance Sheet")
                ws_cf = wb.create_sheet("Cash Flow")
                
                builder.build_historical(ws_is, "Income Statement", INCOME_STRUCTURE, builder.income)
                builder.build_historical(ws_bs, "Balance Sheet", BALANCE_STRUCTURE, builder.balance)
                builder.build_historical(ws_cf, "Cash Flow", CASHFLOW_STRUCTURE, builder.cashflow)
                
                builder.build_assumptions(ws_assump)
                
                builder.build_forecast_is(ws_is)
                builder.build_forecast_bs(ws_bs)
                builder.build_forecast_cf(ws_cf)
                
                builder.add_balance_check(ws_bs)
                
                for ws_name in ["Assumptions", "Income Statement", "Balance Sheet", "Cash Flow"]:
                    builder.apply_borders(wb[ws_name], ws_name)
                    builder.apply_standard_styles(wb[ws_name])
                    
                file_buffer = BytesIO()
                wb.save(file_buffer)
                file_buffer.seek(0)
                
                timestamp = datetime.now().strftime("%Y%m%d")
                
                st.download_button(
                    label="📥 Download Excel Model",
                    data=file_buffer,
                    file_name=f"{ticker_input}_3StatementModel_{timestamp}.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )
            else:
                st.error("Failed to fetch data for the given ticker. Please check the spelling.")
    else:
        st.error("Please enter a ticker.")
