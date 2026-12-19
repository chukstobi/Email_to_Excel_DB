from datetime import datetime
from openpyxl import load_workbook
from bs4 import BeautifulSoup
import pandas as pd

file_path = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\emails\AAMkAGFkOTAxZWVmLWZhM2UtNDEwYy1hMzc1LWE4NWM0NjY1ZDQ3YgBGAAAAAABKHM5Dibf1QoeX99AFp-_lBwATGzNCM6ZhTqrxWlZ0qce-AAAAAAEMAAATGzNCM6ZhTqrxWlZ0qce-AAGuiQjjAAA=.html"

tables = pd.read_html(file_path)

major_quote = tables[0]
major_quote.columns = major_quote.iloc[0]
major_quote = major_quote[1:].reset_index(drop=True)
undebited = tables[4]
undebited.columns = undebited.iloc[0]
undebited = undebited[1:].reset_index(drop=True)

if "S/N" in major_quote.columns:
    major_quote = major_quote.drop(columns=["S/N"])

if "S/N" in undebited.columns:
    undebited = undebited.drop(columns=["S/N"])

branch = "Lagos Metro"
region = "Lagos"

major_quote["BRANCH"] = branch
undebited["BRANCH"] = branch

major_quote["REGION"] = region
undebited["REGION"] = region

reporting_date = "2026-10-09"

major_quote["REPORTING_DATE"] = reporting_date
undebited["REPORTING_DATE"] = reporting_date

source_email = "lagosmetro@company.com"

major_quote["SOURCE_EMAIL"] = source_email
undebited["SOURCE_EMAIL"] = source_email

major_quote = major_quote.rename(columns={
    "PROPOSER": "INSURED",
    "CLASS": "POLICY_CLASS",
    "INTERMEDIARIES": "BROKER",
    "STATUS": "STATUS",
    "PREMIUM(N)": "PREMIUM_NGN",
    "PREMIUM($)": "PREMIUM_USD",
    "PREMIUM(EUR)": "PREMIUM_EURO"
})

undebited = undebited.rename(columns={
    "POLICY CLASS": "POLICY_CLASS",
    "INTERMEDIARIES": "BROKER",
    "AMOUNT (N)": "PREMIUM_NGN",
    "AMOUNT (USD)": "PREMIUM_USD",
    "TRANSACTION TYPE": "TRANSACTION_TYPE",
    "DATE OF INSTRUCTIONS": "DATE_SHARED"
})

##APPENDING TO MAIN SHEET
master_file = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\Quotes_and_Undebited.xlsx"
def append_to_sheet(file_path, sheet_name, dataframe):

    workbook = load_workbook(file_path)

    worksheet = workbook[sheet_name]

    start_row = worksheet.max_row + 1

    for row in dataframe.values.tolist():
        worksheet.append(row)

    workbook.save(file_path)

append_to_sheet(
    master_file,
    "Major Quote Headers",
    major_quote
)
append_to_sheet(
    master_file,
    "Undebited Headers",
    undebited
)

##UPDATE IMPORT_LOGS SHEET
log_record = pd.DataFrame([{
    "Message ID": "TEST001",
    "Sender": "lagosmetro@company.com",
    "Subject": "Weekly Report",
    "Processing Date": datetime.now(),
    "Major Quote Rows": len(major_quote),
    "Undebited Rows": len(undebited),
    "Status": "SUCCESS"
}])

append_to_sheet(
    master_file,
    "IMPORT_LOG",
    log_record
)

