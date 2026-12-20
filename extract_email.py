import shutil
from datetime import datetime
from openpyxl import load_workbook
import pandas as pd
import os
import json

# =====================================================
# CONFIGURATION
# =====================================================
try: 
    file_path = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\emails\AAMkAGFkOTAxZWVmLWZhM2UtNDEwYy1hMzc1LWE4NWM0NjY1ZDQ3YgBGAAAAAABKHM5Dibf1QoeX99AFp-_lBwATGzNCM6ZhTqrxWlZ0qce-AAAAAAEMAAATGzNCM6ZhTqrxWlZ0qce-AAGuiQjjAAA=.html"

    master_file = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\Quotes_and_Undebited.xlsx"

    incoming_folder = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\incoming_emails"
    processed_folder = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\processed_emails"
    failed_folder = r"C:\Users\g-chukwuma\OneDrive - Leadway Assurance Company Ltd\Documents\WeeklyReportAutomation\failed_emails"
    
    json_file = file_path.replace(".html", ".json")

    def process_email(file_path):
        message_id = os.path.splitext(
            os.path.basename(file_path)
        )[0]

        json_file = file_path.replace(".html", ".json")
        with open(json_file, "r") as f:
            metadata = json.load(f)

        reporting_date = metadata["received_date"]
        source_email = metadata["sender"]

        ##BRANCH MAPPING

        branch_map = pd.read_excel(
            master_file,
            sheet_name="Branch Mapping"
        )

        sender_record = branch_map[
            branch_map["Sender Email"].str.lower() ==
            source_email.lower()
        ]

        if sender_record.empty:

            raise Exception(
                f"Sender {source_email} not found in Branch Mapping sheet"
            )

        branch = sender_record.iloc[0]["Branch"]
        region = "Lagos"




        # =====================================================
        # DUPLICATE CHECK
        # =====================================================

        def already_processed(workbook_path, message_id):

            try:
                log_df = pd.read_excel(
                    workbook_path,
                    sheet_name="IMPORT_LOG"
                )

                return str(message_id) in \
                    log_df["Message ID"].astype(str).values

            except Exception:
                return False


        if already_processed(master_file, message_id):
            print("Email already processed.")
            exit()

        # =====================================================
        # APPEND FUNCTION
        # =====================================================

        def append_to_sheet(file_path, sheet_name, dataframe):

            workbook = load_workbook(file_path)

            worksheet = workbook[sheet_name]

            next_row = worksheet.max_row

            while next_row > 1:

                if any(
                    cell.value is not None
                    for cell in worksheet[next_row]
                ):
                    break

                next_row -= 1

            next_row += 1

            for row in dataframe.values.tolist():

                for col_num, value in enumerate(row, start=1):

                    worksheet.cell(
                        row=next_row,
                        column=col_num,
                        value=value
                    )

                next_row += 1

            workbook.save(file_path)

        # =====================================================
        # READ HTML TABLES
        # =====================================================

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
        # =====================================================
        # CLEAN COLUMN NAMES
        # =====================================================

        major_quote.columns = major_quote.columns.astype(str).str.strip()
        undebited.columns = undebited.columns.astype(str).str.strip()

        # =====================================================
        # REMOVE SERIAL NUMBER COLUMN
        # =====================================================

        for df in [major_quote, undebited]:

            cols_to_drop = []

            for col in df.columns:

                clean_col = str(col).strip().upper()

                if clean_col in [
                    "S/N",
                    "SN",
                    "SNO",
                    "SERIAL NO",
                    "SERIAL NUMBER"
                ]:
                    cols_to_drop.append(col)

            if cols_to_drop:
                df.drop(columns=cols_to_drop, inplace=True)

        # =====================================================
        # ADD AUDIT FIELDS
        # =====================================================

        for df in [major_quote, undebited]:

            df["REPORTING_DATE"] = reporting_date
            df["BRANCH"] = branch
            df["REGION"] = region
            df["SOURCE_EMAIL"] = source_email

        # =====================================================
        # RENAME COLUMNS
        # =====================================================

        major_quote = major_quote.rename(columns={
            "PROPOSER": "INSURED",
            "CLASS": "POLICY_CLASS",
            "INTERMEDIARIES": "BROKER",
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

        # =====================================================
        # APPEND TO MAIN WORKBOOK
        # =====================================================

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

        # =====================================================
        # UPDATE IMPORT LOG
        # =====================================================

        log_record = pd.DataFrame([{
            "Message ID": message_id,
            "Sender": source_email,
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

        print("Import completed successfully.")

    for file in os.listdir(incoming_folder):

        if file.endswith(".html"):

            file_path = os.path.join(
                incoming_folder,
                file
            )

            process_email(file_path)

    shutil.move(
        file_path,
        processed_folder
    )

    shutil.move(
        json_file,
        processed_folder
    )

except Exception as e:
    shutil.move(
    file_path,
    failed_folder
    )
    print(e)