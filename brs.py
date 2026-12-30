import streamlit as st
import pandas as pd
import io
import re

from datetime import datetime, date
from decimal import Decimal, InvalidOperation
from collections import defaultdict
from io import BytesIO
from openpyxl.utils import get_column_letter
from openpyxl.styles import Font, Alignment


st.set_page_config(
    page_title="Finance Excel Tools",
    page_icon="📊",
    layout="wide"
)

st.title("Finance Excel Tools")
st.write("Choose a tool below to get started.")

tab1, tab2 = st.tabs([
    "1. Payment & Receipt Merger",
    "2. Excel Reconciliation"
])


with tab1:
    st.header("Payment & Receipt Merger")
    st.write(
        "Upload multiple SAP Receipt and Payment Excel files "
        "and merge them into one Excel file."
    )

    def run_payment_receipt_merger():
        # ==========================================
        # 2. CLOSING BALANCE INPUT
        # ==========================================

        st.subheader("Closing Balance as on 31st March")

        closing_balance = st.number_input(
            "Enter Closing Balance",
            min_value=-999999999999.99,
            max_value=999999999999.99,
            value=0.0,
            step=1000.0,
            format="%.2f"
        )

        # ==========================================
        # 3. REQUIRED COLUMN ORDER
        # ==========================================

        preferred_columns = [
            "Document Date",
            "Posting Date",
            "Document Number",
            "Reference",
            "G/L Account: Long Text",
            "Company Code Currency Value Debit (Dr.)",
            "Company Code Currency Value Credit (Cr.)",
            "Running Balance",
            "Document Currency Value",
            "User Name",
            "Entry Date",
            "Document Header Text",
            "Text",
            "Assignment",
            "Clearing Date",
            "Clearing Document",
            "Reversal document",
            "Reversal Reason",
            "Reversal Ref. No.",
            "Document Currency Key",
            "Company Code Currency Key"
        ]

        # ==========================================
        # 4. FILE NAME IDENTIFICATION
        # ==========================================

        def identify_file_type(filename):

            filename = filename.upper()

            if re.search(r"PAY", filename):
                return "PAYMENT"

            elif re.search(r"REC", filename):
                return "RECEIPT"

            else:
                return "UNKNOWN"


        # ==========================================
        # 5. FILE UPLOAD SECTION
        # ==========================================

        st.subheader("Upload Excel Files")

        uploaded_files = st.file_uploader(
            "Drag and drop your Excel files here",
            type=["xlsx", "xls"],
            accept_multiple_files=True,
            key="excel_uploader"
        )

        if uploaded_files:

            st.success(
                f"{len(uploaded_files)} file(s) uploaded successfully!"
            )

            st.write("### Uploaded Files")

            receipt_files = []
            payment_files = []
            unknown_files = []

            for file in uploaded_files:

                file_type = identify_file_type(file.name)

                if file_type == "RECEIPT":

                    receipt_files.append(file)
                    st.write(f"🟢 RECEIPT: {file.name}")

                elif file_type == "PAYMENT":

                    payment_files.append(file)
                    st.write(f"🔵 PAYMENT: {file.name}")

                else:

                    unknown_files.append(file)

                    st.warning(
                        f"Unrecognized file name: {file.name}"
                    )

            # ==========================================
            # 6. MERGE BUTTON
            # ==========================================

            if st.button(
                "🚀 Merge Excel Files",
                type="primary"
            ):

                receipt_data = []
                payment_data = []

                total_sheets = 0
                processed_files = 0

                files_to_process = (
                    [(f, "RECEIPT") for f in receipt_files]
                    +
                    [(f, "PAYMENT") for f in payment_files]
                )

                if not files_to_process:

                    st.error(
                        "No valid RECEIPT or PAYMENT files found."
                    )

                else:

                    progress_bar = st.progress(0)
                    status_text = st.empty()

                    # ==========================================
                    # 7. PROCESS ALL FILES
                    # ==========================================

                    for file_index, (uploaded_file, file_type) in enumerate(
                        files_to_process
                    ):

                        status_text.write(
                            f"Processing {file_type}: {uploaded_file.name}"
                        )

                        try:

                            sheets = pd.read_excel(
                                uploaded_file,
                                sheet_name=None,
                                dtype=object
                            )

                            processed_files += 1

                            for sheet_name, df in sheets.items():

                                total_sheets += 1

                                # Clean column names
                                df.columns = (
                                    df.columns.astype(str).str.strip()
                                )

                                # Remove completely blank rows
                                df = df.dropna(how="all")

                                # ==================================
                                # 8. REMOVE SUMMARY / TOTAL ROWS
                                # ==================================

                                if "Document Number" in df.columns:

                                    doc_number = (
                                        df["Document Number"]
                                        .fillna("")
                                        .astype(str)
                                        .str.strip()
                                    )

                                    valid_rows = doc_number.ne("")

                                    if "Document Date" in df.columns:

                                        doc_date = (
                                            df["Document Date"]
                                            .fillna("")
                                            .astype(str)
                                            .str.strip()
                                        )

                                        valid_rows = (
                                            valid_rows | doc_date.ne("")
                                        )

                                    df = df[valid_rows]

                                elif "Document Date" in df.columns:

                                    doc_date = (
                                        df["Document Date"]
                                        .fillna("")
                                        .astype(str)
                                        .str.strip()
                                    )

                                    df = df[doc_date.ne("")]

                                df = df.dropna(how="all")

                                if df.empty:
                                    continue

                                # ==================================
                                # 9. RECEIPT / PAYMENT LOGIC
                                # ==================================

                                if file_type == "PAYMENT":

                                    # Payment amount goes into CREDIT (Cr.)

                                    if "Company Code Currency Value" in df.columns:

                                        df["Company Code Currency Value Credit (Cr.)"] = (
                                            df["Company Code Currency Value"]
                                        )

                                        df["Company Code Currency Value"] = pd.NA

                                    elif "Company Code Currency Value Credit (Cr.)" not in df.columns:

                                        df["Company Code Currency Value Credit (Cr.)"] = pd.NA

                                    # Create Debit column if missing
                                    if "Company Code Currency Value Debit (Dr.)" not in df.columns:

                                        df["Company Code Currency Value Debit (Dr.)"] = pd.NA

                                    payment_data.append(df)

                                else:

                                    # Receipt amount stays in DEBIT (Dr.)

                                    if "Company Code Currency Value" in df.columns:

                                        df["Company Code Currency Value Debit (Dr.)"] = (
                                            df["Company Code Currency Value"]
                                        )

                                        df["Company Code Currency Value"] = pd.NA

                                    # Create Credit column if missing
                                    if "Company Code Currency Value Credit (Cr.)" not in df.columns:

                                        df["Company Code Currency Value Credit (Cr.)"] = pd.NA

                                    receipt_data.append(df)

                        except Exception as e:

                            st.error(
                                f"Error processing {uploaded_file.name}: {e}"
                            )

                        progress_bar.progress(
                            (file_index + 1) / len(files_to_process)
                        )

                    # ==========================================
                    # 10. MERGE RECEIPTS FIRST, PAYMENTS LAST
                    # ==========================================

                    all_data = receipt_data + payment_data

                    if not all_data:

                        st.error(
                            "No transaction data found in uploaded files."
                        )

                    else:

                        merged_df = pd.concat(
                            all_data,
                            ignore_index=True,
                            sort=False
                        )

                        # ==========================================
                        # 11. REMOVE OLD COLUMN NAMES
                        # ==========================================

                        merged_df.drop(
                            columns=[
                                "Company Code Currency Value",
                                "Company Code Currency Value (P)"
                            ],
                            errors="ignore",
                            inplace=True
                        )

                        # ==========================================
                        # 12. FILL BLANK AMOUNTS WITH ZERO
                        # ==========================================

                        amount_columns = [
                            "Company Code Currency Value Debit (Dr.)",
                            "Company Code Currency Value Credit (Cr.)"
                        ]

                        for col in amount_columns:

                            if col not in merged_df.columns:

                                merged_df[col] = 0

                            else:

                                merged_df[col] = (
                                    merged_df[col]
                                    .replace(r"^\s*$", pd.NA, regex=True)
                                    .fillna(0)
                                )

                            merged_df[col] = pd.to_numeric(
                                merged_df[col].astype(str).str.replace(
                                    ",", "", regex=False
                                ),
                                errors="coerce"
                            ).fillna(0)

                        # ==========================================
                        # 13. SORT POSTING DATE
                        # OLDEST TO NEWEST
                        # ==========================================

                        if "Posting Date" in merged_df.columns:

                            sort_dates = pd.to_datetime(
                                merged_df["Posting Date"],
                                errors="coerce",
                                dayfirst=True
                            )

                            merged_df = (
                                merged_df.assign(
                                    _sort_date=sort_dates
                                )
                                .sort_values(
                                    by="_sort_date",
                                    ascending=True,
                                    na_position="last",
                                    kind="stable"
                                )
                                .drop(columns=["_sort_date"])
                                .reset_index(drop=True)
                            )

                        # ==========================================
                        # 14. CALCULATE RUNNING BALANCE
                        # ==========================================

                        debit = merged_df[
                            "Company Code Currency Value Debit (Dr.)"
                        ]

                        credit = merged_df[
                            "Company Code Currency Value Credit (Cr.)"
                        ]

                        merged_df["Running Balance"] = (
                            closing_balance + (debit + credit).cumsum()
                        )

                        # ==========================================
                        # 15. ARRANGE COLUMNS
                        # ==========================================

                        existing_preferred = [
                            col for col in preferred_columns
                            if col in merged_df.columns
                        ]

                        remaining_columns = [
                            col for col in merged_df.columns
                            if col not in preferred_columns
                        ]

                        final_columns = (
                            existing_preferred + remaining_columns
                        )

                        merged_df = merged_df[final_columns]

                        # ==========================================
                        # 16. CREATE EXCEL OUTPUT IN MEMORY
                        # ==========================================

                        output = io.BytesIO()

                        with pd.ExcelWriter(
                            output,
                            engine="openpyxl"
                        ) as writer:

                            merged_df.to_excel(
                                writer,
                                sheet_name="Merged Data",
                                index=False,
                                startrow=1
                            )

                            worksheet = writer.sheets["Merged Data"]

                            # ======================================
                            # CLOSING BALANCE DETAILS
                            # ======================================

                            worksheet["G1"] = (
                                "Closing balance as on 31st March"
                            )

                            # Closing balance value shifted from I1 to H1
                            worksheet["H1"] = closing_balance

                            worksheet["G1"].font = Font(
                                bold=True
                            )

                            worksheet["G1"].alignment = Alignment(
                                horizontal="center"
                            )

                            worksheet["H1"].font = Font(
                                bold=True
                            )

                            worksheet["H1"].number_format = '#,##0.00'

                            # ======================================
                            # RUNNING BALANCE FORMULAS
                            # ======================================

                            debit_col = merged_df.columns.get_loc(
                                "Company Code Currency Value Debit (Dr.)"
                            ) + 1

                            credit_col = merged_df.columns.get_loc(
                                "Company Code Currency Value Credit (Cr.)"
                            ) + 1

                            running_col = merged_df.columns.get_loc(
                                "Running Balance"
                            ) + 1

                            debit_letter = get_column_letter(debit_col)

                            credit_letter = get_column_letter(credit_col)

                            running_letter = get_column_letter(running_col)

                            for row in range(3, len(merged_df) + 3):

                                if row == 3:

                                    # First transaction
                                    worksheet[
                                        f"{running_letter}{row}"
                                    ] = (
                                        f"=$H$1+{debit_letter}{row}"
                                        f"+{credit_letter}{row}"
                                    )

                                else:

                                    # Subsequent transactions
                                    worksheet[
                                        f"{running_letter}{row}"
                                    ] = (
                                        f"={running_letter}{row-1}"
                                        f"+{debit_letter}{row}"
                                        f"+{credit_letter}{row}"
                                    )

                            # ======================================
                            # FORMAT RUNNING BALANCE
                            # ======================================

                            for row in range(3, len(merged_df) + 3):

                                worksheet[
                                    f"{running_letter}{row}"
                                ].number_format = '#,##0.00'

                            # ======================================
                            # FREEZE PANES AND FILTER
                            # ======================================

                            worksheet.freeze_panes = "A3"

                            last_column = get_column_letter(
                                len(merged_df.columns)
                            )

                            last_row = len(merged_df) + 2

                            worksheet.auto_filter.ref = (
                                f"A2:{last_column}{last_row}"
                            )

                        output.seek(0)

                        # ==========================================
                        # 17. DISPLAY SUMMARY
                        # ==========================================

                        status_text.success(
                            "Merging completed successfully!"
                        )

                        st.divider()

                        st.subheader("📈 Merge Summary")

                        col1, col2, col3, col4 = st.columns(4)

                        col1.metric(
                            "Files Uploaded",
                            len(uploaded_files)
                        )

                        col2.metric(
                            "Sheets Processed",
                            total_sheets
                        )

                        col3.metric(
                            "Total Records",
                            len(merged_df)
                        )

                        col4.metric(
                            "Total Columns",
                            len(merged_df.columns)
                        )

                        st.write("### Receipt / Payment Summary")

                        col5, col6 = st.columns(2)

                        col5.metric(
                            "Receipt Records",
                            sum(len(df) for df in receipt_data)
                        )

                        col6.metric(
                            "Payment Records",
                            sum(len(df) for df in payment_data)
                        )

                        # ==========================================
                        # 18. PREVIEW DATA
                        # ==========================================

                        st.subheader("Merged Data Preview")

                        st.dataframe(
                            merged_df.head(100),
                            use_container_width=True
                        )

                        # ==========================================
                        # 19. DOWNLOAD EXCEL FILE
                        # ==========================================

                        st.download_button(
                            label="⬇️ Download Merged Excel File",
                            data=output.getvalue(),
                            file_name="merge_file.xlsx",
                            mime=(
                                "application/vnd.openxmlformats-officedocument."
                                "spreadsheetml.sheet"
                            ),
                            type="primary"
                        )

        else:

            st.info(
                "Please drag and drop your Excel files above to get started."
            )



    run_payment_receipt_merger()


with tab2:
    st.header("Excel Reconciliation Tool")
    st.write(
        "Upload two Excel files, select the required sheets, "
        "and compare their transaction records."
    )
    st.info(
        "Transactions will be extracted between the specified "
        "Add and Less headings. Matching uses Date, Particulars "
        "and Amount only."
    )

    def run_excel_reconciliation():
        # =========================================================
        # CONFIGURATION
        # =========================================================

        START_MARKER = "Amount Credited by Bank"
        STOP_MARKER = "Amount Debited by Bank"

        # Canonical column names and their possible Excel headings.
        COLUMN_ALIASES = {
            "Date": [
                "Date",
                "Doc. Date",
                "Doc Date",
                "Document Date",
                "Document Dt",
                "Transaction Date",
                "Txn Date"
            ],

            "Posting Date": [
                "Posting Date",
                "Posting",
                "Post Date"
            ],

            "Voucher No.": [
                "Voucher No.",
                "Voucher No",
                "Voucher Number",
                "Document No.",
                "Document Number"
            ],

            "Cheque No. / Ref. No.": [
                "Cheque No. / Ref. No.",
                "Cheque No",
                "Cheque Number",
                "Ref. No.",
                "Reference No.",
                "Reference Number"
            ],

            "Particulars": [
                "Particulars",
                "Narration",
                "Description",
                "Transaction Details"
            ],

            "Amount": [
                "Amount",
                "Transaction Amount",
                "Value"
            ],

            "Cleared in bank/Posted in SAP on": [
                "Cleared in bank/Posted in SAP on",
                "Cleared in Bank",
                "Posted in SAP on",
                "Cleared Date",
                "Clearing Date"
            ],

            "Journal No.": [
                "Journal No.",
                "Journal No",
                "Journal Number",
                "J.No."
            ]
        }

        # Only these three columns are used for matching.
        MATCH_COLUMNS = [
            "Date",
            "Particulars",
            "Amount"
        ]

        # Preferred order in the output.
        ALL_COLUMNS = [
            "Date",
            "Posting Date",
            "Voucher No.",
            "Cheque No. / Ref. No.",
            "Particulars",
            "Amount",
            "Cleared in bank/Posted in SAP on",
            "Journal No."
        ]


        # =========================================================
        # STREAMLIT PAGE
        # =========================================================


        st.title("Excel Reconciliation Tool")

        st.write(
            "Upload two Excel files, select the required sheets, "
            "and compare their transaction records."
        )

        st.info(
            "Transactions will be extracted between the specified "
            "Add and Less headings. Matching uses Date, Particulars "
            "and Amount only."
        )


        # =========================================================
        # NORMALIZE COLUMN HEADERS
        # =========================================================

        def normalize_header(value):

            if pd.isna(value):
                return ""

            return re.sub(
                r"[^a-z0-9]",
                "",
                str(value).strip().casefold()
            )


        def identify_columns(headers):

            normalized_headers = [
                normalize_header(value)
                for value in headers
            ]

            column_positions = {}

            for canonical_name, aliases in COLUMN_ALIASES.items():

                alias_set = {
                    normalize_header(alias)
                    for alias in aliases
                }

                for index, header in enumerate(normalized_headers):

                    if header in alias_set:

                        column_positions[canonical_name] = index
                        break

            missing = [
                column
                for column in MATCH_COLUMNS
                if column not in column_positions
            ]

            if missing:
                raise ValueError(
                    "Required matching columns not found: "
                    + ", ".join(missing)
                )

            return column_positions


        # =========================================================
        # NORMALIZE VALUES
        # =========================================================

        def clean_text(value):

            if pd.isna(value):
                return ""

            text = str(value).strip().casefold()

            text = re.sub(r"\s+", " ", text)

            return text


        def normalize_date(value):

            if pd.isna(value) or str(value).strip() == "":
                return ""

            if isinstance(value, (datetime, date, pd.Timestamp)):

                return pd.Timestamp(value).strftime("%Y-%m-%d")

            text = str(value).strip()

            parsed = pd.to_datetime(
                text,
                errors="coerce",
                dayfirst=False
            )

            if not pd.isna(parsed):

                return parsed.strftime("%Y-%m-%d")

            return text.casefold()


        def normalize_amount(value):

            if pd.isna(value):
                return ""

            text = str(value).strip()

            if text in ["", "-", "None"]:
                return ""

            text = (
                text.replace(",", "")
                .replace("₹", "")
                .replace("$", "")
                .replace(" ", "")
            )

            negative = (
                text.startswith("(")
                and text.endswith(")")
            )

            text = text.strip("()")

            try:

                amount = Decimal(text)

                if negative:
                    amount = -amount

                return str(
                    amount.quantize(Decimal("0.01"))
                )

            except (InvalidOperation, ValueError):

                return text.casefold()


        # =========================================================
        # CREATE MATCH KEY
        # =========================================================

        def create_match_key(record):

            return (
                normalize_date(record.get("Date")),
                clean_text(record.get("Particulars")),
                normalize_amount(record.get("Amount"))
            )


        # =========================================================
        # GET SHEET NAMES
        # =========================================================

        def get_sheet_names(uploaded_file):

            uploaded_file.seek(0)

            excel_file = pd.ExcelFile(
                uploaded_file,
                engine="openpyxl"
            )

            return excel_file.sheet_names


        # =========================================================
        # FIND START AND STOP MARKERS
        # =========================================================

        def find_marker(df, keyword, start_from=0):

            keyword = keyword.casefold()

            for row_index in range(start_from, len(df)):

                for value in df.iloc[row_index].tolist():

                    if pd.isna(value):
                        continue

                    text = str(value).strip().casefold()

                    if keyword in text:
                        return row_index

            return None


        # =========================================================
        # FIND HEADER ROW
        # =========================================================

        def find_header_row(df, stop_row):

            required = {
                normalize_header("Date"),
                normalize_header("Particulars"),
                normalize_header("Amount")
            }

            for row_index in range(stop_row):

                headers = [
                    normalize_header(value)
                    for value in df.iloc[row_index].tolist()
                ]

                if required.issubset(set(headers)):
                    return row_index

            return None


        # =========================================================
        # EXTRACT TRANSACTION RECORDS
        # =========================================================

        def extract_records(uploaded_file, file_label, sheet_name):

            try:

                uploaded_file.seek(0)

                df = pd.read_excel(
                    uploaded_file,
                    sheet_name=sheet_name,
                    header=None,
                    dtype=object,
                    engine="openpyxl"
                )

            except Exception as e:

                raise ValueError(
                    f"{file_label}: Unable to read sheet "
                    f"'{sheet_name}'. {e}"
                )

            # ---------------------------------------------
            # FIND ADD HEADING
            # ---------------------------------------------

            start_row = find_marker(
                df,
                START_MARKER
            )

            if start_row is None:

                raise ValueError(
                    f"{file_label}: Starting heading not found: "
                    f"{START_MARKER}"
                )

            # ---------------------------------------------
            # FIND LESS HEADING
            # ---------------------------------------------

            stop_row = find_marker(
                df,
                STOP_MARKER,
                start_from=start_row + 1
            )

            if stop_row is None:

                raise ValueError(
                    f"{file_label}: Ending heading not found: "
                    f"{STOP_MARKER}"
                )

            # ---------------------------------------------
            # FIND HEADER ROW
            # ---------------------------------------------

            header_row = find_header_row(
                df,
                start_row
            )

            if header_row is None:

                raise ValueError(
                    f"{file_label}: Could not identify the header row "
                    f"before the Add heading in sheet '{sheet_name}'. "
                    "Date, Particulars and Amount must be present."
                )

            headers = df.iloc[header_row].tolist()

            column_positions = identify_columns(headers)

            available_columns = [
                column
                for column in ALL_COLUMNS
                if column in column_positions
            ]

            # ---------------------------------------------
            # EXTRACT RECORDS BETWEEN ADD AND LESS
            # ---------------------------------------------

            records = []

            for row_index in range(start_row + 1, stop_row):

                record = {}

                for column in available_columns:

                    col_index = column_positions[column]

                    record[column] = df.iloc[
                        row_index,
                        col_index
                    ]

                # Skip completely empty rows.
                if all(
                    pd.isna(value) or str(value).strip() == ""
                    for value in record.values()
                ):
                    continue

                # Skip rows without a transaction date.
                if (
                    pd.isna(record.get("Date"))
                    or str(record.get("Date")).strip() == ""
                ):
                    continue

                # Ensure mandatory fields exist.
                for column in MATCH_COLUMNS:

                    if column not in record:
                        record[column] = ""

                record["Match Key"] = create_match_key(record)

                records.append(record)

            return records, available_columns


        # =========================================================
        # COMPARE FILE 1 AND FILE 2
        # =========================================================

        def compare_records(records1, records2, output_columns):

            file2_lookup = defaultdict(list)

            # Store File 2 records using the matching key.
            for record in records2:

                file2_lookup[
                    record["Match Key"]
                ].append(record)

            matched = []
            file1_only = []

            # ---------------------------------------------
            # MATCH FILE 1 RECORDS
            # ---------------------------------------------

            for record1 in records1:

                key = record1["Match Key"]

                if file2_lookup[key]:

                    # Remove one occurrence to handle duplicates.
                    record2 = file2_lookup[key].pop(0)

                    # Show each column only once.
                    # Values are taken from File 1 for the
                    # Matched output.
                    matched_record = {}

                    for column in output_columns:

                        matched_record[column] = record1.get(
                            column,
                            ""
                        )

                    matched.append(matched_record)

                else:

                    unmatched_record = {}

                    for column in output_columns:

                        unmatched_record[column] = record1.get(
                            column,
                            ""
                        )

                    file1_only.append(unmatched_record)

            # ---------------------------------------------
            # REMAINING FILE 2 RECORDS
            # ---------------------------------------------

            file2_only = []

            for remaining_records in file2_lookup.values():

                for record2 in remaining_records:

                    unmatched_record = {}

                    for column in output_columns:

                        unmatched_record[column] = record2.get(
                            column,
                            ""
                        )

                    file2_only.append(unmatched_record)

            return matched, file1_only, file2_only


        # =========================================================
        # CREATE EXCEL REPORT
        # =========================================================

        def create_excel_report(
            records1,
            records2,
            matched,
            file1_only,
            file2_only,
            file1_columns,
            file2_columns
        ):

            output = BytesIO()

            # ---------------------------------------------
            # SUMMARY
            # ---------------------------------------------

            matching_percentage = (
                round(len(matched) / len(records1) * 100, 2)
                if records1 else 0
            )

            summary = pd.DataFrame({

                "Description": [
                    "Total Records in File 1",
                    "Total Records in File 2",
                    "Total Matched Records",
                    "Records Only in File 1",
                    "Records Only in File 2",
                    "Matching Percentage (File 1)"
                ],

                "Count": [
                    len(records1),
                    len(records2),
                    len(matched),
                    len(file1_only),
                    len(file2_only),
                    f"{matching_percentage}%"
                ]

            })

            # ---------------------------------------------
            # WRITE EXCEL REPORT
            # ---------------------------------------------

            with pd.ExcelWriter(
                output,
                engine="openpyxl"
            ) as writer:

                summary.to_excel(
                    writer,
                    sheet_name="Summary",
                    index=False
                )

                # Matched: one column per field, no File 1/File 2
                # duplicate column names.
                pd.DataFrame(
                    matched,
                    columns=file1_columns
                ).to_excel(
                    writer,
                    sheet_name="Matched",
                    index=False
                )

                # File 1 unmatched records.
                pd.DataFrame(
                    file1_only,
                    columns=file1_columns
                ).to_excel(
                    writer,
                    sheet_name="File1_Only",
                    index=False
                )

                # File 2 unmatched records.
                pd.DataFrame(
                    file2_only,
                    columns=file2_columns
                ).to_excel(
                    writer,
                    sheet_name="File2_Only",
                    index=False
                )

                # -----------------------------------------
                # FORMAT WORKSHEETS
                # -----------------------------------------

                for ws in writer.book.worksheets:

                    ws.freeze_panes = "A2"

                    if ws.max_row > 0 and ws.max_column > 0:
                        ws.auto_filter.ref = ws.dimensions

                    for column_cells in ws.columns:

                        max_length = max(
                            len(str(cell.value))
                            if cell.value is not None else 0
                            for cell in column_cells
                        )

                        ws.column_dimensions[
                            column_cells[0].column_letter
                        ].width = min(
                            max_length + 3,
                            55
                        )

            output.seek(0)

            return output


        # =========================================================
        # FILE UPLOAD SECTION
        # =========================================================

        st.divider()

        col1, col2 = st.columns(2)

        file1 = None
        file2 = None
        sheet1 = None
        sheet2 = None

        # ---------------------------------------------
        # FILE 1
        # ---------------------------------------------

        with col1:

            st.subheader("Excel File 1")

            file1 = st.file_uploader(
                "Upload first Excel file",
                type=["xlsx", "xlsm"],
                key="file1"
            )

            if file1 is not None:

                try:

                    sheet_names1 = get_sheet_names(file1)

                    sheet1 = st.selectbox(
                        "Select Sheet from Excel File 1",
                        options=sheet_names1,
                        key="sheet1"
                    )

                except Exception as e:

                    st.error(
                        f"Unable to read File 1: {str(e)}"
                    )


        # ---------------------------------------------
        # FILE 2
        # ---------------------------------------------

        with col2:

            st.subheader("Excel File 2")

            file2 = st.file_uploader(
                "Upload second Excel file",
                type=["xlsx", "xlsm"],
                key="file2"
            )

            if file2 is not None:

                try:

                    sheet_names2 = get_sheet_names(file2)

                    sheet2 = st.selectbox(
                        "Select Sheet from Excel File 2",
                        options=sheet_names2,
                        key="sheet2"
                    )

                except Exception as e:

                    st.error(
                        f"Unable to read File 2: {str(e)}"
                    )


        # =========================================================
        # RUN RECONCILIATION
        # =========================================================

        st.divider()

        if st.button(
            "Compare Excel Files",
            type="primary",
            use_container_width=True
        ):

            if file1 is None or file2 is None:

                st.error("Please upload both Excel files.")

            elif sheet1 is None or sheet2 is None:

                st.error("Please select a sheet from both files.")

            else:

                try:

                    with st.spinner(
                        "Reading Excel files and comparing transactions..."
                    ):

                        # Extract records.
                        records1, file1_columns = extract_records(
                            file1,
                            "File 1",
                            sheet1
                        )

                        records2, file2_columns = extract_records(
                            file2,
                            "File 2",
                            sheet2
                        )

                        # Matching uses Date, Particulars and Amount.
                        # Output columns are taken from File 1 for
                        # Matched and File1_Only.
                        matched, file1_only, file2_only = compare_records(
                            records1,
                            records2,
                            file1_columns
                        )

                        # Create Excel report.
                        report = create_excel_report(
                            records1,
                            records2,
                            matched,
                            file1_only,
                            file2_only,
                            file1_columns,
                            file2_columns
                        )

                    st.success(
                        "Excel reconciliation completed successfully!"
                    )

                    # -----------------------------------------
                    # SUMMARY
                    # -----------------------------------------

                    st.subheader("Reconciliation Summary")

                    c1, c2, c3, c4 = st.columns(4)

                    c1.metric(
                        "File 1 Records",
                        len(records1)
                    )

                    c2.metric(
                        "File 2 Records",
                        len(records2)
                    )

                    c3.metric(
                        "Matched Records",
                        len(matched)
                    )

                    c4.metric(
                        "Unmatched Records",
                        len(file1_only) + len(file2_only)
                    )

                    st.divider()

                    # -----------------------------------------
                    # MATCHED RECORDS
                    # -----------------------------------------

                    st.subheader("Matched Records")

                    if matched:

                        st.dataframe(
                            pd.DataFrame(
                                matched,
                                columns=file1_columns
                            ),
                            use_container_width=True
                        )

                    else:

                        st.warning(
                            "No matching records found."
                        )

                    # -----------------------------------------
                    # FILE 1 ONLY
                    # -----------------------------------------

                    st.subheader("Records Only in File 1")

                    if file1_only:

                        st.dataframe(
                            pd.DataFrame(
                                file1_only,
                                columns=file1_columns
                            ),
                            use_container_width=True
                        )

                    else:

                        st.success(
                            "All File 1 records matched."
                        )

                    # -----------------------------------------
                    # FILE 2 ONLY
                    # -----------------------------------------

                    st.subheader("Records Only in File 2")

                    if file2_only:

                        st.dataframe(
                            pd.DataFrame(
                                file2_only,
                                columns=file2_columns
                            ),
                            use_container_width=True
                        )

                    else:

                        st.success(
                            "All File 2 records matched."
                        )

                    st.divider()

                    # -----------------------------------------
                    # DOWNLOAD REPORT
                    # -----------------------------------------

                    st.subheader("Download Reconciliation Report")

                    st.download_button(
                        label="Download Excel Result",
                        data=report,
                        file_name="Reconciliation_Result.xlsx",
                        mime=(
                            "application/vnd.openxmlformats-officedocument."
                            "spreadsheetml.sheet"
                        ),
                        use_container_width=True
                    )

                except Exception as e:

                    st.error(
                        f"Error: {str(e)}"
                    )

    run_excel_reconciliation()
