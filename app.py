# THIS IS BUILT TO SERVE PDF STATEMENTS TO EXCEL FORMAT

import streamlit as st
import PyPDF2
import pandas as pd
import re
import io

# UI FOR THE APP

st.set_page_config(
    page_title="PDF Bank Statement Converter by K_M_11",
    layout="wide"
)

st.title("Bank Statement to Excel Converter K_M")
st.write("Upload your bank statement PDF → Get structured Excel output")

uploaded_file = st.file_uploader(
    "Upload Bank Statement PDF",
    type=["pdf"]
)

if uploaded_file is not None:

    reader = PyPDF2.PdfReader(uploaded_file)

    full_text = ""

    # READ PDF TEXT
    for page in reader.pages:

        text = page.extract_text()

        if text:
            full_text += text + "\n"

    # SPLIT INTO LINES
    lines = full_text.split("\n")

    rows = []

    currentdate = None

    # LOOP THROUGH EACH LINE
    for line in lines:

        line = line.strip()

        # EXTRACT DATE
        datematch = re.match(r"(\d{2}/\d{2}/\d{4})", line)

        if datematch:
            currentdate = datematch.group()

        # EXTRACT AMOUNTS
        amountmatch = re.findall(r"\d[\d,]*\.\d{2}", line)

        # PROCESS ROWS WITH 2 VALUES
        if (
                len(amountmatch) == 2
                and currentdate
                and (
                    "deposit" in line.lower()
                    or "debit" in line.lower()
                    or "payment" in line.lower()
                    or "purchase" in line.lower()
                    or "withdrawal" in line.lower()
                    or "transfer" in line.lower()
                    or "ach" in line.lower()
                )
            ):

            # CREDIT TRANSACTION
            if "deposit" in line.lower():

                Debit = "0"
                Credit = amountmatch[0]
                Balance = amountmatch[1]

            # DEBIT TRANSACTION
            else:

                Debit = amountmatch[0]
                Credit = "0"
                Balance = amountmatch[1]

            # APPEND ROW
            rows.append([
                currentdate,
                Debit,
                Credit,
                Balance
            ])

    # CREATE DATAFRAME
    if len(rows) > 0:

        df = pd.DataFrame(
            rows,
            columns=[
                "Date",
                "Withdrawal",
                "Deposit",
                "Balance"
            ]
        )

        # CLEAN DATA
        for column in ["Withdrawal", "Deposit", "Balance"]:

            df[column] = (
                df[column]
                .fillna("0")
                .astype(str)
                .str.replace(",", "", regex=False)
                .str.strip()
            )

        # FORMAT DATE
        df["Date"] = pd.to_datetime(
            df["Date"],
            format="%m/%d/%Y",
            errors="coerce"
        )

        # SHOW SUCCESS
        st.success("✅ Data Extracted Successfully")

        # SHOW DATAFRAME
        st.dataframe(df, use_container_width=True)

        # CREATE EXCEL FILE
        output = io.BytesIO()

        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, index=False)

        excel_data = output.getvalue()

        # DOWNLOAD BUTTON
        st.download_button(
            label="📥 Download Excel",
            data=excel_data,
            file_name=uploaded_file.name.replace(".pdf", ".xlsx"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key="download_excel"
        )

    else:

        st.error("❌ No transaction data found in PDF")