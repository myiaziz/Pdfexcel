import streamlit as st
import pdfplumber
import pandas as pd
import re
from io import BytesIO

st.title("📄 PDF to Excel Converter")

uploaded_file = st.file_uploader("Upload a PDF file", type=["pdf"])

if uploaded_file is not None:
    st.success("PDF uploaded successfully!")

    # Button to trigger conversion
    if st.button("Convert to Excel"):
        with pdfplumber.open(uploaded_file) as pdf:
            output = BytesIO()
            writer = pd.ExcelWriter(output, engine="openpyxl")

            table_count = 0
            for page_num, page in enumerate(pdf.pages, start=1):
                tables = page.extract_tables()
                text = page.extract_text() or ""

                for t_index, table in enumerate(tables, start=1):
                    df = pd.DataFrame(table[1:], columns=table[0])

                    # Try to find a title above the table in text
                    title = f"Page{page_num}_Table{t_index}"
                    lines = text.split("\n")
                    if lines:
                        # crude heuristic: take the line before the first table row
                        possible_title = lines[0].strip()
                        if len(possible_title) > 0 and len(possible_title) < 50:
                            title = re.sub(r"[\\/*?:\\[\\]]", "_", possible_title)

                    # Ensure sheet name length <= 31 (Excel limit)
                    sheet_name = title[:31]
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
                    table_count += 1

            writer.close()
            output.seek(0)

            st.download_button(
                label="📥 Download Excel file",
                data=output,
                file_name="converted_tables.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )

            st.info(f"Extracted {table_count} tables into Excel.")
