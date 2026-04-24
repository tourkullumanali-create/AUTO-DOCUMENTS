import os
import pandas as pd
from docx import Document
from datetime import datetime
from docx2pdf import convert
import streamlit as st

# ---- Configuration ----
BASE_FOLDER = "auto_documents"   # Render पर local folder
EXCEL_MASTER = os.path.join(BASE_FOLDER, "AD_ASSP_DATA.xlsx")

# ---- Streamlit Form ----
st.title("Dealer Automation Document Generator")

town = st.text_input("Enter Town")
type_ = st.selectbox("Enter Type", ["AD", "ASSP"])
applicant_name = st.text_input("Enter Applicant Name")
firm_name = st.text_input("Enter Firm Name")
amd_code = st.text_input("Enter AMD Code")
amd_name = st.text_input("Enter AMD Name")
amd_town = st.text_input("Enter AMD Town")

if st.button("Generate Documents"):
    date = datetime.now().strftime("%d-%m-%Y")
    data = {
        "TOWN": town,
        "TYPE": type_,
        "APPLICANT_NAME": applicant_name,
        "FIRM_NAME": firm_name,
        "AMD_CODE": amd_code,
        "AMD_NAME": amd_name,
        "AMD_TOWN": amd_town,
        "DATE": date
    }

    # ---- Update Excel ----
    os.makedirs(BASE_FOLDER, exist_ok=True)
    df_new = pd.DataFrame([data])
    if os.path.exists(EXCEL_MASTER):
        df_existing = pd.read_excel(EXCEL_MASTER)
        df_final = pd.concat([df_existing, df_new], ignore_index=True)
    else:
        df_final = df_new
    df_final.to_excel(EXCEL_MASTER, index=False, engine="openpyxl")
    st.success(f"Master Excel updated: {EXCEL_MASTER}")

    # ---- Create Town Folder ----
    town_folder = os.path.join(BASE_FOLDER, town)
    os.makedirs(town_folder, exist_ok=True)

    # ---- Generate Documents ----
    template_folder = os.path.join(BASE_FOLDER, type_)
    if not os.path.exists(template_folder):
        st.error(f"Template folder '{template_folder}' not found.")
    else:
        for file in os.listdir(template_folder):
            if file.endswith(".docx"):
                template_name = file.replace(".docx", "").split("(")[0].strip()
                word_filename = f"{template_name}_{town}_{applicant_name}_{date}.docx"
                word_output = os.path.join(town_folder, word_filename)

                doc = Document(os.path.join(template_folder, file))
                for p in doc.paragraphs:
                    for key, value in data.items():
                        if f"{{{{{key}}}}}" in p.text:
                            p.text = p.text.replace(f"{{{{{key}}}}}", str(value))
                for table in doc.tables:
                    for row in table.rows:
                        for cell in row.cells:
                            for key, value in data.items():
                                if f"{{{{{key}}}}}" in cell.text:
                                    cell.text = cell.text.replace(f"{{{{{key}}}}}", str(value))
                doc.save(word_output)
                st.success(f"Created Word file: {word_output}")

                # Convert to PDF
                try:
                    pdf_file = word_output.replace(".docx", ".pdf")
                    convert(word_output, pdf_file)
                    st.success(f"Created PDF file: {pdf_file}")
                except Exception as e:
                    st.error(f"Error converting {word_output} to PDF: {e}")
