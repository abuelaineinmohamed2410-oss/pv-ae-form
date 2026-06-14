import streamlit as st
from docx import Document
import pandas as pd

st.set_page_config(page_title="PV AE Online System", layout="wide")

st.title("🧾 Adverse Event Reporting Form (Online System)")

# -----------------------------
# SESSION STORAGE
# -----------------------------
if "drugs" not in st.session_state:
    st.session_state.drugs = []

if "aes" not in st.session_state:
    st.session_state.aes = []

# =============================
# 1. PRODUCT INFORMATION
# =============================
st.header("1. Product Information")

product_name = st.text_input("Product Name", "Entresto 50 mg")
context = st.text_input("Context of Use", "Program product")

suspected = st.selectbox(
    "Suspected to cause AE?",
    ["Unknown / Not reported", "Yes", "No"]
)

start_date = st.text_input("Start Date", "NA")
end_date = st.text_input("End Date", "NA")

indication = st.text_input("Indication", "HF")
route = st.text_input("Route", "Oral")
dose = st.text_input("Dose", "50 mg")
frequency = st.text_input("Frequency", "half tablet twice daily")

# =============================
# 2. ADDITIONAL PRODUCTS
# =============================
st.header("2. Additional Products")

with st.form("drug_form"):
    d_name = st.text_input("Product Name")
    d_dose = st.text_input("Dose")
    d_route = st.text_input("Route")
    d_ind = st.text_input("Indication")
    add = st.form_submit_button("Add Product")

    if add:
        st.session_state.drugs.append({
            "name": d_name,
            "dose": d_dose,
            "route": d_route,
            "ind": d_ind
        })

st.dataframe(pd.DataFrame(st.session_state.drugs))

# =============================
# 3. ADVERSE EVENTS
# =============================
st.header("3. Adverse Events")

with st.form("ae_form"):
    ae = st.text_input("Adverse Event", "Off label dose")
    causality = st.text_input("Causality", "NA")
    outcome = st.text_input("Outcome", "NA")
    serious = st.text_input("Seriousness", "NA")
    desc = st.text_area("Description")

    add_ae = st.form_submit_button("Add AE")

    if add_ae:
        st.session_state.aes.append({
            "ae": ae,
            "causality": causality,
            "outcome": outcome,
            "serious": serious,
            "desc": desc
        })

st.dataframe(pd.DataFrame(st.session_state.aes))

# =============================
# 4. PATIENT INFO
# =============================
st.header("4. Patient Information")

gender = st.selectbox("Gender", ["Male", "Female"])
age = st.number_input("Age", value=56)
dob = st.text_input("Date of Birth", "01/12/1969")
patient_id = st.text_input("Patient ID", "0012-0004-0607-XX")
initials = st.text_input("Initials", "T.A.S")

# =============================
# 5. CONTACT INFO
# =============================
st.header("5. Contact Information")

country = st.text_input("Country", "Egypt")
mrd = st.text_input("MRD Date", "24-Apr-26")

patient_consent = st.selectbox("Patient Consent", ["Yes", "No"])
hcp_consent = st.selectbox("HCP Consent", ["Yes", "No"])

# =============================
# GENERATE WORD FILE
# =============================
st.header("6. Generate Report")

if st.button("📄 Generate Word Report"):

    doc = Document()
    doc.add_heading("Adverse Event Reporting Form", 0)

    # PRODUCT
    doc.add_heading("1. Product Information", level=1)
    doc.add_paragraph(f"Product Name: {product_name}")
    doc.add_paragraph(f"Context: {context}")
    doc.add_paragraph(f"Suspected: {suspected}")
    doc.add_paragraph(f"Start Date: {start_date}")
    doc.add_paragraph(f"End Date: {end_date}")
    doc.add_paragraph(f"Indication: {indication}")
    doc.add_paragraph(f"Route: {route}")
    doc.add_paragraph(f"Dose: {dose}")
    doc.add_paragraph(f"Frequency: {frequency}")

    # ADDITIONAL PRODUCTS
    doc.add_heading("2. Additional Products", level=1)
    for d in st.session_state.drugs:
        doc.add_paragraph(f"{d['name']} | {d['dose']} | {d['route']} | {d['ind']}")

    # AEs
    doc.add_heading("3. Adverse Events", level=1)
    for a in st.session_state.aes:
        doc.add_paragraph(
            f"{a['ae']} | Causality: {a['causality']} | "
            f"Outcome: {a['outcome']} | Seriousness: {a['serious']}"
        )
        doc.add_paragraph(f"Description: {a['desc']}")

    # PATIENT
    doc.add_heading("4. Patient Information", level=1)
    doc.add_paragraph(f"Gender: {gender}")
    doc.add_paragraph(f"Age: {age}")
    doc.add_paragraph(f"DOB: {dob}")
    doc.add_paragraph(f"Patient ID: {patient_id}")
    doc.add_paragraph(f"Initials: {initials}")

    # CONTACT
    doc.add_heading("5. Contact Information", level=1)
    doc.add_paragraph(f"Country: {country}")
    doc.add_paragraph(f"MRD: {mrd}")
    doc.add_paragraph(f"Patient Consent: {patient_consent}")
    doc.add_paragraph(f"HCP Consent: {hcp_consent}")

    file_name = "PV_QC_Report.docx"
    doc.save(file_name)

    st.success("Report generated successfully!")
    st.download_button("⬇ Download Word File", open(file_name, "rb"), file_name)