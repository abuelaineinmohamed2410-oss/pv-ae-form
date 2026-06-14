import streamlit as st
from docx import Document
import pandas as pd

st.set_page_config(page_title="PV AE System", layout="wide")

st.title("🧾 Pharmacovigilance AE Reporting System (PRO)")

# =========================
# SESSION STATE
# =========================
if "products" not in st.session_state:
    st.session_state.products = []

if "aes" not in st.session_state:
    st.session_state.aes = []

# =========================
# 1. PROGRAM PRODUCT (FIXED)
# =========================
st.header("1. Program Product (Entresto)")

program_product = {
    "name": "Entresto",
    "dose": st.text_input("Dose"),
    "route": st.text_input("Route"),
    "frequency": st.text_input("Frequency"),
    "start": st.text_input("Start Date"),
    "end": st.text_input("End Date"),
    "indication": st.text_input("Indication"),
    "suspected": st.selectbox("Suspected", ["Unknown", "Yes", "No"])
}

# =========================
# 2. ADDITIONAL PRODUCTS (PRO FORM)
# =========================
st.header("2. Additional Products")

with st.expander("➕ Add Additional Product"):
    with st.form("add_product"):
        p_name = st.text_input("Product Name")
        p_dose = st.text_input("Dose")
        p_route = st.text_input("Route")
        p_start = st.text_input("Start Date")
        p_end = st.text_input("End Date")
        p_ind = st.text_input("Indication")
        p_sus = st.selectbox("Suspected?", ["Unknown", "Yes", "No"])

        submit_p = st.form_submit_button("Save Product")

        if submit_p:
            st.session_state.products.append({
                "name": p_name,
                "dose": p_dose,
                "route": p_route,
                "start": p_start,
                "end": p_end,
                "ind": p_ind,
                "sus": p_sus
            })

st.dataframe(pd.DataFrame(st.session_state.products))

# =========================
# 3. ADVERSE EVENTS (PRO FORM)
# =========================
st.header("3. Adverse Events")

with st.expander("➕ Add Adverse Event"):
    with st.form("add_ae"):
        ae_name = st.text_input("Event Name")
        ae_start = st.text_input("Start Date")
        ae_end = st.text_input("End Date")
        ae_caus = st.text_input("Causality")
        ae_out = st.text_input("Outcome")
        ae_ser = st.text_input("Seriousness")
        ae_desc = st.text_area("Description")

        submit_ae = st.form_submit_button("Save AE")

        if submit_ae:
            st.session_state.aes.append({
                "name": ae_name,
                "start": ae_start,
                "end": ae_end,
                "caus": ae_caus,
                "out": ae_out,
                "ser": ae_ser,
                "desc": ae_desc
            })

st.dataframe(pd.DataFrame(st.session_state.aes))

# =========================
# 4. PATIENT INFO
# =========================
st.header("4. Patient Information")

gender = st.selectbox("Gender", ["Male", "Female"])
age = st.number_input("Age", value=50)
dob = st.text_input("DOB")
patient_id = st.text_input("Patient ID")
initials = st.text_input("Initials")

# =========================
# 5. CONTACT
# =========================
st.header("5. Contact Information")

country = st.text_input("Country")
mrd = st.text_input("MRD Date")
patient_consent = st.selectbox("Patient Consent", ["Yes", "No"])
hcp_consent = st.selectbox("HCP Consent", ["Yes", "No"])

# =========================
# 6. GENERATE REPORT
# =========================
st.header("6. Generate QC Report")

if st.button("📄 Generate Word File"):

    doc = Document()
    doc.add_heading("Adverse Event Reporting Form", 0)

    # PROGRAM PRODUCT
    doc.add_heading("1. Program Product", level=1)
    doc.add_paragraph(f"Name: {program_product['name']}")
    doc.add_paragraph(f"Dose: {program_product['dose']}")
    doc.add_paragraph(f"Route: {program_product['route']}")
    doc.add_paragraph(f"Frequency: {program_product['frequency']}")
    doc.add_paragraph(f"Start: {program_product['start']}")
    doc.add_paragraph(f"End: {program_product['end']}")
    doc.add_paragraph(f"Indication: {program_product['indication']}")
    doc.add_paragraph(f"Suspected: {program_product['suspected']}")

    # ADDITIONAL PRODUCTS
    doc.add_heading("2. Additional Products", level=1)
    for p in st.session_state.products:
        doc.add_paragraph(
            f"{p['name']} | {p['dose']} | {p['route']} | "
            f"{p['start']} - {p['end']} | {p['ind']} | Suspected: {p['sus']}"
        )

    # AES
    doc.add_heading("3. Adverse Events", level=1)
    for a in st.session_state.aes:
        doc.add_paragraph(
            f"{a['name']} | {a['start']} - {a['end']} | "
            f"Causality: {a['caus']} | Outcome: {a['out']} | Seriousness: {a['ser']}"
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

    file_name = "QC_AE_Report.docx"
    doc.save(file_name)

    st.success("Report generated successfully!")
    st.download_button("⬇ Download Word File", open(file_name, "rb"), file_name)
