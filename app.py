# Cleaned app.py – no function definitions, pure indentation
import streamlit as st
import pandas as pd
from streamlit_gsheets import GSheetsConnection
import datetime
import os
import shutil

# --- Configuration ------------------------------------------------
TEMPLATE_PATH = 'Rapport Techniciens.xlsx'
WORKING_FILE = 'Rapport_En_Cours.xlsx'
ARCHIVE_FOLDER = 'Archives'

# Ensure archive folder exists
if not os.path.exists(ARCHIVE_FOLDER):
    os.makedirs(ARCHIVE_FOLDER)

# --- Load dropdown data from "Données" sheet -----------------
clients, machines, techniciens = [], [], []
try:
    if os.path.exists(TEMPLATE_PATH):
        import openpyxl
        wb = openpyxl.load_workbook(TEMPLATE_PATH, data_only=True)
        if 'Données' in wb.sheetnames:
            ws = wb['Données']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]: clients.append(str(row[0]))
                if row[1]: machines.append(str(row[1]))
                if row[2]: techniciens.append(str(row[2]))
except Exception as e:
    st.error(f"Erreur de lecture des données : {e}")

# --- Ensure working file exists ---------------------------------
if not os.path.exists(WORKING_FILE):
    if os.path.exists(TEMPLATE_PATH):
        shutil.copy(TEMPLATE_PATH, WORKING_FILE)
    else:
        st.error("Fichier modèle introuvable.")

# --- Streamlit UI setup ----------------------------------------
st.set_page_config(page_title="Rapport d'Intervention", layout="centered")
st.title("🛠️ Rapport d'Intervention")

# Connect to Google Sheets via Streamlit connection API
try:
    conn = st.connection("gsheets")  # type: ignore[arg-type]
except Exception as e:
    st.error(f"Erreur de connexion à gsheets : {e}")
    st.stop()

sheet_url = st.secrets.get("gsheets_url", "")
if not sheet_url:
    st.error("⚠️ Le secret 'gsheets_url' est manquant. Veuillez le configurer dans les Secrets de Streamlit.")
    st.stop()

# --- 1. Informations Générales ---------------------------------
st.subheader("1. Informations Générales")
col_info1, col_info2 = st.columns(2)
with col_info1:
    selected_techn = st.selectbox("Technicien", ["Sélectionner"] + techniciens)
    selected_client = st.text_input("Client")
with col_info2:
    selected_machine = st.selectbox("Machine", ["Sélectionner"] + machines)
    date_val = st.date_input("Date de l'intervention", datetime.date.today())

st.divider()

# --- 2. Détails de l'intervention -------------------------------
st.subheader("2. Détails de l'intervention")

# Trajets (bleu clair)
st.markdown('<div style="background-color:#e3f2fd;padding:15px;border-radius:10px;border:1px solid #bbdefb;">', unsafe_allow_html=True)
st.markdown("### 🚗 Trajets")
c1, c2 = st.columns(2)
with c1:
    t_aller_de = st.text_input("Trajet Aller (De)", key="ta_de")
    t_aller_a = st.text_input("Trajet Aller (À)", key="ta_a")
with c2:
    t_retour_de = st.text_input("Trajet Retour (De)", key="tr_de")
    t_retour_a = st.text_input("Trajet Retour (À)", key="tr_ar")
st.markdown('</div>', unsafe_allow_html=True)

# Horaires
st.markdown('<div style="background-color:#ffffff;padding:15px;border-radius:10px;border:1px solid #f0f0f0;">', unsafe_allow_html=True)
st.markdown("### ⏱️ Horaires de travail")
h1, h2 = st.columns(2)
with h1:
    h_matin_de = st.text_input("Matin (De)", key="hm_de")
    h_matin_a = st.text_input("Matin (À)", key="hm_a")
with h2:
    h_ap_de = st.text_input("Après-midi (De)", key="ha_de")
    h_ap_a = st.text_input("Après-midi (À)", key="ha_a")
st.write("**Attente / Autres**")
att_val = st.text_input("Détails attente", key="att_val")
st.markdown('</div>', unsafe_allow_html=True)

# Observations
st.subheader("3. Observations")
observations = st.text_area("Observations techniques", height=150)

st.divider()

# --- Enregistrement ------------------------------------------------
if st.button("💾 Enregistrer le rapport", type="primary", use_container_width=True):
    if not selected_client or selected_techn == "Sélectionner":
        st.error("⚠️ Veuillez remplir au moins le Client et le Technicien.")
    else:
        try:
            df_existing = conn.read(spreadsheet=sheet_url)
            new_row = {
                "Date": date_val.strftime("%d/%m/%Y"),
                "Technicien": selected_techn,
                "Client": selected_client,
                "Machine": selected_machine,
                "Trajet Aller De": t_aller_de,
                "Trajet Aller À": t_aller_a,
                "Trajet Retour De": t_retour_de,
                "Trajet Retour À": t_retour_a,
                "Matin De": h_matin_de,
                "Matin À": h_matin_a,
                "Après-midi De": h_ap_de,
                "Après-midi À": h_ap_a,
                "Attente": att_val,
                "Observations": observations
            }
            df_new = pd.DataFrame([new_row])
            df_final = pd.concat([df_existing, df_new], ignore_index=True)
            conn.update(spreadsheet=sheet_url, data=df_final)
            st.success("✅ Rapport enregistré dans le Cloud!")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Erreur lors de l'enregistrement : {e}")

# --- Optional local archiving ----------------------------------
if st.button("📁 Clôturer la semaine et archiver", type="secondary"):
    week_num = datetime.date.today().isocalendar()[1]
    archive_name = f"{selected_client}-{week_num}-SS.xlsx"
    archive_path = os.path.join(ARCHIVE_FOLDER, archive_name)
    shutil.copy(WORKING_FILE, archive_path)
    shutil.copy(TEMPLATE_PATH, WORKING_FILE)  # reset working file
    st.success(f"🎉 Semaine archivée sous : {archive_name}")
