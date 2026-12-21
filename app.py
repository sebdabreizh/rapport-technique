# Cleaned version of app.py
import streamlit as st
import pandas as pd
from streamlit_gsheets import GSheetsConnection
import os
import shutil

# Configuration
# Configuration constants
TEMPLATE_PATH = 'Rapport Techniciens.xlsx'
WORKING_FILE = 'Rapport_En_Cours.xlsx'
ARCHIVE_FOLDER = 'Archives'

# Ensure archive folder exists
if not os.path.exists(ARCHIVE_FOLDER):
    os.makedirs(ARCHIVE_FOLDER)

# Load dropdown data from the "Données" sheet
# Load dropdown data directly from the "Données" sheet
clients, machines, techniciens = [], [], []
try:
    if os.path.exists(TEMPLATE_PATH):
except Exception as e:
    st.error(f"Erreur de lecture des données : {e}")

# Ensure working file exists
# Ensure working file exists (copy from template if missing)
if not os.path.exists(WORKING_FILE):
    if os.path.exists(TEMPLATE_PATH):
        shutil.copy(TEMPLATE_PATH, WORKING_FILE)
st.set_page_config(page_title="Rapport d'Intervention", layout="centered")
st.title("🛠️ Rapport d'Intervention")

# Connect to Google Sheets via Streamlit's connection API
try:
    conn = st.connection("gsheets")  # type: ignore[arg-type]
except Exception as e:
    st.error("⚠️ Le secret 'gsheets_url' est manquant. Veuillez le configurer dans les Secrets de Streamlit.")
    st.stop()

# 1. Informations Générales
# 1. Informations Générales -------------------------------------------------
st.subheader("1. Informations Générales")
col_info1, col_info2 = st.columns(2)
with col_info1:

st.divider()

# 2. Détails de l'intervention
# 2. Détails de l'intervention -----------------------------------------------
st.subheader("2. Détails de l'intervention")

# Trajets (bleu clair)

st.divider()

# Enregistrement ---------------------------------------------------------------
if st.button("💾 Enregistrer le rapport", type="primary", use_container_width=True):
    if not selected_client or selected_techn == "Sélectionner":
        st.error("⚠️ Veuillez remplir au moins le Client et le Technicien.")
        except Exception as e:
            st.error(f"❌ Erreur lors de l'enregistrement : {e}")

# Optional local archiving (works only if app runs locally)
# Local archiving (optional) --------------------------------------------------
if st.button("📁 Clôturer la semaine et archiver", type="secondary"):
    week_num = datetime.date.today().isocalendar()[1]
    archive_name = f"{selected_client}-{week_num}-SS.xlsx"
    archive_path = os.path.join(ARCHIVE_FOLDER, archive_name)
    shutil.copy(WORKING_FILE, archive_path)
    shutil.copy(TEMPLATE_PATH, WORKING_FILE)  # reset working file
    st.success(f"🎉 Semaine archivée sous : {archive_name}")
    st.success(f"🎉 Semaine archivée sous : {archive_name}")
