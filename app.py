import streamlit as st
import pandas as pd
import openpyxl
from openpyxl import load_workbook
from streamlit_gsheets import GSheetsConnection
import datetime
import os
import shutil

# --- CONFIGURATION ---
# --- CONFIGURATION ---------------------------------
TEMPLATE_PATH = 'Rapport Techniciens.xlsx'
WORKING_FILE = 'Rapport_En_Cours.xlsx'
ARCHIVE_FOLDER = 'Archives'

# Création du dossier archives
# Create archive folder if it doesn't exist
if not os.path.exists(ARCHIVE_FOLDER):
    os.makedirs(ARCHIVE_FOLDER)

# Chargement des données de la feuille 'Données'
def load_dropdown_data(path):
# Load dropdown data from the "Données" sheet
def load_dropdown_data(path: str):
    clients, machines, techniciens = [], [], []
    try:
        if not os.path.exists(path):
            return [], [], []
        import openpyxl
        wb = load_workbook(path, data_only=True)
        wb = openpyxl.load_workbook(path, data_only=True)
        if 'Données' in wb.sheetnames:
            ws = wb['Données']
            # On saute la ligne d'entête (ligne 1)
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]: clients.append(row[0])
                if row[1]: machines.append(row[1])
                if row[2]: techniciens.append(row[2])
        else:
            st.error("Feuille 'Données' introuvable !")
                if row[0]: clients.append(str(row[0]))
                if row[1]: machines.append(str(row[1]))
                if row[2]: techniciens.append(str(row[2]))
    except Exception as e:
        st.error(f"Erreur lecture données : {e}")
        st.error(f"Erreur de lecture des données : {e}")
    return clients, machines, techniciens

clients_list, machines_list, techniciens_list = load_dropdown_data(TEMPLATE_PATH)

# Initialisation du fichier de travail
# Ensure working file exists (copy from template if needed)
if not os.path.exists(WORKING_FILE):
    if os.path.exists(TEMPLATE_PATH):
        shutil.copy(TEMPLATE_PATH, WORKING_FILE)
    else:
        st.error("Fichier modèle introuvable.")

DAYS_MAP = {
    "Lundi": 21, "Mardi": 22, "Mercredi": 23, 
    "Jeudi": 24, "Vendredi": 25, "Samedi": 26, "Dimanche": 27
}
# --- INTERFACE -------------------------------------
st.set_page_config(page_title="Rapport d'Intervention", layout="centered")
st.title("🛠️ Rapport d'Intervention")

# --- CSS CUSTOM ---
st.markdown("""
    <style>
    .travel-section {
        background-color: #e3f2fd;
        padding: 20px;
        border-radius: 10px;
        margin-bottom: 20px;
        border: 1px solid #bbdefb;
    }
    .work-section {
        background-color: #ffffff;
        padding: 20px;
        border-radius: 10px;
        border: 1px solid #f0f0f0;
    }
    </style>
    """, unsafe_allow_html=True)
# Connect to Google Sheets via Streamlit secrets
try:
    conn = st.connection("gsheets")  # type: ignore[arg-type]
except Exception as e:
    st.error(f"Erreur de connexion à gsheets : {e}")
    st.stop()

st.title("🛠️ Rapport d'Intervention")
sheet_url = st.secrets.get("gsheets_url", "")
if not sheet_url:
    st.error("⚠️ Le secret 'gsheets_url' est manquant. Veuillez le configurer dans les Secrets de Streamlit.")
    st.stop()

# --- PARTIE 1 : INFORMATIONS GÉNÉRALES ---
# --- PARTIE 1 : INFORMATIONS GÉNÉRALES -----------------
st.subheader("1. Informations Générales")
col_info1, col_info2 = st.columns(2)
with col_info1:
    selected_technician = st.selectbox("Technicien", techniciens_list)
    selected_client = st.selectbox("Client", clients_list)
    selected_techn = st.selectbox("Technicien", ["Sélectionner"] + techniciens_list)
    selected_client = st.text_input("Client")
with col_info2:
    selected_machine = st.selectbox("Machine", machines_list)
    date_selection = st.date_input("Date", datetime.date.today())
    selected_machine = st.selectbox("Machine", ["Sélectionner"] + machines_list)
    date_val = st.date_input("Date de l'intervention", datetime.date.today())

st.divider()

# --- PARTIE 2 : DÉTAILS DE L'INTERVENTION ---
# --- PARTIE 2 : DÉTAILS DE L'INTERVENTION -----------------
st.subheader("2. Détails de l'intervention")

# SECTION TRAJETS (Bleu clair via HTML/CSS)
st.markdown('<div class="travel-section">', unsafe_allow_html=True)
# TRAJETS (Bleu clair)
st.markdown('<div style="background-color:#e3f2fd;padding:15px;border-radius:10px;border:1px solid #bbdefb;">', unsafe_allow_html=True)
st.markdown("### 🚗 Trajets")
col_t1, col_t2 = st.columns(2)
with col_t1:
    st.write("**Trajet Aller**")
    t_aller_de = st.text_input("De (Heure)", key="ta_de")
    t_aller_a = st.text_input("À (Heure)", key="ta_a")
with col_t2:
    st.write("**Trajet Retour**")
    t_retour_de = st.text_input("De (Heure)", key="tr_de")
    t_retour_a = st.text_input("À (Heure)", key="tr_ar")
c1, c2 = st.columns(2)
with c1:
    t_aller_de = st.text_input("Trajet Aller (De)", key="ta_de")
    t_aller_a = st.text_input("Trajet Aller (À)", key="ta_a")
with c2:
    t_retour_de = st.text_input("Trajet Retour (De)", key="tr_de")
    t_retour_a = st.text_input("Trajet Retour (À)", key="tr_ar")
st.markdown('</div>', unsafe_allow_html=True)

# SECTION HORAIRES
st.markdown('<div class="work-section">', unsafe_allow_html=True)
# HORAIRES
st.markdown('<div style="background-color:#ffffff;padding:15px;border-radius:10px;border:1px solid #f0f0f0;">', unsafe_allow_html=True)
st.markdown("### ⏱️ Horaires de travail")
col_h1, col_h2 = st.columns(2)
with col_h1:
    st.write("**Horaires Matin**")
    h_matin_de = st.text_input("De (Heure)", key="hm_de")
    h_matin_a = st.text_input("À (Heure)", key="hm_a")
with col_h2:
    st.write("**Horaires Après-midi**")
    h_apres_de = st.text_input("De (Heure)", key="ha_de")
    h_apres_a = st.text_input("À (Heure)", key="ha_a")

h1, h2 = st.columns(2)
with h1:
    h_matin_de = st.text_input("Matin (De)", key="hm_de")
    h_matin_a = st.text_input("Matin (À)", key="hm_a")
with h2:
    h_ap_de = st.text_input("Après-midi (De)", key="ha_de")
    h_ap_a = st.text_input("Après-midi (À)", key="ha_a")
st.write("**Attente / Autres**")
attente = st.text_input("Temps d'attente", key="att")
att_val = st.text_input("Détails attente", key="att_val")
st.markdown('</div>', unsafe_allow_html=True)

# OBSERVATIONS
st.subheader("3. Observations")
observations = st.text_area("Observations techniques", height=150)

st.divider()
st.subheader("4. Enregistrement")
day_selected = st.selectbox("Choisir le jour de la semaine à remplir", list(DAYS_MAP.keys()))

if st.button("💾 Enregistrer la journée", type="primary"):
    try:
        wb = load_workbook(WORKING_FILE)
        sheet = wb.active
        row = DAYS_MAP[day_selected]
# --- ENREGISTREMENT ---------------------------------
if st.button("💾 Enregistrer le rapport", type="primary", use_container_width=True):
    if not selected_client or selected_techn == "Sélectionner":
        st.error("⚠️ Veuillez remplir au moins le Client et le Technicien.")
    else:
        try:
            # Read current data from Google Sheet
            df_existing = conn.read(spreadsheet=sheet_url)
            # Prepare new row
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
            # Update Google Sheet
            conn.update(spreadsheet=sheet_url, data=df_final)
            st.success("✅ Rapport enregistré dans le Cloud !")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Erreur lors de l'enregistrement : {e}")

        # Mise à jour date
        sheet.cell(row=row, column=3).value = date_strength = date_selection.strftime("%d/%m/%Y")
        # Remplissage
        sheet.cell(row=row, column=3).value = t_aller_de
        sheet.cell(row=row, column=4).value = t_aller_a
        sheet.cell(row=row, column=5).value = h_matin_de
        sheet.cell(row=row, column=6).value = h_matin_a
        sheet.cell(row=row, column=7).value = h_apres_de
        sheet.cell(row=row, column=8).value = h_apres_a
        sheet.cell(row=row, column=9).value = t_retour_de
        sheet.cell(row=row, column=10).value = t_retour_a
        sheet.cell(row=row, column=11).value = attente

        # Observations
        sheet.cell(row=29, column=2).value = observations

        wb.save(WORKING_FILE)
        st.success(f"✅ Journée du {day_selected} enregistrée !")
    except Exception as e:
        st.error(f"❌ Erreur : {e}")

if st.button("📁 Clôturer la semaine et Archiver"):
    try:
        week_num = datetime.date.today().isocalendar()[1]
        archive_name = f"{selected_client}-{week_num}-SS.xlsx"
        archive_path = os.path.join(ARCHIVE_FOLDER, archive_name)
        
        # Copie du fichier de travail vers l'archive
        shutil.copy(WORKING_FILE, archive_path)
        # Réinitialisation du fichier de travail à partir du modèle
        shutil.copy(TEMPLATE_PATH, WORKING_FILE)

        st.success(f"🎉 Semaine archivée sous : {archive_name}")
        st.balloons()
    except Exception as e:
        st.error(f"❌ Erreur : {e}")
# --- (Optionnel) Clôture hebdomadaire local -----------------
if st.button("📁 Clôturer la semaine et archiver", type="secondary"):
    # Cette partie ne fonctionne que si l'app tourne sur votre PC
    week_num = datetime.date.today().isocalendar()[1]
    archive_name = f"{selected_client}-{week_num}-SS.xlsx"
    archive_path = os.path.join(ARCHIVE_FOLDER, archive_name)
    shutil.copy(WORKING_FILE, archive_path)
    shutil.copy(TEMPLATE_PATH, WORKING_FILE)  # reset working file
    st.success(f"🎉 Semaine archivée sous : {archive_name}")
