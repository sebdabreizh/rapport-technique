import streamlit as st
import pandas as pd
from streamlit_gsheets import GSheetsConnection
import datetime
import os
import shutil

# --- CONFIGURATION ---
TEMPLATE_PATH = 'Rapport Techniciens.xlsx'
WORKING_FILE = 'Rapport_En_Cours.xlsx'
ARCHIVE_FOLDER = 'Archives'

# Création du dossier archives s'il n'existe pas
if not os.path.exists(ARCHIVE_FOLDER):
    os.makedirs(ARCHIVE_FOLDER)

# Fonction pour charger les listes déroulantes
def load_dropdown_data(path):
    clients, machines, techniciens = [], [], []
    try:
        if not os.path_exists(path):
            return [], [], []
        import openpyxl
        from openpyxl import load_workbook
        if os.path.exists(path):
            wb = load_workbook(path, data_only=True)
            if 'Données' in wb.sheetnames:
                ws = wb['Données']
                for row in ws.iter_rows(min_row=2, values_only=True):
                    if row[0]: clients.append(str(row[0]))
                    if row[1]: machines.append(str(row[1]))
                    if row[2]: techn_val = row[2]
                        if techn_val: techniciens.append(str(techn_val))
        return clients, machines, techniciens
    except Exception as e:
        st.error(f"Erreur de lecture des données : {e}")
        return [], [], []

# Tentative de chargement des données (en mode sécurisé)
try:
    import os
    clients_list, machines_list, techniciens_list = [], [], []
    if os.path.exists(TEMPLATE_PATH):
        import openpyxl
        from openpyxl import load_workbook
        wb = load_workbook(TEMPLATE_PATH, data_only=True)
        if 'Données' in wb.sheetnames:
            ws = wb['Données']
            for row in ws.iter_rows(min_row=2, values_only=True):
                if row[0]: clients_list.append(str(row[0]))
                if row[1]: machines_list.append(str(row[1]))
                if row[2]: 
                    if row[2]: techniciens_list.append(str(row[2]))
except:
    clients_list, machines_list, techniciens_list = [], [], []

# Initialisation du fichier de travail
if not os.path.exists(WORKING_FILE):
    if os.path.exists(TEMPLATE_PATH):
        shutil.copy(TEMPLATE_PATH, WORKING_FILE)

# --- INTERFACE UTILISATEUR ---
st.set_page_config(page_title="Rapport d'Intervention", layout="centered")
st.title("🛠️ Rapport d'Intervention")

# Connexion à Google Sheets (via les Secrets de Streamlit)
try:
    conn = st.connection("gsheets", type="gsheets", url=st.secrets["gsheets_url"])
except Exception:
    st.error("⚠️ Configuration manquante : Veuillez configurer l'URL dans les 'Secrets' de Streamlit Cloud.")
    st.stop()

# --- PARTIE 1 : INFORMATIONS GÉNÉRALES ---
st.subheader("1. Informations Générales")
col_info1, col_info2 = st.columns(2)
with col_info1:
    selected_techn = st.selectbox("Technicien", ["Sélectionner"] + techniciens_list)
    selected_client = st.text_input("Client")
with col_info2:
    selected_machine = st.selectbox("Machine", ["Sélectionner"] + machines_list)
    date_val = st.date_input("Date de l'intervention", datetime.date.today())

st.divider()

# --- PARTIE 2 : DÉTAILS DE L'INTERVENTION ---
st.subheader("2. Détails de l'intervention")

# SECTION TRAJETS (Bleu Clair)
st.markdown('<div style="background-color: #e3f2fd; padding: 15px; border-radius: 10px; border: 1px solid #bbdefb;">', unsafe_allow_html=True)
st.markdown("### 🚗 Trajets")
col_t1, col_t2 = st.columns(2)
with col_t1:
    t_aller_de = st.text_input("Trajet Aller (De)", key="ta_de")
    t_aller_a = st.text_input("Trajet Aller (À)", key="ta_a")
with col_t2:
    t_retour_de = st.text_input("Trajet Retour (De)", key="tr_de")
    t_retour_a = st.text_input("Trajet_retour_a", key="tr_ar")
st.markdown('</div>', unsafe_allow_html=True)

st.write("") 

# SECTION HORAIRES
st.markdown('<div style="background-color: #ffffff; padding: 15px; border-radius: 10px; border: 1px solid #f0f0f0;">', unsafe_allow_html=True)
st.markdown("### ⏱️ Horaires de travail")
col_h1, col_h2 = st.columns(2)
with col_h1:
    h_matin_de = st.text_input("Matin (De)", key="hm_de")
    h_matin_a = st.text_input("Matin (À)", key="hm_a")
with col_h2:
    h_ap_de = st.text_input("Après-midi (De)", key="ha_de")
    h_ap_a = st.text_input("Après-midi (À)", key="ha_a")
st.write("**Temps d'attente / Autres**")
att_val = st.text_input("Détails attente", key="att_val")
st.markdown('</div>', unsafe_allow_html=True)

st.subheader("3. Observations")
observations = st.text_area("Détails techniques", height=150)

st.divider()

# --- ACTION D'ENREGISTREMENT ---
if st.button("💾 ENREGISTRER LE RAPPORT", type="primary", use_container_width=True):
    if not selected_client or selected_techn == "Sélectionner":
        st.error("⚠️ Veuillez au moins remplir le Client et le Technicien !")
    else:
        try:
            # On utilise l'URL des secrets pour lire/écrire
            url_gsheets = st.secrets["gsheets_url"]
            
            # Chargement des données existantes du Google Sheet
            df_existing = conn.read(spreadsheet=url_gsheets)
            
            # Préparation de la nouvelle ligne
            new_data = {
                "Date": date_val.strftime("%d/%m/%    Y"),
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
            
            df_new = pd.DataFrame([new_data])
            df_final = pd.concat([df_existing, df_new], ignore_index=True)
            
            # Mise à jour du Google Sheet
            conn.update(spreadsheet=url_gsheets, data=df_final)
            
            st.success("✅ Rapport enregistré avec succès dans le Cloud !")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Erreur lors de l'enregistrement : {e}")

if st.button("📁 Clôturer la semaine (Archive)") :
    st.warning("Cette fonction ne fonctionne que si l'application tourne sur votre PC local.")
