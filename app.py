import streamlit as st
from streamlit_gsheets import GSheetsConnection
import datetime

# --- CONFIGURATION DE L'APPLICATION ---
st.set_page_config(page_title="Rapport d'Intervention Cloud", layout="centered")

# Connexion à Google Sheets (L'URL sera configurée lors du déploiage)
conn = st.connection("gsheets", type=gsheets_connection)

st.title("🛠️ Rapport d'Intervention Mobile")
st.info("Saisissez vos informations ci-dessous. Les données sont envoyées directement vers votre Google Sheet.")

# --- FORMULAIRE DE SAISIE ---

# Section 1 : Informations Générales
st.subheader("1. Informations Généraler")
col_info1, col_info2 = st.columns(2)
with col_info1:
    technicien = st.text_input("Technicien", placeholder="Votre nom")
    client = st.text_input("Client", placeholder="Nom du client")
with col_info2:
    machine = st.text_input("Machine", placeholder="Modèle/Série")
    date_interv = st.date_input("Date de l'intervention", datetime.date.today())

st.divider()

# Section 2 : Détails de l'intervention (Ordre demandé : Trajets puis Horaires)
st.subheader("2. Détails de l'intervention")

# Bloc TRAJETS (En Bleu Clair)
st.markdown('<div style="background-color: #e3f2fd; padding: 20px; border-radius: 10px; border: 1px solid #bbdefb;">', unsafe_allow_html=True)
st.markdown("### 🚗 Trajets")
col_t1, col_t2 = st.columns(2)
with col_t1:
    t_aller_de = st.text_input("Trajet Aller (De)", key="ta_de")
    t_aller_a = st.text_input("Trajet Aller (À)", key="ta_a")
with col_t2:
    t_retour_de = st.text_input("Trajet Retour (De)", key="tr_de")
    t_retour_a = st.text_input("Trajet Retour (À)", key="tr_ar")
st.markdown('</div>', unsafe_allow_html=True)

st.write("") # Espacement

# Bloc HORAIRES
st.markdown('<div style="background-color: #ffffff; padding: 20px; border-radius: 10px; border: 1px solid #f0f0f0;">', unsafe_allow_html=True)
st.markdown("### ⏱️ Horaires de travail")
col_h1, col_h  = st.columns(2)
with col_h1:
    h_matin_de = st.text_input("Matin (De)", key="hm_de")
    h_matin_a = st.text_input("Matin (À)", key="hm_a")
with col_h2:
    h_ap_de = st.text_input("Après-midi (De)", key="ha_de")
    h_ap_a = st.text_input("Après-midi (À)", key="ha_a")

st.write("**Attente / Autres**")
attente = st.text_input("Temps d'attente ou notes rapides", key="att")
st.markdown('</div>', unsafe_allow_html=True)

st.subheader("3. Observations")
observations = st.text_area("Détails techniques", height=150)

st.divider()

# --- LOGIQUE D'ENREGISTREMENT ---
if st.button("💾 ENREGISTRER LE RAPPORT", type="primary", use_container_width=True):
    if not client or not technicien:
        st.error("Veuillez au moins remplir le nom du technicien et du client !")
    else:
        try:
            # Préparation de la nouvelle ligne
            new_data = pd.DataFrame([{
                "Date": date_interv.strftime("%d/%m/%Y"),
                "Technic_ien": technicien,
                "Client": client,
                "Machine": machine,
                "Trajet_Aller_De": t_aller_de,
                "Trajet_Aller_A": t_aller_a,
                "Trajet_Retour_De": t_retour_de,
                "Trajet_Retour_A": t_retour_a,
                "Horaires_Matin_De": h_matin_de,
                "Horaires_Matin_A": h_matin_a,
                "Horaires_Apres_Midi_De": h_ap_de,
                "Horaires_Apres_Midi_A": h_ap_a,
                "Attente": attente,
                "Observations": observations
            }])

            # Lecture de l'existant et ajout de la nouvelle ligne
            existing_data = conn.read(spreadsheet="URL_DE_VOTRE_SHEET") 
            updated_df = pd.concat([existing_data, new_data], ignore_index=True)
            
            # Écriture dans Google Sheets
            conn.update(spreadsheet="URL_DE_VOTRE_SHEET", data=updated_df)
            
            st.success("✅ Rapport enregistré avec succès dans le Cloud !")
            st.balloons()
        except Exception as e:
            st.error(f"❌ Erreur lors de l'enregistrement : {e}")
            st.info("Note : Vérifiez que l'URL du Sheet est bien configurée dans les secrets.")
