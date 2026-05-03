import streamlit as st
import google.generativeai as genai
from io import BytesIO

# --- 1. CONFIGURATION GLOBALE ---
st.set_page_config(page_title="EduForge Pro V44", layout="wide", page_icon="⚡")

# --- 2. VÉRIFICATION DES DÉPENDANCES WORD ---
try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# --- 3. MÉMOIRE DE SESSION ---
if 'cours_memoire' not in st.session_state:
    st.session_state.cours_memoire = None
if 'sujet_memoire' not in st.session_state:
    st.session_state.sujet_memoire = None

# --- 4. MOTEUR DE GÉNÉRATION V44 (EXIGENCE CFA CHARTRES) ---
def forger_cours_v44(formation, sujet, lieu, moteur, api_key):
    # Nettoyage de la clé API pour le mobile
    cle_propre = api_key.strip().replace(" ", "")
    genai.configure(api_key=cle_propre)
    model = genai.GenerativeModel(moteur)
    
    prompt = f"""
    Agis en expert pédagogique et prescripteur de formation pour le CFA Interpro de Chartres. 
    Module FOAD de 60 minutes. Formation : {formation}. Sujet : {sujet}. 
    Localisation : {lieu} (Chartres/Champhol).
    
    RÈGLES D'OR V44 :
    1. AUCUNE SALUTATION (Pas de "Bonjour" ou de phrases d'accueil). Entre directement dans le titre.
    2. Ne cite JAMAIS 'Manu'.
    3. Ton ludique, humour technique et jeux de mots (ex: "Marche ou Crêpes").
    4. SECTION EXCLUSIVE : "Le Diagnostic du Manager". Analyse l'impact d'une erreur ou d'une décision technique sur le Coût, le Temps et la Relation Client.
    5. NE PROPOSE PAS de PowerPoint ni de diapositives.
    6. Certification d'exactitude : auto-critique chaque argument pour valider sa logique métier.
    7. Respecte scrupuleusement le plan classique (missions, exercices, synthèses).
    
    STRUCTURE OBLIGATOIRE : 
    - # 🎓 [TITRE JEU DE MOTS]
    - ## 🎯 RÉFÉRENTIEL & MISSIONS
    - ## 🎬 SCÉNARIO (Ancrage à Chartres/Champhol)
    - ## 📖 CŒUR TECHNIQUE CERTIFIÉ
    - ## 💰 LE DIAGNOSTIC DU MANAGER (Impact Coût/Qualité/Temps)
    - ## 🔄 ET SI LA SITUATION CHANGEAIT ?
    - ## 📝 ÉVALUATION /20
    - ## 👨‍🏫 CORRECTION & AUTO-CRITIQUE LOGIQUE
    """
    return model.generate_content(prompt).text

# --- 5. EXPORT WORD ---
def generer_docx(titre, contenu):
    if not HAS_DOCX: return None
    doc = Document()
    t = doc.add_heading(titre, 0)
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    
    for ligne in contenu.split('\n'):
        if ligne.startswith('# '):
            doc.add_heading(ligne.replace('# ', ''), level=1)
        elif ligne.startswith('## '):
            p = doc.add_heading(ligne.replace('## ', ''), level=2)
            if "MANAGER" in ligne:
                p.runs[0].font.color.rgb = RGBColor(204, 0, 0) # Rouge Business
        else:
            doc.add_paragraph(ligne)
            
    buf = BytesIO()
    doc.save(buf)
    return buf.getvalue()

# --- 6. PAGE PRINCIPALE (EN-TÊTE) ---
st.title("⚡ EduForge Pro : V44 (Stabilité Certifiée)")
st.markdown("*L'ingénierie qui lie geste technique et rentabilité - CFA Chartres*")

# --- 7. BARRE LATÉRALE : TOUTE LA LOGIQUE D'EXÉCUTION ET LES ANIMATIONS SONT ICI ---
with st.sidebar:
    st.header("🔑 Configuration")
    raw_key = st.text_input("Clé Gemini :", type="password")
    
    moteurs_dispos = ["gemini-1.5-flash-latest", "gemini-1.5-pro-latest", "gemini-pro"]
    moteur = st.selectbox("Moteur IA :", moteurs_dispos)
    
    st.divider()
    
    with st.form("forge_v44"):
        formations = [
            "BTS Maintenance Véhicule", "Bac Pro Maintenance Véhicule", 
            "BM Boulanger", "BP Boulanger", "BP Boucher", 
            "CAP EPC", "BP Coiffure", "AMLHR"
        ]
        f_sel = st.selectbox("Formation :", formations)
        sujet_in = st.text_input("Sujet :")
        lieu_in = st.text_input("Lieu :", value="Chartres / Champhol")
        submit = st.form_submit_button("🚀 Forger le Module")

    # Exécution isolée dans la barre latérale pour empêcher le crash React "removeChild"
    if submit:
        if not raw_key or not sujet_in:
            st.error("⚠️ Clé et Sujet obligatoires.")
        else:
            with st.spinner("⏳ Forgeage pédagogique en cours..."):
                try:
                    res = forger_cours_v44(f_sel, sujet_in, lieu_in, moteur, raw_key)
                    st.session_state.cours_memoire = res
                    st.session_state.sujet_memoire = sujet_in
                except Exception as e:
                    erreur_str = str(e)
                    if "API_KEY_INVALID" in erreur_str or "400" in erreur_str:
                        st.error("🚨 ACCÈS REFUSÉ : Clé Gemini invalide.")
                    elif "404" in erreur_str or "not found" in erreur_str:
                        st.error("🚨 MOTEUR INTROUVABLE. Changez de moteur IA.")
                    else:
                        st.error(f"❌ Erreur inattendue : {erreur_str}")

# --- 8. PAGE PRINCIPALE : AFFICHAGE STATIQUE DU RÉSULTAT ---
# Aucun spinner ou composant temporaire ne vient polluer cette zone
if st.session_state.cours_memoire:
    st.success(f"✅ Module '{st.session_state.sujet_memoire}' généré avec exactitude.")
    
    if HAS_DOCX:
        data = generer_docx(st.session_state.sujet_memoire, st.session_state.cours_memoire)
        st.download_button(
            label="📥 Télécharger le fichier WORD", 
            data=data, 
            file_name=f"Cours_{st.session_state.sujet_memoire}.docx",
            key="btn_dl_v44_stable"
        )
        
    st.divider()
    st.markdown(st.session_state.cours_memoire)
