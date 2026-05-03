import streamlit as st
import google.generativeai as genai
from io import BytesIO

# --- 1. CONFIGURATION DE LA PAGE ---
st.set_page_config(page_title="EduForge Pro V41", layout="wide", page_icon="⚡")

# --- 2. VÉRIFICATION DU MODULE WORD ---
try:
    from docx import Document
    from docx.shared import Pt, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    HAS_DOCX = True
except ImportError:
    HAS_DOCX = False

# --- 3. MÉMOIRE DE SESSION ---
for key in ['cours_memoire', 'sujet_memoire']:
    if key not in st.session_state:
        st.session_state[key] = None

# --- 4. MOTEUR DE GÉNÉRATION V41 (EXIGENCE CFA) ---
def forger_cours_v41(formation, sujet, lieu, moteur, api_key):
    # Nettoyage ultra-strict de la clé API
    cle_propre = api_key.strip().replace(" ", "")
    genai.configure(api_key=cle_propre)
    model = genai.GenerativeModel(moteur)
    
    prompt = f"""
    Agis en expert pédagogique et prescripteur de formation pour le CFA Interpro de Chartres. 
    Module FOAD de 60 minutes. Formation : {formation}. Sujet : {sujet}. 
    Localisation : {lieu} (Chartres/Champhol).
    
    RÈGLES D'OR V41 :
    1. AUCUNE SALUTATION (Pas de "Bonjour" ou de phrases d'accueil). Entre directement dans le titre.
    2. Ne cite JAMAIS 'Manu'.
    3. Ton ludique, humour technique et jeux de mots (ex: "Marche ou Crêpes").
    4. SECTION EXCLUSIVE : "Le Diagnostic du Manager". Analyse l'impact d'une erreur ou d'une décision technique sur le Coût, le Temps et la Relation Client.
    5. NE PROPOSE PAS de PowerPoint ni de diapositives.
    6. Certification d'exactitude : auto-critique chaque argument pour valider sa logique métier.
    
    STRUCTURE : 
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

# --- 6. INTERFACE ---
st.title("⚡ EduForge Pro : V41 (Stabilité DOM Absolue)")
st.markdown("*L'ingénierie qui lie geste technique et rentabilité - CFA Chartres*")

# ANTIDOTE REMOVECHILD : Création de zones figées dès le départ
zone_chargement = st.empty()
zone_resultat = st.container()

with st.sidebar:
    st.header("🔑 Configuration")
    raw_key = st.text_input("Clé Gemini :", type="password")
    
    moteurs_dispos = [
        "gemini-1.5-flash-latest", 
        "gemini-1.5-pro-latest", 
        "gemini-pro"
    ]
    moteur = st.selectbox("Moteur IA :", moteurs_dispos)
    
    st.divider()
    
    with st.form("forge_v41"):
        formations = [
            "BTS Maintenance Véhicule", "Bac Pro Maintenance Véhicule", 
            "BM Boulanger", "BP Boulanger", "BP Boucher", 
            "CAP EPC", "BP Coiffure", "AMLHR"
        ]
        f_sel = st.selectbox("Formation :", formations)
        sujet_in = st.text_input("Sujet :")
        lieu_in = st.text_input("Lieu :", value="Chartres / Champhol")
        submit = st.form_submit_button("🚀 Forger le Module")

# --- 7. EXÉCUTION ---
if submit:
    if not raw_key or not sujet_in:
        st.error("⚠️ Clé et Sujet obligatoires.")
    else:
        # On affiche le spinner dans sa zone isolée
        with zone_chargement.container():
            with st.spinner("Analyse technico-économique en cours..."):
                try:
                    res = forger_cours_v41(f_sel, sujet_in, lieu_in, moteur, raw_key)
                    st.session_state.cours_memoire = res
                    st.session_state.sujet_memoire = sujet_in
                except Exception as e:
                    erreur_str = str(e)
                    if "API_KEY_INVALID" in erreur_str or "400" in erreur_str:
                        st.error("🚨 ACCÈS REFUSÉ : La clé Gemini saisie est invalide.")
                    elif "404" in erreur_str or "not found" in erreur_str:
                        st.error("🚨 MOTEUR INTROUVABLE. Essayez 'gemini-pro'.")
                    else:
                        st.error(f"❌ Erreur inattendue : {erreur_str}")
        
        # On vide la zone de chargement proprement sans casser l'arbre React
        zone_chargement.empty()

# --- 8. AFFICHAGE (Dans la zone pré-allouée) ---
with zone_resultat:
    if st.session_state.cours_memoire:
        st.success(f"✅ Module '{st.session_state.sujet_memoire}' forgé.")
        
        if HAS_DOCX:
            data = generer_docx(st.session_state.sujet_memoire, st.session_state.cours_memoire)
            # ANTIDOTE REMOVECHILD : Ajout d'une CLÉ STATIQUE OBLIGATOIRE au bouton
            st.download_button(
                label="📥 WORD", 
                data=data, 
                file_name=f"Cours_{st.session_state.sujet_memoire}.docx",
                key="btn_dl_v41_stable"
            )
            
        st.divider()
        st.markdown(st.session_state.cours_memoire)
