import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
import tempfile
import os
from datetime import datetime
import pyreadstat  # Pour les fichiers SPSS (.sav)
import zipfile
import json

# Configuration de la page
st.set_page_config(
    page_title="Extraction de Données Flexible 🔬",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded"
)

# Styles CSS personnalisés
st.markdown("""
<style>
    .main-header {
        font-size: 2.5rem;
        color: #1f77b4;
        margin-bottom: 1rem;
    }
    .section-header {
        font-size: 1.5rem;
        color: #2ca02c;
        margin-top: 1.5rem;
        margin-bottom: 0.5rem;
        border-bottom: 2px solid #eee;
        padding-bottom: 0.5rem;
    }
    .info-box {
        background-color: #f0f2f6;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
    .success-box {
        background-color: #d4edda;
        color: #155724;
        padding: 1rem;
        border-radius: 0.5rem;
        margin: 1rem 0;
    }
    .stButton button {
        width: 100%;
        background-color: #4CAF50;
        color: white;
        font-weight: bold;
    }
    .download-btn {
        background-color: #2196F3 !important;
    }
    .footer {
        text-align: center;
        color: #666;
        font-size: 0.8rem;
        margin-top: 2rem;
        padding-top: 1rem;
        border-top: 1px solid #ddd;
    }
    .powered-by {
        font-weight: bold;
        color: #1f77b4;
    }
</style>
""", unsafe_allow_html=True)

# Titre principal
st.markdown('<h1 class="main-header">🔬 Extraction de Données Flexible</h1>', unsafe_allow_html=True)

# Fonctions utilitaires
@st.cache_data
def load_data(file, file_type):
    """Charge les données depuis différents formats"""
    try:
        if file_type == "xlsx":
            return pd.read_excel(file)
        elif file_type == "csv":
            return pd.read_csv(file, encoding='utf-8')
        elif file_type == "txt":
            return pd.read_csv(file, delimiter='\t', encoding='utf-8')
        elif file_type == "dta":
            df, meta = pyreadstat.read_dta(file)
            return df
        elif file_type == "sav":
            df, meta = pyreadstat.read_sav(file)
            return df
        elif file_type == "sas7bdat":
            df, meta = pyreadstat.read_sas7bdat(file)
            return df
        elif file_type == "json":
            return pd.read_json(file)
        else:
            st.error(f"Format non supporté: {file_type}")
            return None
    except Exception as e:
        st.error(f"Erreur lors du chargement: {str(e)}")
        return None

def get_file_extension(filename):
    """Détecte l'extension du fichier"""
    ext = filename.split('.')[-1].lower()
    mapping = {
        'xlsx': 'xlsx', 'xls': 'xlsx',
        'csv': 'csv',
        'txt': 'txt', 'tsv': 'txt',
        'dta': 'dta',
        'sav': 'sav',
        'sas7bdat': 'sas7bdat',
        'json': 'json'
    }
    return mapping.get(ext, 'unknown')

def create_excel_download(df):
    """Crée un fichier Excel pour téléchargement"""
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False, sheet_name='Extraction')
        
        # Formater l'en-tête
        workbook = writer.book
        worksheet = writer.sheets['Extraction']
        
        # Style pour l'en-tête
        from openpyxl.styles import PatternFill, Font, Alignment
        header_fill = PatternFill(start_color="D7E4BC", end_color="D7E4BC", fill_type="solid")
        header_font = Font(bold=True, color="000000")
        header_alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        
        for col in range(1, len(df.columns) + 1):
            cell = worksheet.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = header_alignment
        
        # Ajuster la largeur des colonnes
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width
    
    output.seek(0)
    return output

# Sidebar - Paramètres
with st.sidebar:
    st.markdown('<h2 style="color: #1f77b4;">📊 Paramètres d\'Extraction</h2>', unsafe_allow_html=True)
    
    # Section 1: Upload du fichier
    st.markdown('<div class="section-header">1. 📂 Importation des Données</div>', unsafe_allow_html=True)
    
    uploaded_file = st.file_uploader(
        "Choisissez un fichier",
        type=['xlsx', 'xls', 'csv', 'txt', 'tsv', 'dta', 'sav', 'sas7bdat', 'json'],
        help="Supporte: Excel, CSV, TXT, Stata, SPSS, SAS, JSON"
    )
    
    # Options de chargement supplémentaires
    col1, col2 = st.columns(2)
    with col1:
        sample_data = st.checkbox("Utiliser données exemple", help="Charge un jeu de données exemple")
    with col2:
        encoding = st.selectbox("Encodage", ['auto', 'utf-8', 'latin-1', 'cp1252'], 
                               help="Sélectionnez l'encodage si problème de caractères")
    
    # Section 2: Filtre principal
    st.markdown('<div class="section-header">2. 🔍 Critère Principal</div>', unsafe_allow_html=True)
    
    # Ces selectbox seront mis à jour après chargement
    var_groupe = st.selectbox(
        "Colonne :",
        ["Chargement..."],
        key="var_groupe",
        help="Sélectionnez la colonne pour le filtrage principal"
    )
    
    mod_groupe = st.selectbox(
        "Valeur à garder :",
        ["Chargement..."],
        key="mod_groupe",
        help="Sélectionnez la valeur spécifique à filtrer"
    )
    
    # Section 3: Filtre optionnel
    st.markdown('<div class="section-header">3. ⚙️ Filtre Secondaire</div>', unsafe_allow_html=True)
    
    st.info("Choisissez une variable à afficher. Sélectionnez 'TOUS' pour ne pas filtrer.")
    
    var_cible = st.selectbox(
        "Colonne à détailler :",
        ["Chargement..."],
        key="var_cible",
        help="Sélectionnez une colonne pour un filtrage supplémentaire"
    )
    
    mod_cible = st.selectbox(
        "Filtre (ou TOUS) :",
        ["Chargement..."],
        key="mod_cible",
        help="Sélectionnez une valeur ou 'TOUS' pour ignorer ce filtre"
    )
    
    # Section 4: Colonnes supplémentaires
    st.markdown('<div class="section-header">4. 📈 Options d\'Affichage</div>', unsafe_allow_html=True)
    
    col_sup = st.multiselect(
        "Colonnes supplémentaires :",
        ["Chargement..."],
        default=[],
        help="Sélectionnez une ou plusieurs colonnes à ajouter"
    )
    
    # Options d'affichage
    show_all_cols = st.checkbox("Afficher toutes les colonnes", value=False,
                               help="Si cochée, toutes les colonnes seront affichées")
    
    # Section 5: Actions
    st.markdown('<div class="section-header">5. 🚀 Extraction</div>', unsafe_allow_html=True)
    
    extract_button = st.button(
        "GÉNÉRER L'EXTRACTION",
        type="primary",
        use_container_width=True
    )
    
    # Informations sur les données
    if 'df' in st.session_state and st.session_state.df is not None:
        st.markdown('<div class="info-box">', unsafe_allow_html=True)
        st.markdown(f"**📊 Informations sur les données:**")
        st.markdown(f"- Lignes totales: `{len(st.session_state.df):,}`")
        st.markdown(f"- Colonnes: `{len(st.session_state.df.columns)}`")
        st.markdown(f"- Types de données:")
        for dtype, count in st.session_state.df.dtypes.value_counts().items():
            st.markdown(f"  - `{dtype}`: {count}")
        st.markdown('</div>', unsafe_allow_html=True)

# Zone principale
if uploaded_file is not None or sample_data:
    # Chargement des données
    if uploaded_file is not None:
        file_type = get_file_extension(uploaded_file.name)
        df = load_data(uploaded_file, file_type)
    else:
        # Données exemple
        df = pd.DataFrame({
            'Nom du Laboratoire': ['Lab A', 'Lab B', 'Lab C', 'Lab D'],
            'Pays': ['France', 'France', 'Belgique', 'Suisse'],
            'Ville /District (Département)': ['Paris', 'Lyon', 'Bruxelles', 'Genève'],
            'Adresse de la structure sanitaire': ['Adr1', 'Adr2', 'Adr3', 'Adr4'],
            'Sélectionnez le niveau de complexité du laboratoire': ['Niveau 4', 'Niveau 3', 'Niveau 4', 'Niveau 2'],
            'Tests rapides d\'anticorps contre le VIH': ['Oui', 'Non', 'Oui', 'Non'],
            'Coordonnées GPS': ['GPS1', 'GPS2', 'GPS3', 'GPS4'],
            'Numéro de téléphone personnel du répondant': ['+331', '+332', '+333', '+334'],
            'Adresse électronique du répondant': ['a@a.com', 'b@b.com', 'c@c.com', 'd@d.com'],
            'Fonction du répondant': ['Directeur', 'Technicien', 'Directeur', 'Technicien'],
            'Autre colonne 1': ['Info1', 'Info2', 'Info3', 'Info4'],
            'Autre colonne 2': ['Data1', 'Data2', 'Data3', 'Data4']
        })
    
    if df is not None:
        # Sauvegarde dans session state
        st.session_state.df = df
        
        # Mise à jour des selectbox
        vars_all = sorted(df.columns.tolist())
        
        # Mise à jour var_groupe
        default_groupe = next((v for v in vars_all if "niveau de complexité" in v.lower()), vars_all[0])
        var_groupe = st.sidebar.selectbox(
            "Colonne :",
            vars_all,
            index=vars_all.index(default_groupe) if default_groupe in vars_all else 0,
            key="var_groupe_updated"
        )
        
        # Mise à jour mod_groupe
        if var_groupe in df.columns:
            modalities = sorted(df[var_groupe].dropna().unique().tolist())
            mod_groupe = st.sidebar.selectbox(
                "Valeur à garder :",
                modalities,
                key="mod_groupe_updated"
            )
        
        # Mise à jour var_cible
        default_cible = next((v for v in vars_all if "tests rapides" in v.lower()), 
                           vars_all[1] if len(vars_all) > 1 else vars_all[0])
        var_cible = st.sidebar.selectbox(
            "Colonne à détailler :",
            vars_all,
            index=vars_all.index(default_cible) if default_cible in vars_all else 0,
            key="var_cible_updated"
        )
        
        # Mise à jour mod_cible avec option TOUS
        if var_cible in df.columns:
            modalities_cible = sorted(df[var_cible].dropna().unique().tolist())
            modalities_cible_with_all = ["TOUS (Afficher tout)"] + modalities_cible
            mod_cible = st.sidebar.selectbox(
                "Filtre (ou TOUS) :",
                modalities_cible_with_all,
                key="mod_cible_updated"
            )
        
        # Mise à jour col_sup (multiselect)
        col_sup = st.sidebar.multiselect(
            "Colonnes supplémentaires :",
            vars_all,
            default=vars_all[min(5, len(vars_all)-1):min(8, len(vars_all))] if len(vars_all) > 5 else [],
            key="col_sup_updated"
        )
        
        # Extraction des données
        if extract_button or 'extracted_data' in st.session_state:
            try:
                # Filtre principal
                filtered_df = df[df[var_groupe] == mod_groupe].copy()
                
                # Filtre secondaire (si pas TOUS)
                if mod_cible != "TOUS (Afficher tout)":
                    filtered_df = filtered_df[filtered_df[var_cible] == mod_cible]
                
                # Sauvegarde pour réutilisation
                st.session_state.extracted_data = filtered_df
                
                # Affichage des résultats
                if len(filtered_df) > 0:
                    st.markdown(f'<div class="success-box">✅ <b>{len(filtered_df):,}</b> enregistrement(s) trouvé(s)</div>', 
                              unsafe_allow_html=True)
                    
                    # Définition des colonnes à afficher
                    cols_debut = ['Nom du Laboratoire', 'Pays', 'Ville /District (Département)', 
                                 'Adresse de la structure sanitaire']
                    cols_fin = ['Coordonnées GPS', 'Numéro de téléphone personnel du répondant',
                               'Adresse électronique du répondant', 'Fonction du répondant']
                    
                    # Colonnes sélectionnées
                    if show_all_cols:
                        display_cols = filtered_df.columns.tolist()
                    else:
                        selected_cols = cols_debut + [var_groupe, var_cible] + col_sup + cols_fin
                        display_cols = [col for col in selected_cols if col in filtered_df.columns]
                        # Ajouter les colonnes manquantes à la fin
                        other_cols = [col for col in filtered_df.columns if col not in display_cols]
                        display_cols = display_cols + other_cols
                    
                    # Affichage du tableau
                    st.markdown("### 📋 Aperçu des données extraites")
                    
                    # Options d'affichage
                    col_view1, col_view2, col_view3 = st.columns(3)
                    with col_view1:
                        page_size = st.selectbox("Lignes par page", [5, 10, 20, 50, 100], index=0)
                    with col_view2:
                        show_index = st.checkbox("Afficher l'index", value=False)
                    with col_view3:
                        show_full_text = st.checkbox("Texte complet", value=False)
                    
                    # Aperçu des données
                    st.dataframe(
                        filtered_df[display_cols],
                        use_container_width=True,
                        height=400,
                        hide_index=not show_index
                    )
                    
                    # Statistiques descriptives
                    with st.expander("📈 Statistiques descriptives"):
                        tab1, tab2, tab3 = st.tabs(["Vue d'ensemble", "Types de données", "Valeurs manquantes"])
                        
                        with tab1:
                            st.write(f"**Dimensions:** {filtered_df.shape[0]} lignes × {filtered_df.shape[1]} colonnes")
                            
                        with tab2:
                            dtype_counts = filtered_df.dtypes.value_counts()
                            for dtype, count in dtype_counts.items():
                                st.write(f"- `{dtype}`: {count} colonne(s)")
                        
                        with tab3:
                            missing = filtered_df.isnull().sum()
                            if missing.sum() > 0:
                                st.write("Valeurs manquantes par colonne:")
                                for col, count in missing[missing > 0].items():
                                    percentage = (count / len(filtered_df)) * 100
                                    st.write(f"- **{col}**: {count} ({percentage:.1f}%)")
                            else:
                                st.write("✅ Aucune valeur manquante")
                    
                    # Section de téléchargement
                    st.markdown("---")
                    st.markdown("### 📥 Téléchargement des données")
                    
                    col_dl1, col_dl2, col_dl3 = st.columns(3)
                    
                    with col_dl1:
                        # Format Excel
                        excel_data = create_excel_download(filtered_df[display_cols])
                        st.download_button(
                            label="📊 Télécharger Excel",
                            data=excel_data,
                            file_name=f"extraction_{var_groupe}_{mod_groupe}_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                            use_container_width=True,
                            key="download_excel"
                        )
                    
                    with col_dl2:
                        # Format CSV
                        csv_data = filtered_df[display_cols].to_csv(index=False).encode('utf-8-sig')
                        st.download_button(
                            label="📄 Télécharger CSV",
                            data=csv_data,
                            file_name=f"extraction_{var_groupe}_{mod_groupe}_{datetime.now().strftime('%Y%m%d_%H%M')}.csv",
                            mime="text/csv",
                            use_container_width=True,
                            key="download_csv"
                        )
                    
                    with col_dl3:
                        # Format JSON
                        json_data = filtered_df[display_cols].to_json(orient='records', force_ascii=False)
                        st.download_button(
                            label="📋 Télécharger JSON",
                            data=json_data,
                            file_name=f"extraction_{var_groupe}_{mod_groupe}_{datetime.now().strftime('%Y%m%d_%H%M')}.json",
                            mime="application/json",
                            use_container_width=True,
                            key="download_json"
                        )
                    
                    # Option pour toutes les colonnes
                    with st.expander("⚙️ Options de téléchargement avancées"):
                        dl_all_cols = st.checkbox("Télécharger toutes les colonnes", value=False)
                        if dl_all_cols:
                            st.info("Le fichier contiendra toutes les colonnes disponibles, pas seulement celles affichées.")
                
                else:
                    st.warning("⚠️ Aucun résultat trouvé avec les critères sélectionnés")
                    
            except Exception as e:
                st.error(f"Erreur lors de l'extraction: {str(e)}")
        
        # Section d'exploration des données (toujours visible)
        with st.expander("🔍 Explorer les données brutes"):
            st.dataframe(df.head(100), use_container_width=True)
            
            # Visualisation des distributions
            if var_groupe in df.columns and len(df[var_groupe].unique()) < 20:
                st.markdown(f"### Distribution de '{var_groupe}'")
                dist_data = df[var_groupe].value_counts().reset_index()
                dist_data.columns = ['Valeur', 'Count']
                st.bar_chart(dist_data.set_index('Valeur'))
    
    else:
        st.error("❌ Erreur lors du chargement des données")

else:
    # Page d'accueil sans données
    st.markdown("""
    <div class="info-box">
    <h3>👋 Bienvenue dans l'outil d'extraction de données flexible</h3>
    
    **Instructions:**
    1. 📂 **Importez vos données** via le panneau latéral
    2. 🔍 **Configurez vos critères** d'extraction
    3. 🚀 **Générez l'extraction**
    4. 📥 **Téléchargez les résultats**
    
    **Formats supportés:**
    - 📊 Excel (.xlsx, .xls)
    - 📄 CSV, TSV, TXT
    - 🗃️ Stata (.dta)
    - 📋 SPSS (.sav)
    - 📁 SAS (.sas7bdat)
    - 📋 JSON
    
    **Fonctionnalités avancées:**
    - Filtrage multiple avec option "TOUS"
    - Sélection flexible des colonnes
    - Prévisualisation interactive
    - Téléchargement en plusieurs formats
    - Statistiques descriptives
    </div>
    """, unsafe_allow_html=True)
    
    # Exemple rapide
    if st.button("🚀 Charger un exemple de données", use_container_width=True):
        st.session_state.sample_data = True
        st.rerun()

# Pied de page avec crédit
st.markdown("---")
st.markdown(
    """
    <div class="footer">
    🔬 <b>Extraction de Données Flexible</b> v2.0 • Déployé sur Streamlit Cloud
    <br>
    Supporte tous formats de données • Extraction intelligente • Export multiple
    <br><br>
    <span class="powered-by">Powered by Lab_Math et SCSM GROUP and CIE</span>
    </div>
    """,
    unsafe_allow_html=True
)