import streamlit as st
import sqlite3
import json
from datetime import datetime
import PyPDF2
import docx
import io
from openai import OpenAI
import pandas as pd
from reportlab.lib.pagesizes import letter, A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import inch
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak
from reportlab.lib import colors
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.enums import TA_CENTER, TA_LEFT

# Configuration de la page
st.set_page_config(
    page_title="Recrutement Assisté par IA",
    page_icon="🎯",
    layout="wide"
)

# Initialisation de la base de données
def init_db():
    conn = sqlite3.connect('recruitment.db')
    c = conn.cursor()
    
    # Table des analyses
    c.execute('''CREATE TABLE IF NOT EXISTS analyses
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  job_title TEXT,
                  job_description TEXT,
                  required_skills TEXT,
                  created_at TEXT)''')
    
    # Table des résultats
    c.execute('''CREATE TABLE IF NOT EXISTS results
                 (id INTEGER PRIMARY KEY AUTOINCREMENT,
                  analysis_id INTEGER,
                  candidate_name TEXT,
                  filename TEXT,
                  score REAL,
                  strengths TEXT,
                  weaknesses TEXT,
                  recommendation TEXT,
                  skills TEXT,
                  created_at TEXT)''')
    
    conn.commit()
    conn.close()

# Génération de PDF pour les résultats
def generate_results_pdf(analysis_id, job_title):
    """Génère un PDF avec tous les résultats d'une analyse"""
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=72, leftMargin=72, topMargin=72, bottomMargin=18)
    
    # Styles
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=30,
        alignment=TA_CENTER
    )
    
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=16,
        textColor=colors.HexColor('#2c3e50'),
        spaceAfter=12,
        spaceBefore=12
    )
    
    # Récupérer les données
    conn = sqlite3.connect('recruitment.db')
    c = conn.cursor()
    
    c.execute("SELECT job_description, required_skills, created_at FROM analyses WHERE id=?", (analysis_id,))
    analysis_info = c.fetchone()
    
    c.execute("""
        SELECT candidate_name, score, strengths, weaknesses, recommendation, skills
        FROM results
        WHERE analysis_id = ?
        ORDER BY score DESC
    """, (analysis_id,))
    results = c.fetchall()
    conn.close()
    

    story = []
    

    story.append(Paragraph(f"Rapport d'Analyse - {job_title}", title_style))
    story.append(Paragraph(f"Date: {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    

    scores = [r[1] for r in results]
    story.append(Paragraph("Statistiques Générales", heading_style))
    
    stats_data = [
        ['Métrique', 'Valeur'],
        ['CVs analysés', str(len(results))],
        ['Score moyen', f"{sum(scores)/len(scores):.1f}/100"],
        ['Meilleur score', f"{max(scores):.0f}/100"],
        ['Excellents profils (≥80)', str(len([s for s in scores if s >= 80]))]
    ]
    
    stats_table = Table(stats_data, colWidths=[3*inch, 2*inch])
    stats_table.setStyle(TableStyle([
        ('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#1f77b4')),
        ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke),
        ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
        ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'),
        ('FONTSIZE', (0, 0), (-1, 0), 12),
        ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
        ('BACKGROUND', (0, 1), (-1, -1), colors.beige),
        ('GRID', (0, 0), (-1, -1), 1, colors.black)
    ]))
    
    story.append(stats_table)
    story.append(Spacer(1, 0.5*inch))
    

    story.append(Paragraph("Classement des Candidats", heading_style))
    story.append(Spacer(1, 0.2*inch))
    

    for idx, result in enumerate(results):
        if idx > 0:
            story.append(PageBreak())
        
        candidate_name = result[0]
        score = result[1]
        strengths = json.loads(result[2])
        weaknesses = json.loads(result[3])
        recommendation = result[4]
        skills = json.loads(result[5])
        
        if score >= 80:
            badge = "Excellent"
            color = colors.green
        elif score >= 60:
            badge = "Bon"
            color = colors.orange
        elif score >= 40:
            badge = "Moyen"
            color = colors.yellow
        else:
            badge = "Faible"
            color = colors.red
        

        story.append(Paragraph(f"#{idx+1} - {candidate_name}", heading_style))
        story.append(Paragraph(f"Score: {score:.0f}/100 - {badge}", ParagraphStyle(
            'Score',
            parent=styles['Normal'],
            fontSize=14,
            textColor=color,
            spaceAfter=12
        )))
        

        story.append(Paragraph("Points Forts:", styles['Heading3']))
        for strength in strengths[:5]:
            story.append(Paragraph(f"• {strength}", styles['Normal']))
        story.append(Spacer(1, 0.2*inch))

        story.append(Paragraph("Points à Améliorer:", styles['Heading3']))
        for weakness in weaknesses[:3]:
            story.append(Paragraph(f"• {weakness}", styles['Normal']))
        story.append(Spacer(1, 0.2*inch))

        story.append(Paragraph("Recommandation:", styles['Heading3']))
        story.append(Paragraph(recommendation, styles['Normal']))
        story.append(Spacer(1, 0.2*inch))
        

        story.append(Paragraph("Compétences Identifiées:", styles['Heading3']))
        skills_text = ", ".join(skills[:10])
        story.append(Paragraph(skills_text, styles['Normal']))

    doc.build(story)
    buffer.seek(0)
    return buffer

def generate_single_cv_pdf(cv_name, analysis):
    """Génère un PDF pour l'analyse d'un CV individuel"""
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(buffer, pagesize=A4, rightMargin=72, leftMargin=72, topMargin=72, bottomMargin=18)
    
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=24,
        textColor=colors.HexColor('#1f77b4'),
        spaceAfter=30,
        alignment=TA_CENTER
    )
    
    story = []
    
    
    story.append(Paragraph(f"Analyse de CV - {cv_name}", title_style))
    story.append(Paragraph(f"Date: {datetime.now().strftime('%d/%m/%Y %H:%M')}", styles['Normal']))
    story.append(Spacer(1, 0.5*inch))

    story.append(Paragraph("Résumé du Profil", styles['Heading2']))
    story.append(Paragraph(analysis.get('summary', 'Non disponible'), styles['Normal']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("Compétences Techniques", styles['Heading2']))
    for skill in analysis.get('technical_skills', []):
        story.append(Paragraph(f"• {skill}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    
    story.append(Paragraph("Soft Skills", styles['Heading2']))
    for skill in analysis.get('soft_skills', []):
        story.append(Paragraph(f"• {skill}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))

    story.append(Paragraph("Points Forts", styles['Heading2']))
    for strength in analysis.get('strengths', []):
        story.append(Paragraph(f"✓ {strength}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    
    story.append(Paragraph("Points d'Attention", styles['Heading2']))
    for area in analysis.get('areas_for_improvement', []):
        story.append(Paragraph(f"• {area}", styles['Normal']))
    story.append(Spacer(1, 0.3*inch))
    

    if 'experience' in analysis:
        story.append(Paragraph("Expérience Professionnelle", styles['Heading2']))
        story.append(Paragraph(analysis.get('experience', 'Non disponible'), styles['Normal']))
        story.append(Spacer(1, 0.3*inch))
    

    if 'education' in analysis:
        story.append(Paragraph("Formation", styles['Heading2']))
        story.append(Paragraph(analysis.get('education', 'Non disponible'), styles['Normal']))
        story.append(Spacer(1, 0.3*inch))
    

    if 'recommendations' in analysis:
        story.append(Paragraph("Recommandations", styles['Heading2']))
        for rec in analysis.get('recommendations', []):
            story.append(Paragraph(f"→ {rec}", styles['Normal']))
    
    doc.build(story)
    buffer.seek(0)
    return buffer

def extract_text_from_pdf(file):
    try:
        pdf_reader = PyPDF2.PdfReader(file)
        text = ""
        for page in pdf_reader.pages:
            text += page.extract_text()
        return text
    except Exception as e:
        return f"Erreur: {str(e)}"


def extract_text_from_docx(file):
    try:
        doc = docx.Document(file)
        text = "\n".join([paragraph.text for paragraph in doc.paragraphs])
        return text
    except Exception as e:
        return f"Erreur: {str(e)}"


def analyze_single_cv(cv_text, api_key, analysis_depth):
    try:
        client = OpenAI(api_key=api_key)
        
        if "Complète" in analysis_depth:
            prompt = """Analyse ce CV en profondeur et retourne un JSON avec:
            {
                "skills": ["liste de toutes les compétences"],
                "technical_skills": ["compétences techniques"],
                "soft_skills": ["soft skills"],
                "summary": "résumé du profil en 2-3 phrases",
                "experience": "résumé de l'expérience professionnelle",
                "education": "résumé de la formation",
                "strengths": ["3-5 points forts majeurs"],
                "areas_for_improvement": ["2-3 points d'attention ou axes d'amélioration"],
                "recommendations": ["3-5 recommandations pour ce candidat"]
            }"""
        else:
            prompt = """Analyse ce CV rapidement et retourne un JSON avec:
            {
                "skills": ["liste des compétences principales"],
                "technical_skills": ["compétences techniques"],
                "soft_skills": ["soft skills"],
                "summary": "résumé rapide du profil",
                "strengths": ["points forts"],
                "areas_for_improvement": ["points d'attention"]
            }"""
        
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": "Tu es un expert en analyse de CV. Réponds UNIQUEMENT avec un JSON valide."},
                #{"role": "user", "content": f"{prompt}\n\nCV:\n{cv_text[:6000]}"}
                {"role": "user", "content": f"{prompt}\n\nCV:\n{cv_text}"}

            ],
            temperature=0.3
        )
        
        analysis_text = response.choices[0].message.content.strip()
        
  
        if "```json" in analysis_text:
            analysis_text = analysis_text.split("```json")[1].split("```")[0].strip()
        elif "```" in analysis_text:
            analysis_text = analysis_text.split("```")[1].split("```")[0].strip()
        
        return json.loads(analysis_text)
        
    except Exception as e:
        return {
            "skills": [],
            "summary": f"Erreur lors de l'analyse: {str(e)}",
            "strengths": ["Erreur d'analyse"],
            "areas_for_improvement": []
        }

def analyze_cv(cv_text, job_title, job_description, required_skills, api_key):
    try:
        client = OpenAI(api_key=api_key)
        response = client.chat.completions.create(
            model="gpt-4o-mini",
            messages=[
                {"role": "system", "content": """Tu es un expert en recrutement. Analyse la compatibilité entre un CV et une offre d'emploi.
                Tu dois retourner UNIQUEMENT un objet JSON valide avec cette structure exacte:
                {
                    "score": 85,
                    "strengths": ["point fort 1", "point fort 2"],
                    "weaknesses": ["point faible 1", "point faible 2"],
                    "recommendation": "Recommandation finale",
                    "skills": ["compétence 1", "compétence 2"]
                }"""},
                {"role": "user", "content": f"""
Poste: {job_title}

Description du poste:
{job_description}

Compétences requises:
{required_skills}

CV du candidat:
{cv_text[:5000]}

Analyse ce candidat et donne:
1. Un score de 0 à 100
2. 3-5 points forts
3. 2-3 points faibles ou manques
4. Une recommandation (recruter/entretien/refuser)
5. Liste des compétences identifiées

Réponds UNIQUEMENT avec un JSON valide."""}
            ],
            temperature=0.3
        )
        
        analysis_text = response.choices[0].message.content.strip()
        
        if "```json" in analysis_text:
            analysis_text = analysis_text.split("```json")[1].split("```")[0].strip()
        elif "```" in analysis_text:
            analysis_text = analysis_text.split("```")[1].split("```")[0].strip()
        
        analysis = json.loads(analysis_text)
        return analysis
        
    except Exception as e:
        return {
            "score": 0,
            "strengths": [f"Erreur d'analyse: {str(e)}"],
            "weaknesses": ["Impossible d'analyser"],
            "recommendation": "Erreur",
            "skills": []
        }
    
def main():
    init_db()
    
    st.title("🎯 Recrutement Assisté par IA")
    st.markdown("### Chargez une offre d'emploi et uploadez vos CVs en masse pour obtenir un classement automatique")
    st.markdown("---")
    
 
    with st.sidebar:
        st.header("⚙️ Configuration")
        api_key = st.text_input("Clé API OpenAI", type="password", help="Votre clé API OpenAI")
        
        if not api_key:
            st.warning("⚠️ Veuillez entrer votre clé API OpenAI")
        
        st.markdown("---")
        st.markdown("### 📊 Historique")
        
   
        conn = sqlite3.connect('recruitment.db')
        c = conn.cursor()
        c.execute("SELECT id, job_title, created_at FROM analyses ORDER BY created_at DESC LIMIT 5")
        past_analyses = c.fetchall()
        conn.close()
        
        if past_analyses:
            for analysis in past_analyses:
                if st.button(f"📋 {analysis[1][:30]}...", key=f"hist_{analysis[0]}"):
                    st.session_state.view_analysis_id = analysis[0]
    

    if 'view_analysis_id' in st.session_state:
        display_past_analysis(st.session_state.view_analysis_id)
        if st.button("← Retour à la nouvelle analyse"):
            del st.session_state.view_analysis_id
            st.rerun()
        return
    

    tab1, tab2, tab3 = st.tabs(["🚀 Nouvelle Analyse", "📈 Résultats", "📄 Analyse CV Individuel"])
    

    with tab1:
        col1, col2 = st.columns([1, 1])
        
        with col1:
            st.subheader("📝 Offre d'emploi")
            
 
            offer_input_method = st.radio(
                "Comment souhaitez-vous fournir l'offre ?",
                ["✍️ Saisie manuelle", "📄 Upload PDF"],
                horizontal=True
            )
            
            if offer_input_method == "📄 Upload PDF":
                offer_file = st.file_uploader("Chargez l'offre d'emploi (PDF)", type=['pdf'], key="offer_pdf")
                
                if offer_file:
                    offer_text = extract_text_from_pdf(offer_file)
                    st.success("✅ Offre chargée avec succès!")
                    
                    with st.expander("👀 Prévisualiser le contenu extrait"):
                        st.text_area("Contenu de l'offre", offer_text, height=200, disabled=True)
                    
                    job_title = st.text_input("Titre du poste (extrait ou à compléter)", placeholder="Ex: Développeur Full Stack Senior")
                    job_description = offer_text
                    required_skills = st.text_area(
                        "Compétences requises (complétez si nécessaire)", 
                        height=150,
                        placeholder="Listez les compétences clés..."
                    )
                else:
                    job_title = ""
                    job_description = ""
                    required_skills = ""
            else:
                job_title = st.text_input("Titre du poste", placeholder="Ex: Développeur Full Stack Senior")
                
                st.markdown("**Contenu complet de l'offre** (vous pouvez copier-coller tout le texte)")
                offer_full_text = st.text_area(
                    "Offre complète", 
                    height=400,
                    placeholder="""Collez ici toute l'offre d'emploi (titre, description, missions, compétences requises, etc.)
                    
Exemple:
- Titre du poste
- Description du poste et missions
- Compétences techniques requises
- Soft skills recherchés
- Expérience demandée
- etc.""",
                    label_visibility="collapsed"
                )
                
                job_description = offer_full_text
                required_skills = offer_full_text
        
        with col2:
            st.subheader("📤 Upload des CVs")
            
            st.markdown("**Sélectionnez plusieurs CVs à la fois**")
            
            uploaded_files = st.file_uploader(
                "Choisissez vos CVs",
                type=['pdf', 'docx'],
                accept_multiple_files=True,
                help="Vous pouvez sélectionner autant de fichiers que vous voulez en une seule fois",
                key="cv_uploader"
            )
            
            if uploaded_files:
                st.success(f"✅ **{len(uploaded_files)} fichier(s) chargé(s)**")
                
                with st.expander(f"📋 Voir les {len(uploaded_files)} fichiers chargés", expanded=len(uploaded_files) <= 5):
                    for idx, file in enumerate(uploaded_files, 1):
                        file_size = len(file.getvalue()) / 1024  # Taille en KB
                        st.write(f"{idx}. **{file.name}** ({file_size:.1f} KB)")
                

                total_size = sum(len(f.getvalue()) for f in uploaded_files) / (1024 * 1024)  # MB
                st.caption(f"📊 Taille totale: {total_size:.2f} MB")
            else:
                st.warning("⚠️ Aucun CV chargé. Utilisez le bouton ci-dessus pour sélectionner plusieurs fichiers.")
        
        st.markdown("---")
        

        if st.button("🎯 LANCER L'ANALYSE COMPLÈTE", type="primary", use_container_width=True):
            if not api_key:
                st.error("⚠️ Veuillez configurer votre clé API OpenAI dans la sidebar")
            elif not job_title or not job_description or not required_skills:
                st.error("⚠️ Veuillez remplir tous les champs de l'offre d'emploi")
            elif not uploaded_files:
                st.error("⚠️ Veuillez charger au moins un CV")
            else:

                conn = sqlite3.connect('recruitment.db')
                c = conn.cursor()
                c.execute(
                    "INSERT INTO analyses (job_title, job_description, required_skills, created_at) VALUES (?, ?, ?, ?)",
                    (job_title, job_description, required_skills, datetime.now().isoformat())
                )
                analysis_id = c.lastrowid
                conn.commit()
                

                progress_bar = st.progress(0)
                status_text = st.empty()
                
                results = []
                total_files = len(uploaded_files)
                
                for idx, file in enumerate(uploaded_files):
                    status_text.text(f"Analyse de {file.name}... ({idx + 1}/{total_files})")
                    
                    if file.type == "application/pdf":
                        cv_text = extract_text_from_pdf(file)
                    else:
                        cv_text = extract_text_from_docx(file)
                    
                    candidate_name = file.name.replace('.pdf', '').replace('.docx', '')
                    
                    analysis = analyze_cv(cv_text, job_title, job_description, required_skills, api_key)
                    
                    c.execute("""
                        INSERT INTO results 
                        (analysis_id, candidate_name, filename, score, strengths, weaknesses, recommendation, skills, created_at)
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        analysis_id,
                        candidate_name,
                        file.name,
                        analysis.get('score', 0),
                        json.dumps(analysis.get('strengths', []), ensure_ascii=False),
                        json.dumps(analysis.get('weaknesses', []), ensure_ascii=False),
                        analysis.get('recommendation', ''),
                        json.dumps(analysis.get('skills', []), ensure_ascii=False),
                        datetime.now().isoformat()
                    ))
                    
                    results.append({
                        'candidate': candidate_name,
                        'score': analysis.get('score', 0),
                        'analysis': analysis
                    })
                    
                    progress_bar.progress((idx + 1) / total_files)
                
                conn.commit()
                conn.close()
                
                status_text.text("✅ Analyse terminée!")
                st.success(f"🎉 {total_files} CV(s) analysé(s) avec succès!")
                
                st.session_state.current_analysis_id = analysis_id
                st.session_state.view_analysis_id = analysis_id
                st.rerun()

    with tab2:
        if 'current_analysis_id' in st.session_state:
            display_results(st.session_state.current_analysis_id)
        else:
            st.info("👈 Lancez une analyse dans l'onglet 'Nouvelle Analyse' pour voir les résultats ici")
    

    with tab3:
        st.subheader("📄 Analyse approfondie d'un CV")
        st.markdown("Chargez un CV pour obtenir une analyse détaillée sans offre d'emploi")
        
        col1, col2 = st.columns([1, 1])
        
        with col1:
            st.markdown("### 📤 Charger le CV")
            single_cv = st.file_uploader(
                "Sélectionnez un CV (PDF ou DOCX)",
                type=['pdf', 'docx'],
                key="single_cv"
            )
            
            if single_cv:
                st.success(f"✅ {single_cv.name} chargé")
        
        with col2:
            st.markdown("### ⚙️ Options d'analyse")
            analysis_depth = st.selectbox(
                "Profondeur de l'analyse",
                ["Rapide (compétences + résumé)", "Complète (détails + recommandations)"]
            )
        
        if st.button("🔍 ANALYSER CE CV", type="primary", use_container_width=True):
            if not api_key:
                st.error("⚠️ Veuillez configurer votre clé API OpenAI dans la sidebar")
            elif not single_cv:
                st.error("⚠️ Veuillez charger un CV")
            else:
                with st.spinner("Analyse en cours..."):
                    if single_cv.type == "application/pdf":
                        cv_text = extract_text_from_pdf(single_cv)
                    else:
                        cv_text = extract_text_from_docx(single_cv)
                    
  
                    detailed_analysis = analyze_single_cv(cv_text, api_key, analysis_depth)
                    
                    st.markdown("---")
                    st.subheader("📊 Résultats de l'analyse")
                    
                    col1, col2 = st.columns([2, 1])
                    
                    with col1:
                        st.markdown("### 🎯 Compétences identifiées")
                        skills = detailed_analysis.get('skills', [])
                        
                        if skills:

                            technical_skills = detailed_analysis.get('technical_skills', skills[:len(skills)//2])
                            soft_skills = detailed_analysis.get('soft_skills', skills[len(skills)//2:])
                            
                            st.markdown("**💻 Compétences techniques:**")
                            for skill in technical_skills:
                                st.markdown(f"• {skill}")
                            
                            st.markdown("**🤝 Soft skills:**")
                            for skill in soft_skills:
                                st.markdown(f"• {skill}")
                        
                        st.markdown("### 📝 Résumé du profil")
                        st.write(detailed_analysis.get('summary', 'Non disponible'))
                        
                        st.markdown("### 💼 Expérience")
                        st.write(detailed_analysis.get('experience', 'Non disponible'))
                        
                        st.markdown("### 🎓 Formation")
                        st.write(detailed_analysis.get('education', 'Non disponible'))
                    
                    with col2:
                        st.markdown("### 🌟 Points forts")
                        strengths = detailed_analysis.get('strengths', [])
                        for strength in strengths:
                            st.success(f"✅ {strength}")
                        
                        st.markdown("### ⚠️ Points d'attention")
                        weaknesses = detailed_analysis.get('areas_for_improvement', [])
                        for weakness in weaknesses:
                            st.warning(f"• {weakness}")
                        
                        st.markdown("### 💡 Recommandations")
                        recommendations = detailed_analysis.get('recommendations', [])
                        for rec in recommendations:
                            st.info(f"💡 {rec}")
                    
                    st.markdown("---")
                    st.subheader("📥 Télécharger le rapport")
                    
                    cv_name = single_cv.name.replace('.pdf', '').replace('.docx', '')
                    pdf_buffer = generate_single_cv_pdf(cv_name, detailed_analysis)
                    
                    st.download_button(
                        label="📄 Télécharger le rapport PDF",
                        data=pdf_buffer,
                        file_name=f"analyse_{cv_name}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
                        mime="application/pdf",
                        use_container_width=True,
                        type="primary"
                    )

def display_past_analysis(analysis_id):
    """Affiche une analyse précédente"""
    conn = sqlite3.connect('recruitment.db')
    c = conn.cursor()
    

    c.execute("SELECT job_title, job_description, required_skills, created_at FROM analyses WHERE id=?", (analysis_id,))
    analysis_info = c.fetchone()
    
    st.header(f"📋 Analyse: {analysis_info[0]}")
    st.caption(f"Créée le: {analysis_info[3]}")
    
    with st.expander("📝 Détails de l'offre"):
        st.write(f"**Description:** {analysis_info[1]}")
        st.write(f"**Compétences requises:** {analysis_info[2]}")
    
    st.markdown("---")
    
    display_results(analysis_id)
    conn.close()

def display_results(analysis_id):
    """Affiche les résultats d'une analyse"""
    conn = sqlite3.connect('recruitment.db')
    c = conn.cursor()
    

    c.execute("""
        SELECT candidate_name, filename, score, strengths, weaknesses, recommendation, skills
        FROM results
        WHERE analysis_id = ?
        ORDER BY score DESC
    """, (analysis_id,))
    
    results = c.fetchall()
    conn.close()
    
    if not results:
        st.warning("Aucun résultat disponible")
        return
    

    st.subheader("📊 Vue d'ensemble")
    col1, col2, col3, col4 = st.columns(4)
    
    scores = [r[2] for r in results]
    
    with col1:
        st.metric("📄 CVs analysés", len(results))
    with col2:
        st.metric("⭐ Score moyen", f"{sum(scores)/len(scores):.1f}/100")
    with col3:
        st.metric("🏆 Meilleur score", f"{max(scores):.0f}/100")
    with col4:
        excellent = len([s for s in scores if s >= 80])
        st.metric("🌟 Excellents profils", excellent)
    
    st.markdown("---")
    

    st.subheader("🏅 Classement des candidats")

    df_data = []
    for r in results:
        df_data.append({
            'Rang': results.index(r) + 1,
            'Candidat': r[0],
            'Score': f"{r[2]:.0f}/100",
            'Recommandation': r[5]
        })
    
    df = pd.DataFrame(df_data)
    st.dataframe(df, use_container_width=True, hide_index=True)
    
    st.markdown("---")
    

    st.subheader("📋 Détails des candidats")
    
    for idx, result in enumerate(results):
        candidate_name = result[0]
        score = result[2]
        strengths = json.loads(result[3])
        weaknesses = json.loads(result[4])
        recommendation = result[5]
        skills = json.loads(result[6])
        
       
        if score >= 80:
            color = "🟢"
            badge = "Excellent"
        elif score >= 60:
            color = "🟡"
            badge = "Bon"
        elif score >= 40:
            color = "🟠"
            badge = "Moyen"
        else:
            color = "🔴"
            badge = "Faible"
        
        with st.expander(f"#{idx+1} - {color} {candidate_name} - {score:.0f}/100 - {badge}"):
            col1, col2 = st.columns([2, 1])
            
            with col1:
                st.markdown(f"### Score: **{score:.0f}/100**")
                st.progress(score / 100)
                
                st.markdown("#### ✅ Points forts")
                for strength in strengths:
                    st.markdown(f"- {strength}")
                
                st.markdown("#### ⚠️ Points à améliorer")
                for weakness in weaknesses:
                    st.markdown(f"- {weakness}")
                
                st.markdown(f"#### 💡 Recommandation")
                st.info(recommendation)
            
            with col2:
                st.markdown("#### 🎯 Compétences identifiées")
                for skill in skills:
                    st.markdown(f"• {skill}")
    

    st.markdown("---")
    st.subheader("📥 Télécharger le rapport")
    

    conn = sqlite3.connect('recruitment.db')
    c = conn.cursor()
    c.execute("SELECT job_title FROM analyses WHERE id=?", (analysis_id,))
    job_title = c.fetchone()[0]
    conn.close()
    

    pdf_buffer = generate_results_pdf(analysis_id, job_title)
    
    st.download_button(
        label="📄 Télécharger le rapport PDF complet",
        data=pdf_buffer,
        file_name=f"rapport_recrutement_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf",
        mime="application/pdf",
        use_container_width=True,
        type="primary"
    )

if __name__ == "__main__":
    main()