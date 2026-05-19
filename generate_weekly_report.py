import json
import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def generate_pptx_report():
    input_file = 'mock_jira_projects.json'
    output_file = 'weekly_reporting_mobilize.pptx'

    # Palette de couleurs "Premium Corporate"
    NAVY = RGBColor(12, 34, 56)      # Fond header / Titres
    SLATE = RGBColor(70, 90, 110)    # Texte secondaire
    CYAN = RGBColor(0, 163, 224)     # Accent / Barre de progression
    LIGHT_BG = RGBColor(248, 249, 250) # Fond des cartes
    WHITE = RGBColor(255, 255, 255)
    RED_ERROR = RGBColor(214, 40, 40)
    GREEN_SUCCESS = RGBColor(40, 167, 69)

    try:
        if not os.path.exists(input_file):
            print(f"❌ Fichier d'entrée introuvable : {input_file}")
            return

        with open(input_file, 'r', encoding='utf-8') as f:
            projects = json.load(f)

        prs = Presentation()
        
        # --- SLIDE DE TITRE ---
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        
        # Fond de demi-page décoratif
        bg_shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(4), Inches(7.5))
        bg_shape.fill.solid()
        bg_shape.fill.fore_color.rgb = NAVY
        bg_shape.line.fill.background()

        # Petit accent cyan
        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(3.8), Inches(2), Inches(0.4), Inches(3.5))
        accent.fill.solid()
        accent.fill.fore_color.rgb = CYAN
        accent.line.fill.background()

        # Titre Principal
        title_box = slide.shapes.add_textbox(Inches(4.5), Inches(2.8), Inches(5), Inches(1))
        tf = title_box.text_frame
        p = tf.paragraphs[0]
        p.text = "REPORTING"
        p.font.bold = True
        p.font.size = Pt(54)
        p.font.name = 'Segoe UI'
        p.font.color.rgb = NAVY
        
        p = tf.add_paragraph()
        p.text = "WEEKLY DEVOPS"
        p.font.size = Pt(28)
        p.font.name = 'Segoe UI Light'
        p.font.color.rgb = SLATE

        # Info de bas de page
        footer_box = slide.shapes.add_textbox(Inches(4.5), Inches(6.8), Inches(5), Inches(0.5))
        p = footer_box.text_frame.paragraphs[0]
        p.text = "Mobilize PoC • Automatisation Jira • 2026"
        p.font.size = Pt(12)
        p.font.color.rgb = SLATE

        # --- SLIDES PROJETS ---
        for project in projects:
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            
            # 1. En-tête
            header_line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(0.5), Inches(9), Inches(0.02))
            header_line.fill.solid()
            header_line.fill.fore_color.rgb = NAVY
            header_line.line.fill.background()

            # Nom du projet
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.6), Inches(6), Inches(0.6))
            p = title_box.text_frame.paragraphs[0]
            p.text = project['nom_projet']
            p.font.bold = True
            p.font.size = Pt(24)
            p.font.name = 'Segoe UI'
            p.font.color.rgb = NAVY

            # 2. Barre de progression visuelle
            try:
                prog_val = int(project['avancement'].replace('%', ''))
            except:
                prog_val = 0
            
            # Fond de la barre
            bg_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(0.85), Inches(2.5), Inches(0.15))
            bg_bar.fill.solid()
            bg_bar.fill.fore_color.rgb = LIGHT_BG
            bg_bar.line.fill.background()

            # Remplissage
            prog_width = (prog_val / 100) * 2.5
            if prog_width > 0.01:
                bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(7), Inches(0.85), Inches(prog_width), Inches(0.15))
                bar.fill.solid()
                bar.fill.fore_color.rgb = CYAN
                bar.line.fill.background()
            
            # Texte %
            prog_text = slide.shapes.add_textbox(Inches(7), Inches(0.6), Inches(2.5), Inches(0.3))
            p = prog_text.text_frame.paragraphs[0]
            p.text = f"Avancement: {project['avancement']}"
            p.font.size = Pt(10)
            p.alignment = PP_ALIGN.RIGHT
            p.font.color.rgb = SLATE

            # 3. Badge de Statut
            status_color = GREEN_SUCCESS if "En cours" in project['statut'] else (RED_ERROR if "Bloqué" in project['statut'] else SLATE)
            status_box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.5), Inches(1.4), Inches(2), Inches(0.4))
            status_box.fill.solid()
            status_box.fill.fore_color.rgb = status_color
            status_box.line.fill.background()
            
            p = status_box.text_frame.paragraphs[0]
            p.text = project['statut'].upper()
            p.font.size = Pt(11)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.CENTER

            # ID Ticket
            ticket_box = slide.shapes.add_textbox(Inches(2.6), Inches(1.4), Inches(2), Inches(0.4))
            p = ticket_box.text_frame.paragraphs[0]
            p.text = f"ID: {project['id_ticket']}"
            p.font.size = Pt(11)
            p.font.italic = True
            p.font.color.rgb = SLATE

            # 4. Sections "Card"
            # --- Card Haut ---
            card_top = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(2.2), Inches(9), Inches(2.2))
            card_top.fill.solid()
            card_top.fill.fore_color.rgb = LIGHT_BG
            card_top.line.color.rgb = RGBColor(230, 230, 230)

            content_top = slide.shapes.add_textbox(Inches(0.7), Inches(2.3), Inches(8.6), Inches(2))
            tf = content_top.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = "FAITS MARQUANTS"
            p.font.bold = True
            p.font.size = Pt(14)
            p.font.color.rgb = NAVY
            
            p = tf.add_paragraph()
            p.text = project['faits_marquants']
            p.font.size = Pt(13)
            p.font.color.rgb = SLATE
            p.space_before = Pt(10)

            # --- Card Bas ---
            card_bot = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.5), Inches(4.6), Inches(9), Inches(2))
            card_bot.fill.solid()
            card_bot.fill.fore_color.rgb = LIGHT_BG
            card_bot.line.color.rgb = RGBColor(230, 230, 230)

            content_bot = slide.shapes.add_textbox(Inches(0.7), Inches(4.7), Inches(8.6), Inches(1.8))
            tf = content_bot.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = "POINTS D'ATTENTION / BLOCAGES"
            p.font.bold = True
            p.font.size = Pt(14)
            p.font.color.rgb = NAVY
            
            p = tf.add_paragraph()
            p.text = project['points_bloquants']
            p.font.size = Pt(13)
            p.font.color.rgb = SLATE
            p.space_before = Pt(10)
            if "Aucun" not in project['points_bloquants'] and "Bloqué" in project['statut']:
                p.font.color.rgb = RED_ERROR

            # Décoration latérale
            side_decor = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(9.8), Inches(1.5), Inches(0.2), Inches(4.5))
            side_decor.fill.solid()
            side_decor.fill.fore_color.rgb = NAVY
            side_decor.line.fill.background()

        prs.save(output_file)
        print(f"💎 Design Premium généré avec succès dans : {output_file}")

    except Exception as e:
        print(f"❌ Erreur lors de la génération : {e}")

if __name__ == "__main__":
    generate_pptx_report()
