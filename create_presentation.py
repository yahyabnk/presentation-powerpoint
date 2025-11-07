#!/usr/bin/env python3
# -*- coding: utf-8 -*-

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor

def create_title_slide(prs, title, subtitle):
    """Crée une diapositive de titre"""
    slide_layout = prs.slide_layouts[0]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    subtitle_shape = slide.placeholders[1]
    
    title_shape.text = title
    subtitle_shape.text = subtitle
    
    # Style du titre
    title_frame = title_shape.text_frame
    title_frame.paragraphs[0].font.size = Pt(44)
    title_frame.paragraphs[0].font.bold = True
    title_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    return slide

def create_content_slide(prs, title, content_points):
    """Crée une diapositive avec titre et points"""
    slide_layout = prs.slide_layouts[1]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    title_shape.text_frame.paragraphs[0].font.size = Pt(32)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    body_shape = slide.placeholders[1]
    text_frame = body_shape.text_frame
    text_frame.clear()
    
    for point in content_points:
        p = text_frame.add_paragraph()
        p.text = point
        p.level = 0
        p.font.size = Pt(18)
        p.space_before = Pt(12)
        
    return slide

def create_two_column_slide(prs, title, left_content, right_content):
    """Crée une diapositive avec deux colonnes"""
    slide_layout = prs.slide_layouts[5]
    slide = prs.slides.add_slide(slide_layout)
    
    title_shape = slide.shapes.title
    title_shape.text = title
    title_shape.text_frame.paragraphs[0].font.size = Pt(32)
    title_shape.text_frame.paragraphs[0].font.bold = True
    title_shape.text_frame.paragraphs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Colonne gauche
    left_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(4.5), Inches(4))
    left_frame = left_box.text_frame
    left_frame.word_wrap = True
    
    for item in left_content:
        p = left_frame.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.space_before = Pt(10)
    
    # Colonne droite
    right_box = slide.shapes.add_textbox(Inches(5.2), Inches(2), Inches(4.5), Inches(4))
    right_frame = right_box.text_frame
    right_frame.word_wrap = True
    
    for item in right_content:
        p = right_frame.add_paragraph()
        p.text = item
        p.font.size = Pt(16)
        p.space_before = Pt(10)
    
    return slide

def main():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)
    
    # Diapositive 1: Titre
    create_title_slide(
        prs,
        "Recyclage des Eaux Grises",
        "Applications et Enjeux dans un Contexte Militaire"
    )
    
    # Diapositive 2: Introduction
    create_content_slide(
        prs,
        "Introduction",
        [
            "Les eaux grises : eaux usées domestiques légèrement polluées",
            "Sources : douches, lavabos, cuisines, buanderies",
            "Exclut les eaux noires (toilettes)",
            "Potentiel de réutilisation important en milieu militaire",
            "Enjeu stratégique : autonomie en eau des bases opérationnelles"
        ]
    )
    
    # Diapositive 3: Contexte militaire
    create_content_slide(
        prs,
        "Contexte Militaire Spécifique",
        [
            "Déploiements en zones arides ou isolées",
            "Approvisionnement en eau potable limité et coûteux",
            "Besoin d'autonomie opérationnelle",
            "Réduction de l'empreinte logistique",
            "Contraintes de mobilité et de rapidité de déploiement",
            "Sécurité sanitaire des troupes"
        ]
    )
    
    # Diapositive 4: Avantages du recyclage
    create_content_slide(
        prs,
        "Avantages du Recyclage des Eaux Grises",
        [
            "Réduction de 50-80% de la consommation d'eau potable",
            "Diminution des besoins en approvisionnement externe",
            "Économies financières substantielles",
            "Réduction de l'impact environnemental",
            "Augmentation de l'autonomie des bases avancées",
            "Amélioration de la résilience opérationnelle"
        ]
    )
    
    # Diapositive 5: Technologies de traitement
    create_content_slide(
        prs,
        "Technologies de Traitement Adaptées",
        [
            "Filtration mécanique (sables, membranes)",
            "Traitement biologique (bioréacteurs compacts)",
            "Désinfection (UV, chloration, ozonation)",
            "Systèmes modulaires et transportables",
            "Technologies à faible consommation énergétique",
            "Solutions autonomes (solaire, générateurs)"
        ]
    )
    
    # Diapositive 6: Applications militaires
    create_two_column_slide(
        prs,
        "Applications Militaires",
        [
            "• Irrigation des espaces verts",
            "• Nettoyage des véhicules",
            "• Lutte contre les incendies",
            "• Refroidissement des équipements",
            "• Chasses d'eau des sanitaires"
        ],
        [
            "• Lavage des équipements",
            "• Arrosage anti-poussière",
            "• Processus industriels",
            "• Construction et génie civil",
            "• Barrières de sécurité hydrauliques"
        ]
    )
    
    # Diapositive 7: Défis et contraintes
    create_content_slide(
        prs,
        "Défis et Contraintes",
        [
            "Qualité variable des eaux grises selon les sources",
            "Nécessité de maintenance régulière des systèmes",
            "Formation du personnel aux procédures",
            "Respect des normes sanitaires militaires",
            "Adaptation aux conditions climatiques extrêmes",
            "Coûts d'investissement initiaux"
        ]
    )
    
    # Diapositive 8: Normes et réglementation
    create_content_slide(
        prs,
        "Normes et Réglementation",
        [
            "Conformité aux standards militaires nationaux",
            "Normes OMS pour la réutilisation des eaux",
            "Protocoles de contrôle qualité stricts",
            "Analyses bactériologiques régulières",
            "Documentation et traçabilité obligatoires",
            "Procédures d'urgence en cas de contamination"
        ]
    )
    
    # Diapositive 9: Cas d'étude
    create_content_slide(
        prs,
        "Exemples de Mise en Œuvre",
        [
            "Bases militaires américaines au Moyen-Orient",
            "Camps de l'OTAN en Afghanistan",
            "Installations navales (porte-avions, sous-marins)",
            "Bases aériennes en zones désertiques",
            "Centres d'entraînement militaire",
            "Résultats : économies de 40-60% sur l'eau potable"
        ]
    )
    
    # Diapositive 10: Système type
    create_content_slide(
        prs,
        "Composants d'un Système Type",
        [
            "1. Collecte et séparation des eaux grises",
            "2. Prétraitement (dégrillage, dégraissage)",
            "3. Traitement primaire (filtration)",
            "4. Traitement secondaire (biologique)",
            "5. Désinfection finale",
            "6. Stockage de l'eau recyclée",
            "7. Système de distribution dédié"
        ]
    )
    
    # Diapositive 11: Critères de performance
    create_two_column_slide(
        prs,
        "Critères de Performance",
        [
            "Paramètres physico-chimiques :",
            "• Turbidité < 5 NTU",
            "• pH entre 6,5 et 8,5",
            "• DBO5 < 10 mg/L",
            "• DCO < 50 mg/L",
            "• Matières en suspension < 10 mg/L"
        ],
        [
            "Paramètres microbiologiques :",
            "• E. coli < 200 UFC/100mL",
            "• Coliformes totaux < 1000 UFC/100mL",
            "• Absence de pathogènes",
            "• Contrôles quotidiens",
            "• Traçabilité complète"
        ]
    )
    
    # Diapositive 12: Aspects économiques
    create_content_slide(
        prs,
        "Aspects Économiques",
        [
            "Coût d'installation : 50 000 - 500 000 € selon capacité",
            "Retour sur investissement : 3-7 ans",
            "Économies annuelles : 30-50% du budget eau",
            "Réduction des coûts de transport en zone isolée",
            "Maintenance : 5-10% du coût d'installation/an",
            "Subventions et aides possibles pour projets pilotes"
        ]
    )
    
    # Diapositive 13: Formation du personnel
    create_content_slide(
        prs,
        "Formation et Sensibilisation",
        [
            "Formation technique des opérateurs (2-5 jours)",
            "Sensibilisation de l'ensemble du personnel",
            "Procédures d'exploitation standardisées",
            "Protocoles de maintenance préventive",
            "Gestion des situations d'urgence",
            "Mise à jour continue des compétences"
        ]
    )
    
    # Diapositive 14: Innovation et futur
    create_content_slide(
        prs,
        "Innovations et Perspectives",
        [
            "Systèmes intelligents avec IoT et monitoring à distance",
            "Miniaturisation des unités de traitement",
            "Technologies membranaires avancées",
            "Intégration avec énergies renouvelables",
            "Systèmes hybrides (eaux grises + pluviales)",
            "Recherche sur la récupération de ressources (nutriments)"
        ]
    )
    
    # Diapositive 15: Recommandations
    create_content_slide(
        prs,
        "Recommandations Stratégiques",
        [
            "Intégrer le recyclage dès la conception des bases",
            "Développer des partenariats public-privé",
            "Investir dans la R&D de technologies robustes",
            "Créer des retours d'expérience inter-armées",
            "Former massivement le personnel",
            "Établir des standards militaires harmonisés"
        ]
    )
    
    # Diapositive 16: Conclusion
    create_content_slide(
        prs,
        "Conclusion",
        [
            "Le recyclage des eaux grises : solution stratégique majeure",
            "Amélioration significative de l'autonomie opérationnelle",
            "Bénéfices économiques et environnementaux démontrés",
            "Technologies matures et éprouvées disponibles",
            "Nécessité d'une approche systématique et planifiée",
            "Investissement rentable à moyen terme"
        ]
    )
    
    # Diapositive 17: Questions
    slide_layout = prs.slide_layouts[6]
    slide = prs.slides.add_slide(slide_layout)
    
    text_box = slide.shapes.add_textbox(Inches(2), Inches(3), Inches(6), Inches(1.5))
    text_frame = text_box.text_frame
    text_frame.text = "Questions ?"
    
    p = text_frame.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(54)
    p.font.bold = True
    p.font.color.rgb = RGBColor(0, 51, 102)
    
    # Sauvegarder la présentation
    prs.save('Recyclage_Eaux_Grises_Militaire.pptx')
    print("✓ Présentation créée avec succès : Recyclage_Eaux_Grises_Militaire.pptx")
    print(f"✓ Nombre de diapositives : {len(prs.slides)}")

if __name__ == "__main__":
    main()
