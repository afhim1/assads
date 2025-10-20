# -*- coding: utf-8 -*-

import argparse
from pptx import Presentation
import os

KEYWORDS = [
    "الوحدة", "المجال", "المكون", "الاسبوع", "المدة الزمنية",
    "المستوى", "الاهداف", "رقم الخطاطة", "الانشطة الاعتيادية",
    "مكون المعجم", "مكون القراءة", "مكون الاستماع و التحدث",
    "مكون الكتابة", "اختتمام الحصة"
]

def extraire_infos_pptx(chemin_fichier_pptx):
    """
    Extrait les informations textuelles d'un fichier PowerPoint en se basant sur une liste de mots-clés.
    """
    if not os.path.exists(chemin_fichier_pptx):
        raise FileNotFoundError(f"Le fichier {chemin_fichier_pptx} est introuvable.")

    donnees = {}
    presentation = Presentation(chemin_fichier_pptx)

    for slide in presentation.slides:
        for shape in slide.shapes:
            if not shape.has_text_frame:
                continue
            for paragraph in shape.text_frame.paragraphs:
                texte_complet = paragraph.text
                for keyword in KEYWORDS:
                    if keyword in texte_complet:
                        # Supposer que la valeur suit le mot-clé, séparé par ':' ou simplement après.
                        try:
                            valeur = texte_complet.split(keyword)[1].strip()
                            if valeur.startswith(':'):
                                valeur = valeur[1:].strip()
                            donnees[keyword] = valeur
                        except IndexError:
                            donnees[keyword] = "N/A" # Pas de valeur trouvée après le mot-clé
    return donnees

from fpdf import FPDF

def creer_rapport_pdf(donnees, chemin_fichier_pdf, chemin_police):
    """
    Génère un fichier PDF à partir des données extraites, en utilisant une police arabe.
    """
    pdf = FPDF()
    pdf.add_page()

    # Ajouter la police arabe
    pdf.add_font('Amiri', '', chemin_police, uni=True)
    pdf.set_font('Amiri', '', 12)

    pdf.set_right_to_left(True)

    pdf.cell(0, 10, 'تقرير ملخص', 0, 1, 'C')
    pdf.ln(10)

    for cle, valeur in donnees.items():
        # La bibliothèque inverse automatiquement le texte pour l'affichage de droite à gauche
        ligne = f"{valeur} : {cle}"
        pdf.multi_cell(0, 10, ligne, 0, 'R')
        pdf.ln(5)

    pdf.output(chemin_fichier_pdf)

def main():
    """Fonction principale de l'application."""
    parser = argparse.ArgumentParser(description="Génère une fiche récapitulative PDF à partir d'un fichier PowerPoint.")
    parser.add_argument("input_pptx", help="Chemin vers le fichier PowerPoint d'entrée (.pptx)")
    parser.add_argument("output_pdf", help="Chemin pour le fichier PDF de sortie (.pdf)")
    args = parser.parse_args()

    print(f"Fichier d'entrée : {args.input_pptx}")
    print(f"Fichier de sortie : {args.output_pdf}")

    try:
        donnees_extraites = extraire_infos_pptx(args.input_pptx)
        print("\nDonnées extraites :")
        for cle, valeur in donnees_extraites.items():
            print(f"- {cle}: {valeur}")

        # Le chemin de la police est codé en dur pour l'instant.
        chemin_police = "Amiri-Regular.ttf"
        if not os.path.exists(chemin_police):
            print(f"Erreur : Le fichier de police {chemin_police} est introuvable.")
            return

        creer_rapport_pdf(donnees_extraites, args.output_pdf, chemin_police)
        print(f"\nLe rapport PDF a été généré avec succès : {args.output_pdf}")

    except FileNotFoundError as e:
        print(f"Erreur : {e}")
    except Exception as e:
        print(f"Une erreur inattendue est survenue : {e}")

if __name__ == "__main__":
    main()
