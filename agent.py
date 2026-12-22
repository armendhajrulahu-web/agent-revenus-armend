from datetime import date
from pathlib import Path

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# ==========================================
# AGENT REVENUS AUTOMATIQUE
# Armend Hajrullahu
# Version verifiee
# ==========================================


# ==========================================
# THEMES DES PRODUITS NUMERIQUES
# ==========================================

THEMES = [
    (
        "Controle documentaire transport",
        [
            "Verifier documents de mission",
            "Verifier adresses et references",
            "Controler informations chauffeur",
            "Classer les justificatifs",
            "Signaler les pieces manquantes"
        ]
    ),
    (
        "Prise de poste disponent",
        [
            "Consulter les missions",
            "Verifier horaires et contraintes",
            "Verifier les vehicules",
            "Identifier les urgences",
            "Informer les interlocuteurs"
        ]
    ),
    (
        "Suivi des livraisons",
        [
            "Saisir la reference",
            "Noter les horaires prevus",
            "Relever les horaires reels",
            "Documenter les ecarts",
            "Confirmer la cloture"
        ]
    ),
    (
        "Passation entre equipes",
        [
            "Lister les missions",
            "Noter les incidents",
            "Identifier les echeances",
            "Preciser les contacts",
            "Confirmer les actions"
        ]
    )
]


# ==========================================
# FONCTION PRINCIPALE
# ==========================================

def main():

    # Date du jour
    today = date.today()

    # Selection automatique du produit
    index = today.toordinal() % len(THEMES)

    title, steps = THEMES[index]

    # Dossier des documents generes
    output = Path("sorties")

    output.mkdir(
        parents=True,
        exist_ok=True
    )

    stem = "produit_" + today.isoformat()


    # ======================================
    # CREATION DU FICHIER EXCEL
    # ======================================

    workbook = Workbook()

    sheet = workbook.active

    sheet.title = "Checklist"

    # Informations generales
    sheet.append([title])

    sheet.append([
        "BROUILLON A VERIFIER AVANT VENTE"
    ])

    sheet.append([
        "Date",
        today.isoformat()
    ])

    sheet.append([])

    # En-tetes du tableau
    sheet.append([
        "No",
        "Point de controle",
        "Effectue (oui/non)",
        "Observations"
    ])

    # Ajouter les points de controle
    for number, step in enumerate(steps, 1):

        sheet.append([
            number,
            step,
            "",
            ""
        ])

    # Largeur des colonnes
    widths = {
        "A": 8,
        "B": 48,
        "C": 24,
        "D": 42
    }

    for column, width in widths.items():

        sheet.column_dimensions[column].width = width

    # Bloquer les en-tetes
    sheet.freeze_panes = "B6"

    # Activer les filtres
    sheet.auto_filter.ref = (
        f"A5:D{5 + len(steps)}"
    )

    # ======================================
    # MISE EN FORME EXCEL
    # ======================================

    # Colorer les en-tetes
    for cell in sheetcell.fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        cell.font = Font(
            color="FFFFFF",
            bold=True
        )

    # Titre principal
    sheet["A1"].font = Font(
        size=16,
        bold=True,
        color="17365D"
    )

    # Avertissement
    sheet["A2"].font = Font(
        bold=True,
        color="B91C1C"
    )

    # Enregistrer Excel
    excel_file = output / (
        stem + ".xlsx"
    )

    workbook.save(excel_file)


    # ======================================
    # CREATION DU FICHIER PDF
    # ======================================

    pdf_file = output / (
        stem + ".pdf"
    )

    pdf = canvas.Canvas(
        str(pdf_file),
        pagesize=A4
    )

    width, height = A4

    # Bandeau bleu
    pdf.setFillColorRGB(
        0.09,
        0.21,
        0.36
    )

    pdf.rect(
        0,
        height - 100,
        width,
        100,
        stroke=0,
        fill=1
    )

    # Titre blanc
    pdf.setFillColorRGB(
        1,
        1,
        1
    )

    pdf.setFont(
        "Helvetica-Bold",
        18
    )

    pdf.drawString(
        40,
        height - 55,
        "CHECKLIST TRANSPORT"
    )

    # Sous-titre
    pdf.setFont(
        "Helvetica",
        11
    )

    pdf.drawString(
        40,
        height - 76,
        title
    )

    # ======================================
    # AVERTISSEMENT PDF
    # ======================================

    pdf.setFillColorRGB(
        0.7,
        0.1,
        0.1
    )

    pdf.setFont(
        "Helvetica-Bold",
        10
    )

    pdf.drawString(
        40,
        height - 130,
        "BROUILLON A VERIFIER AVANT VENTE"
    )

    # Date
    pdf.setFillColorRGB(
        0,
        0,
        0
    )

    pdf.setFont(
        "Helvetica",
        10
    )

    pdf.drawString(
        40,
        height - 152,
        "Date : " + today.isoformat()
    )


    # ======================================
    # POINTS DE CONTROLE PDF
    # ======================================

    for number, step in enumerate(steps, 1):

        y = height - 190 - (
            number - 1
        ) * 70

        # Case a cocher
        pdf.rect(
            40,
            y - 7,
            13,
            13
        )

        # Texte du controle
        pdf.setFont(
            "Helvetica",
            11
        )

        pdf.drawString(
            65,
            y - 4,
            f"{number}. {step}"
        )

        # Ligne de separation
        pdf.line(
            65,
            y - 30,
            width - 40,
            y - 30
        )


    # ======================================
    # PIED DE PAGE PDF
    # ======================================

    pdf.setFont(
        "Helvetica-Oblique",
        9
    )

    pdf.drawString(
        40,
        42,
        "Modele generique : adapter aux procedures applicables."
    )

    # Enregistrer le PDF
    pdf.save()


    # ======================================
    # CREATION DE LA FICHE COMMERCIALE
    # ======================================

    fiche_file = output / (
        stem + "_fiche.txt"
    )

    description = (
        f"Titre propose : {title}\n"
        "Public : transport et logistique\n"
        "Formats : PDF et Excel\n"
        "Description : checklist de suivi quotidien "
        "avec espaces pour observations.\n"
        "Statut : BROUILLON A VERIFIER AVANT VENTE\n"
    )

    fiche_file.write_text(
        description,
        encoding="utf-8"
    )


    # ======================================
    # RAPPORT D'EXECUTION
    # ======================================

    print("================================")

    print("AGENT REVENUS AUTOMATIQUE")

    print("================================")

    print("Date :", today.isoformat())

    print("Produit :", title)

    print("PDF :", pdf_file)

    print("Excel :", excel_file)

    print("Fiche :", fiche_file)

    print("================================")

    print("AGENT TERMINE AVEC SUCCES")

    print("================================")


# ==========================================
# DEMARRAGE DU PROGRAMME
# ==========================================

if __name__ == "__main__":

    main()
