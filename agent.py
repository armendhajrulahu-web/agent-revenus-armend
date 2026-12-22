for cell in sheet```

Le programme conserve les fonctions prévues : création automatique d'un PDF, d'un Excel et d'une fiche commerciale.

## ✅ Code complet `agent.py`

Supprime entièrement l'ancien code dans GitHub et colle celui-ci.

```python
from datetime import date
from pathlib import Path

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# ==========================================
# AGENT REVENUS AUTOMATIQUE
# ARMEND HAJRULLAHU
# VERSION 6.0
# ==========================================


# ==========================================
# THEMES DES PRODUITS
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

    today = date.today()

    # Selection du produit du jour
    index = today.toordinal() % len(THEMES)

    title, steps = THEMES[index]

    # Dossier de sortie
    output = Path("sorties")
    output.mkdir(parents=True, exist_ok=True)

    stem = "produit_" + today.isoformat()


    # ======================================
    # GENERATION EXCEL
    # ==========================================

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Checklist"

    # Informations
    sheet.append([title])
    sheet.append(["BROUILLON A VERIFIER AVANT VENTE"])
    sheet.append(["Date", today.isoformat()])
    sheet.append([])

    # En-tetes
    sheet.append([
        "No",
        "Point de controle",
        "Effectue (oui/non)",
        "Observations"
    ])

    # Points de controle
    for number, step in enumerate(steps, 1):

        sheet.append([
            number,
            step,
            "",
            ""
        ])

    # Largeur des colonnes
    sheet.column_dimensions["A"].width = 8
    sheet.column_dimensions["B"].width = 48
    sheet.column_dimensions["C"].width = 24
    sheet.column_dimensions["D"].width = 42

    # Figer les en-tetes
    sheet.freeze_panes = "B6"

    # Filtres
    sheet.auto_filter.ref = f"A5:D{5 + len(steps)}"

    # ======================================
    # MISE EN FORME EXCEL CORRIGEE
    # ==========================================

    for cell in sheetcell.fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        cell.font = Font(
            color="FFFFFF",
            bold=True
        )

    # Titre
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

    # Enregistrement Excel
    excel_file = output / (stem + ".xlsx")

    workbook.save(excel_file)


    # ======================================
    # GENERATION PDF
    # ==========================================

    pdf_file = output / (stem + ".pdf")

    pdf = canvas.Canvas(
        str(pdf_file),
        pagesize=A4
    )

    width, height = A4

    # Bandeau bleu
    pdf.setFillColorRGB(0.09, 0.21, 0.36)

    pdf.rect(
        0,
        height - 100,
        width,
        100,
        stroke=0,
        fill=1
    )

    # Titre
    pdf.setFillColorRGB(1, 1, 1)
    pdf.setFont("Helvetica-Bold", 18)

    pdf.drawString(
        40,
        height - 55,
        "CHECKLIST TRANSPORT"
    )

    # Sous-titre
    pdf.setFont("Helvetica", 11)

    pdf.drawString(
        40,
        height - 76,
        title
    )

    # Avertissement
    pdf.setFillColorRGB(0.7, 0.1, 0.1)
    pdf.setFont("Helvetica-Bold", 10)

    pdf.drawString(
        40,
        height - 130,
        "BROUILLON A VERIFIER AVANT VENTE"
    )

    # Date
    pdf.setFillColorRGB(0, 0, 0)
    pdf.setFont("Helvetica", 10)

    pdf.drawString(
        40,
        height - 152,
        "Date : " + today.isoformat()
    )


    # ======================================
    # POINTS DE CONTROLE PDF
    # ==========================================

    for number, step in enumerate(steps, 1):

        y = height - 190 - (number - 1) * 70

        # Case a cocher
        pdf.rect(
            40,
            y - 7,
            13,
            13
        )

        # Texte
        pdf.setFont("Helvetica", 11)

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

    # Pied de page
    pdf.setFont("Helvetica-Oblique", 9)

    pdf.drawString(
        40,
        42,
        "Modele generique : adapter aux procedures applicables."
    )

    # Enregistrement PDF
    pdf.save()


    # ======================================
    # FICHE COMMERCIALE
    # ==========================================

    fiche_file = output / (stem + "_fiche.txt")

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
    # ==========================================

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
# DEMARRAGE
# ==========================================

if __name__ == "__main__":
    main()
