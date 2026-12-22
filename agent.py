from datetime import date
from pathlib import Path

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# ==========================================
# AGENT REVENUS AUTOMATIQUE
# Armend Hajrullahu
# Version 2.1 - Corrigee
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


def main():

    # Date du jour
    day = date.today()

    # Choisir automatiquement le theme
    index = day.toordinal() % len(THEMES)

    title, steps = THEMES[index]

    # Creer le dossier de sortie
    out = Path("sorties")
    out.mkdir(parents=True, exist_ok=True)

    stem = "produit_" + day.isoformat()

    # ======================================
    # GENERATION EXCEL
    # ======================================

    wb = Workbook()
    ws = wb.active
    ws.title = "Checklist"

    ws.append([title])
    ws.append(["BROUILLON A VERIFIER AVANT VENTE"])
    ws.append(["Date", day.isoformat()])
    ws.append([])

    ws.append([
        "No",
        "Point de controle",
        "Effectue (oui/non)",
        "Observations"
    ])

    for i, step in enumerate(steps, 1):
        ws.append([
            i,
            step,
            "",
            ""
        ])

    # Largeur des colonnes
    ws.column_dimensions["A"].width = 8
    ws.column_dimensions["B"].width = 48
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["D"].width = 42

    # Bloquer la ligne des titres
    ws.freeze_panes = "B6"

    # Ajouter les filtres
    ws.auto_filter.ref = "A5:D10"

    # Mise en forme des en-tetes
    for cell in wscell.fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        cell.font = Font(
            color="FFFFFF",
            bold=True
        )

    # Mise en forme du titre
    ws["A1"].font = Font(
        size=16,
        bold=True,
        color="17365D"
    )

    ws["A2"].font = Font(
        bold=True,
        color="B91C1C"
    )

    # Enregistrer Excel
    excel_file = out / (stem + ".xlsx")
    wb.save(excel_file)

    # ======================================
    # GENERATION PDF
    # ======================================

    pdf_file = out / (stem + ".pdf")

    c = canvas.Canvas(
        str(pdf_file),
        pagesize=A4
    )

    w, h = A4

    # Bandeau bleu
    c.setFillColorRGB(0.09, 0.21, 0.36)

    c.rect(
        0,
        h - 100,
        w,
        100,
        stroke=0,
        fill=1
    )

    # Titre blanc
    c.setFillColorRGB(1, 1, 1)
    c.setFont("Helvetica-Bold", 18)

    c.drawString(
        40,
        h - 55,
        "CHECKLIST TRANSPORT"
    )

    c.setFont("Helvetica", 11)

    c.drawString(
        40,
        h - 76,
        title
    )

    # Avertissement
    c.setFillColorRGB(0.7, 0.1, 0.1)
    c.setFont("Helvetica-Bold", 10)

    c.drawString(
        40,
        h - 130,
        "BROUILLON A VERIFIER AVANT VENTE"
    )

    # Date
    c.setFillColorRGB(0, 0, 0)
    c.setFont("Helvetica", 10)

    c.drawString(
        40,
        h - 152,
        "Date : " + day.isoformat()
    )

    # Liste des points de controle
    for i, step in enumerate(steps, 1):

        y = h - 190 - (i - 1) * 70

        # Case a cocher
        c.rect(
            40,
            y - 7,
            13,
            13
        )

        # Texte
        c.setFont("Helvetica", 11)

        c.drawString(
            65,
            y - 4,
            str(i) + ". " + step
        )

        # Ligne pour observations
        c.line(
            65,
            y - 30,
            w - 40,
            y - 30
        )

    # Pied de page
    c.setFont("Helvetica-Oblique", 9)

    c.drawString(
        40,
        42,
        "Modele generique : adapter aux procedures applicables."
    )

    # Enregistrer PDF
    c.save()

    # ======================================
    # FICHE COMMERCIALE
    # ======================================

    description = (
        "Titre propose : " + title + "\n"
        "Public : transport et logistique\n"
        "Formats : PDF et Excel\n"
        "Description : checklist de suivi quotidien "
        "avec espaces pour observations.\n"
        "Statut : BROUILLON A VERIFIER AVANT VENTE\n"
    )

    fiche_file = out / (stem + "_fiche.txt")

    fiche_file.write_text(
        description,
        encoding="utf-8"
    )

    # ======================================
    # CONFIRMATION
    # ======================================

    print("================================")
    print("AGENT REVENUS AUTOMATIQUE")
    print("================================")
    print("Date :", day.isoformat())
    print("Produit :", title)
    print("PDF :", pdf_file)
    print("Excel :", excel_file)
    print("Fiche :", fiche_file)
    print("Agent termine avec succes")


if __name__ == "__main__":
    main()
