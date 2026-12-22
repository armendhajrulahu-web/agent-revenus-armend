from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4


# ==========================================
# AGENT REVENUS - ARMEND HAJRULLAHU
# GENERATION AUTOMATIQUE DE PRODUITS
# ==========================================

THEMES = [
    (
        "Controle documentaire transport",
        [
            "Verifier les documents de mission",
            "Verifier les adresses et references",
            "Controler les informations chauffeur",
            "Classer les justificatifs",
            "Signaler les pieces manquantes"
        ]
    ),
    (
        "Prise de poste disponent",
        [
            "Consulter les missions du jour",
            "Verifier les horaires et contraintes",
            "Verifier les vehicules disponibles",
            "Identifier les urgences",
            "Informer les interlocuteurs"
        ]
    ),
    (
        "Suivi des livraisons",
        [
            "Saisir la reference de commande",
            "Noter les horaires prevus",
            "Relever les horaires reels",
            "Documenter les ecarts",
            "Confirmer la cloture"
        ]
    ),
    (
        "Passation entre equipes",
        [
            "Lister les missions en cours",
            "Noter les incidents ouverts",
            "Identifier les prochaines echeances",
            "Preciser les contacts",
            "Confirmer les actions restantes"
        ]
    )
]


# ==========================================
# GENERATION EXCEL
# ==========================================

def creer_excel(dossier, nom, titre, etapes, jour):

    fichier = dossier / (nom + ".xlsx")

    classeur = Workbook()
    feuille = classeur.active
    feuille.title = "Checklist"

    feuille.append([titre])
    feuille.append(["BROUILLON A VERIFIER AVANT VENTE"])
    feuille.append(["Date", jour])
    feuille.append([])

    feuille.append([
        "Numero",
        "Point de controle",
        "Effectue",
        "Observations"
    ])

    for numero, etape in enumerate(etapes, start=1):
        feuille.append([
            numero,
            etape,
            "",
            ""
        ])

    largeurs = {
        "A": 12,
        "B": 50,
        "C": 18,
        "D": 45
    }

    for colonne, largeur in largeurs.items():
        feuille.column_dimensions[colonne].width = largeur

    feuille.freeze_panes = "B6"

    derniere_ligne = 5 + len(etapes)

    feuille.auto_filter.ref = (
        f"A5:D{derniere_ligne}"
    )

    # CORRECTION DEFINITIVE DE LA BOUCLE
    # Chaque cellule de la ligne 5 est formatee.

    for cellule in feuillecellule.fill = PatternFill(
            fill_type="solid",
            fgColor="17365D"
        )

        cellule.font = Font(
            color="FFFFFF",
            bold=True
        )

        cellule.alignment = Alignment(
            horizontal="center",
            vertical="center"
        )

    feuille["A1"].font = Font(
        size=16,
        bold=True,
        color="17365D"
    )

    feuille["A2"].font = Font(
        bold=True,
        color="B91C1C"
    )

    for ligne in feuille.iter_rows(min_row=6):
        for cellule in ligne:
            cellule.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

    classeur.save(fichier)

    return fichier


# ==========================================
# GENERATION PDF
# ==========================================

def creer_pdf(dossier, nom, titre, etapes, jour):

    fichier = dossier / (nom + ".pdf")

    pdf = canvas.Canvas(
        str(fichier),
        pagesize=A4
    )

    largeur, hauteur = A4

    # Bandeau bleu
    pdf.setFillColorRGB(0.09, 0.21, 0.36)

    pdf.rect(
        0,
        hauteur - 100,
        largeur,
        100,
        stroke=0,
        fill=1
    )

    # Titre
    pdf.setFillColorRGB(1, 1, 1)
    pdf.setFont("Helvetica-Bold", 18)

    pdf.drawString(
        40,
        hauteur - 55,
        "CHECKLIST TRANSPORT"
    )

    pdf.setFont("Helvetica", 11)

    pdf.drawString(
        40,
        hauteur - 76,
        titre
    )

    # Avertissement
    pdf.setFillColorRGB(0.7, 0.1, 0.1)
    pdf.setFont("Helvetica-Bold", 10)

    pdf.drawString(
        40,
        hauteur - 130,
        "BROUILLON A VERIFIER AVANT VENTE"
    )

    # Date
    pdf.setFillColorRGB(0, 0, 0)
    pdf.setFont("Helvetica", 10)

    pdf.drawString(
        40,
        hauteur - 152,
        "Date : " + jour
    )

    # Checklist
    for numero, etape in enumerate(etapes, start=1):

        y = hauteur - 190 - (numero - 1) * 70

        pdf.rect(
            40,
            y - 7,
            13,
            13
        )

        pdf.setFont("Helvetica", 11)

        pdf.drawString(
            65,
            y - 4,
            f"{numero}. {etape}"
        )

        pdf.line(
            65,
            y - 30,
            largeur - 40,
            y - 30
        )

    # Pied de page
    pdf.setFont("Helvetica-Oblique", 9)

    pdf.drawString(
        40,
        42,
        "Modele generique : adapter aux procedures applicables."
    )

    pdf.save()

    return fichier


# ==========================================
# FICHE COMMERCIALE
# ==========================================

def creer_fiche(dossier, nom, titre):

    fichier = dossier / (nom + "_fiche.txt")

    texte = (
        f"Titre propose : {titre}\n"
        "Public : professionnels du transport "
        "et de la logistique\n"
        "Formats : PDF et Excel\n"
        "Description : checklist professionnelle "
        "avec points de controle et observations.\n"
        "Statut : BROUILLON A VERIFIER AVANT VENTE\n"
    )

    fichier.write_text(
        texte,
        encoding="utf-8"
    )

    return fichier


# ==========================================
# PROGRAMME PRINCIPAL
# ==========================================

def main():

    aujourd_hui = date.today()

    jour = aujourd_hui.isoformat()

    # Choix automatique du theme
    index = aujourd_hui.toordinal() % len(THEMES)

    titre, etapes = THEMES[index]

    # Dossier de sortie
    dossier = Path("sorties")

    dossier.mkdir(
        parents=True,
        exist_ok=True
    )

    nom = "produit_" + jour

    print("================================")
    print("AGENT REVENUS AUTOMATIQUE")
    print("================================")

    print("Date :", jour)
    print("Produit :", titre)

    # Creation Excel
    excel = creer_excel(
        dossier,
        nom,
        titre,
        etapes,
        jour
    )

    print("Excel cree :", excel)

    # Creation PDF
    pdf = creer_pdf(
        dossier,
        nom,
        titre,
        etapes,
        jour
    )

    print("PDF cree :", pdf)

    # Creation fiche commerciale
    fiche = creer_fiche(
        dossier,
        nom,
        titre
    )

    print("Fiche creee :", fiche)

    print("================================")
    print("GENERATION TERMINEE AVEC SUCCES")
    print("================================")


# ==========================================
# DEMARRAGE
# ==========================================

if __name__ == "__main__":
    main()
