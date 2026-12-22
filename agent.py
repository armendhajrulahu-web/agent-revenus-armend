from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4


# ==========================================
# AGENT REVENUS AUTOMATIQUE
# ARMEND HAJRULLAHU
# VERSION CORRIGEE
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
# CREATION DU FICHIER EXCEL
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

    # Largeur des colonnes
    largeurs = {
        "A": 12,
        "B": 50,
        "C": 18,
        "D": 45
    }

    for colonne, largeur in largeurs.items():
        feuille.column_dimensions[colonne].width = largeur

    # Figer les en-tetes
    feuille.freeze_panes = "B6"

    # Filtres automatiques
    derniere_ligne = 5 + len(etapes)
    feuille.auto_filter.ref = f"A5:D{derniere_ligne}"

    # ======================================
    # MISE EN FORME EXCEL CORRIGEE
    # ======================================

    couleur = PatternFill(
        fill_type="solid",
        fgColor="17365D"
    )

    police = Font(
        color="FFFFFF",
        bold=True
    )

    # Couleur des en-tetes
    feuille["A5"].fill = couleur
    feuille["B5"].fill = couleur
    feuille["C5"].fill = couleur
    feuille["D5"].fill = couleur

    # Police des en-tetes
    feuille["A5"].font = police
    feuille["B5"].font = police
    feuille["C5"].font = police
    feuille["D5"].font = police

    # Alignement des en-tetes
    alignement = Alignment(
        horizontal="center",
        vertical="center"
    )

    feuille["A5"].alignment = alignement
    feuille["B5"].alignment = alignement
    feuille["C5"].alignment = alignement
    feuille["D5"].alignment = alignement

    # Titre principal
    feuille["A1"].font = Font(
        size=16,
        bold=True,
        color="17365D"
    )

    # Avertissement
    feuille["A2"].font = Font(
        bold=True,
        color="B91C1C"
    )

    # Ajustement des lignes
    for ligne in feuille.iter_rows(min_row=6):
        for cellule in ligne:
            cellule.alignment = Alignment(
                vertical="center",
                wrap_text=True
            )

    # Enregistrement
    classeur.save(fichier)

    return fichier


# ==========================================
# CREATION DU FICHIER PDF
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

    # Titre principal
    pdf.setFillColorRGB(1, 1, 1)
    pdf.setFont("Helvetica-Bold", 18)

    pdf.drawString(
        40,
        hauteur - 55,
        "CHECKLIST TRANSPORT"
    )

    # Sous-titre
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

    # ======================================
    # POINTS DE CONTROLE
    # ======================================

    for numero, etape in enumerate(etapes, start=1):

        y = hauteur - 190 - (numero - 1) * 70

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
            f"{numero}. {etape}"
        )

        # Ligne pour observations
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

    # Enregistrer le PDF
    pdf.save()

    return fichier


# ==========================================
# CREATION DE LA FICHE COMMERCIALE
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

    # Generation Excel
    excel = creer_excel(
        dossier,
        nom,
        titre,
        etapes,
        jour
    )

    print("Excel cree :", excel)

    # Generation PDF
    pdf = creer_pdf(
        dossier,
        nom,
        titre,
        etapes,
        jour
    )

    print("PDF cree :", pdf)

    # Generation fiche commerciale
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
# DEMARRAGE AUTOMATIQUE
# ==========================================

if __name__ == "__main__":
    main()
