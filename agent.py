from datetime import date
from pathlib import Path

from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


# ==========================================
# AGENT REVENUS AUTOMATIQUE
# Armend Hajrullahu
# Version 3.1 - Corrigee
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
    day = date.today()

    # Choisir automatiquement un theme
    index = day.toordinal() % len(THEMES)

    title, steps = THEMES[index]

    # Creer le dossier de sortie
    out = Path("sorties")

    out.mkdir(
        parents=True,
        exist_ok=True
    )

    stem = "produit_" + day.isoformat()


    # ======================================
    # CREATION DU FICHIER EXCEL
    # ======================================

    wb = Workbook()

    ws = wb.active

    ws.title = "Checklist"

    # Informations generales
    ws.append([title])

    ws.append([
        "BROUILLON A VERIFIER AVANT VENTE"
    ])

    ws.append([
        "Date",
        day.isoformat()
    ])

    ws.append([])

    # En-tetes du tableau
    ws.append([
        "No",
        "Point de controle",
        "Effectue (oui/non)",
        "Observations"
    ])

    # Ajouter les controles
    for i, step in enumerate(steps, 1):

        ws.append([
            i,
            step,
            "",
            ""
        ])

