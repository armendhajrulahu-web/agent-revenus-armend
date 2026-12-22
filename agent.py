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
       
