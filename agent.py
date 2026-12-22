from pathlib import Path
from datetime import date
import csv

THEMES = [
    ('Checklist prise de poste disponent', ['Verifier les commandes du jour', 'Verifier les contraintes horaires', 'Confirmer les disponibilites des vehicules', 'Reperer les incidents en cours', 'Preparer les contacts utiles']),
    ('Suivi des livraisons', ['Enregistrer reference et client', 'Noter heure prevue et heure reelle', 'Signaler les ecarts', 'Documenter les incidents', 'Confirmer la cloture']),
    ('Controle documentaire transport', ['Verifier documents de mission', 'Verifier adresses et references', 'Controler les informations chauffeur', 'Classer les justificatifs', 'Signaler les pieces manquantes']),
    ('Passation entre equipes', ['Lister les transports en cours', 'Identifier les urgences', 'Signaler les changements', 'Nommer les interlocuteurs', 'Confirmer les prochaines actions']),
]

def main():
    idx = date.today().toordinal() // 7 % len(THEMES)
    title, steps = THEMES[idx]
    folder = Path('sorties'); folder.mkdir(exist_ok=True)
    day = date.today().isoformat()
    filename = folder / f'produit_brouillon_{day}.csv'
    with filename.open('w', newline='', encoding='utf-8-sig') as f:
        w = csv.writer(f, delimiter=';')
        w.writerow(['Titre', title]); w.writerow(['Statut', 'BROUILLON A VERIFIER - NE PAS VENDRE TEL QUEL'])
        w.writerow(['Date', day]); w.writerow([])
        w.writerow(['Numero', 'Point de controle', 'Fait (oui/non)', 'Commentaires'])
        for n, step in enumerate(steps, 1): w.writerow([n, step, '', ''])
    (folder / f'fiche_produit_{day}.txt').write_text(
        f'Titre propose : {title}\nPublic : equipes de transport et logistique\n'
        'Description a personnaliser : modele de checklist pour structurer le travail quotidien.\n'
        'Avant publication : verifier la pertinence, ajouter des exemples originaux et tester le fichier.\n',
        encoding='utf-8')
    print('Brouillons crees dans', folder)

if __name__ == '__main__': main()
