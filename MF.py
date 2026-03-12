from playwright.sync_api import sync_playwright
from datetime import datetime
import os
import requests
import openpyxl
import subprocess
import sys


path_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\MIF\MIF.xlsx"
feuille_nom = "Solde Budgetaire"

try:
    
    wb = openpyxl.load_workbook(path_excel)
    feuille = wb[feuille_nom] if feuille_nom in wb.sheetnames else None
    if not feuille:
        print(f"Feuille '{feuille_nom}' non trouvée dans le fichier Excel.")
        sys.exit(2)

    
    last_row = feuille.max_row
    while last_row > 1 and feuille.cell(row=last_row, column=1).value is None:
        last_row -= 1

    dernier_mois_cell = feuille.cell(row=last_row, column=1).value
    if isinstance(dernier_mois_cell, datetime):
        dernier_mois = dernier_mois_cell.month
        dernier_annee = dernier_mois_cell.year
    else:
        dernier_mois_dt = datetime.strptime(str(dernier_mois_cell), "%b-%y")
        dernier_mois = dernier_mois_dt.month
        dernier_annee = dernier_mois_dt.year

    
    if dernier_mois == 12:
        mois_suivant = 1
        annee_suivante = dernier_annee + 1
    else:
        mois_suivant = dernier_mois + 1
        annee_suivante = dernier_annee

    
    mois_noms = [
        "Janvier", "Février", "Mars", "Avril", "Mai", "Juin",
        "Juillet", "Août", "Septembre", "Octobre", "Novembre", "Décembre"
    ]
    mois_suivant_nom = mois_noms[mois_suivant - 1]

    
    dossier = r"Filtrage\Telechargements"
    os.makedirs(dossier, exist_ok=True)

    
    textes_recherche = [
        f"Résultats Provisoires de l'Exécution de Budget de l'Etat à fin {mois_suivant_nom} {annee_suivante}",
        f"Résultats Provisoires de l'Exécution de Budget de l'Etat à fin {mois_suivant_nom}{annee_suivante}",
        f"Résultats provisoires de l'exécution de Budget à fin {mois_suivant_nom} {annee_suivante}",
        f"Résultats provisoires de l'exécution de Budget à fin {mois_suivant_nom}{annee_suivante}"
    ]

    pdf_trouve = False
    fichier_pdf = os.path.join(dossier, "MF.pdf")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        for texte in textes_recherche:
            print(f"\nRecherche avec : {texte}")
            try:
                
                page.goto("https://www.finances.gov.tn/fr")
                page.wait_for_selector('input[name="keys"]', timeout=8000)
                page.fill('input[name="keys"]', texte)
                page.click('input#edit-submit')
                page.wait_for_load_state('networkidle', timeout=12000)

                results_locator = page.locator(f'a[href*="resultats-provisoires"]')
                if results_locator.count() == 0:
                    print("Aucun lien 'resultats-provisoires' trouvé pour ce texte.")
                    continue

                result = results_locator.first
                popup_page = None
                try:
                    with page.expect_popup() as popup_info:
                        result.click(timeout=7000)
                    popup_page = popup_info.value
                except Exception:
                    popup_page = None

                target_page = popup_page if popup_page else page
                target_page.wait_for_load_state('networkidle', timeout=10000)

                pdf_locator = target_page.locator('a[href$=".pdf"]')
                if pdf_locator.count() == 0:
                    print("Aucun lien PDF trouvé sur la page du résultat.")
                    if popup_page:
                        popup_page.close()
                    continue

                pdf_link = pdf_locator.first.get_attribute('href')
                if not pdf_link:
                    if popup_page:
                        popup_page.close()
                    continue

                pdf_url = pdf_link if pdf_link.startswith('http') else f"https://www.finances.gov.tn{pdf_link}"
                print(f"Lien PDF trouvé : {pdf_url}")

                r = requests.get(pdf_url, timeout=30)
                r.raise_for_status()
                with open(fichier_pdf, "wb") as f:
                    f.write(r.content)
                print(f"PDF téléchargé : {fichier_pdf}")

                pdf_trouve = True
                if popup_page:
                    popup_page.close()

                
                break

            except Exception as e:
                print(f"Erreur pour '{texte}' : {e}")
                continue

        browser.close()

    if not pdf_trouve:
        print("Aucun PDF trouvé pour le mois recherché.")
        sys.exit(1)

except Exception as e:
    print(f"Erreur inattendue : {e}")
    sys.exit(2)
