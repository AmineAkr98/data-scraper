from playwright.sync_api import sync_playwright
from datetime import datetime
import subprocess
import time
import os
import sys

aujourd_hui = datetime.now()
mois = aujourd_hui.month
annee = aujourd_hui.year


if mois in {1, 2, 3}:  
    trimestre = "quatrieme"
    annee_utilisee = annee - 1

elif mois in (4, 5, 6):  
    trimestre = "premier"
    annee_utilisee = annee

elif mois in {7, 8, 9}:  
    trimestre = "deuxieme"
    annee_utilisee = annee

elif mois in {10, 11, 12}:  
    trimestre = "troisieme"
    annee_utilisee = annee

else:
    print(" Pas de publication prévue pour ce mois.")
    exit()


url = f"https://www.ins.tn/publication/la-croissance-economique-au-{trimestre}-trimestre-{annee_utilisee}"
print(f" URL générée : {url}")


fichier_sortie = r"Filtrage\Telechargements\PIB.xlsx"

with sync_playwright() as p:
    browser = p.chromium.launch(headless=True)
    context = browser.new_context(accept_downloads=True)
    page = context.new_page()

    try:
        page.goto(url, timeout=60000)
        page.wait_for_load_state("networkidle")

        print(" Recherche du lien contenant 'Données' et '.xlsx'...")

        
        liens = page.locator("a")
        trouve = False

        for i in range(liens.count()):
            lien = liens.nth(i)
            texte = lien.inner_text()
            href = lien.get_attribute("href")
            
            if texte and "Données" in texte and href and href.endswith(".xlsx"):
                print(f" Lien trouvé : {href}")
                trouve = True

                
                with page.expect_download() as download_info:
                    lien.click()

                download = download_info.value
                download.save_as(fichier_sortie)
                print(f" Fichier téléchargé {fichier_sortie}")

        if not trouve:
            sys.exit(1)
            print(" Aucun lien correspondant trouvé.")

    except Exception as e:
        print(f" Erreur : {e}")
        sys.exit(2)
    browser.close()
