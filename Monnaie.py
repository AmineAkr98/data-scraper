from playwright.sync_api import sync_playwright
from bs4 import BeautifulSoup
from rapidfuzz import fuzz
import pdfplumber
import requests
import pandas as pd
import openpyxl
import os
from datetime import datetime
from dateutil.relativedelta import relativedelta
from bs4 import BeautifulSoup
import re
import subprocess
import sys

sys.path.append(os.path.dirname(os.path.abspath(__file__)))
mm_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\MM.xlsx"
cp_path = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData\MM\CP.xlsx"
from target_date import get_next_target_date, formater_date_affichage


wanted_indicators = [
    "MASSE MONETAIRE M3",
    "MASSE MONETAIRE M1",
    "MONNAIE FIDUCIAIRE",
    "dt:Dépôts a vue auprès bques",
    "dt : Dépôts à terme et autres produits financiers",
    "Epargne bancaire",
    "dt : Cértificats de dépôt",
    "AVOIRS EXTERIEURS NETS",
    "Créances nettes sur l'Administration Centrale",
    "Créances sur l'économie"
]




def extraire_indicateurs_depuis_tableau_html(target_date: str) -> bool:
    from rapidfuzz import fuzz
    from bs4 import BeautifulSoup
    from playwright.sync_api import sync_playwright
    import re

    target_display = formater_date_affichage(target_date)  

    indicateurs = {}

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        context = browser.new_context()
        page = context.new_page()

        page.goto("https://www.bct.gov.tn/bct/siteprod/stat_index.jsp")
        page.wait_for_selector("div.mainmenu", timeout=10000)

        soup = BeautifulSoup(page.content(), "html.parser")
        mainmenu = soup.find("div", class_="mainmenu")
        monnaie_link = mainmenu.find("a", class_="top_link", string=lambda t: t and "Monnaie" in t)
        first_ul = monnaie_link.find_next("ul")
        first_li = first_ul.find("li") if first_ul else None
        second_ul = first_li.find("ul") if first_li else None

        target_text = "Agrégats de monnaie et leurs contreparties"
        best_href, best_score = None, 0

        for li in second_ul.find_all("li"):
            a_tag = li.find("a")
            if a_tag and a_tag.text:
                score = fuzz.token_set_ratio(a_tag.text.strip(), target_text)
                if score > best_score:
                    best_href = a_tag.get("href", "")
                    best_score = score

        if not best_href or best_score < 80:
            print(" Aucun lien PDF trouvé avec un bon score")
            return False

        if not best_href.startswith("http"):
            best_href = "https://www.bct.gov.tn" + best_href

        page.goto(best_href)
        page.wait_for_selector("div.bct-table-fixed", timeout=10000)

        soup = BeautifulSoup(page.content(), "html.parser")
        table_div = soup.find("div", class_="bct-table-fixed")
        table = table_div.find("table") if table_div else None
        if not table:
            print(" Tableau non trouvé")
            return False

        
        thead = table.find("thead")
        header_row = thead.find("tr")  
        header_cells = header_row.find_all(["td", "th"])

        index_cible = None
        for idx, cell in enumerate(header_cells):
            texte = cell.get_text(strip=True).lower()
            if fuzz.partial_ratio(texte, target_display.lower()) > 95:
                index_cible = idx
                break

        if index_cible is None:
            print(f" Mois '{target_display}' non trouvé dans l’en-tête.")
            return False

        indicateurs = {}

        def normaliser_nom(nom: str) -> str:
            return re.sub(r"[^A-Za-z0-9]", "", nom).lower()

        tbody_sections = table.find_all("tbody")

        for tbody in tbody_sections:
            lignes = tbody.find_all("tr")
            for i, ligne in enumerate(lignes):
                colonnes = ligne.find_all(["td", "th"])
                if len(colonnes) <= index_cible:
                    continue

                nom = colonnes[0].get_text(strip=True)
                valeur_cell = colonnes[index_cible].get_text(strip=True)

                nom_normalise = normaliser_nom(nom)

                for indicateur in wanted_indicators:
                    indicateur_normalise = normaliser_nom(indicateur)

                    if (
                        nom_normalise == indicateur_normalise
                        or fuzz.token_sort_ratio(nom.lower(), indicateur.lower()) >= 95
                    ):
                        
                        if indicateur in indicateurs:
                            break  

                        valeur_num = re.sub(r"[^\d,.-]", "", valeur_cell)
                        if valeur_num == "" or valeur_num.lower() in ["nd", "n.d.", "-"]:
                            indicateurs[indicateur] = ""
                        else:
                            try:
                                valeur_float = float(valeur_num.replace(",", "."))
                                indicateurs[indicateur] = valeur_float
                            except ValueError:
                                indicateurs[indicateur] = ""
                        break
        browser.close()

        
        if any(val != "" for val in indicateurs.values()):
            sauvegarder_vers_excels(target_date, indicateurs, mm_path, cp_path)
            return True
        else:
            print(" Aucun indicateur valide trouvé.")
            return False

def extract_indicators_from_pdf(pdf_path: str, target_date: str) -> bool:
    indicateurs_dict = {}
    with pdfplumber.open(pdf_path) as pdf:
        max_pages = 3  
        for page_num, page in enumerate(pdf.pages[:max_pages]):
            table = page.extract_table()
            if not table:
                continue

            headers = None
            date_index = -1

            for i, row in enumerate(table):
                if not row:
                    continue

                if not headers:
                    for j, cell in enumerate(row):
                        if cell and target_date in cell:
                            headers = row
                            date_index = j
                            break

                if headers and date_index != -1:
                    for indicator in wanted_indicators:
                        best_score = 0
                        best_row = None
                        for r in table:
                            if r and r[0]:
                                score = fuzz.token_set_ratio(r[0].strip(), indicator)
                                if score > best_score:
                                    best_score = score
                                    best_row = r

                        if best_score > 80 and best_row:
                            value = best_row[date_index] if date_index < len(best_row) else ""
                            indicateurs_dict[indicator] = value.strip()
                            print(f" {indicator}  {value.strip()}")

                    
                    if any(val for val in indicateurs_dict.values() if val and val.strip() and val != "N/A"):
                        sauvegarder_vers_excels(target_date, indicateurs_dict, mm_path, cp_path)
                        return True
                    else:
                        print(f" Données vides pour {target_date}, rien sauvegardé.")
                        return False

    print(f" Aucune ligne correspondant à {target_date} dans les 2 pages.")
    return False




def sauvegarder_vers_excels(target_date: str, indicateurs: dict, mm_path: str, cp_path: str):
    mm_indicators = wanted_indicators[:7]
    cp_indicators = wanted_indicators[7:]

    def convertir_valeur(val):
        try:
            val_str = str(val).replace(" ", "").replace(",", "").strip()
            if val_str == "":
                return ""
            return float(val_str)
        except:
            return val  

    def convertir_date(target_date: str):
        """Convertit target_date (format texte, ex: '03-2025') en datetime + format d’affichage 'mmm-yy'."""
        try:
            dt = datetime.strptime(target_date, "%m-%Y")
        except ValueError:
            
            dt = pd.to_datetime(target_date, errors='coerce')
        return dt

    def ajouter_ligne(filepath, liste_indicateurs):
        if not os.path.exists(filepath):
            print(f" Fichier introuvable : {filepath}")
            return

        wb = openpyxl.load_workbook(filepath)
        ws = wb["Monnaie"]

        
        date_obj = convertir_date(target_date)
        new_row = [date_obj]

        for indicateur in liste_indicateurs:
            val = indicateurs.get(indicateur, "")
            new_row.append(convertir_valeur(val))

        ws.append(new_row)

        
        last_row = ws.max_row
        cell = ws.cell(row=last_row, column=1)
        cell.number_format = "mmm-yy"  

        wb.save(filepath)
        wb.close()

    ajouter_ligne(mm_path, mm_indicators)
    ajouter_ligne(cp_path, cp_indicators)






PDF_URL = "https://www.bct.gov.tn/bct/siteprod/documents/2024_Agregats_monnaie_contreparties_fr.pdf"
def download_and_preview_agregats(pdf_name="bct_agregats.pdf"):
    response = requests.get(PDF_URL)

    if response.status_code == 200:
        with open(pdf_name, "wb") as f:
            f.write(response.content)

        
        while True:
            next_date = get_next_target_date(mm_path)
            if not next_date:
                print(" Impossible de calculer la prochaine date.")
                break

            found = extract_indicators_from_pdf(pdf_path=pdf_name, target_date=next_date)

            if not found:
                print(f" Données PDF non trouvées pour {next_date}  arrêt.")
                os.remove(pdf_name)
                print(f" PDF supprimé : {pdf_name}")
                break  

        while True:
            next_date = get_next_target_date(mm_path)
            if not next_date:
                print(" Plus aucune date à traiter via HTML.")
                break

            found = extraire_indicateurs_depuis_tableau_html(next_date)
            if not found:
                print(f" Données HTML non trouvées pour {next_date}  arrêt.")
                break

    else:
        print(f" Échec du téléchargement PDF (HTTP {response.status_code})")

        
        while True:
            next_date = get_next_target_date(mm_path)
            if not next_date:
                print(" Plus aucune date à traiter via HTML.")
                break

            found = extraire_indicateurs_depuis_tableau_html(next_date)
            if not found:
                print(f" Données HTML non trouvées pour {next_date}  arrêt.")
                break



def calculer_variation_annee(fichier_excel: str):
    if not os.path.exists(fichier_excel):
        print(f" Fichier introuvable : {fichier_excel}")
        return

    wb = openpyxl.load_workbook(fichier_excel)

    if "Variation" not in wb.sheetnames:
        print(" Feuille 'Variation' manquante.")
        return

    ws_variation = wb["Variation"]
    
    ws_variation.delete_rows(2, ws_variation.max_row)

    ws_source = wb.worksheets[0]
    dates = []
    valeurs = {}

    for i, row in enumerate(ws_source.iter_rows(min_row=2, values_only=True), start=2):
        date_cell = row[0]
        if not isinstance(date_cell, datetime):
            continue
        dates.append(date_cell)
        valeurs[date_cell.strftime("%Y-%m")] = row[1:]

    dates = sorted(set(dates))
    if len(dates) < 3:
        print("Pas assez de données pour calculer la variation.")
        return

    date_actuelle = dates[-1]
    date_n_1 = date_actuelle - relativedelta(years=1)
    date_n_2 = date_actuelle - relativedelta(years=2)

    k1 = date_actuelle.strftime("%Y-%m")
    k2 = date_n_1.strftime("%Y-%m")
    k3 = date_n_2.strftime("%Y-%m")

    if k1 not in valeurs or k2 not in valeurs or k3 not in valeurs:
        print("Données manquantes pour les années précédentes.")
        return

    var1 = []
    var2 = []

    for v_actuel, v_prec in zip(valeurs[k1], valeurs[k2]):
        try:
            v = ((v_actuel / v_prec) - 1) if v_prec != 0 else 0
        except:
            v = None
        var1.append(v)

    for v_prec, v_old in zip(valeurs[k2], valeurs[k3]):
        try:
            v = ((v_prec / v_old) - 1) if v_old != 0 else 0
        except:
            v = None
        var2.append(v)

    for date_dt, variation in zip(
        [date_actuelle, date_n_1],
        [var1, var2]
    ):
        
        excel_date = datetime(date_dt.year, date_dt.month, 1)
        row = [excel_date]
        for v in variation:
            if v is None:
                row.append("")
            else:
                row.append(v)
        ws_variation.append(row)

    
    for col in range(2, ws_variation.max_column + 1):
        for row in range(2, ws_variation.max_row + 1):
            cell = ws_variation.cell(row=row, column=col)
            if isinstance(cell.value, float):
                cell.number_format = "0.0%"

    
    for row in range(2, ws_variation.max_row + 1):
        cell = ws_variation.cell(row=row, column=1)
        if isinstance(cell.value, datetime):
            cell.number_format = "mmm-yy"
    wb.save(fichier_excel)
    wb.close()
    print(f"Variation enregistrée dans la feuille 'Variation' de {os.path.basename(fichier_excel)}")


def find_row(ws, date_val):
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if isinstance(val, datetime) and val == date_val:
            return r
    return None

download_and_preview_agregats()
ok_mm = False
ok_cp = False

try:
    calculer_variation_annee(mm_path)
    ok_mm = True
    print(" Calcul MM terminé avec succès")
except Exception as e:
    print(f"Erreur lors du calcul MM : {e}")

try:
    calculer_variation_annee(cp_path)
    ok_cp = True
    print(" Calcul CP terminé avec succès")
except Exception as e:
    print(f" Erreur lors du calcul CP : {e}")

