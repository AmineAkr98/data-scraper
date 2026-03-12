from bs4 import BeautifulSoup
from playwright.sync_api import sync_playwright
from datetime import datetime
import json
import re
from pprint import pprint
from rapidfuzz import fuzz
import pandas as pd
import locale
import openpyxl
from dateutil.relativedelta import relativedelta
import os
import sys
import subprocess


try:
    locale.setlocale(locale.LC_TIME, "fr_FR.UTF-8")
except locale.Error:
    try:
        locale.setlocale(locale.LC_TIME, "fr_FR")
    except:
        print(" Locale française non disponible. Les mois peuvent être en anglais.")


def extracter():
    with sync_playwright() as p:
        browser = p.chromium.launch(headless=False)
        page = browser.new_page()
        page.goto("https://www.bct.gov.tn/bct/siteprod/index.jsp")

        try:
            page.wait_for_selector("div#recherche", timeout=500000)
        except:
            print(" Le contenu dynamique ne s'est pas chargé.")
            return

        soup = BeautifulSoup(page.content(), "html.parser")
        recherche_div = soup.find("div", id="recherche")
        if not recherche_div:
            print(" Div 'recherche' non trouvé.")
            return None

        blocs = recherche_div.find_all("div", recursive=True)
        for i, bloc in enumerate(blocs):
            h_tags = bloc.find_all(["h1", "h2", "h3", "h4", "h5", "h6"])
            for h in h_tags:
                if "Principaux Taux" in h.get_text(strip=True):
                    for j in range(i+1, len(blocs)):
                        suivant = blocs[j]
                        if "content" in suivant.get("class", []):
                            spans = suivant.find_all("span")
                            contenu = [span.get_text(strip=True) for span in spans if span.get_text(strip=True)]
                            return "\n".join(contenu)
        print(" Section 'Principaux Taux' non trouvée.")
        return None


def parser_indicateurs_fuzzy(texte):
    lignes = texte.splitlines()
    indicateurs = []

    cibles = {
        "TD": "Taux d'intérêt directeur",
        "TMM": "Taux moyen du marché monétaire",
        "TRE": "Taux de rémunération de l'épargne",
    }

    for ligne in lignes:
        ligne_clean = ligne.strip()
        for code, cible in cibles.items():
            score = fuzz.partial_ratio(cible.lower(), ligne_clean.lower())
            if score >= 90:
                match = re.search(r"(?:au|du mois de)\s+([^\:]+):\s*([\d.,]+)", ligne_clean, re.IGNORECASE)
                if match:
                    date_str, valeur = match.groups()
                    try:
                        
                        try:
                            parsed_date = pd.to_datetime(date_str.strip(), dayfirst=True, errors="coerce")
                            if pd.notnull(parsed_date):
                                date_formatee = parsed_date.strftime("%B-%Y").lower()
                            else:
                                date_formatee = convertir_mois_francais(date_str.strip())
                        except:
                            date_formatee = convertir_mois_francais(date_str.strip())
                        valeur_float = round(float(valeur.replace(",", ".")), 2)
                        indicateurs.append({
                            "indicateur": code,
                            "date": date_formatee,
                            "valeur": valeur_float
                        })
                    except ValueError:
                        print(f" Problème de conversion pour ligne : {ligne_clean}")
                break
    return indicateurs


MOIS_FR_MAP_PARSE = {
    "janvier": 1, "fevrier": 2, "février": 2, "mars": 3, "avril": 4, "mai": 5,
    "juin": 6, "juillet": 7, "septembre": 9, "octobre": 10, "novembre": 11,
    "decembre": 12, "décembre": 12, "aout": 8, "août": 8
}

def normaliser_mois_fr(texte: str) -> str:
    if not texte:
        return ""
    s = str(texte).strip().lower()
    s = s.replace(".", "").replace(",", "").replace("_", " ")
    s = s.replace("û", "u").replace("ô", "o").replace("é", "e").replace("è", "e")
    s = s.replace("à", "a").replace("ï", "i").replace("août", "aout")
    s = re.sub(r"\s+", " ", s)
    return s

def convertir_mois_francais(texte: str) -> str:
    s = normaliser_mois_fr(texte)
    m = re.match(r"([a-z]+)[\s\-]+(\d{4})", s)
    if m:
        mois_txt, annee = m.group(1), m.group(2)
        if mois_txt in MOIS_FR_MAP_PARSE:
            return f"{mois_txt}-{annee}"
    try:
        dt = pd.to_datetime(texte, dayfirst=True, errors="coerce")
        if pd.notnull(dt):
            return dt.strftime("%B-%Y").lower()
    except Exception:
        pass
    return s.replace(" ", "-")

def parse_month_year_to_date(date_str: str):
    s = normaliser_mois_fr(date_str)
    m = re.match(r"([a-z]+)[\s\-]+(\d{4})", s)
    if m:
        mois_txt, annee = m.group(1), int(m.group(2))
        mois_txt_norm = mois_txt
        if mois_txt_norm in MOIS_FR_MAP_PARSE:
            return datetime(annee, MOIS_FR_MAP_PARSE[mois_txt_norm], 1)
    try:
        dt = pd.to_datetime(date_str, dayfirst=True, errors="coerce")
        if pd.notnull(dt):
            return datetime(dt.year, dt.month, 1)
    except:
        pass
    return None


def nettoyer_et_valider_json(texte):
    try:
        if isinstance(texte, list):
            data = texte
        else:
            cleaned_text = "[" + texte.replace("}\n{", "},\n{") + "]"
            data = json.loads(cleaned_text)

        unique_data = []
        seen = set()
        for item in data:
            item["valeur"] = round(float(item["valeur"]), 2)
            key = (item["indicateur"], item["date"], item["valeur"])
            if key not in seen:
                seen.add(key)
                unique_data.append(item)

        print("\n Résultat structuré :")
        print(json.dumps(unique_data, indent=2, ensure_ascii=False))
        return unique_data
    except Exception as e:
        print(" Erreur de parsing JSON :", e)
        print("Texte brut :", texte)
        return []


def sauvegarder_dans_excel(indicateurs, dossier_base):
    count_added = 0
    for item in indicateurs:
        indicateur = item["indicateur"]
        date_str = item["date"]
        valeur = item["valeur"]

        excel_path = os.path.join(dossier_base, f"{indicateur}.xlsx")

        if os.path.exists(excel_path):
            wb = openpyxl.load_workbook(excel_path)
            ws = wb.active
        else:
            wb = openpyxl.Workbook()
            ws = wb.active
            ws.append(["Date", "Valeur"])

        date_obj = parse_month_year_to_date(date_str)
        if date_obj is None:
            print(f" Date non reconnue: {date_str}")
            wb.close()
            continue

        existe = False
        for row in ws.iter_rows(min_row=2, max_col=2):
            if isinstance(row[0].value, datetime):
                if row[0].value.year == date_obj.year and row[0].value.month == date_obj.month:
                    existe = True
                    break

        if not existe:
            new_row = ws.max_row + 1
            ws.cell(row=new_row, column=1, value=date_obj)
            ws.cell(row=new_row, column=2, value=valeur)

            ws.cell(row=new_row, column=1).number_format = "mmmm-yyyy"
            ws.cell(row=new_row, column=2).number_format = "0.00"

            print(f" Ajouté : {indicateur}  {date_str} = {valeur:.4f}")
            count_added += 1
        else:
            print(f" Déjà présent dans {indicateur}.xlsx : {date_str}")

        wb.save(excel_path)
        wb.close()
    return count_added

brut = parser_indicateurs_fuzzy(extracter())
resultat_final = nettoyer_et_valider_json(brut)
dossier_excel = r"C:\Users\Dell 6540\chatbotMacroEco\ChatBot\dashboard-macro\public\Data\BCTData"
sauvegarder_dans_excel(resultat_final, dossier_excel)
