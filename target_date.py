import os
import pandas as pd
from datetime import datetime
from dateutil.relativedelta import relativedelta

def get_next_target_date(excel_path: str) -> str | None:
    if not os.path.exists(excel_path):
        print(" Fichier non trouvé.")
        return None

    try:
        df = pd.read_excel(excel_path)
        date_col = df.columns[0]

        for val in reversed(df[date_col].dropna().tolist()):
            try:
                parsed_date = None
                if isinstance(val, datetime):
                    parsed_date = val
                else:
                    val_str = str(val).strip()
                    for fmt in ["%Y-%m", "%Y/%m", "%Y-%m-%d", "%Y/%m/%d"]:
                        try:
                            parsed_date = datetime.strptime(val_str, fmt)
                            break
                        except:
                            continue
                    if not parsed_date:
                        parsed_date = pd.to_datetime(val_str, errors="coerce")

                if pd.notnull(parsed_date):
                    next_date = parsed_date + relativedelta(months=1)
                    return next_date.strftime("%Y-%m")

            except Exception as e:
                print(f" Erreur parsing date '{val}': {e}")

        print(" Aucune date valide trouvée.")
        return None

    except Exception as e:
        print(f" Erreur générale : {e}")
        return None


def formater_date_affichage(date_str: str) -> str:
    try:
        date_obj = datetime.strptime(date_str, "%Y-%m")
        mois_fr = {
            1: "janv.",
            2: "févr.",
            3: "mars",
            4: "avr.",
            5: "mai",
            6: "juin",
            7: "juil.",
            8: "août.",
            9: "sept.",
            10: "oct.",
            11: "nov.",
            12: "déc."
        }
        mois = mois_fr[date_obj.month]
        annee = date_obj.strftime("%Y")
        return f"{mois} {annee}"
    except Exception as e:
        print(f" Erreur dans formater_date_affichage : {e}")
        return date_str
def formater_date(date_str: str) -> str:
    try:
        date_obj = datetime.strptime(date_str, "%Y-%m")
        mois_fr = {
            1: "Janvier",
            2: "Février",
            3: "Mars",
            4: "Avril",
            5: "Mai",
            6: "Juin",
            7: "juillet",
            8: "Août",
            9: "Septembre",
            10: "Octobre",
            11: "Novembre",
            12: "Décembre"
        }
        mois = mois_fr[date_obj.month]
        annee = date_obj.strftime("%Y")
        return f"{mois} {annee}"
    except Exception as e:
        print(f" Erreur dans formater_date_affichage : {e}")
        return date_str
