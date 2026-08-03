"""Gestionnaire Excel - Ajout et mise à jour du récapitulatif."""
import shutil
from datetime import datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from helpers import HAIR_TTC_FORFAIT, get_excel_path_for_month
from logger_config import get_logger

logger = get_logger()

HEADER_ROW = 7

def nombre_en_lettres(n: int) -> str:
    """Convertit un nombre entier en lettres français."""
    unites = ["", "Un", "Deux", "Trois", "Quatre", "Cinq", "Six", "Sept", "Huit", "Neuf",
              "Dix", "Onze", "Douze", "Treize", "Quatorze", "Quinze", "Seize",
              "Dix-Sept", "Dix-Huit", "Dix-Neuf"]
    dizaines = ["", "Dix", "Vingt", "Trente", "Quarante", "Cinquante", "Soixante",
                "Soixante-Dix", "Quatre-Vingt", "Quatre-Vingt-Dix"]

    def convert_moins_100(n):
        if n < 20:
            return unites[n]
        d, u = divmod(n, 10)
        if d == 7 or d == 9:
            return dizaines[d] + ("-" + unites[u + 10] if u else "")
        return dizaines[d] + ("-" + unites[u] if u else "")

    def convert_moins_1000(n):
        if n < 100:
            return convert_moins_100(n)
        c, r = divmod(n, 100)
        if c == 1:
            return "Cent" + (" " + convert_moins_100(r) if r else "")
        return unites[c] + " Cent" + (" " + convert_moins_100(r) if r else "")

    def convert(n):
        if n == 0:
            return "Zéro"
        if n < 1000:
            return convert_moins_1000(n)
        m, r = divmod(n, 1000)
        mille = "Mille" if m == 1 else convert_moins_1000(m) + " Mille"
        return mille + (" " + convert_moins_1000(r) if r else "")

    return convert(n)


def  add_pv_to_excel(data: dict, excel_path: str) -> dict:
    """
    Ajoute un PV au fichier Excel et met à jour les totaux.
    Retourne un dict avec les infos de la ligne ajoutée.
    """
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # Repérer la dernière ligne de données, la ligne « Total » et la ligne « Arrêtons »
    last_data_row = HEADER_ROW
    # last_num = 0
    total_row = None
    for row in range(HEADER_ROW + 1, ws.max_row + 1):
        # val_b = ws.cell(row=row, column=2).value
        # if val_b and str(val_b).strip() == "Total":
        #     total_row = row
        # elif val_b and "Arrêtons" in str(val_b):
        #     arretons_row = row
        val = ws.cell(row=row, column=1).value
        if val and str(val).strip() == None:
            last_data_row = row
            # val_a = ws.cell(row=row, column=1).value
            # if isinstance(val_a, (int, float)):
            #     last_num = max(last_num, int(val_a))

    new_row = last_data_row + 1
    new_num = new_row - HEADER_ROW

    # Insérer les données
    ws.cell(row=new_row, column=1, value=new_num)
    ws.cell(row=new_row, column=2, value=data.get('assure'))
    ws.cell(row=new_row, column=3, value=data.get('tiers'))
    ws.cell(row=new_row, column=4, value=data.get('sinistre'))
    ws.cell(row=new_row, column=5, value=data.get('date_accident'))
    ws.cell(row=new_row, column=6, value=data.get('montant_dommage'))
    ws.cell(row=new_row, column=12, value=HAIR_TTC_FORFAIT)

    # Somme réelle des montants de la colonne 12 (L)
    total_amount = sum(
        ws.cell(row=r, column=12).value or 0
        for r in range(HEADER_ROW + 1, new_row + 1)
    )
    montant_lettres = nombre_en_lettres(total_amount)

    # Mettre à jour la ligne « Total » et la mention « Arrêtons »
    total_row = new_row + 1

    if total_row:
        ws.cell(row=total_row, column=2, value="Total")
        ws.cell(row=total_row, column=12,
                value=f"=SUM(L{HEADER_ROW+1}:L{new_row})")
        ws.cell(row=total_row + 1, column=2,
                value=f"Arrêtons à la somme de: {montant_lettres} Dinars .")
        ws.cell(row=total_row + 2, column=4, value=f"Cachet et Signature")

    # Sauvegarder
    wb.save(excel_path)

    return {
        "row_number": new_row,
        "line_number": new_num,
        "total_amount": total_amount,
        "total_text": f"{montant_lettres} Dinars",
    }


def get_excel_stats(excel_path: str) -> dict:
    """Retourne les statistiques actuelles du fichier Excel."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    last_data_row = HEADER_ROW
    for row in range(HEADER_ROW + 1, ws.max_row + 1):
        val = ws.cell(row=row, column=2).value
        if val and str(val).strip():
            last_data_row = row

    count = last_data_row - HEADER_ROW
    return {
        "total_lines": count,
        "total_hair_ttc": count * HAIR_TTC_FORFAIT,
        "last_row": last_data_row,
    }


def get_all_pvs(excel_path: str) -> list:
    """Retourne la liste de tous les PVs dans le Excel."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    pvs = []
    for row in range(HEADER_ROW + 1, ws.max_row + 1):
        assure = ws.cell(row=row, column=2).value
        if not assure or not str(assure).strip():
            continue

        pvs.append({
            "num": ws.cell(row=row, column=1).value,
            "assure": assure,
            "tiers": ws.cell(row=row, column=3).value,
            "sinistre": ws.cell(row=row, column=4).value,
            "date_accident": ws.cell(row=row, column=5).value,
            "montant_dommage": ws.cell(row=row, column=6).value,
            "hair_ttc": ws.cell(row=row, column=12).value,
            "row": row,
        })

    return pvs

def create_sinistres_excel(data: list[dict], month: int, year: int) -> str:
    """Crée un fichier Excel avec les sinistres fournis."""
    wb = openpyxl.Workbook()
    ws = wb.active

    excel_path = get_excel_path_for_month(year, month)
    ws.title = excel_path.name
    somme_totale = 0

    # Écrire l'en-tête
    headers = ["N°", "Assuré", "Tiers", "Sinistre", "Date Accident", "Montant Dommage", "Honoraire HT", "T-éplacement", "Frais Dossier", "Photo", "TVA", "Hair TTC"]
    for colm, header in enumerate(headers, start=1):
        cell = ws.cell(row=HEADER_ROW, column=colm, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="left", vertical="center")

    # Écrire les données
    for row_num, sinistre in enumerate(data, start=HEADER_ROW + 1):
        ws.cell(row=row_num, column=1, value=row_num - HEADER_ROW)  # N°
        ws.cell(row=row_num, column=2, value=sinistre.assure)
        ws.cell(row=row_num, column=3, value=sinistre.tiers)
        ws.cell(row=row_num, column=4, value=sinistre.sinistre)
        ws.cell(row=row_num, column=5, value=sinistre.date_accident)
        ws.cell(row=row_num, column=6, value=sinistre.montant_dommage)
        ws.cell(row=row_num, column=12, value=HAIR_TTC_FORFAIT)
        somme_totale += HAIR_TTC_FORFAIT

    total_row = ws.max_row + 1
    if(total_row):
        # Add a total row
        total = ws.cell(row=total_row, column=2, value="Total")
        total.font = Font(bold=True)
        total.alignment = Alignment(horizontal="left", vertical="center")

        total_value = ws.cell(row=total_row, column=12, value=f"=SUM(L{HEADER_ROW + 1}:L{total_row - 1})")
        total_value.font = Font(bold=True)
        total_value.alignment = Alignment(horizontal="right", vertical="center")

        # Add a row for the total in words
        montant_lettres = nombre_en_lettres(somme_totale)
        lettre_somme = ws.cell(row=total_row + 1, column=2, value=f"Arrêtons à la somme de: {montant_lettres} Dinars .")
        lettre_somme.font = Font(bold=True)
        lettre_somme.alignment = Alignment(horizontal="right", vertical="center")
        
        signature = ws.cell(row=total_row + 2, column=4, value=f"Cachet et Signature")
        signature.font = Font(bold=True)
        signature.alignment = Alignment(horizontal="center", vertical="center")

    # Ajuster la largeur des colonnes
    for col in ws.columns:
        max_length = 0
        column = col[0].column_letter  # Get the column name
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except Exception:
                pass
        adjusted_width = (max_length + 2)
        ws.column_dimensions[column].width = adjusted_width

    # Sauvegarder le fichier Excel
    wb.save(excel_path)
    return excel_path