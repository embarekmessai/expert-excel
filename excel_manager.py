"""Gestionnaire Excel - Ajout et mise à jour du récapitulatif."""
import shutil
from datetime import datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side
from helpers import HAIR_TTC_FORFAIT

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
    total_row = None
    arretons_row = None
    for row in range(HEADER_ROW + 1, ws.max_row + 1):
        val_b = ws.cell(row=row, column=2).value
        if val_b and str(val_b).strip() == "Total":
            total_row = row
        elif val_b and "Arrêtons" in str(val_b):
            arretons_row = row
        elif ws.cell(row=row, column=1).value not in (None, ""):
            last_data_row = row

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

    # Ajouter la ligne Total
    total_row = None
    for row in range(1, ws.max_row + 1):
        if ws.cell(row=row, column=1).value == "":
            total_row = row
            break

    # Somme réelle des montants de la colonne 12 (L)
    total_amount = sum(
        ws.cell(row=r, column=12).value or 0
        for r in range(HEADER_ROW + 1, new_row + 1)
    )
    montant_lettres = nombre_en_lettres(total_amount)

    if total_row:
        ws.cell(row=total_row, column=2, value="Total")
        ws.cell(row=total_row, column=12,
                value=f"=SUM(L{HEADER_ROW+1}:L{new_row})")

        arretons_row = total_row + 3
        ws.cell(row=arretons_row, column=2,
                value=f"Arrêtons à la somme de: {montant_lettres} Dinars .")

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