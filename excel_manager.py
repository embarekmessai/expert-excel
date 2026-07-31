#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Auto PV → Excel
Ajoute automatiquement un PV PDF au fichier Excel récapitulatif.

Usage:
    python auto_pv_excel.py --pdf "PV_NOM.pdf" --excel "RECAP.xlsx"
    
    Si des champs ne sont pas détectés, le script les demande interactivement.
"""

import argparse
import sys
import re
import shutil
from datetime import datetime
from pathlib import Path

try:
    import PyPDF2
except ImportError:
    print("❌ PyPDF2 non installé. Installez-le avec: pip install PyPDF2")
    sys.exit(1)

try:
    import openpyxl
    from openpyxl.styles import Font, Alignment, Border, Side
except ImportError:
    print("❌ openpyxl non installé. Installez-le avec: pip install openpyxl")
    sys.exit(1)


# ───────────────────────────────────────────────────────────────
# CONFIGURATION
# ───────────────────────────────────────────────────────────────
HAIR_TTC_FORFAIT = 400  # Forfait honoraire TTC par sinistre
HEADER_ROW = 7          # Ligne des en-têtes dans le Excel
AGENCES_TIERS = [
    "SAA", "GAM", "CIAR", "SALAMA", "GIG", "NSIA", "AXA", "ALLIANZ",
    "MAAF", "MACIF", "AGF", "GMF", "MAT", "COFACE", "ATLAS", "TRUST",
    "Wafa", "Salam", "El Baraka", "BNP", "SG", "BADR", "CPA", "BEA",
    "AB", "NA", "CN", "Al Salam", "Al Baraka", "Générali", "AMI",
    "AG2R", "Groupama", "MAIF", "MAPA"
]


def extract_text_from_pdf(pdf_path):
    """Extrait tout le texte d'un PDF avec PyPDF2."""
    text = ""
    with open(pdf_path, 'rb') as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


def parse_pv_pdf(pdf_path):
    """
    Parse un PV PDF et extrait les données clés.
    Retourne un dict avec les champs trouvés (None si non trouvé).
    """
    text = extract_text_from_pdf(pdf_path)
    data = {
        'assure': None,
        'tiers': None,
        'sinistre': None,
        'date_accident': None,
        'montant_dommage': None,
    }

    # ── Montant dommages ──
    # Pattern robuste: montant après "Montant vétusté:" et avant "DA" + "Fait Le"
    montant_match = re.search(
        r'Montant\s*vétusté:\s*[\d\s.]+\s*\n\s*(\d{1,3}(?:\s\d{3})*\.\d{2})\s*DA',
        text, re.IGNORECASE
    )
    if montant_match:
        data['montant_dommage'] = float(montant_match.group(1).replace(' ', ''))
    else:
        # Fallback: dernier nombre formaté avant "DA" + "Fait Le"
        fallback = re.findall(
            r'(\d{1,3}(?:\s\d{3})*\.\d{2})\s*DA\s*\n\s*Fait Le',
            text, re.IGNORECASE
        )
        if fallback:
            data['montant_dommage'] = float(fallback[-1].replace(' ', ''))

    # ── Bloc Agence Tiers ──
    agence_match = re.search(
        r'Agence Tiers:\s*([^\n]*?)(?=Caractéristique|Genre:|Marque:)',
        text, re.DOTALL
    )
    if not agence_match:
        return data

    bloc = re.sub(r'\s+', ' ', agence_match.group(1).strip())

    # Dates
    dates = re.findall(r'(\d{2}/\d{2}/\d{4})', bloc)
    if dates:
        data['date_accident'] = dates[0]

    # Sinistre: numéro à 10 chiffres commençant par 260
    sinistres = re.findall(r'(260\d{7})', bloc)
    if sinistres:
        data['sinistre'] = sinistres[0]

    # Assuré: entre le sinistre et l'agence de l'assuré (format XX.X.NOM)
    if data['sinistre']:
        pos = bloc.find(data['sinistre'])
        if pos >= 0:
            after = bloc[pos + 10:]
            m = re.search(r'^(\d{2}\.[A-Z]\.[A-Z]+)', after)
            if m:
                agence = m.group(1)
                data['assure'] = after[:after.find(agence)].strip()
            else:
                m2 = re.search(r'^([A-Z][A-Z\s]+?)(?=\d{2}\.|GAM|SAA|CIAR|SALAMA|GIG)', after)
                if m2:
                    data['assure'] = m2.group(1).strip()

    # Tiers: entre "Agence Tiers:" et la première date
    if dates:
        date_pos = bloc.find(dates[0])
        if date_pos > 0:
            before = bloc[:date_pos].strip()
            ag_pat = r'^(' + '|'.join(AGENCES_TIERS) + r')\s*'
            m = re.match(ag_pat, before, re.IGNORECASE)
            if m:
                tiers = before[m.end():].strip()
                if tiers:
                    data['tiers'] = tiers
            elif not re.match(r'^\d+$', before):
                data['tiers'] = before

    return data


def ask_missing(data, filename):
    """Demande interactivement les champs manquants."""
    print(f"\n📄 Fichier: {filename}")
    print("─" * 50)

    if not data['assure']:
        data['assure'] = input("  👤 Nom de l'ASSURÉ      : ").strip().upper()
    else:
        print(f"  👤 ASSURÉ détecté       : {data['assure']}")

    if not data['tiers']:
        data['tiers'] = input("  🚗 Nom du TIERS (Entrée=aucun) : ").strip().upper() or None
    else:
        print(f"  🚗 TIERS détecté       : {data['tiers']}")

    if not data['sinistre']:
        data['sinistre'] = input("  🔢 N° Sinistre           : ").strip()
    else:
        print(f"  🔢 Sinistre détecté     : {data['sinistre']}")

    if not data['date_accident']:
        data['date_accident'] = input("  📅 Date accident (JJ/MM/AAAA) : ").strip()
    else:
        print(f"  📅 Date détectée        : {data['date_accident']}")

    if data['montant_dommage'] is None:
        montant_str = input("  💰 Montant dommages (ex: 19176.50) : ").strip().replace(' ', '')
        data['montant_dommage'] = float(montant_str) if montant_str else 0.0
    else:
        print(f"  💰 Montant détecté     : {data['montant_dommage']:,.2f} DA")

    print("─" * 50)
    return data


def add_to_excel(data, excel_path):
    """Ajoute une ligne au fichier Excel et met à jour le total."""
    wb = openpyxl.load_workbook(excel_path)
    ws = wb.active

    # Trouver la dernière ligne de données
    last_data_row = HEADER_ROW
    for row in range(HEADER_ROW + 1, ws.max_row + 1):
        val = ws.cell(row=row, column=2).value  # Colonne ASSURE
        if val and str(val).strip():
            last_data_row = row

    new_row = last_data_row + 1
    new_num = new_row - HEADER_ROW

    # Insérer les données
    ws.cell(row=new_row, column=1, value=new_num)          # N°
    ws.cell(row=new_row, column=2, value=data['assure'])     # ASSURE
    ws.cell(row=new_row, column=3, value=data['tiers'])      # TIERS
    ws.cell(row=new_row, column=4, value=data['sinistre'])    # SINISTRE
    ws.cell(row=new_row, column=5, value=data['date_accident'])  # D- ACCIDENT
    ws.cell(row=new_row, column=6, value=data['montant_dommage'])  # M- DOMMAGE
    ws.cell(row=new_row, column=12, value=HAIR_TTC_FORFAIT)   # HAIR TTC

    # Mettre à jour la ligne Total
    total_row = None
    for row in range(1, ws.max_row + 1):
        if ws.cell(row=row, column=2).value == "Total":
            total_row = row
            break

    if total_row:
        ws.cell(row=total_row, column=2, value="Total")
        ws.cell(row=total_row, column=12,
                value=f"=SUM(L{HEADER_ROW+1}:L{new_row})")

        # Ligne "Arrêtons à la somme de"
        arretons_row = total_row + 1
        montant_lettres = nombre_en_lettres(new_num * HAIR_TTC_FORFAIT)
        ws.cell(row=arretons_row, column=2,
                value=f"Arrêtons à la somme de: {montant_lettres} Dinars .")

    # Sauvegarder avec backup
    backup_path = str(excel_path).replace(
        '.xlsx',
        f'_backup_{datetime.now().strftime("%Y%m%d_%H%M%S")}.xlsx'
    )
    shutil.copy(excel_path, backup_path)
    wb.save(excel_path)

    return new_row, new_num * HAIR_TTC_FORFAIT, backup_path


def nombre_en_lettres(n):
    """Convertit un nombre entier en lettres français (simplifié)."""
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


def main():
    parser = argparse.ArgumentParser(
        description="Ajoute automatiquement un PV PDF au fichier Excel récapitulatif."
    )
    parser.add_argument('--pdf', required=True, help='Chemin du fichier PDF du PV')
    parser.add_argument('--excel', required=True, help='Chemin du fichier Excel récapitulatif')
    parser.add_argument('--montant', type=float, default=None,
                        help='Montant dommages (si auto-détection échoue)')
    parser.add_argument('--auto', action='store_true',
                        help='Mode non-interactif (échoue si champs manquants)')
    args = parser.parse_args()

    pdf_path = Path(args.pdf)
    excel_path = Path(args.excel)

    if not pdf_path.exists():
        print(f"❌ Fichier PDF introuvable: {pdf_path}")
        sys.exit(1)
    if not excel_path.exists():
        print(f"❌ Fichier Excel introuvable: {excel_path}")
        sys.exit(1)

    print("🔍 Extraction des données du PV...")
    data = parse_pv_pdf(str(pdf_path))

    # Injecter montant manuel si fourni
    if args.montant is not None:
        data['montant_dommage'] = args.montant

    # Vérifier les champs manquants
    missing = [k for k, v in data.items() if v is None or v == '']
    if missing and not args.auto:
        print(f"\n⚠️  Champs non détectés automatiquement: {', '.join(missing)}")
        data = ask_missing(data, pdf_path.name)
    elif missing and args.auto:
        print(f"❌ Champs manquants en mode auto: {', '.join(missing)}")
        sys.exit(1)

    print("\n💾 Ajout au fichier Excel...")
    new_row, total, backup = add_to_excel(data, str(excel_path))

    print(f"\n✅ Ligne ajoutée avec succès!")
    print(f"   📊 Ligne n°{new_row - HEADER_ROW} ajoutée à la ligne {new_row}")
    print(f"   👤 Assuré : {data['assure']}")
    print(f"   🔢 Sinistre : {data['sinistre']}")
    print(f"   💰 Montant dommages : {data['montant_dommage']:,.2f} DA")
    print(f"   💵 Honoraire TTC : {HAIR_TTC_FORFAIT} DA")
    print(f"   📈 Nouveau total : {total:,.2f} DA ({nombre_en_lettres(int(total))} Dinars)")
    print(f"   💾 Backup créé : {backup}")


if __name__ == '__main__':
    main()