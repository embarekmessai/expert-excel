"""Parser de PV PDF - Extraction automatique des données."""
import re
import PyPDF2
from pathlib import Path

AGENCES_TIERS = [
    "SAA", "GAM", "CIAR", "SALAMA", "GIG", "NSIA", "AXA", "ALLIANZ",
    "MAAF", "MACIF", "AGF", "GMF", "MAT", "COFACE", "ATLAS", "TRUST",
    "Wafa", "Salam", "El Baraka", "BNP", "SG", "BADR", "CPA", "BEA",
    "AB", "NA", "CN", "Al Salam", "Al Baraka", "Générali", "AMI",
    "AG2R", "Groupama", "MAIF", "MAPA"
]


def extract_text_from_pdf(pdf_path: str) -> str:
    """Extrait tout le texte d'un PDF."""
    text = ""
    with open(pdf_path, 'rb') as f:
        reader = PyPDF2.PdfReader(f)
        for page in reader.pages:
            page_text = page.extract_text()
            if page_text:
                text += page_text + "\n"
    return text


def parse_pv_pdf(pdf_path: str) -> dict:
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
        'raw_text': text[:2000],  # Pour debug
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