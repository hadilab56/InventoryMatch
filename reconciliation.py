import pandas as pd
import numpy as np
from datetime import datetime
import json
import sys
import os
from difflib import SequenceMatcher
from collections import defaultdict
import re

# ============================================================
# RECONCILIATION MODULE
# ============================================================

# ============================================================
# COLUMN MAPPING CONSTANTS
# ============================================================

LIB_HOM_BASE_1 = "LIB STANDARD"
LIB_HOM_BASE_2 = "lib standard"
YEAR_BASE_1 = "ann"
YEAR_BASE_2 = "YEAR"
COMMENT_INV = "INV/NINV DEF"
SORT_BY_BASE_1_DATE = "ann\u00e9e"
CODE_REF = "Num\u00e9ro d'inventaire"
CODE_COMPTABLE = "Rech V CC"
INV_NINV = "INV/NINV"
P_HP = "P/HP"
VB = "CAP V"
AM_ANT = "AMT V"
VCN = "VCN V"
UNIT_BASE_1 = "unit\u00e9"
UNIT_BASE_2 = "UNIT\u00c9"

COLUMN_ALIASES = {
    "code_inventaire": [
        CODE_REF, CODE_COMPTABLE,
        "code", "code inv", "code_inventaire", "n\u00b0 inventaire",
        "numero", "n\u00b0", "ref", "reference", "id"
    ],
    "libelle": [
        LIB_HOM_BASE_1, LIB_HOM_BASE_2,
        "libelle", "designation", "description", "nom",
        "intitule", "article", "produit"
    ],
    "valeur_brute": [
        VB, "valeur brute", "valeur_brute", "montant", "prix",
        "cout", "valeur", "prix d'achat", "cout acquisition"
    ],
    "amortissement": [
        AM_ANT, "amortissement", "amort cumule", "dotation",
        "amort", "depreciation"
    ],
    "vnc": [
        VCN, "vnc", "valeur nette", "valeur nette comptable",
        "net", "valeur residuelle", "reste"
    ],
    "date_acquisition": [
        SORT_BY_BASE_1_DATE, "date", "date acquisition", "date_acquisition",
        "date d'acquisition", "date achat"
    ],
    "annee": [
        YEAR_BASE_1, YEAR_BASE_2,
        "annee", "year", "exercice", "periode"
    ],
    "unite": [
        UNIT_BASE_1, UNIT_BASE_2,
        "unite", "unit", "unit\u00e9"
    ],
    "statut_inv": [
        INV_NINV, "inv", "ninv", "statut", "type"
    ],
    "statut_p_hp": [
        P_HP, "p", "hp", "p_hp", "propriete"
    ],
    "commentaire": [
        COMMENT_INV, "commentaire", "note", "remarque", "observation"
    ],
}

def detect_columns(df_columns):
    mapping = {}
    df_cols_lower = [str(c).strip().lower() for c in df_columns]
    for standard_name, aliases in COLUMN_ALIASES.items():
        for alias in aliases:
            alias_lower = alias.lower().strip()
            if alias_lower in df_cols_lower:
                idx = df_cols_lower.index(alias_lower)
                mapping[standard_name] = df_columns[idx]
                break
            for i, col in enumerate(df_cols_lower):
                if alias_lower in col or col in alias_lower:
                    if len(col) > 2 and len(alias_lower) > 2:
                        mapping[standard_name] = df_columns[i]
                        break
            if standard_name in mapping:
                break
    return mapping

def reconcile_data(data):
    executions = data.get("executions")
    return {
        "status": "pending",
        "executions": executions,
        "message": "Reconciliation logic to be implemented"
    }

def similarity(a, b):
    return SequenceMatcher(None, str(a).lower().strip(), str(b).lower().strip()).ratio()

def normalize_value(val, allow_empty=False):
    if pd.isna(val):
        return '__EMPTY__' if allow_empty else None
    val = str(val).strip()
    if val.upper() in ['NAN', 'NONE', 'NULL', '']:
        return '__EMPTY__' if allow_empty else None
    numeric = _normalize_numeric_string(val)
    if numeric is not None:
        return numeric
    return val.upper()

def _normalize_numeric_string(val):
    """
    If `val` looks like a number, return a canonical string form so that
    values coming from different sources compare equal regardless of
    formatting: 1500, 1500.0, "1500", "1 500", "1 500,00" and "1,500.00"
    should all normalize to the same key. Returns None if `val` doesn't
    look numeric (leaves it to the plain text comparison instead).

    This matters a lot in practice: pandas frequently reads a whole-number
    Excel column as float64 (1500 -> "1500.0"), while the same value in the
    other file may be stored as text ("1500") or with a thousands
    separator - without this normalization those rows never match even
    though the value is identical.
    """
    s = val.replace('\xa0', ' ').strip()
    if not s:
        return None
    negative = s.startswith('-')
    core = s[1:] if negative else s
    core = core.replace(' ', '')
    # Disambiguate "," / "." as decimal separator vs thousands separator.
    has_comma = ',' in core
    has_dot = '.' in core
    if has_comma and has_dot:
        # Whichever appears last is the decimal separator (e.g. "1.234,56" or "1,234.56")
        if core.rfind(',') > core.rfind('.'):
            core = core.replace('.', '').replace(',', '.')
        else:
            core = core.replace(',', '')
    elif has_comma:
        # A single comma with <=2 trailing digits is treated as a decimal mark;
        # otherwise it's a thousands separator (e.g. "1,234").
        if core.count(',') == 1 and len(core.split(',')[-1]) in (1, 2):
            core = core.replace(',', '.')
        else:
            core = core.replace(',', '')
    if not re.fullmatch(r'\d+(\.\d+)?', core):
        return None
    try:
        f = float(core)
    except ValueError:
        return None
    sign = '-' if negative and f != 0 else ''
    if f == int(f):
        return sign + str(int(f))
    return sign + ('%f' % f).rstrip('0').rstrip('.')

def load_config(path="config_3.json"):
    with open(path, 'r', encoding='utf-8') as f:
        return json.load(f)

def find_config_file():
    files = [f for f in os.listdir('.') if f.endswith('.json')]
    for f in files:
        try:
            with open(f, 'r', encoding='utf-8') as file:
                data = json.load(file)
                if 'scenarios' in data and 'executions' in data:
                    return f
        except:
            continue
    return None

def find_source_files(config):
    files = [f for f in os.listdir('.') if f.endswith('.xlsx') and not f.startswith('~')]
    xlsx = [f for f in files if not f.lower().endswith('_output.xlsx')]
    sources = config.get('sources', [])
    if sources and len(sources) >= 2:
        if os.path.exists(sources[0]) and os.path.exists(sources[1]):
            return sources[0], sources[1]
    base1 = base2 = None
    for f in xlsx:
        fl = f.lower().replace('%20', ' ').replace('_', ' ').replace('-', ' ')
        if any(x in fl for x in ['comptable', 'accounting', 'base1', 'source1', 'file1']):
            base1 = f
        elif any(x in fl for x in ['physique', 'physical', 'base2', 'source2', 'file2']):
            base2 = f
    if base1 and base2:
        return base1, base2
    if len(xlsx) >= 2:
        return xlsx[0], xlsx[1]
    return None, None

def load_base(filepath):
    df = pd.read_excel(filepath)
    df['__original_idx__'] = df.index
    return df

def homogenize_designation(designation):
    """Convert detailed designation to standardized lib hom"""
    if pd.isna(designation):
        return 'NON DEFINI'

    des = str(designation).upper().strip()

    # Remove common suffixes/prefixes (dimensions, codes, etc.)
    # Remove patterns like "1234X567", "(REF:ABC)", "-123", etc.
    des = re.sub(r'\d+[Xx\*]\d+.*', '', des)  # Remove dimensions
    des = re.sub(r'\(.*?\)', '', des)  # Remove parentheses
    des = re.sub(r'\[.*?\]', '', des)  # Remove brackets
    des = re.sub(r'\d{3,}', '', des)  # Remove numbers 3+ digits
    des = re.sub(r'REF[:\s]?\w*', '', des, flags=re.IGNORECASE)  # Remove REF
    des = re.sub(r'N[°\s]?\d+', '', des)  # Remove N°123
    des = re.sub(r'HP|COMPAQ|DELL|LENOVO|ASUS', '', des)  # Remove brand names
    des = re.sub(r'\s+', ' ', des).strip()  # Clean spaces

    # Mapping rules for common items (extend as needed)
    homo_map = {
        'ARMOIRE': 'ARMOIRE DE RANGEMENT',
        'RANGEMENT': 'ARMOIRE DE RANGEMENT',
        'BUREAU': 'BUREAU',
        'TABLE': 'TABLE',
        'CHAISE': 'CHAISE',
        'FAUTEUIL': 'FAUTEUIL',
        'ECRAN': 'ECRAN',
        'MONITEUR': 'ECRAN',
        'DISPLAY': 'ECRAN',
        'UNITE CENTRALE': 'UNITE CENTRALE',
        'UC': 'UNITE CENTRALE',
        'ORDINATEUR': 'UNITE CENTRALE',
        'PC': 'UNITE CENTRALE',
        'POSTE DE TRAVAIL': 'UNITE CENTRALE',
        'IMPRIMANTE': 'IMPRIMANTE',
        'SCANNER': 'SCANNER',
        'PHOTOCOPIEUR': 'PHOTOCOPIEUR',
        'COPIEUR': 'PHOTOCOPIEUR',
        'SERVEUR': 'SERVEUR',
        'SWITCH': 'SWITCH',
        'ROUTEUR': 'ROUTEUR',
        'CABLAGE': 'CABLAGE',
        'CABLE': 'CABLAGE',
        'ASCENSEUR': 'ASCENSEUR',
        'LIFT': 'ASCENSEUR',
        'APPAREIL MEDICAL': 'APPAREIL MEDICAL',
        'MEDICAL': 'APPAREIL MEDICAL',
        'ACCEE CONTROLE': 'ACCEE CONTROLE',
        'ACCES CONTROLE': 'ACCEE CONTROLE',
        'CONTROLE ACCES': 'ACCEE CONTROLE',
        'DISQUE DUR': 'DISQUE DUR',
        'HARD DRIVE': 'DISQUE DUR',
        'CLAVIER': 'CLAVIER',
        'KEYBOARD': 'CLAVIER',
        'SOURIS': 'SOURIS',
        'MOUSE': 'SOURIS',
        'PROJECTEUR': 'PROJECTEUR',
        'VIDEO PROJECTEUR': 'PROJECTEUR',
        'CAMERA': 'CAMERA',
        'WEBCAM': 'CAMERA',
        'TELEPHONE': 'TELEPHONE',
        'PHONE': 'TELEPHONE',
        'POSTE TELE': 'TELEPHONE',
        'VENTILATEUR': 'VENTILATEUR',
        'VENTILO': 'VENTILATEUR',
        'CLIMATISEUR': 'CLIMATISEUR',
        'CLIM': 'CLIMATISEUR',
        'RACK': 'RACK',
        'BAIE': 'RACK',
        'ONDE': 'PARAFOUDRE',
        'PARAFOUDRE': 'PARAFOUDRE',
        'UPS': 'UPS',
        'BATTERIE': 'BATTERIE',
        'PORTE': 'PORTE',
        'FENETRE': 'FENETRE',
        'VOLET': 'VOLET',
        'PLAFOND': 'PLAFOND',
        'SOL': 'SOL',
        'MOQUETTE': 'MOQUETTE',
        'PARQUET': 'PARQUET',
        'CARRELAGE': 'CARRELAGE',
        'PEINTURE': 'PEINTURE',
        'LUMINAIRE': 'LUMINAIRE',
        'LUSTRE': 'LUMINAIRE',
        'APPLIQUE': 'LUMINAIRE',
        'NEON': 'LUMINAIRE',
        'SPOT': 'LUMINAIRE',
        'RADIATEUR': 'RADIATEUR',
        'CHAUFFAGE': 'RADIATEUR',
        'CONVECTEUR': 'CONVECTEUR',
        'TERMINAL': 'TERMINAL',
        'TPE': 'TERMINAL',
        'GABARIT': 'GABARIT',
        'MOBILIER': 'MOBILIER',
        'MEUBLE': 'MOBILIER',
        'PLATELAGE': 'PLATELAGE',
        'PALETTE': 'PLATELAGE',
        'CHARIOT': 'CHARIOT',
        'TRANSPORTEUR': 'CHARIOT',
        'CONVOYEUR': 'CONVOYEUR',
        'MANUTENTION': 'MANUTENTION',
        'PONT ROULANT': 'PONT ROULANT',
        'GRUE': 'PONT ROULANT',
        'NAVE': 'NAVE',
        'ENTREPOT': 'NAVE',
        'SILO': 'SILO',
        'RESERVOIR': 'RESERVOIR',
        'CUVE': 'CUVE',
        'TANK': 'CUVE',
        'POMPE': 'POMPE',
        'COMPRESSEUR': 'COMPRESSEUR',
        'MOTEUR': 'MOTEUR',
        'GENERATRICE': 'GENERATRICE',
        'TRANSFORMATEUR': 'TRANSFORMATEUR',
        'REDRESSEUR': 'REDRESSEUR',
        'ONDULEUR': 'ONDULEUR',
        'STABILISATEUR': 'STABILISATEUR',
        'ARMOIRE ELECTRIQUE': 'ARMOIRE ELECTRIQUE',
        'TABLEAU ELECTRIQUE': 'TABLEAU ELECTRIQUE',
        'COFFRET': 'COFFRET',
        'BOITIER': 'COFFRET',
        'DISJONCTEUR': 'DISJONCTEUR',
        'FUSIBLE': 'FUSIBLE',
        'CONTACTEUR': 'CONTACTEUR',
        'RELAIS': 'RELAIS',
        'COMMUTATEUR': 'COMMUTATEUR',
        'INTERRUPTEUR': 'INTERRUPTEUR',
        'PRISE': 'PRISE',
        'CABLE ELECTRIQUE': 'CABLE ELECTRIQUE',
        'GAINE': 'GAINE',
        'GOULOTTE': 'GOULOTTE',
        'CHEMIN DE CABLE': 'CHEMIN DE CABLE',
        'TRAPPE': 'TRAPPE',
        'GRILLE': 'GRILLE',
        'VENTILATION': 'VENTILATION',
        'HOTTE': 'HOTTE',
        'HOTT': 'HOTTE',
        'EXTRACTEUR': 'EXTRACTEUR',
        'ASPIRATEUR': 'ASPIRATEUR',
        'LAVE-LINGE': 'LAVE-LINGE',
        'LAVE': 'LAVE-LINGE',
        'LAVE-VAISSELLE': 'LAVE-VAISSELLE',
        'SECHE-LINGE': 'SECHE-LINGE',
        'SECHE': 'SECHE-LINGE',
        'REFRIGERATEUR': 'REFRIGERATEUR',
        'FRIGO': 'REFRIGERATEUR',
        'CONGELATEUR': 'CONGELATEUR',
        'FOUR': 'FOUR',
        'CUISEUR': 'CUISEUR',
        'PLAQUE DE CUISSON': 'PLAQUE DE CUISSON',
        'PLAQUE': 'PLAQUE DE CUISSON',
        'MICRO-ONDE': 'MICRO-ONDE',
        'MICRO ONDE': 'MICRO-ONDE',
        'CAFETIERE': 'CAFETIERE',
        'MACHINE A CAFE': 'CAFETIERE',
        'DISTRIBUTEUR': 'DISTRIBUTEUR',
        'FONTAINE': 'FONTAINE',
        'PURIFICATEUR': 'PURIFICATEUR',
        'FILTRE': 'FILTRE',
        'POMPE A CHALEUR': 'POMPE A CHALEUR',
        'PANNEAU SOLAIRE': 'PANNEAU SOLAIRE',
        'EOLIEN': 'EOLIENNE',
        'CAMION': 'CAMION',
        'VEHICULE': 'VEHICULE',
        'VOITURE': 'VEHICULE',
        'MOTO': 'MOTO',
        'SCOOTER': 'SCOOTER',
        'TRACTEUR': 'TRACTEUR',
        'ENGIN': 'ENGIN',
        'NACELLE': 'NACELLE',
        'GRUE MOBILE': 'GRUE MOBILE',
        'CHARGEUR': 'CHARGEUR',
        'PELLETEUSE': 'PELLETEUSE',
        'BULLDOZER': 'BULLDOZER',
        'COMPACTEUR': 'COMPACTEUR',
        'FINISSEUR': 'FINISSEUR',
        'NIVELEUSE': 'NIVELEUSE',
        'DECAPEUSE': 'DECAPEUSE',
        'TRANCHEUSE': 'TRANCHEUSE',
        'FOREUSE': 'FOREUSE',
        'PERFORATEUR': 'PERFORATEUR',
        'MARTEAU': 'MARTEAU-PIQUEUR',
        'TARIÈRE': 'TARIÈRE',
        'BETONNIERE': 'BETONNIERE',
        'POMPE A BETON': 'POMPE A BETON',
        'CENTRALE': 'CENTRALE A BETON',
        'MALAXEUR': 'MALAXEUR',
        'SILO CIMENT': 'SILO CIMENT',
        'ELEVATEUR': 'ELEVATEUR',
        'MONTE CHARGE': 'MONTE-CHARGE',
        'MONTE-MATERIAU': 'MONTE-MATERIAU',
        'PLATEFORME': 'PLATEFORME',
        'ECHAFAUDAGE': 'ECHAFAUDAGE',
        'BARAQUE': 'BARAQUE',
        'BUNGALOW': 'BUNGALOW',
        'CHALET': 'CHALET',
        'CONTENEUR': 'CONTENEUR',
        'BOX': 'BOX',
        'GARAGE': 'GARAGE',
        'PARKING': 'PARKING',
        'ABRI': 'ABRI',
        'HANGAR': 'HANGAR',
        'HALLE': 'HALLE',
        'ATELIER': 'ATELIER',
        'LABORATOIRE': 'LABORATOIRE',
        'BLOC OPERATOIRE': 'BLOC OPERATOIRE',
        'SALLE BLANCHE': 'SALLE BLANCHE',
        'CHAMBRE FROIDE': 'CHAMBRE FROIDE',
        'CELLULE': 'CELLULE',
        'INCUBATEUR': 'INCUBATEUR',
        'ETUVE': 'ETUVE',
        'AUTOCLAVE': 'AUTOCLAVE',
        'STERILISATEUR': 'STERILISATEUR',
        'DESINFECTION': 'DESINFECTION',
        'LAVEUSE': 'LAVEUSE',
        'DESINFECTEUR': 'DESINFECTEUR',
        'LAVEUSE-DESINFECTEUR': 'LAVEUSE-DESINFECTEUR',
        'ENDOSCOPE': 'ENDOSCOPE',
        'COLONNE': 'COLONNE',
        'TABLE OPERATION': 'TABLE OPERATION',
        'LIT': 'LIT',
        'MATELAS': 'MATELAS',
        'BRANCARD': 'BRANCARD',
        'FAUTEUIL DENTAIRE': 'FAUTEUIL DENTAIRE',
        'UNIT DENTAIRE': 'UNIT DENTAIRE',
        'RADIO': 'RADIO',
        'RADIOLOGIE': 'RADIO',
        'SCANNER MEDICAL': 'SCANNER MEDICAL',
        'IRM': 'IRM',
        'ELECTROCARDIO': 'ELECTROCARDIOGRAPHE',
        'DEFIBRILLATEUR': 'DEFIBRILLATEUR',
        'RESPIRATEUR': 'RESPIRATEUR',
        'VENTILATEUR MEDICAL': 'VENTILATEUR MEDICAL',
        'ANESTHESIE': 'ANESTHESIE',
        'POMPE PERFUSION': 'POMPE PERFUSION',
        'MONITEUR MEDICAL': 'MONITEUR MEDICAL',
        'MONITEUR PATIENT': 'MONITEUR MEDICAL',
        'CAPTEUR': 'CAPTEUR',
        'SONDE': 'SONDE',
        'CATHETER': 'CATHETER',
        'STIMULATEUR': 'STIMULATEUR',
        'PACEMAKER': 'PACEMAKER',
        'PROTHESE': 'PROTHESE',
        'IMPLANT': 'IMPLANT',
        'MATERIEL CHIRURGICAL': 'MATERIEL CHIRURGICAL',
        'INSTRUMENT': 'INSTRUMENT',
        'TROUSSE': 'TROUSSE',
        'CHARIOT MEDICAL': 'CHARIOT MEDICAL',
        'CHARIOT URGENCE': 'CHARIOT URGENCE',
        'PANIER': 'PANIER',
        'CORBEILLE': 'CORBEILLE',
        'POUBELLE': 'POUBELLE',
        'POUBELLE MEDICAL': 'POUBELLE MEDICAL',
        'CONTENEUR DECHET': 'CONTENEUR DECHET',
        'BROYEUR': 'BROYEUR',
        'COMPACTEUR DECHET': 'COMPACTEUR DECHET',
        'INCINERATEUR': 'INCINERATEUR',
        'FOSS': 'FOSS',
        'SEPTIQUE': 'SEPTIQUE',
        'EPURATION': 'EPURATION',
        'STATION': 'STATION',
        'POMPE RELEVAGE': 'POMPE RELEVAGE',
        'SURPRESSEUR': 'SURPRESSEUR',
        'COMPRESSEUR AIR': 'COMPRESSEUR AIR',
        'SECHOIR': 'SECHOIR',
        'DESHUIMIDIFICATEUR': 'DESHUIMIDIFICATEUR',
        'HUMIDIFICATEUR': 'HUMIDIFICATEUR',
        'PURIFICATEUR AIR': 'PURIFICATEUR AIR',
        'IONISEUR': 'IONISEUR',
        'OZONATEUR': 'OZONATEUR',
        'DESODORISANT': 'DESODORISANT',
        'DIFFUSEUR': 'DIFFUSEUR',
        'BRUMISATEUR': 'BRUMISATEUR',
        'NEBULISEUR': 'NEBULISEUR',
        'INHALATEUR': 'INHALATEUR',
        'AEROSOL': 'AEROSOL',
        'OXYGENATEUR': 'OXYGENATEUR',
        'CONCENTRATEUR': 'CONCENTRATEUR',
        'BOUTEILLE': 'BOUTEILLE',
        'CYLINDRE': 'CYLINDRE',
        'DETENDEUR': 'DETENDEUR',
        'MANODETENDEUR': 'MANODETENDEUR',
        'MANOMETRE': 'MANOMETRE',
        'THERMOMETRE': 'THERMOMETRE',
        'HYGROMETRE': 'HYGROMETRE',
        'BAROMETRE': 'BAROMETRE',
        'ANEMOMETRE': 'ANEMOMETRE',
        'PLUVIOMETRE': 'PLUVIOMETRE',
        'COMPTEUR': 'COMPTEUR',
        'COMPTEUR EAU': 'COMPTEUR EAU',
        'COMPTEUR ELEC': 'COMPTEUR ELECTRIQUE',
        'COMPTEUR GAZ': 'COMPTEUR GAZ',
        'COMPTEUR CHALEUR': 'COMPTEUR CHALEUR',
        'COMPTEUR FROID': 'COMPTEUR FROID',
        'REGULATEUR PRESSION': 'REGULATEUR PRESSION',
        'VANNE': 'VANNE',
        'ROBINET': 'ROBINET',
        'TUYAU': 'TUYAU',
        'TUBE': 'TUBE',
        'RACCORD': 'RACCORD',
        'COUDE': 'COUDE',
        'REDUCTION': 'REDUCTION',
        'BRIDE': 'BRIDE',
        'JOINT': 'JOINT',
        'SOUDURE': 'SOUDURE',
        'COLLIER': 'COLLIER',
        'SUPPORT': 'SUPPORT',
        'ETRIER': 'ETRIER',
        'CONSOLE': 'CONSOLE',
        'PIED': 'PIED',
        'SOCLE': 'SOCLE',
        'EMBASE': 'EMBASE',
        'FIXATION': 'FIXATION',
        'ANCRAGE': 'ANCRAGE',
        'FONDATION': 'FONDATION',
        'SEMELLE': 'SEMELLE',
        'LONGERINE': 'LONGERINE',
        'POTEAU': 'POTEAU',
        'PILIER': 'PILIER',
        'COLONNE BETON': 'COLONNE BETON',
        'POUTRE': 'POUTRE',
        'POUTRELLE': 'POUTRELLE',
        'DALLE': 'DALLE',
        'PLANCHER': 'PLANCHER',
        'PLAFOND BA13': 'PLAFOND BA13',
        'CLOISON': 'CLOISON',
        'CLOISON SECHE': 'CLOISON SECHE',
        'CLOISON COULISSANTE': 'CLOISON COULISSANTE',
        'PORTE COULISSANTE': 'PORTE COULISSANTE',
        'PORTE PLIANTE': 'PORTE PLIANTE',
        'PORTE BLINDEE': 'PORTE BLINDEE',
        'PORTE COUPE-FEU': 'PORTE COUPE-FEU',
        'PORTE ANTI-RADIATION': 'PORTE ANTI-RADIATION',
        'PORTE ETANCHE': 'PORTE ETANCHE',
        'PORTE PNEUMATIQUE': 'PORTE PNEUMATIQUE',
        'PORTE AUTOMATIQUE': 'PORTE AUTOMATIQUE',
        'PORTAIL': 'PORTAIL',
        'BARRIERE': 'BARRIERE',
        'BARRIERE LEVANTE': 'BARRIERE LEVANTE',
        'TOURNIQUET': 'TOURNIQUET',
        'TURNSTILE': 'TOURNIQUET',
        'PORTILLON': 'PORTILLON',
        'CLÔTURE': 'CLÔTURE',
        'GRILLAGE': 'GRILLAGE',
        'HAIE': 'HAIE',
        'MIROIR': 'MIROIR',
        'VITRE': 'VITRE',
        'VITRAGE': 'VITRAGE',
        'DOUBLE VITRAGE': 'DOUBLE VITRAGE',
        'TRIPLE VITRAGE': 'TRIPLE VITRAGE',
        'VITRE ANTI-BALLE': 'VITRE ANTI-BALLE',
        'VITRE FEUILLETEE': 'VITRE FEUILLETEE',
        'VITRE TREMPEE': 'VITRE TREMPEE',
        'VITRE DEPOLIE': 'VITRE DEPOLIE',
        'VITRE TEINTEE': 'VITRE TEINTEE',
        'STORE': 'STORE',
        'STORE VENITIEN': 'STORE VENITIEN',
        'STORE ROULANT': 'STORE ROULANT',
        'STORE BANNE': 'STORE BANNE',
        'VOLET ROULANT': 'VOLET ROULANT',
        'VOLET BATTANT': 'VOLET BATTANT',
        'PERSIENNE': 'PERSIENNE',
        'JALOUSIE': 'JALOUSIE',
        'MOUSTIQUAIRE': 'MOUSTIQUAIRE',
        'FILM SOLAIRE': 'FILM SOLAIRE',
        'FILM ANTI-UV': 'FILM ANTI-UV',
        'FILM SECURITE': 'FILM SECURITE',
        'MARQUAGE': 'MARQUAGE',
        'SIGNALETIQUE': 'SIGNALETIQUE',
        'PANNEAU': 'PANNEAU',
        'PANNEAU AFFICHAGE': 'PANNEAU AFFICHAGE',
        'ECRAN AFFICHAGE': 'ECRAN AFFICHAGE',
        'AFFICHEUR': 'AFFICHEUR',
        'ENSEIGNE': 'ENSEIGNE',
        'NEON ENSEIGNE': 'NEON ENSEIGNE',
        'LED ENSEIGNE': 'LED ENSEIGNE',
        'ENSEIGNE LUMINEUSE': 'ENSEIGNE LUMINEUSE',
        'HORLOGE': 'HORLOGE',
        'PENDULE': 'HORLOGE',
        'CHRONOMETRE': 'CHRONOMETRE',
        'COMPTEUR TEMPS': 'COMPTEUR TEMPS',
        'BADGEUSE': 'BADGEUSE',
        'POINTEUSE': 'POINTEUSE',
        'LECTEUR BADGE': 'LECTEUR BADGE',
        'LECTEUR CARTE': 'LECTEUR CARTE',
        'LECTEUR QR': 'LECTEUR QR',
        'LECTEUR BIOMETRIQUE': 'LECTEUR BIOMETRIQUE',
        'RECONNAISSANCE FACIALE': 'RECONNAISSANCE FACIALE',
        'DETECTEUR': 'DETECTEUR',
        'DETECTEUR INCENDIE': 'DETECTEUR INCENDIE',
        'DETECTEUR FUMEE': 'DETECTEUR FUMEE',
        'DETECTEUR CHALEUR': 'DETECTEUR CHALEUR',
        'DETECTEUR GAZ': 'DETECTEUR GAZ',
        'DETECTEUR MOUVEMENT': 'DETECTEUR MOUVEMENT',
        'DETECTEUR INTRUSION': 'DETECTEUR INTRUSION',
        'DETECTEUR OUVERTURE': 'DETECTEUR OUVERTURE',
        'DETECTEUR VIBRATIONS': 'DETECTEUR VIBRATIONS',
        'DETECTEUR EAU': 'DETECTEUR EAU',
        'ALARME': 'ALARME',
        'SIRENE': 'SIRENE',
        'CLIGNOTANT': 'CLIGNOTANT',
        'GYROPHARE': 'GYROPHARE',
        'EXTINCTEUR': 'EXTINCTEUR',
        'RIA': 'RIA',
        'ROBINET INCENDIE': 'ROBINET INCENDIE',
        'BOC': 'BOC',
        'BOITE A CLE': 'BOITE A CLE',
        'BOC INCENDIE': 'BOC INCENDIE',
        'DESENFUMAGE': 'DESENFUMAGE',
        'DESENFUMAGE MECANIQUE': 'DESENFUMAGE MECANIQUE',
        'DESENFUMAGE NATUREL': 'DESENFUMAGE NATUREL',
        'EXTRACTEUR FUME': 'EXTRACTEUR FUME',
        'SURPRESSION': 'SURPRESSION',
        'DEPRESSURISATION': 'DEPRESSURISATION',
        'CONFINE': 'CONFINE',
        'SAS': 'SAS',
        'AIRLOCK': 'SAS',
        'DOUCHE': 'DOUCHE',
        'DOUCHE SECURITE': 'DOUCHE SECURITE',
        'BAIGNOIRE': 'BAIGNOIRE',
        'LAVABO': 'LAVABO',
        'EVIER': 'EVIER',
        'BIDET': 'BIDET',
        'WC': 'WC',
        'URINOIR': 'URINOIR',
        'BROYEUR SANITAIRE': 'BROYEUR SANITAIRE',
        'FOSS SEPTIQUE': 'FOSS SEPTIQUE',
        'BAC DEGRAISSEUR': 'BAC DEGRAISSEUR',
        'FILTRE GRAISSE': 'FILTRE GRAISSE',
        'GARAGE A VELO': 'GARAGE A VELO',
        'RACK VELO': 'RACK VELO',
        'PARKING VELO': 'PARKING VELO',
        'BORNE VELO': 'BORNE VELO',
        'STATION RECHARGE': 'STATION RECHARGE',
        'BORN ELECTRIQUE': 'BORN ELECTRIQUE',
        'PARKING VOITURE': 'PARKING VOITURE',
        'PARKING COUVERT': 'PARKING COUVERT',
        'PARKING ENTERRE': 'PARKING ENTERRE',
        'SILO PARKING': 'SILO PARKING',
        'RAMPE': 'RAMPE',
        'RAMPE ACCES': 'RAMPE ACCES',
        'RAMPE PMR': 'RAMPE PMR',
        'ESCALIER': 'ESCALIER',
        'ESCALIER MECANIQUE': 'ESCALIER MECANIQUE',
        'ESCALIER MOBILE': 'ESCALIER MOBILE',
        'MONTE ESCALIER': 'MONTE ESCALIER',
        'TAPIS ROULANT': 'TAPIS ROULANT',
        'WALKWAY': 'WALKWAY',
        'PASSERELLE': 'PASSERELLE',
        'PONT': 'PONT',
        'VIADUC': 'VIADUC',
        'TUNNEL': 'TUNNEL',
        'GALERIE': 'GALERIE',
        'CANAL': 'CANAL',
        'TRANCHEE': 'TRANCHEE',
        'FOU': 'FOU',
        'FONDATION PROFONDE': 'FONDATION PROFONDE',
        'PIEUX': 'PIEUX',
        'MICROPIEUX': 'MICROPIEUX',
        'ANCRAGE PROFOND': 'ANCRAGE PROFOND',
        'PAROI': 'PAROI',
        'PAROI MOULEE': 'PAROI MOULEE',
        'PAROI BERLINOISE': 'PAROI BERLINOISE',
        'VOILE': 'VOILE',
        'CONTREVENTEMENT': 'CONTREVENTEMENT',
        'ARC': 'ARC',
        'CUPOLE': 'CUPOLE',
        'DOME': 'DOME',
        'VOÛTE': 'VOÛTE',
        'ARCHE': 'ARCHE',
        'PERRON': 'PERRON',
        'TERRASSE': 'TERRASSE',
        'BALCON': 'BALCON',
        'LOGGIA': 'LOGGIA',
        'VERANDA': 'VERANDA',
        'JARDIN': 'JARDIN',
        'PARC': 'PARC',
        'PELOUSE': 'PELOUSE',
        'ALLEE': 'ALLEE',
        'COUR': 'COUR',
        'PATIO': 'PATIO',
        'PISCINE': 'PISCINE',
        'BASSIN': 'BASSIN',
        'FONTAINE': 'FONTAINE',
        'JET D EAU': 'JET D EAU',
        'CASCADE': 'CASCADE',
        'BARRAGE': 'BARRAGE',
        'DIGUE': 'DIGUE',
        'MOLE': 'MOLE',
        'JETEE': 'JETEE',
        'QUAI': 'QUAI',
        'APPONTEMENT': 'APPONTEMENT',
        'PONTON': 'PONTON',
        'DEBARCADERE': 'DEBARCADERE',
        'PHARE': 'PHARE',
        'BALISE': 'BALISE',
        'BOUEE': 'BOUEE',
        'AMARRE': 'AMARRE',
        'CAPTAGE': 'CAPTAGE',
        'FORAGE': 'FORAGE',
        'PUITS': 'PUITS',
        'SOURCE': 'SOURCE',
        'AQUIFERE': 'AQUIFERE',
        'NAPE': 'NAPE',
        'NAPE PHREATIQUE': 'NAPE PHREATIQUE',
        'DRAIN': 'DRAIN',
        'DRAINAGE': 'DRAINAGE',
        'CANIVEAU': 'CANIVEAU',
        'GOULOTTE': 'GOULOTTE',
        'GRILLE CANIVEAU': 'GRILLE CANIVEAU',
        'AVALOIR': 'AVALOIR',
        'REGARD': 'REGARD',
        'CHAMBRE DE VISITE': 'CHAMBRE DE VISITE',
        'PUTS': 'PUTS',
        'CITERNE': 'CITERNE',
        'RESERVOIR EAU': 'RESERVOIR EAU',
        'CHATEAU D EAU': 'CHATEAU D EAU',
        'TOUR REFROIDISSEMENT': 'TOUR REFROIDISSEMENT',
        'CONDENSEUR': 'CONDENSEUR',
        'EVAPORATEUR': 'EVAPORATEUR',
        'REFROIDISSEUR': 'REFROIDISSEUR',
        'ECHANGEUR': 'ECHANGEUR',
        'RECUPERATEUR': 'RECUPERATEUR',
        'BALLON': 'BALLON',
        'BALLON TAMPON': 'BALLON TAMPON',
        'VASE D EXPANSION': 'VASE D EXPANSION',
        'SEPARATEUR': 'SEPARATEUR',
        'FILTRE A SABLE': 'FILTRE A SABLE',
        'FILTRE A CARTOUCHE': 'FILTRE A CARTOUCHE',
        'FILTRE A DIATOMEE': 'FILTRE A DIATOMEE',
        'FILTRE A ANTHRACITE': 'FILTRE A ANTHRACITE',
        'FILTRE A CHARBON': 'FILTRE A CHARBON',
        'FILTRE A ZEOLITE': 'FILTRE A ZEOLITE',
        'FILTRE UV': 'FILTRE UV',
        'OZONATEUR EAU': 'OZONATEUR EAU',
        'CHLOREUR': 'CHLOREUR',
        'DESINFECTION EAU': 'DESINFECTION EAU',
        'POTABILISATION': 'POTABILISATION',
        'DESSALEMENT': 'DESSALEMENT',
        'DISTILLATION': 'DISTILLATION',
        'CRYSTALLISATION': 'CRYSTALLISATION',
        'EVAPORATION': 'EVAPORATION',
        'SECHAGE': 'SECHAGE',
        'LYOPHILISATION': 'LYOPHILISATION',
        'CONGELATION': 'CONGELATION',
        'REFRIGERATION': 'REFRIGERATION',
        'CLIMATISATION': 'CLIMATISATION',
        'CHAUFFAGE': 'CHAUFFAGE',
        'VENTILATION': 'VENTILATION',
        'DESENFUMAGE': 'DESENFUMAGE',
        'PROTECTION INCENDIE': 'PROTECTION INCENDIE',
        'DETECTION INCENDIE': 'DETECTION INCENDIE',
        'EXTINCTION INCENDIE': 'EXTINCTION INCENDIE',
        'SECURITE INCENDIE': 'SECURITE INCENDIE',
        'GTC': 'GTC',
        'GTB': 'GTB',
        'BMS': 'BMS',
        'CVC': 'CVC',
        'PLUMBERIE': 'PLUMBERIE',
        'ELECTRICITE': 'ELECTRICITE',
        'COURANT FORT': 'COURANT FORT',
        'COURANT FAIBLE': 'COURANT FAIBLE',
        'COURANT TRES FAIBLE': 'COURANT TRES FAIBLE',
        'DOMOTIQUE': 'DOMOTIQUE',
        'INFORMATIQUE': 'INFORMATIQUE',
        'TELECOMMUNICATION': 'TELECOMMUNICATION',
        'TELEPHONIE': 'TELEPHONIE',
        'RESEAU': 'RESEAU',
        'STOCKAGE': 'STOCKAGE',
        'SAUVEGARDE': 'SAUVEGARDE',
        'ARCHIVAGE': 'ARCHIVAGE',
        'NUMERISATION': 'NUMERISATION',
        'SCAN': 'SCAN',
        'IMPRESSION': 'IMPRESSION',
        'PLOTTER': 'PLOTTER',
        'TRACEUR': 'TRACEUR',
        'DECOUPE': 'DECOUPE',
        'GRAVURE': 'GRAVURE',
        'LASER': 'LASER',
        'CNC': 'CNC',
        'ROBOT': 'ROBOT',
        'AUTOMATE': 'AUTOMATE',
        'API': 'API',
        'PLC': 'PLC',
        'SCADA': 'SCADA',
        'HMI': 'HMI',
        'IHM': 'IHM',
        'SUPERVISION': 'SUPERVISION',
        'MES': 'MES',
        'ERP': 'ERP',
        'CRM': 'CRM',
        'BI': 'BI',
        'SIG': 'SIG',
        'GIS': 'GIS',
        'BIM': 'BIM',
        'CAO': 'CAO',
        'DAO': 'DAO',
        'PAO': 'PAO',
        'FAO': 'FAO',
        'CFAO': 'CFAO',
        'SIMULATION': 'SIMULATION',
        'CALCUL': 'CALCUL',
        'ANALYSE': 'ANALYSE',
        'MESURE': 'MESURE',
        'CONTROLE': 'CONTROLE',
        'ESSAI': 'ESSAI',
        'TEST': 'TEST',
        'VERIFICATION': 'VERIFICATION',
        'VALIDATION': 'VALIDATION',
        'CERTIFICATION': 'CERTIFICATION',
        'ACCREDITATION': 'ACCREDITATION',
        'AUDIT': 'AUDIT',
        'INSPECTION': 'INSPECTION',
        'EXPERTISE': 'EXPERTISE',
        'EVALUATION': 'EVALUATION',
        'ESTIMATION': 'ESTIMATION',
        'COTATION': 'COTATION',
        'TARIFICATION': 'TARIFICATION',
        'FACTURATION': 'FACTURATION',
        'COMPTABILISATION': 'COMPTABILISATION',
        'AMORTISSEMENT': 'AMORTISSEMENT',
        'DEPRECIATION': 'DEPRECIATION',
        'PROVISION': 'PROVISION',
        'RESERVE': 'RESERVE',
        'FONDS': 'FONDS',
        'CAPITAL': 'CAPITAL',
        'ACTIF': 'ACTIF',
        'PASSIF': 'PASSIF',
        'BILAN': 'BILAN',
        'COMPTE': 'COMPTE',
        'GRAND LIVRE': 'GRAND LIVRE',
        'BALANCE': 'BALANCE',
        'JOURNAL': 'JOURNAL',
        'REGISTRE': 'REGISTRE',
        'INVENTAIRE': 'INVENTAIRE',
        'RECOLEMENT': 'RECOLEMENT',
        'RELEVATION': 'RELEVATION',
        'CONSTAT': 'CONSTAT',
        'PV': 'PV',
        'PROCES VERBAL': 'PV',
        'RAPPORT': 'RAPPORT',
        'NOTE': 'NOTE',
        'FICHE': 'FICHE',
        'DOSSIER': 'DOSSIER',
        'CLASSEUR': 'CLASSEUR',
        'ETIQUETTE': 'ETIQUETTE',
        'CODE BARRE': 'CODE BARRE',
        'RFID': 'RFID',
        'PUCE': 'PUCE',
        'TRANSPONDEUR': 'TRANSPONDEUR',
        'BEACON': 'BEACON',
        'GPS': 'GPS',
        'LOCALISATION': 'LOCALISATION',
        'TRACKING': 'TRACKING',
        'GEOREFERENCEMENT': 'GEOREFERENCEMENT',
        'QUARTZ': 'QUARTZ',
        'MARQUAGE LASER': 'MARQUAGE LASER',
        'MARQUAGE MICRO PERCUSSION': 'MARQUAGE MICRO PERCUSSION',
        'MARQUAGE ELECTROCHIMIQUE': 'MARQUAGE ELECTROCHIMIQUE',
        'MARQUAGE JET ENCRE': 'MARQUAGE JET ENCRE',
    }

    # Try exact match first
    if des in homo_map:
        return homo_map[des]

    # Try partial match (keyword contained in designation).
    # Pick the LONGEST matching keyword rather than the first one found in
    # dict order: otherwise a short generic word inserted earlier in the
    # dict (e.g. 'PANNEAU', 'DETECTEUR', 'PORTE', 'COMPTEUR', 'ESCALIER',
    # 'COMPRESSEUR', 'STORE'...) permanently shadows every more specific
    # phrase that contains it and is defined later ('PANNEAU AFFICHAGE',
    # 'DETECTEUR INCENDIE', 'PORTE COULISSANTE', 'COMPTEUR EAU', ...),
    # making those specific rules unreachable. Keywords shorter than 3
    # characters are skipped to avoid spurious substring matches (e.g. 'PC').
    best_keyword = None
    best_standard = None
    for keyword, standard in homo_map.items():
        if len(keyword) < 3:
            continue
        if keyword in des and (best_keyword is None or len(keyword) > len(best_keyword)):
            best_keyword = keyword
            best_standard = standard
    if best_standard is not None:
        return best_standard

    # If no match, return cleaned designation (first 3 significant words)
    words = [w for w in des.split() if len(w) > 2 and w not in ['DES', 'DE', 'DU', 'LA', 'LE', 'LES', 'UN', 'UNE', 'ET', 'EN', 'A', 'AU', 'AUX', 'PAR', 'POUR', 'SUR', 'DANS', 'AVEC', 'SANS']]
    if words:
        return ' '.join(words[:3])
    return des[:50] if des else 'NON DEFINI'

def field_overlap_diagnostic(base1, base2, b1_mapping, b2_mapping):
    """
    For each logical field present on both sides, report how much the
    normalized values actually overlap between Base 1 and Base 2. This is
    meant to be shown BEFORE running the reconciliation: a field with 0%
    (or near-0%) overlap will never produce matches in any scenario that
    requires it, no matter how the scenarios are combined - so it's better
    to know that upfront than to see a wall of zeros in the results.
    """
    diagnostics = {}
    common_fields = [f for f in b1_mapping if f in b2_mapping]
    for field in common_fields:
        col1 = b1_mapping[field]
        col2 = b2_mapping[field]
        if col1 not in base1.columns or col2 not in base2.columns:
            continue
        vals1 = {normalize_value(v) for v in base1[col1]}
        vals1.discard(None)
        vals2 = {normalize_value(v) for v in base2[col2]}
        vals2.discard(None)
        common = vals1 & vals2
        base = min(len(vals1), len(vals2)) or 1
        overlap_pct = round(100 * len(common) / base, 1)
        diagnostics[field] = {
            'base1_column': col1,
            'base2_column': col2,
            'base1_distinct': len(vals1),
            'base2_distinct': len(vals2),
            'common_distinct': len(common),
            'overlap_pct': overlap_pct,
            'sample_base1_only': sorted(list(vals1 - vals2))[:3],
            'sample_base2_only': sorted(list(vals2 - vals1))[:3],
        }
    return diagnostics

def apply_lib_standard_homogenization(base1, base2, b1_mapping, b2_mapping):
    """
    Force the logical field 'LIB STANDARD' to point to a homogenized category
    (via homogenize_designation) instead of a raw column. This is what produces
    values like 'ECRAN', 'UNITE CENTRALE', 'ONDULEUR' instead of raw designation
    text or a company/entity code.
    """
    des_candidates = ["Désignation", "Designation", "DESIGNATION", "Article", "ARTICLE",
                       "Libellé", "LIBELLE", "Libelle", "Description", "DESCRIPTION",
                       "Nom", "NOM", "Intitulé", "INTITULE", "Produit", "PRODUIT"]

    def find_des_col(df, mapping):
        for c in des_candidates:
            if c in df.columns:
                return c
        for lf, col in mapping.items():
            if any(k in lf.lower() for k in ['designation', 'libelle', 'description', 'article', 'nom', 'intitule', 'produit']):
                return col
        best_col, best_avg_len = None, 0
        for col in df.columns:
            if col.startswith('__'):
                continue
            try:
                vals = [str(v) for v in df[col].dropna() if len(str(v)) > 3]
                if vals:
                    avg_len = sum(len(v) for v in vals) / len(vals)
                    if avg_len > best_avg_len and avg_len > 10:
                        best_avg_len = avg_len
                        best_col = col
            except Exception:
                pass
        return best_col

    des_col_b1 = find_des_col(base1, b1_mapping)
    des_col_b2 = find_des_col(base2, b2_mapping)

    if des_col_b1:
        base1['__LIB_STANDARD_HOM__'] = base1[des_col_b1].apply(homogenize_designation)
        b1_mapping['LIB STANDARD'] = '__LIB_STANDARD_HOM__'
    if des_col_b2:
        base2['__LIB_STANDARD_HOM__'] = base2[des_col_b2].apply(homogenize_designation)
        b2_mapping['LIB STANDARD'] = '__LIB_STANDARD_HOM__'

    return base1, base2, b1_mapping, b2_mapping


def detect_columns_mapping(base1, base2, field_mapping, base_detection, scenarios, manual_mapping):
    b1_cols = [c for c in base1.columns if not c.startswith('__')]
    b2_cols = [c for c in base2.columns if not c.startswith('__')]
    logical_fields = list(field_mapping.keys())
    b1_manual = manual_mapping.get('base1', {})
    b2_manual = manual_mapping.get('base2', {})

    b1_mapping = {}
    b2_mapping = {}
    used_b1 = set()
    used_b2 = set()
    assigned_lf = set()

    if b1_manual and b2_manual:
        b1_map = {k: v for k, v in b1_manual.items() if v in b1_cols}
        b2_map = {k: v for k, v in b2_manual.items() if v in b2_cols}
        missing_b1 = sorted(set(b1_manual) - set(b1_map))
        missing_b2 = sorted(set(b2_manual) - set(b2_map))
        if not missing_b1 and not missing_b2:
            print("  Using manual_mapping from config")
            return b1_map, b2_map
        # Partial manual mapping: some configured column names were not
        # found as-is in the uploaded file (accent/casing/rename). Instead
        # of silently discarding the whole thing (or silently dropping just
        # the missing field), keep what matched and let the automatic
        # detection below try to recover the missing field(s).
        print(f"  manual_mapping incomplet - colonnes introuvables -> Base1: {missing_b1 or 'aucune'} / Base2: {missing_b2 or 'aucune'}")
        print("  -> champs trouves conserves, detection automatique pour le reste")
        for lf in set(b1_map) & set(b2_map):
            b1_mapping[lf] = b1_map[lf]
            b2_mapping[lf] = b2_map[lf]
            used_b1.add(b1_map[lf])
            used_b2.add(b2_map[lf])
            assigned_lf.add(lf)

    def content_score(c1, c2):
        vals_b1 = set(str(v).strip().upper() for v in base1[c1] if pd.notna(v))
        vals_b2 = set(str(v).strip().upper() for v in base2[c2] if pd.notna(v))
        if not vals_b1 or not vals_b2:
            return 0.0
        common = len(vals_b1 & vals_b2)
        return common / min(len(vals_b1), len(vals_b2))
    pairs = []
    for c1 in b1_cols:
        for c2 in b2_cols:
            cs = content_score(c1, c2)
            if cs > 0.15:
                pairs.append((cs, c1, c2))
    pairs.sort(reverse=True, key=lambda x: x[0])
    def name_score(col_name, logical_field):
        score = 0.0
        expected = field_mapping.get(logical_field, "")
        score += similarity(col_name, expected) * 3.0
        score += similarity(col_name, logical_field) * 2.0
        for bd_list in base_detection.values():
            for pattern in bd_list:
                for p in pattern:
                    score += similarity(col_name, p) * 1.0
        return score
    def type_hint(c1, c2):
        common_vals = []
        vals_b1 = [str(v).strip() for v in base1[c1] if pd.notna(v)]
        vals_b2 = [str(v).strip() for v in base2[c2] if pd.notna(v)]
        set_b2 = set(v.upper() for v in vals_b2)
        for v in vals_b1:
            if v.upper() in set_b2:
                common_vals.append(v)
        if not common_vals:
            return None
        avg_len = sum(len(v) for v in common_vals) / len(common_vals)
        has_spaces = any(' ' in v for v in common_vals)
        if avg_len > 15 and has_spaces:
            return 'LIB_STANDARD'
        elif avg_len < 10 and not has_spaces:
            return 'CODE'
        else:
            return 'MIXED'
    for cs, c1, c2 in pairs:
        if c1 in used_b1 or c2 in used_b2:
            continue
        hint = type_hint(c1, c2)
        ns_b1 = {lf: name_score(c1, lf) for lf in logical_fields}
        ns_b2 = {lf: name_score(c2, lf) for lf in logical_fields}
        best_lf = None
        best_score = -1
        for lf in logical_fields:
            if lf in assigned_lf:
                continue
            total = ns_b1[lf] + ns_b2[lf] + cs * 8.0
            if hint == 'LIB_STANDARD' and lf == 'LIB STANDARD':
                total += 4.0
            elif hint == 'CODE' and lf in ["Num\u00e9ro d'inventaire", 'INDEX']:
                total += 3.0
                if lf == "Num\u00e9ro d'inventaire":
                    total += 0.5
            elif hint == 'MIXED' and lf in ['Marque', "N\u00b0 s\u00e9rie"]:
                total += 2.0
            if total > best_score:
                best_score = total
                best_lf = lf
        if best_lf and best_score > 1.0:
            b1_mapping[best_lf] = c1
            b2_mapping[best_lf] = c2
            used_b1.add(c1)
            used_b2.add(c2)
            assigned_lf.add(best_lf)
    def exact_name_score(col_name, logical_field):
        col = col_name.lower().strip()
        expected = field_mapping.get(logical_field, "").lower().strip()
        logical = logical_field.lower().strip()
        if col == expected or col == logical:
            return 10.0
        if expected and expected in col:
            return 5.0
        if logical in col:
            return 5.0
        if expected and col in expected:
            return 3.0
        if col in logical:
            return 3.0
        return 0.0
    for lf in logical_fields:
        if lf not in b1_mapping:
            best_col = None
            best_score = -1
            for c1 in b1_cols:
                if c1 not in used_b1:
                    s = exact_name_score(c1, lf)
                    if s > best_score:
                        best_score = s
                        best_col = c1
            if best_col and best_score >= 3.0:
                b1_mapping[lf] = best_col
                used_b1.add(best_col)
        if lf not in b2_mapping:
            best_col = None
            best_score = -1
            for c2 in b2_cols:
                if c2 not in used_b2:
                    s = exact_name_score(c2, lf)
                    if s > best_score:
                        best_score = s
                        best_col = c2
            if best_col and best_score >= 3.0:
                b2_mapping[lf] = best_col
                used_b2.add(best_col)
    return b1_mapping, b2_mapping

def build_key(row, scenario_fields, mapping):
    key_parts = []
    non_empty_count = 0
    for field in scenario_fields:
        col = mapping.get(field)
        if col is None or col not in row.index:
            key_parts.append('__MISSING__')
            continue
        val = normalize_value(row.get(col), allow_empty=True)
        if val != '__EMPTY__':
            non_empty_count += 1
        key_parts.append(val)
    # Exiger au moins 1 champ non-vide (ou la moitié si plus de 2 champs)
    min_required = max(1, len(scenario_fields) // 2)
    if non_empty_count < min_required:
        return None
    return tuple(key_parts)

def run_pass(base1, base2, execution_order, scenarios, b1_mapping, b2_mapping, pass_name,
             excluded_b1=None, excluded_b2=None):
    # excluded_b1/excluded_b2: original indexes already matched or flagged as
    # doubles in a PREVIOUS pass. Without this, every call started fresh
    # from the full base, so a second pass re-matched rows the first pass
    # had already resolved -> duplicate entries in all_matches and inflated
    # "matched" stats.
    excluded_b1 = excluded_b1 or set()
    excluded_b2 = excluded_b2 or set()
    b1_available = set(base1['__original_idx__'].tolist()) - excluded_b1
    b2_available = set(base2['__original_idx__'].tolist()) - excluded_b2
    matches = []
    doubles = []
    scenario_stats = {}
    for scenario_name in execution_order:
        scenario_fields = scenarios[scenario_name]
        available_fields = []
        missing_fields = []
        for field in scenario_fields:
            b1_col = b1_mapping.get(field)
            b2_col = b2_mapping.get(field)
            if b1_col and b2_col and b1_col in base1.columns and b2_col in base2.columns:
                available_fields.append(field)
            else:
                missing_fields.append(field)
        if not available_fields:
            scenario_stats[scenario_name] = {
                'matches': 0, 'doubles': 0,
                'status': 'SKIPPED (no fields available)',
                'key_fields': ', '.join(scenario_fields),
                'actual_fields': ''
            }
            continue
        b2_lookup = {}
        for idx in list(b2_available):
            row = base2[base2['__original_idx__'] == idx].iloc[0]
            key = build_key(row, available_fields, b2_mapping)
            if key:
                b2_lookup.setdefault(key, []).append(idx)
        # Build the Base 1 side the same way (snapshot), instead of mutating
        # b1_available/b2_lookup while iterating over it. This matters
        # because several Base 1 rows can share the exact same key: the old
        # code recorded doubles for the FIRST such row only, then deleted
        # the key from b2_lookup - so the next Base 1 row with that same
        # key found no candidates left and silently fell through to
        # "non apparié" instead of being flagged as a doublon too.
        b1_lookup = {}
        for idx in list(b1_available):
            row = base1[base1['__original_idx__'] == idx].iloc[0]
            key = build_key(row, available_fields, b1_mapping)
            if key:
                b1_lookup.setdefault(key, []).append(idx)
        scenario_matches = 0
        scenario_doubles = 0
        for key, b1_candidates in b1_lookup.items():
            b2_candidates = b2_lookup.get(key)
            if not b2_candidates:
                continue
            if len(b1_candidates) == 1 and len(b2_candidates) == 1:
                b1_idx = b1_candidates[0]
                b2_idx = b2_candidates[0]
                matches.append({
                    'b1_idx': b1_idx, 'b2_idx': b2_idx,
                    'scenario': scenario_name, 'pass': pass_name, 'key': key
                })
                b1_available.discard(b1_idx)
                b2_available.discard(b2_idx)
                scenario_matches += 1
            else:
                # Ambiguous on at least one side: every row sharing this key,
                # on either side, is a candidate that needs manual review -
                # not a confident 1-to-1 match.
                for b1_idx in b1_candidates:
                    for b2_idx in b2_candidates:
                        doubles.append({
                            'b1_idx': b1_idx, 'b2_idx': b2_idx,
                            'scenario': scenario_name, 'pass': pass_name, 'key': key
                        })
                for b1_idx in b1_candidates:
                    b1_available.discard(b1_idx)
                for b2_idx in b2_candidates:
                    b2_available.discard(b2_idx)
                scenario_doubles += len(b1_candidates)
        scenario_stats[scenario_name] = {
            'matches': scenario_matches, 'doubles': scenario_doubles,
            'status': 'EXECUTED',
            'key_fields': ', '.join(scenario_fields),
            'actual_fields': ', '.join(available_fields)
        }
    unmatched_b1 = list(b1_available)
    unmatched_b2 = list(b2_available)
    return {
        'matches': matches, 'doubles': doubles,
        'unmatched_b1': unmatched_b1, 'unmatched_b2': unmatched_b2,
        'scenario_stats': scenario_stats
    }

def extract_year_from_value(val):
    if pd.isna(val):
        return None
    val_str = str(val).strip()
    try:
        dt = pd.to_datetime(val_str, errors='raise')
        return dt.year
    except:
        pass
    year_match = re.search(r'\b(19|20)\d{2}\b', val_str)
    if year_match:
        return int(year_match.group(0))
    return None

def find_date_column(df, mapping):
    date_candidates = ["Date acquisition", "Date d'acquisition", "Date", "Ann\u00e9e", "Year",
                       "Date achat", "Date d'achat", "Date mise en service"]
    for candidate in date_candidates:
        col = mapping.get(candidate)
        if col and col in df.columns:
            return col
    for col in df.columns:
        col_lower = col.lower()
        if any(k in col_lower for k in ['date', 'ann\u00e9e', 'year', 'acquisition', 'achat']):
            return col
    return None

def find_value_column(df, mapping):
    value_candidates = ["Valeur nette comptable", "Valeur brute", "Montant", "Prix",
                        "Co\u00fbt", "Valeur", "Amount", "Cost", "Price", "VNC"]
    for candidate in value_candidates:
        col = mapping.get(candidate)
        if col and col in df.columns:
            return col
    for col in df.columns:
        col_lower = col.lower()
        if any(k in col_lower for k in ['valeur', 'montant', 'prix', 'co\u00fbt', 'amount', 'cost', 'price', 'vnc']):
            return col
    return None

def find_quantity_column(df, mapping):
    qty_candidates = ["Quantit\u00e9", "Quantity", "Qt\u00e9", "Qte", "Nombre"]
    for candidate in qty_candidates:
        col = mapping.get(candidate)
        if col and col in df.columns:
            return col
    for col in df.columns:
        if any(k in col.lower() for k in ['quantit\u00e9', 'quantity', 'qt\u00e9', 'qte', 'nombre']):
            return col
    return None

def find_column_by_name(df, candidates):
    for candidate in candidates:
        if candidate in df.columns:
            return candidate
        for col in df.columns:
            if col.lower().strip() == candidate.lower().strip():
                return col
    return None

def build_annual_dashboard_base1(base1, b1_mapping):
    df = base1.copy()
    date_col = find_date_column(df, b1_mapping)
    value_col = find_value_column(df, b1_mapping)
    qty_col = find_quantity_column(df, b1_mapping)
    valeur_origine_col = find_column_by_name(df, [
        "Valeur d'origine", "Valeur origine", "Valeur brute", "VALEUR ORIGINE",
        "Valeur acquisition", "Montant acquisition", "Cout acquisition",
        "Valeur historique", "Prix d'achat", "Prix achat"
    ])
    if not valeur_origine_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['origine', 'brute', 'acquisition', 'achat', 'historique']):
                valeur_origine_col = col
                break
    amort_col = find_column_by_name(df, [
        "Amort 31/12/2025", "Amortissement", "Amort", "Cumul amortissement",
        "Amort cumule", "Dotation amortissement", "Rech V CC"
    ])
    if not amort_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['amort', 'rech', 'v cc']):
                amort_col = col
                break
        if not amort_col:
            for col in df.columns:
                if 'amort' in col.lower() or 'rech' in col.lower():
                    amort_col = col
                    break
    if not date_col:
        print("  [Dashboard] Aucune colonne de date trouvee dans Base 1")
        return pd.DataFrame()
    df['__year__'] = df[date_col].apply(extract_year_from_value)
    df = df[df['__year__'].notna()]
    if df.empty:
        print("  [Dashboard] Aucune annee extraite des donnees")
        return pd.DataFrame()
    if value_col:
        df['__value_num__'] = pd.to_numeric(df[value_col], errors='coerce')
    else:
        df['__value_num__'] = np.nan
    if valeur_origine_col:
        df['__valeur_origine_num__'] = pd.to_numeric(df[valeur_origine_col], errors='coerce')
        print(f"  [Dashboard] Colonne 'Valeur d'origine' trouvee: {valeur_origine_col}")
    else:
        df['__valeur_origine_num__'] = np.nan
        print("  [Dashboard] Colonne 'Valeur d'origine' non trouvee")
    if amort_col:
        df['__amort_num__'] = pd.to_numeric(df[amort_col], errors='coerce')
        print(f"  [Dashboard] Colonne 'Amort 31/12/2025' trouvee: {amort_col}")
    else:
        df['__amort_num__'] = np.nan
        print("  [Dashboard] Colonne 'Amort 31/12/2025' non trouvee")
    if qty_col:
        df['__qty_num__'] = pd.to_numeric(df[qty_col], errors='coerce').fillna(1)
    else:
        df['__qty_num__'] = 1
    inv_col = find_column_by_name(df, [
        "Num\u00e9ro d'inventaire", "N\u00b0 inventaire", "Code inventaire", "Code immob",
        "N\u00b0 immob", "Numero immob", "Code", "Ref", "Reference", "R\u00e9f\u00e9rence"
    ])
    if not inv_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['inventaire', 'immob', 'num\u00e9ro', 'numero', 'code', 'index']):
                inv_col = col
                break
    if inv_col:
        print(f"  [Dashboard] Colonne 'Code inventaire' trouvee: {inv_col}")
    else:
        print("  [Dashboard] Colonne 'Code inventaire' non trouvee")
    dashboard_rows = []
    for year in sorted(df['__year__'].unique()):
        year_df = df[df['__year__'] == year]
        row = {
            'Annee': int(year),
            "Nombre d'articles": len(year_df),
            'Quantite totale': int(year_df['__qty_num__'].sum()),
        }
        if inv_col:
            unique_codes = year_df[inv_col].dropna().unique()
            row['Codes uniques'] = len(unique_codes)
            code_list = [str(c).strip() for c in unique_codes if str(c).strip()]
            if code_list:
                if len(code_list) <= 5:
                    row['Liste codes'] = ', '.join(sorted(code_list))
                else:
                    row['Liste codes'] = ', '.join(sorted(code_list)[:5]) + f" ... (+{len(code_list)-5})"
            else:
                row['Liste codes'] = ''
        else:
            row['Codes uniques'] = np.nan
            row['Liste codes'] = ''
        if value_col and year_df['__value_num__'].notna().any():
            row['Valeur totale (VNC)'] = year_df['__value_num__'].sum()
            row['Valeur moyenne (VNC)'] = year_df['__value_num__'].mean()
            row['Valeur minimale (VNC)'] = year_df['__value_num__'].min()
            row['Valeur maximale (VNC)'] = year_df['__value_num__'].max()
        else:
            row['Valeur totale (VNC)'] = np.nan
            row['Valeur moyenne (VNC)'] = np.nan
            row['Valeur minimale (VNC)'] = np.nan
            row['Valeur maximale (VNC)'] = np.nan
        if valeur_origine_col and year_df['__valeur_origine_num__'].notna().any():
            row["Valeur d'origine"] = year_df['__valeur_origine_num__'].sum()
        else:
            row["Valeur d'origine"] = np.nan
        if amort_col and year_df['__amort_num__'].notna().any():
            row['Amort 31/12/2025'] = year_df['__amort_num__'].sum()
        else:
            row['Amort 31/12/2025'] = np.nan
        dashboard_rows.append(row)
    if dashboard_rows:
        total_row = {
            'Annee': 'TOTAL',
            "Nombre d'articles": sum(r["Nombre d'articles"] for r in dashboard_rows),
            'Quantite totale': sum(r['Quantite totale'] for r in dashboard_rows),
        }
        if inv_col:
            all_codes = df[inv_col].dropna().unique()
            total_row['Codes uniques'] = len(all_codes)
            total_row['Liste codes'] = ''
        else:
            total_row['Codes uniques'] = np.nan
            total_row['Liste codes'] = ''
        valid_vnc = [r['Valeur totale (VNC)'] for r in dashboard_rows if not pd.isna(r['Valeur totale (VNC)'])]
        if valid_vnc:
            total_row['Valeur totale (VNC)'] = sum(valid_vnc)
            total_row['Valeur moyenne (VNC)'] = np.nan
            total_row['Valeur minimale (VNC)'] = min(r['Valeur minimale (VNC)'] for r in dashboard_rows if not pd.isna(r['Valeur minimale (VNC)']))
            total_row['Valeur maximale (VNC)'] = max(r['Valeur maximale (VNC)'] for r in dashboard_rows if not pd.isna(r['Valeur maximale (VNC)']))
        else:
            total_row['Valeur totale (VNC)'] = np.nan
            total_row['Valeur moyenne (VNC)'] = np.nan
            total_row['Valeur minimale (VNC)'] = np.nan
            total_row['Valeur maximale (VNC)'] = np.nan
        valid_orig = [r["Valeur d'origine"] for r in dashboard_rows if not pd.isna(r["Valeur d'origine"])]
        total_row["Valeur d'origine"] = sum(valid_orig) if valid_orig else np.nan
        valid_amort = [r['Amort 31/12/2025'] for r in dashboard_rows if not pd.isna(r['Amort 31/12/2025'])]
        total_row['Amort 31/12/2025'] = sum(valid_amort) if valid_amort else np.nan
        dashboard_rows.append(total_row)
    dashboard_df = pd.DataFrame(dashboard_rows)
    df.drop(columns=[c for c in ['__year__', '__value_num__', '__qty_num__',
                                  '__valeur_origine_num__', '__amort_num__'] if c in df.columns],
            inplace=True, errors='ignore')
    return dashboard_df

def format_annual_dashboard_rows(dashboard_df):
    if dashboard_df.empty:
        return dashboard_df
    formatted = dashboard_df.copy()
    numeric_cols = ["Nombre d'articles", 'Quantit\u00e9 totale']
    for col in numeric_cols:
        if col in formatted.columns:
            formatted[col] = formatted[col].apply(lambda x: f"{int(x):,}".replace(',', ' ') if pd.notna(x) else '')
    value_cols = ['Valeur totale', 'Valeur moyenne', 'Valeur minimale', 'Valeur maximale']
    for col in value_cols:
        if col in formatted.columns:
            formatted[col] = formatted[col].apply(
                lambda x: f"{x:,.2f}".replace(',', ' ').replace('.', ',') if pd.notna(x) else ''
            )
    return formatted

def _find_col_by_candidates(df, candidates):
    for c in candidates:
        if c in df.columns:
            return c
        for col in df.columns:
            if col.lower().strip() == c.lower().strip():
                return col
    return None

def _ensure_float_val(val):
    try:
        if isinstance(val, str):
            return float(val.replace(",", "."))
        if val is None:
            return 0
        if isinstance(val, (int, float)):
            return val
        return 0
    except:
        return 0


def build_full_overview(base1, base2, b1_mapping, b2_mapping, matches, doubles,
                        unmatched_b1, unmatched_b2, scenario_stats, execution_order, scenarios):
    b1_count = len(base1)
    b2_count = len(base2)

    # === FIX: More robust INV/NINV column detection ===
    inv_ninv_col = None
    for c in ["INV/NINV", "inv/ninv", "INV NINV", "NINV", "INV", "Inv/Ninv", "inv ninv", "Inv/Non inv", "inv/non inv"]:
        if c in base1.columns:
            inv_ninv_col = c
            break
    if not inv_ninv_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['inv/ninv', 'inv', 'ninv', 'statut_inv', 'type']):
                inv_ninv_col = col
                break
    if not inv_ninv_col:
        for col in base1.columns:
            col_lower = col.lower().replace(' ', '').replace('_', '').replace('/', '')
            if col_lower in ['invninv', 'inv', 'ninv', 'statutinv', 'type', 'invnoninv', 'invnoninventoriable']:
                inv_ninv_col = col
                break

    p_hp_col = None
    for c in ["P/HP", "p/hp", "P HP", "PHP", "P_HP"]:
        if c in base2.columns:
            p_hp_col = c
            break
    if not p_hp_col:
        for lf, col in b2_mapping.items():
            if any(k in lf.lower() for k in ['p/hp', 'php', 'p_hp', 'propriete']):
                p_hp_col = col
                break
    if not p_hp_col:
        for col in base2.columns:
            col_lower = col.lower().replace(' ', '').replace('_', '').replace('/', '')
            if col_lower in ['php', 'propriete']:
                p_hp_col = col
                break

    vb_col = _find_col_by_candidates(base1, ["CAP V", "Valeur brute", "VB", "Valeur d'origine", "Valeur acquisition"])
    if not vb_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['valeur', 'brute', 'cap', 'vb', 'origine']):
                vb_col = col
                break
    amort_col = _find_col_by_candidates(base1, ["AMT V", "Amortissement", "Amort", "Cumul amortissement"])
    if not amort_col:
        for lf, col in b1_mapping.items():
            if 'amort' in lf.lower():
                amort_col = col
                break
    vcn_col = _find_col_by_candidates(base1, ["VCN V", "VCN", "Valeur nette comptable"])
    if not vcn_col:
        for lf, col in b1_mapping.items():
            if 'vcn' in lf.lower() or 'nette' in lf.lower():
                vcn_col = col
                break

    rows = [
        ["I-Bases telechargees"],
        [],
        ["Numero", "Nom"],
        ["Base 1", "Base Comptable"],
        ["Base 2", "Base Physique"],
        [],
        ["Statistiques bases", "Nbre lignes", "Nombre INV", "Nombre NINV",
         "Valeur brute INV", "VNC INV", "Valeur brute NINV", "VNC NINV",
         "Valeur Brute TOTALE", "VNC TOTALE"],
    ]

    def get_inv_status(val):
        if pd.isna(val):
            return 'unknown'
        v = str(val).strip().lower()
        if v in ['inv', 'i', 'inventoriable', '1', 'true', 'yes', 'oui', 'inventorié']:
            return 'inv'
        elif v in ['ninv', 'ni', 'non inventoriable', 'non-inventoriable', '0', 'false', 'no', 'non', 'non inventorié']:
            return 'ninv'
        return 'unknown'

    if inv_ninv_col:
        n_inv = sum(1 for _, r in base1.iterrows() if get_inv_status(r.get(inv_ninv_col)) == 'inv')
        n_ninv = sum(1 for _, r in base1.iterrows() if get_inv_status(r.get(inv_ninv_col)) == 'ninv')
        n_unknown = b1_count - n_inv - n_ninv
        if n_unknown > 0 and n_inv == 0 and n_ninv == 0:
            sample_vals = [str(r.get(inv_ninv_col, '')).strip() for _, r in base1.head(10).iterrows()]
            print(f"  [DEBUG] INV/NINV column '{inv_ninv_col}' sample values: {sample_vals}")
            if sample_vals and all('inventor' in v.lower() for v in sample_vals if v):
                n_inv = b1_count
                n_ninv = 0
                n_unknown = 0
    else:
        n_inv = b1_count
        n_ninv = 0
        print("  [WARNING] Colonne INV/NINV non detectee dans Base 1")

    vb_inv = sum(_ensure_float_val(r[vb_col]) for _, r in base1.iterrows()
                 if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'inv') if vb_col else 0
    vb_ninv = sum(_ensure_float_val(r[vb_col]) for _, r in base1.iterrows()
                  if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'ninv') if vb_col else 0
    vcn_inv = sum(_ensure_float_val(r[vcn_col]) for _, r in base1.iterrows()
                  if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'inv') if vcn_col else 0
    vcn_ninv = sum(_ensure_float_val(r[vcn_col]) for _, r in base1.iterrows()
                   if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'ninv') if vcn_col else 0
    amort_inv = sum(_ensure_float_val(r[amort_col]) for _, r in base1.iterrows()
                    if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'inv') if amort_col else 0
    amort_ninv = sum(_ensure_float_val(r[amort_col]) for _, r in base1.iterrows()
                     if inv_ninv_col and get_inv_status(r.get(inv_ninv_col)) == 'ninv') if amort_col else 0

    rows.append([
        "Base 1 (Comptable)", b1_count, n_inv, n_ninv,
        round(vb_inv, 3), round(vcn_inv, 3), round(vb_ninv, 3), round(vcn_ninv, 3),
        round(vb_inv + vb_ninv, 3), round(vcn_inv + vcn_ninv, 3)
    ])
    rows.append(["Base 2 (Physique)", b2_count])

    rows.extend([
        [],
        ["II- Cles utilisees pour le rapprochement et correspondance Champs dans chaque base"],
        [],
        ["Champs base / cle"] + [f"Cle {i}" for i in range(1, len(b1_mapping) + 1)]
    ])

    fields_b1 = ["Champs Base 1"]
    fields_b2 = ["Champs Base 2"]

    for lf in b1_mapping.keys():
        fields_b1.append(lf)
        fields_b2.append(lf)
    rows.append(fields_b1)
    rows.append(fields_b2)

    rows.extend([
        [],
        ["III-resultats de rapprochement automatique"],
        [],
        [None, "Ordre et ID scenario", "Criteres de rapprochement retenus",
         "INV", "NINV", "AUTRES", "Nombre de biens rapproches",
         "Pourcentage scenario", "Valeur brute", "Amortissement cumule",
         "Valeur nette comptable", "scoring", "SCORE*NBRE RAPP"]
    ])

    total_matched_lvb = 0
    total_matched_lam = 0
    total_matched_lvcn = 0
    m_by_scenario_inv = {}
    m_by_scenario_ninv = {}
    m_by_scenario_other = {}
    lvb_by_scenario = {}
    lam_by_scenario = {}
    lvcn_by_scenario = {}

    for m in matches:
        b1_idx = m['b1_idx']
        s_id = m['scenario']
        b1_row = base1[base1['__original_idx__'] == b1_idx].iloc[0]
        inv_val = get_inv_status(b1_row.get(inv_ninv_col, '')) if inv_ninv_col else 'inv'
        if inv_val == 'inv':
            m_by_scenario_inv[s_id] = m_by_scenario_inv.get(s_id, 0) + 1
        elif inv_val == 'ninv':
            m_by_scenario_ninv[s_id] = m_by_scenario_ninv.get(s_id, 0) + 1
        else:
            m_by_scenario_other[s_id] = m_by_scenario_other.get(s_id, 0) + 1
        if vb_col:
            val = _ensure_float_val(b1_row[vb_col])
            lvb_by_scenario[s_id] = lvb_by_scenario.get(s_id, 0) + val
            total_matched_lvb += val
        if amort_col:
            val = _ensure_float_val(b1_row[amort_col])
            lam_by_scenario[s_id] = lam_by_scenario.get(s_id, 0) + val
            total_matched_lam += val
        if vcn_col:
            val = _ensure_float_val(b1_row[vcn_col])
            lvcn_by_scenario[s_id] = lvcn_by_scenario.get(s_id, 0) + val
            total_matched_lvcn += val

    for s_id in execution_order:
        if isinstance(s_id, dict):
            s_id = s_id.get('name', '')
        scenario_fields = scenarios.get(s_id, [])
        fields_str = ", ".join(scenario_fields)
        total_s = m_by_scenario_inv.get(s_id, 0) + m_by_scenario_ninv.get(s_id, 0) + m_by_scenario_other.get(s_id, 0)
        pct = f"{round(total_s * 100 / len(matches), 2)}%" if matches else "0%"
        rows.append([
            None, s_id, fields_str,
            m_by_scenario_inv.get(s_id, 0), m_by_scenario_ninv.get(s_id, 0),
            m_by_scenario_other.get(s_id, 0),
            total_s, pct,
            round(lvb_by_scenario.get(s_id, 0), 3),
            round(lam_by_scenario.get(s_id, 0), 3),
            round(lvcn_by_scenario.get(s_id, 0), 3),
            None, None
        ])

    rows.append([
        None, "TOTAL RAPPROCHE", None, None, None, None,
        len(matches), "100%" if matches else "0%",
        round(total_matched_lvb, 3), round(total_matched_lam, 3),
        round(total_matched_lvcn, 3)
    ])
    rows.append([None, "INV RAPPROCHES", None, None, None, None,
                 sum(m_by_scenario_inv.values()), None, None, None, None])
    rows.append([None, "NINV RAPPROCHES", None, None, None, None,
                 sum(m_by_scenario_ninv.values()), None, None, None, None])
    if p_hp_col:
        p_matched = sum(1 for m in matches
                        if str(base2[base2['__original_idx__'] == m['b2_idx']].iloc[0].get(p_hp_col, '')).lower().strip() == 'p')
        hp_matched = sum(1 for m in matches
                         if str(base2[base2['__original_idx__'] == m['b2_idx']].iloc[0].get(p_hp_col, '')).lower().strip() == 'hp')
        rows.append([None, "P RAPPROCHES", None, None, None, None, p_matched, None, None, None, None])
        rows.append([None, "HP RAPPROCHES", None, None, None, None, hp_matched, None, None, None, None])

    rows.extend([
        [],
        [None, "SYNTHESE"],
        [None, "BASE 1: COMPTABLE"],
        [None, "TOTAL RAPPROCHE", None, None, None, None, len(matches),
         f"{round(len(matches) * 100 / b1_count, 2)}%" if b1_count else "0%",
         round(total_matched_lvb, 3), round(total_matched_lam, 3),
         round(total_matched_lvb - total_matched_lam, 3)],
        [None, "TOTAL NON RAPPROCHE", None, None, None, None, len(unmatched_b1),
         f"{round(len(unmatched_b1) * 100 / b1_count, 2)}%" if b1_count else "0%"],
        [None, "TOTAL INV NON RAPPROCHE SUR TOTAL BASE COMPTABLE", None, None, None, None, 
         len([i for i in unmatched_b1 if get_inv_status(base1[base1['__original_idx__'] == i].iloc[0].get(inv_ninv_col, '')) == 'inv']) if inv_ninv_col else len(unmatched_b1),
         None, None, None, None],
        [None, "TOTAL INV NON RAPPROCHE SUR TOTAL INV", None, None, None, None,
         len([i for i in unmatched_b1 if get_inv_status(base1[base1['__original_idx__'] == i].iloc[0].get(inv_ninv_col, '')) == 'inv']) if inv_ninv_col else len(unmatched_b1),
         None, None, None, None],
        [None, "TOTAL GENERAL BASE COMPTABLE INV", None, None, None, None, n_inv, 
         f"{round(n_inv * 100 / b1_count, 2)}%" if b1_count else "0%",
         round(vb_inv, 3), round(amort_inv, 3), round(vcn_inv, 3)],
        [None, "TOTAL GENERAL BASE COMPTABLE NINV", None, None, None, None, n_ninv,
         f"{round(n_ninv * 100 / b1_count, 2)}%" if b1_count else "0%",
         round(vb_ninv, 3), round(amort_ninv, 3), round(vcn_ninv, 3)],
        [None, "TOTAL GENERAL BASE COMPTABLE NINV ET INV", None, None, None, None, b1_count, "100%",
         round(vb_inv + vb_ninv, 3), round(amort_inv + amort_ninv, 3),
         round(vcn_inv + vcn_ninv, 3)],
        [],
        [None, "BASE 2: PHYSIQUE"],
        [None, "TOTAL RAPPROCHE", None, None, None, None, len(matches),
         f"{round(len(matches) * 100 / b2_count, 2)}%" if b2_count else "0%"],
        [None, "TOTAL HP RAPPROCHES", None, None, None, None, 0, "0.0%", 0, 0, 0],
        [None, "TOTAL NON RAPPROCHE", None, None, None, None, len(unmatched_b2),
         f"{round(len(unmatched_b2) * 100 / b2_count, 2)}%" if b2_count else "0%"],
        [None, "TOTAL P NON RAPPROCHE", None, None, None, None, 
         len([i for i in unmatched_b2 if str(base2[base2['__original_idx__'] == i].iloc[0].get(p_hp_col, '')).lower().strip() == 'p']) if p_hp_col else len(unmatched_b2),
         None, None, None, None],
        [None, "TOTAL HP NON RAPPROCHE", None, None, None, None,
         len([i for i in unmatched_b2 if str(base2[base2['__original_idx__'] == i].iloc[0].get(p_hp_col, '')).lower().strip() == 'hp']) if p_hp_col else 0,
         None, None, None, None],
        [None, "TOTAL NOMBRE BASE PHYSIQUE", None, None, None, None, b2_count, "100%"],
    ])
    return pd.DataFrame(rows)
def build_overview_base1(base1, base2, b1_mapping, b2_mapping, matches, doubles, unmatched_b1, unmatched_b2,
                         scenario_stats, execution_order, scenarios):
    """
    Build Overview Base 1 - grouped by LIB STANDARD (same structure as Base 2)
    """
    # === FIX: Use LIB STANDARD instead of CENTRE DE COUT ===
    lib_col_b1 = None
    for lf, col in b1_mapping.items():
        if any(k in lf.lower() for k in ['lib', 'standard', 'libelle', 'designation', 'description', 'article', 'nom', 'intitule', 'produit']):
            lib_col_b1 = col
            break
    if not lib_col_b1:
        for col in base1.columns:
            if any(k in col.lower() for k in ['lib', 'standard', 'libelle', 'designation', 'description', 'article', 'nom', 'intitule', 'produit']):
                lib_col_b1 = col
                break
    # Fallback: use __LIB_STANDARD_HOM__ if homogenization was applied
    if not lib_col_b1 and '__LIB_STANDARD_HOM__' in base1.columns:
        lib_col_b1 = '__LIB_STANDARD_HOM__'

    vb_col = _find_col_by_candidates(base1, ["CAP V", "Valeur brute", "VB", "Valeur d'origine"])
    if not vb_col:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['valeur', 'brute', 'cap', 'vb', 'origine']):
                vb_col = col
                break
    amort_col = _find_col_by_candidates(base1, ["AMT V", "Amortissement", "Amort", "Cumul amortissement"])
    if not amort_col:
        for lf, col in b1_mapping.items():
            if 'amort' in lf.lower():
                amort_col = col
                break
    vcn_col = _find_col_by_candidates(base1, ["VCN V", "VCN", "Valeur nette comptable"])
    if not vcn_col:
        for lf, col in b1_mapping.items():
            if 'vcn' in lf.lower() or 'nette' in lf.lower():
                vcn_col = col
                break

    # === FIX: Group by LIB STANDARD instead of CENTRE DE COUT ===
    matched_by_lib = defaultdict(lambda: {
        'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0,
        'scenarios': defaultdict(int)
    })
    for m in matches:
        b1_idx = m['b1_idx']
        b1_row = base1[base1['__original_idx__'] == b1_idx].iloc[0]
        lib = str(b1_row.get(lib_col_b1, '')).strip().upper() if lib_col_b1 else 'NON_DEFINI'
        if not lib:
            lib = 'NON_DEFINI'
        matched_by_lib[lib]['count'] += 1
        matched_by_lib[lib]['scenarios'][m['scenario']] += 1
        if vb_col:
            matched_by_lib[lib]['vb'] += _ensure_float_val(b1_row.get(vb_col, 0))
        if amort_col:
            matched_by_lib[lib]['am'] += _ensure_float_val(b1_row.get(amort_col, 0))
        if vcn_col:
            matched_by_lib[lib]['vnc'] += _ensure_float_val(b1_row.get(vcn_col, 0))

    unmatched_by_lib = defaultdict(lambda: {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0})
    for idx in unmatched_b1:
        b1_row = base1[base1['__original_idx__'] == idx].iloc[0]
        lib = str(b1_row.get(lib_col_b1, '')).strip().upper() if lib_col_b1 else 'NON_DEFINI'
        if not lib:
            lib = 'NON_DEFINI'
        unmatched_by_lib[lib]['count'] += 1
        if vb_col:
            unmatched_by_lib[lib]['vb'] += _ensure_float_val(b1_row.get(vb_col, 0))
        if amort_col:
            unmatched_by_lib[lib]['am'] += _ensure_float_val(b1_row.get(amort_col, 0))
        if vcn_col:
            unmatched_by_lib[lib]['vnc'] += _ensure_float_val(b1_row.get(vcn_col, 0))

    def build_stats_str(scenarios_dict):
        if not scenarios_dict:
            return ''
        total = sum(scenarios_dict.values())
        parts = []
        for s_id, count in sorted(scenarios_dict.items()):
            pct = count / total * 100 if total > 0 else 0
            parts.append(f"{s_id}: {count} ({pct:.2f}%)")
        return ' | '.join(parts)

    all_libs = set(matched_by_lib.keys()) | set(unmatched_by_lib.keys())
    rows = []
    total_matched = 0
    total_unmatched = 0
    total_vb_m = 0.0
    total_am_m = 0.0
    total_vnc_m = 0.0
    total_vb_um = 0.0
    total_am_um = 0.0
    total_vnc_um = 0.0

    for lib in sorted(all_libs):
        m = matched_by_lib.get(lib, {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0, 'scenarios': {}})
        um = unmatched_by_lib.get(lib, {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0})
        stats_str = build_stats_str(m['scenarios'])
        # === SAME COLUMN NAMES AS BASE 2 ===
        rows.append({
            'LIB STANDARD': lib,
            'total matched': m['count'],
            'not matched': um['count'],
            'matched stats': stats_str,
            'VB matched': round(m['vb'], 3),
            'AM matched': round(m['am'], 3),
            'VNC matched': round(m['vnc'], 3),
            'VB not matched': round(um['vb'], 3),
            'AM not matched': round(um['am'], 3),
            'VNC not matched': round(um['vnc'], 3)
        })
        total_matched += m['count']
        total_unmatched += um['count']
        total_vb_m += m['vb']
        total_am_m += m['am']
        total_vnc_m += m['vnc']
        total_vb_um += um['vb']
        total_am_um += um['am']
        total_vnc_um += um['vnc']

    # Add totals row
    rows.append({
        'LIB STANDARD': 'TOTAL',
        'total matched': total_matched,
        'not matched': total_unmatched,
        'matched stats': '',
        'VB matched': round(total_vb_m, 3),
        'AM matched': round(total_am_m, 3),
        'VNC matched': round(total_vnc_m, 3),
        'VB not matched': round(total_vb_um, 3),
        'AM not matched': round(total_am_um, 3),
        'VNC not matched': round(total_vnc_um, 3)
    })

    # Add summary rows - SAME AS BASE 2
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched VB',
        'VB matched': round(total_vb_m, 3),
        'VB not matched': round(total_vb_um, 3)
    })
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched AM',
        'AM matched': round(total_am_m, 3),
        'AM not matched': round(total_am_um, 3)
    })
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched VNC',
        'VNC matched': round(total_vnc_m, 3),
        'VNC not matched': round(total_vnc_um, 3)
    })

    return pd.DataFrame(rows)
def build_overview_base2(base1, base2, b1_mapping, b2_mapping,
                         matches, doubles, unmatched_b1, unmatched_b2):
    """
    Build Overview Base 2 - grouped by LIB STANDARD
    SAME STRUCTURE as Overview Base 1: LIB STANDARD | total matched | not matched | matched stats | VB matched | AM matched | VNC matched | VB not matched | AM not matched | VNC not matched
    """

    # Get LIB STANDARD column (Société in Base 2)
    lib_col_b2 = None
    for lf, col in b2_mapping.items():
        if any(k in lf.lower() for k in ['lib', 'standard', 'societe', 'société']):
            lib_col_b2 = col
            break
    if not lib_col_b2:
        for col in base2.columns:
            if any(k in col.lower() for k in ['societe', 'société', 'lib', 'standard']):
                lib_col_b2 = col
                break

    # Financial columns for Base 2 - SAME AS BASE 1 STRUCTURE
    vb_col = _find_col_by_candidates(base2, ["Valeur d'origine", "Valeur brute", "VB"])
    if not vb_col:
        for lf, col in b2_mapping.items():
            if any(k in lf.lower() for k in ['valeur', 'brute', 'origine']):
                vb_col = col
                break
    amort_col = _find_col_by_candidates(base2, ["Amort 31/12/2025", "Amortissement", "Amort"])
    if not amort_col:
        for lf, col in b2_mapping.items():
            if 'amort' in lf.lower():
                amort_col = col
                break
    vcn_col = _find_col_by_candidates(base2, ["VCN 31/12/2025", "VCN", "Valeur nette comptable"])
    if not vcn_col:
        for lf, col in b2_mapping.items():
            if 'vcn' in lf.lower() or 'nette' in lf.lower():
                vcn_col = col
                break

    # Build matched data by LIB STANDARD
    matched_by_lib = defaultdict(lambda: {
        'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0,
        'scenarios': defaultdict(int)
    })
    for m in matches:
        b2_idx = m['b2_idx']
        b2_row = base2[base2['__original_idx__'] == b2_idx].iloc[0]
        lib = str(b2_row.get(lib_col_b2, '')).strip().upper() if lib_col_b2 else 'NON_DEFINI'
        if not lib:
            lib = 'NON_DEFINI'
        matched_by_lib[lib]['count'] += 1
        matched_by_lib[lib]['scenarios'][m['scenario']] += 1
        if vb_col:
            matched_by_lib[lib]['vb'] += _ensure_float_val(b2_row.get(vb_col, 0))
        if amort_col:
            matched_by_lib[lib]['am'] += _ensure_float_val(b2_row.get(amort_col, 0))
        if vcn_col:
            matched_by_lib[lib]['vnc'] += _ensure_float_val(b2_row.get(vcn_col, 0))

    # Build unmatched data by LIB STANDARD
    unmatched_by_lib = defaultdict(lambda: {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0})
    for idx in unmatched_b2:
        b2_row = base2[base2['__original_idx__'] == idx].iloc[0]
        lib = str(b2_row.get(lib_col_b2, '')).strip().upper() if lib_col_b2 else 'NON_DEFINI'
        if not lib:
            lib = 'NON_DEFINI'
        unmatched_by_lib[lib]['count'] += 1
        if vb_col:
            unmatched_by_lib[lib]['vb'] += _ensure_float_val(b2_row.get(vb_col, 0))
        if amort_col:
            unmatched_by_lib[lib]['am'] += _ensure_float_val(b2_row.get(amort_col, 0))
        if vcn_col:
            unmatched_by_lib[lib]['vnc'] += _ensure_float_val(b2_row.get(vcn_col, 0))

    def build_stats_str(scenarios_dict):
        if not scenarios_dict:
            return ''
        total = sum(scenarios_dict.values())
        parts = []
        for s_id, count in sorted(scenarios_dict.items()):
            pct = count / total * 100 if total > 0 else 0
            parts.append(f"{s_id}: {count} ({pct:.2f}%)")
        return ' | '.join(parts)

    all_libs = set(matched_by_lib.keys()) | set(unmatched_by_lib.keys())
    rows = []
    total_matched = 0
    total_unmatched = 0
    total_vb_m = 0.0
    total_am_m = 0.0
    total_vnc_m = 0.0
    total_vb_um = 0.0
    total_am_um = 0.0
    total_vnc_um = 0.0

    for lib in sorted(all_libs):
        m = matched_by_lib.get(lib, {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0, 'scenarios': {}})
        um = unmatched_by_lib.get(lib, {'count': 0, 'vb': 0.0, 'am': 0.0, 'vnc': 0.0})
        stats_str = build_stats_str(m['scenarios'])
        # === SAME COLUMN NAMES AS BASE 1 ===
        rows.append({
            'LIB STANDARD': lib,
            'total matched': m['count'],
            'not matched': um['count'],
            'matched stats': stats_str,
            'VB matched': round(m['vb'], 3),
            'AM matched': round(m['am'], 3),
            'VNC matched': round(m['vnc'], 3),
            'VB not matched': round(um['vb'], 3),
            'AM not matched': round(um['am'], 3),
            'VNC not matched': round(um['vnc'], 3)
        })
        total_matched += m['count']
        total_unmatched += um['count']
        total_vb_m += m['vb']
        total_am_m += m['am']
        total_vnc_m += m['vnc']
        total_vb_um += um['vb']
        total_am_um += um['am']
        total_vnc_um += um['vnc']

    # Add totals row
    rows.append({
        'LIB STANDARD': 'TOTAL',
        'total matched': total_matched,
        'not matched': total_unmatched,
        'matched stats': '',
        'VB matched': round(total_vb_m, 3),
        'AM matched': round(total_am_m, 3),
        'VNC matched': round(total_vnc_m, 3),
        'VB not matched': round(total_vb_um, 3),
        'AM not matched': round(total_am_um, 3),
        'VNC not matched': round(total_vnc_um, 3)
    })

    # Add summary rows - SAME AS BASE 1
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched VB',
        'VB matched': round(total_vb_m, 3),
        'VB not matched': round(total_vb_um, 3)
    })
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched AM',
        'AM matched': round(total_am_m, 3),
        'AM not matched': round(total_am_um, 3)
    })
    rows.append({})
    rows.append({
        'LIB STANDARD': 'Total matched VNC',
        'VNC matched': round(total_vnc_m, 3),
        'VNC not matched': round(total_vnc_um, 3)
    })

    return pd.DataFrame(rows)



def build_lib_hom_sheet(base1, base2, b1_mapping, b2_mapping, matches, unmatched_b1, unmatched_b2):
    """
    Build LIB_HOM sheet with INV/P and NINV/HP sections
    Uses designation/article label as grouping key (dynamic based on data)
    """

    # --- Find designation column (lib hom source) ---
    # Priority: Désignation > LIB STANDARD > any text column with article names
    des_col_b1 = None
    des_candidates_b1 = ["Désignation", "Designation", "DESIGNATION", "Article", "ARTICLE", 
                         "Libellé", "LIBELLE", "Libelle", "Description", "DESCRIPTION",
                         "Nom", "NOM", "Intitulé", "INTITULE", "Produit", "PRODUIT"]
    for c in des_candidates_b1:
        if c in base1.columns:
            des_col_b1 = c
            break
    if not des_col_b1:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['designation', 'libelle', 'description', 'article', 'nom', 'intitule', 'produit']):
                des_col_b1 = col
                break
    if not des_col_b1:
        # Fallback: find column with longest text values (likely designation)
        best_col = None
        best_avg_len = 0
        for col in base1.columns:
            if col.startswith('__'):
                continue
            try:
                vals = [str(v) for v in base1[col].dropna() if len(str(v)) > 3]
                if vals:
                    avg_len = sum(len(v) for v in vals) / len(vals)
                    if avg_len > best_avg_len and avg_len > 10:
                        best_avg_len = avg_len
                        best_col = col
            except:
                pass
        des_col_b1 = best_col

    des_col_b2 = None
    des_candidates_b2 = ["Désignation", "Designation", "DESIGNATION", "Article", "ARTICLE",
                         "Libellé", "LIBELLE", "Libelle", "Description", "DESCRIPTION",
                         "Nom", "NOM", "Intitulé", "INTITULE", "Produit", "PRODUIT"]
    for c in des_candidates_b2:
        if c in base2.columns:
            des_col_b2 = c
            break
    if not des_col_b2:
        for lf, col in b2_mapping.items():
            if any(k in lf.lower() for k in ['designation', 'libelle', 'description', 'article', 'nom', 'intitule', 'produit']):
                des_col_b2 = col
                break
    if not des_col_b2:
        best_col = None
        best_avg_len = 0
        for col in base2.columns:
            if col.startswith('__'):
                continue
            try:
                vals = [str(v) for v in base2[col].dropna() if len(str(v)) > 3]
                if vals:
                    avg_len = sum(len(v) for v in vals) / len(vals)
                    if avg_len > best_avg_len and avg_len > 10:
                        best_avg_len = avg_len
                        best_col = col
            except:
                pass
        des_col_b2 = best_col

    # --- Find INV/NINV column in Base 1 ---
    inv_ninv_col_b1 = None
    inv_candidates = ["Inv/Non inv", "INV/NINV", "inv/ninv", "Inv/Ninv", "Type", "TYPE", 
                      "Statut", "STATUT", "Categorie", "CATEGORIE", "Catégorie", "CATEGORIE"]
    for c in inv_candidates:
        if c in base1.columns:
            inv_ninv_col_b1 = c
            break
    if not inv_ninv_col_b1:
        for lf, col in b1_mapping.items():
            if any(k in lf.lower() for k in ['inv', 'ninv', 'statut', 'type', 'categorie']):
                inv_ninv_col_b1 = col
                break
    if not inv_ninv_col_b1:
        for col in base1.columns:
            col_clean = col.lower().replace(' ', '').replace('_', '').replace('/', '')
            if any(k in col_clean for k in ['invninv', 'invnoninv', 'invnoninventoriable', 'statutinv', 'typeinv']):
                inv_ninv_col_b1 = col
                break

    # --- Find P/HP column in Base 2 ---
    p_hp_col_b2 = None
    p_hp_candidates = ["P/HP", "p/hp", "P HP", "PHP", "P_HP", "Propriété", "PROPRIETE", "Propriete"]
    for c in p_hp_candidates:
        if c in base2.columns:
            p_hp_col_b2 = c
            break
    if not p_hp_col_b2:
        for lf, col in b2_mapping.items():
            if any(k in lf.lower() for k in ['p/hp', 'php', 'p_hp', 'propriete', 'propriété']):
                p_hp_col_b2 = col
                break
    if not p_hp_col_b2:
        for col in base2.columns:
            col_clean = col.lower().replace(' ', '').replace('_', '').replace('/', '')
            if col_clean in ['php', 'p_hp', 'propriete']:
                p_hp_col_b2 = col
                break

    # --- Helper: normalize INV/NINV status ---
    def get_inv_status(val):
        if pd.isna(val):
            return 'unknown'
        v = str(val).strip().lower()
        # INV: inventoriable, inv, i, 1, true, yes, oui, p, and anything containing "inventor" without "non"
        if v in ['inv', 'i', 'inventoriable', 'inventorié', '1', 'true', 'yes', 'oui', 'p', 'invent']:
            return 'inv'
        if 'inventor' in v and 'non' not in v:
            return 'inv'
        # NINV: non inventoriable, ninv, ni, 0, false, no, non, hp
        if v in ['ninv', 'ni', 'non inventoriable', 'non-inventoriable', 'non inventorié', 
                 '0', 'false', 'no', 'non', 'hp', 'noninv']:
            return 'ninv'
        if 'non' in v and 'inventor' in v:
            return 'ninv'
        return 'unknown'

    # --- Helper: normalize P/HP status ---
    def get_p_hp_status(val):
        if pd.isna(val):
            return 'unknown'
        v = str(val).strip().lower()
        if v in ['p', 'propriete', 'propriété', 'proprietaire', 'own', 'owned', '1', 'true', 'yes', 'oui']:
            return 'p'
        if v in ['hp', 'hors propriete', 'hors-propriete', 'hors propriété', 'hors-propriété',
                 'non propriete', 'non-propriete', 'rent', 'lease', 'location', '0', 'false', 'no', 'non']:
            return 'hp'
        return 'unknown'

    # --- Helper: homogenize designation (extract generic label) ---
    # homogenize_designation() is now defined at module level (see top of file)

    # --- Count by homogenized designation and INV/NINV status ---
    b1_counts_inv = defaultdict(int)   # homo_des -> count for INV
    b1_counts_ninv = defaultdict(int)  # homo_des -> count for NINV
    b1_counts_unknown = defaultdict(int)  # homo_des -> count for unknown

    for _, row in base1.iterrows():
        if des_col_b1 and des_col_b1 in row.index:
            des = row.get(des_col_b1, '')
            homo_des = homogenize_designation(des)
        else:
            homo_des = 'NON DEFINI'

        if inv_ninv_col_b1 and inv_ninv_col_b1 in row.index:
            status = get_inv_status(row.get(inv_ninv_col_b1, ''))
        else:
            status = 'unknown'

        if status == 'inv':
            b1_counts_inv[homo_des] += 1
        elif status == 'ninv':
            b1_counts_ninv[homo_des] += 1
        else:
            b1_counts_unknown[homo_des] += 1

    # If no INV/NINV column found, assume all are INV (since they have inventory numbers)
    if not inv_ninv_col_b1 or (sum(b1_counts_inv.values()) == 0 and sum(b1_counts_ninv.values()) == 0):
        b1_counts_inv = defaultdict(int)
        b1_counts_ninv = defaultdict(int)
        b1_counts_unknown = defaultdict(int)
        for _, row in base1.iterrows():
            if des_col_b1 and des_col_b1 in row.index:
                des = row.get(des_col_b1, '')
                homo_des = homogenize_designation(des)
            else:
                homo_des = 'NON DEFINI'
            b1_counts_inv[homo_des] += 1

    # --- Count by homogenized designation and P/HP status for Base 2 ---
    b2_counts_p = defaultdict(int)     # homo_des -> count for P
    b2_counts_hp = defaultdict(int)    # homo_des -> count for HP
    b2_counts_unknown = defaultdict(int)  # homo_des -> count for unknown

    for _, row in base2.iterrows():
        if des_col_b2 and des_col_b2 in row.index:
            des = row.get(des_col_b2, '')
            homo_des = homogenize_designation(des)
        else:
            homo_des = 'NON DEFINI'

        if p_hp_col_b2 and p_hp_col_b2 in row.index:
            status = get_p_hp_status(row.get(p_hp_col_b2, ''))
        else:
            status = 'unknown'

        if status == 'p':
            b2_counts_p[homo_des] += 1
        elif status == 'hp':
            b2_counts_hp[homo_des] += 1
        else:
            b2_counts_unknown[homo_des] += 1

    # If no P/HP column found, assume all are P
    if not p_hp_col_b2 or (sum(b2_counts_p.values()) == 0 and sum(b2_counts_hp.values()) == 0):
        b2_counts_p = defaultdict(int)
        b2_counts_hp = defaultdict(int)
        b2_counts_unknown = defaultdict(int)
        for _, row in base2.iterrows():
            if des_col_b2 and des_col_b2 in row.index:
                des = row.get(des_col_b2, '')
                homo_des = homogenize_designation(des)
            else:
                homo_des = 'NON DEFINI'
            b2_counts_p[homo_des] += 1

    # --- Build sections INV/P and NINV/HP ---
    # INV/P: items that are INV in Base 1 AND P in Base 2 (or just INV in Base 1 if no P/HP)
    # NINV/HP: items that are NINV in Base 1 AND HP in Base 2 (or just NINV in Base 1 if no P/HP)

    all_homo_des = set(b1_counts_inv.keys()) | set(b1_counts_ninv.keys()) | set(b1_counts_unknown.keys()) |                    set(b2_counts_p.keys()) | set(b2_counts_hp.keys()) | set(b2_counts_unknown.keys())

    # For each homogenized designation, determine if it belongs to INV/P or NINV/HP
    # Based on majority status in Base 1
    invp_data = []
    ninv_hp_data = []

    for homo_des in sorted(all_homo_des):
        nb1_inv = b1_counts_inv.get(homo_des, 0)
        nb1_ninv = b1_counts_ninv.get(homo_des, 0)
        nb1_unknown = b1_counts_unknown.get(homo_des, 0)
        nb1_total = nb1_inv + nb1_ninv + nb1_unknown

        nb2_p = b2_counts_p.get(homo_des, 0)
        nb2_hp = b2_counts_hp.get(homo_des, 0)
        nb2_unknown = b2_counts_unknown.get(homo_des, 0)
        nb2_total = nb2_p + nb2_hp + nb2_unknown

        # Determine section based on majority in Base 1
        if nb1_ninv > nb1_inv:
            # Majority NINV -> NINV/HP section
            ninv_hp_data.append({
                'lib hom': homo_des,
                'Nb base 1': nb1_total,
                'Nb base 2': nb2_total,
                'ecart': nb1_total - nb2_total
            })
        else:
            # Majority INV (or equal/unknown) -> INV/P section
            invp_data.append({
                'lib hom': homo_des,
                'Nb base 1': nb1_total,
                'Nb base 2': nb2_total,
                'ecart': nb1_total - nb2_total
            })

    # --- Build output rows ---
    rows = []

    # Section INV/P
    rows.append({'lib hom': 'INV/P'})
    rows.append({'lib hom': 'lib hom', 'Nb base 1': 'Nb base 1', 'Nb base 2': 'Nb base 2', 'ecart': 'ecart'})
    for r in invp_data:
        rows.append(r)
    rows.append({})
    total_b1_inv = sum(r['Nb base 1'] for r in invp_data)
    total_b2_inv = sum(r['Nb base 2'] for r in invp_data)
    rows.append({
        'lib hom': 'TOTAL INV/P',
        'Nb base 1': total_b1_inv,
        'Nb base 2': total_b2_inv,
        'ecart': total_b1_inv - total_b2_inv
    })

    rows.append({})

    # Section NINV/HP
    rows.append({'lib hom': 'NINV/HP'})
    rows.append({'lib hom': 'lib hom', 'Nb base 1': 'Nb base 1', 'Nb base 2': 'Nb base 2', 'ecart': 'ecart'})
    for r in ninv_hp_data:
        rows.append(r)
    rows.append({})
    total_b1_ninv = sum(r['Nb base 1'] for r in ninv_hp_data)
    total_b2_ninv = sum(r['Nb base 2'] for r in ninv_hp_data)
    rows.append({
        'lib hom': 'TOTAL NINV/HP',
        'Nb base 1': total_b1_ninv,
        'Nb base 2': total_b2_ninv,
        'ecart': total_b1_ninv - total_b2_ninv
    })

    return pd.DataFrame(rows)

def build_all_matched(base1, base2, b1_mapping, b2_mapping, matches):
    inv_col_b1 = None
    for lf, col in b1_mapping.items():
        if any(k in lf.lower() for k in ['inventaire', 'immob', 'numero', 'num\u00e9ro', 'code', 'index']):
            inv_col_b1 = col
            break
    if not inv_col_b1:
        for col in base1.columns:
            if any(k in col.lower() for k in ['inventaire', 'immob', 'code', 'ref', 'n\u00b0', 'num', 'vcn']):
                inv_col_b1 = col
                break
    if not matches:
        cols = ['Sc\u00e9nario', 'Pass', 'Cl\u00e9', 'Code inventaire']
        for lf, col in b1_mapping.items():
            cols.append(f'B1_{lf}')
        for lf, col in b2_mapping.items():
            cols.append(f'B2_{lf}')
        return pd.DataFrame(columns=cols)
    rows = []
    for m in matches:
        b1_row = base1[base1['__original_idx__'] == m['b1_idx']].iloc[0]
        b2_row = base2[base2['__original_idx__'] == m['b2_idx']].iloc[0]
        code_inv = ''
        if inv_col_b1 and inv_col_b1 in b1_row.index:
            code_inv = str(b1_row.get(inv_col_b1, '')).strip()
        row = {
            'Sc\u00e9nario': m['scenario'],
            'Pass': m['pass'],
            'Cl\u00e9': str(m['key']),
            'Code inventaire': code_inv
        }
        for lf, b1_col in b1_mapping.items():
            row[f'B1_{lf}'] = b1_row.get(b1_col, '')
        for lf, b2_col in b2_mapping.items():
            row[f'B2_{lf}'] = b2_row.get(b2_col, '')
        rows.append(row)
    return pd.DataFrame(rows)


def build_base_after_reconciliation(base, mapping, matches, doubles, unmatched, base_name):
    df = base.copy()
    df.drop(columns=['__original_idx__'], inplace=True, errors='ignore')
    base_with_idx = base.copy()
    matched_set = set(m['b1_idx'] if base_name == 'Base 1' else m['b2_idx'] for m in matches)
    double_set = set(d['b1_idx'] if base_name == 'Base 1' else d['b2_idx'] for d in doubles)
    unmatched_set = set(unmatched)
    def get_status(idx):
        if idx in matched_set:
            return 'MATCHED'
        elif idx in double_set:
            return 'DOUBLE'
        elif idx in unmatched_set:
            return 'UNMATCHED'
        else:
            return 'UNKNOWN'
    df.insert(0, '__RECON_STATUS__', base_with_idx['__original_idx__'].apply(get_status))
    return df


def build_doubles_sheet(base1, base2, b1_mapping, b2_mapping, doubles):
    inv_col_b1 = None
    for lf, col in b1_mapping.items():
        if any(k in lf.lower() for k in ['inventaire', 'immob', 'numero', 'num\u00e9ro', 'code', 'index']):
            inv_col_b1 = col
            break
    if not inv_col_b1:
        for col in base1.columns:
            if any(k in col.lower() for k in ['inventaire', 'immob', 'code', 'ref', 'n\u00b0', 'num', 'vcn']):
                inv_col_b1 = col
                break
    inv_col_b2 = None
    for lf, col in b2_mapping.items():
        if any(k in lf.lower() for k in ['inventaire', 'immob', 'numero', 'num\u00e9ro', 'code', 'index']):
            inv_col_b2 = col
            break
    if not inv_col_b2:
        for col in base2.columns:
            if any(k in col.lower() for k in ['inventaire', 'immob', 'code', 'ref', 'n\u00b0', 'num', 'vcn']):
                inv_col_b2 = col
                break
    if not doubles:
        cols = ['Sc\u00e9nario', 'Pass', 'Cl\u00e9', 'Code inventaire B1', 'Code inventaire B2']
        for lf, col in b1_mapping.items():
            cols.append(f'B1_{lf}')
        for lf, col in b2_mapping.items():
            cols.append(f'B2_{lf}')
        return pd.DataFrame(columns=cols)
    rows = []
    for d in doubles:
        b1_row = base1[base1['__original_idx__'] == d['b1_idx']].iloc[0]
        b2_row = base2[base2['__original_idx__'] == d['b2_idx']].iloc[0]
        code_inv_b1 = ''
        if inv_col_b1 and inv_col_b1 in b1_row.index:
            code_inv_b1 = str(b1_row.get(inv_col_b1, '')).strip()
        code_inv_b2 = ''
        if inv_col_b2 and inv_col_b2 in b2_row.index:
            code_inv_b2 = str(b2_row.get(inv_col_b2, '')).strip()
        row = {
            'Sc\u00e9nario': d['scenario'],
            'Pass': d['pass'],
            'Cl\u00e9': str(d['key']),
            'Code inventaire B1': code_inv_b1,
            'Code inventaire B2': code_inv_b2
        }
        for lf, b1_col in b1_mapping.items():
            row[f'B1_{lf}'] = b1_row.get(b1_col, '')
        for lf, b2_col in b2_mapping.items():
            row[f'B2_{lf}'] = b2_row.get(b2_col, '')
        rows.append(row)
    return pd.DataFrame(rows)


def write_results_to_excel(output_path, base1, base2, b1_mapping, b2_mapping,
                             matches, doubles, unmatched_b1, unmatched_b2,
                             scenario_stats, dashboard_df, execution_order, scenarios):
    overview_b1 = build_overview_base1(base1, base2, b1_mapping, b2_mapping,
                                        matches, doubles, unmatched_b1, unmatched_b2,
                                        scenario_stats, execution_order, scenarios)
    overview_b2 = build_overview_base2(base1, base2, b1_mapping, b2_mapping,
                                         matches, doubles, unmatched_b1, unmatched_b2)
    lib_hom = build_lib_hom_sheet(base1, base2, b1_mapping, b2_mapping,
                                   matches, unmatched_b1, unmatched_b2)
    all_matched = build_all_matched(base1, base2, b1_mapping, b2_mapping, matches)
    base1_after = build_base_after_reconciliation(base1, b1_mapping, matches, doubles, unmatched_b1, 'Base 1')
    base2_after = build_base_after_reconciliation(base2, b2_mapping, matches, doubles, unmatched_b2, 'Base 2')
    doubles_df = build_doubles_sheet(base1, base2, b1_mapping, b2_mapping, doubles)
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        overview_df = build_full_overview(base1, base2, b1_mapping, b2_mapping,
                                          matches, doubles, unmatched_b1, unmatched_b2,
                                          scenario_stats, execution_order, scenarios)
        overview_df.to_excel(writer, sheet_name='Overview', index=False, header=False)
        overview_b1.to_excel(writer, sheet_name='Overview Base 1', index=False)
        overview_b2.to_excel(writer, sheet_name='Overview Base 2', index=False)
        lib_hom.to_excel(writer, sheet_name='LIB_HOM', index=False)
        all_matched.to_excel(writer, sheet_name='All Matched', index=False)
        base1_after.to_excel(writer, sheet_name='Base 1 after reconciliation', index=False)
        base2_after.to_excel(writer, sheet_name='Base 2 after reconciliation', index=False)
        if unmatched_b1:
            unmatched_b1_df = base1[base1['__original_idx__'].isin(unmatched_b1)].copy()
            unmatched_b1_df.drop(columns=['__original_idx__'], inplace=True, errors='ignore')
            unmatched_b1_df.to_excel(writer, sheet_name='Base 1 unmatched', index=False)
        else:
            b1_display_cols = [c for c in base1.columns if not c.startswith('__')]
            pd.DataFrame(columns=b1_display_cols).to_excel(writer, sheet_name='Base 1 unmatched', index=False)
        if unmatched_b2:
            unmatched_b2_df = base2[base2['__original_idx__'].isin(unmatched_b2)].copy()
            unmatched_b2_df.drop(columns=['__original_idx__'], inplace=True, errors='ignore')
            unmatched_b2_df.to_excel(writer, sheet_name='Base 2 unmatched', index=False)
        else:
            b2_display_cols = [c for c in base2.columns if not c.startswith('__')]
            pd.DataFrame(columns=b2_display_cols).to_excel(writer, sheet_name='Base 2 unmatched', index=False)
        doubles_df.to_excel(writer, sheet_name='Doubles', index=False)
        if not dashboard_df.empty:
            formatted_dashboard = format_annual_dashboard_rows(dashboard_df)
            formatted_dashboard.to_excel(writer, sheet_name='Dashboard Annuel Base 1', index=False)
        else:
            dashboard_cols = ['Ann\u00e9e', "Nombre d'articles", 'Quantit\u00e9 totale',
                              'Valeur totale (VNC)', 'Valeur moyenne (VNC)', 'Valeur minimale (VNC)', 'Valeur maximale (VNC)',
                              "Valeur d'origine", 'Amort 31/12/2025']
            pd.DataFrame(columns=dashboard_cols).to_excel(writer, sheet_name='Dashboard Annuel Base 1', index=False)
        for sheet_name in writer.sheets:
            worksheet = writer.sheets[sheet_name]
            for column in worksheet.columns:
                max_length = 0
                column_letter = column[0].column_letter
                for cell in column:
                    try:
                        if cell.value:
                            max_length = max(max_length, len(str(cell.value)))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column_letter].width = adjusted_width


def main():
    print("=" * 80)
    print("UNIVERSAL RECONCILIATION PROGRAM - CONFIG 3")
    print("(avec Dashboard Annuel Base 1)")
    print("=" * 80)
    config_path = find_config_file()
    if not config_path:
        config_path = "config_3.json"
    if not os.path.exists(config_path):
        print(f"ERREUR: Fichier de configuration '{config_path}' non trouv\u00e9.")
        sys.exit(1)
    config = load_config(config_path)
    print(f"Configuration charg\u00e9e: {config_path}")
    base1_path, base2_path = find_source_files(config)
    if not base1_path or not base2_path:
        print("ERREUR: Impossible de trouver les fichiers source.")
        sys.exit(1)
    print(f"Base 1 (Comptable): {base1_path}")
    print(f"Base 2 (Physique): {base2_path}")
    base1 = load_base(base1_path)
    base2 = load_base(base2_path)
    print(f"Base 1: {len(base1)} lignes, {len(base1.columns)} colonnes")
    print(f"Base 2: {len(base2)} lignes, {len(base2.columns)} colonnes")
    field_mapping = config.get('field_mapping', {})
    base_detection = config.get('base_detection', {})
    scenarios = config.get('scenarios', {})
    executions = config.get('executions', [])
    manual_mapping = config.get('manual_mapping', {})
    print("\nD\u00e9tection des colonnes...")
    b1_mapping, b2_mapping = detect_columns_mapping(base1, base2, field_mapping, base_detection, scenarios, manual_mapping)
    base1, base2, b1_mapping, b2_mapping = apply_lib_standard_homogenization(base1, base2, b1_mapping, b2_mapping)
    print("\nMapping Base 1:")
    for lf, col in b1_mapping.items():
        print(f"  {lf} -> {col}")
    print("\nMapping Base 2:")
    for lf, col in b2_mapping.items():
        print(f"  {lf} -> {col}")
    all_matches = []
    all_doubles = []
    all_scenario_stats = {}
    execution_order_list = []
    excluded_b1 = set()
    excluded_b2 = set()
    for i, execution in enumerate(executions):
        if isinstance(execution, dict):
            pass_name = execution.get('name', f'Pass {i+1}')
            execution_order = execution.get('order', [])
        elif isinstance(execution, list):
            pass_name = f'Pass {i+1}'
            execution_order = execution
        else:
            print(f"  AVERTISSEMENT: Format d'ex\u00e9cution inconnu \u00e0 l'index {i}: {type(execution)}")
            continue
        # Trier les scénarios par nombre de champs croissant (moins restrictif d'abord)
        execution_order = sorted(execution_order, key=lambda s: len(scenarios.get(s, [])))
        print(f"\n--- {pass_name} ---")
        print(f"  Ordre des scénarios: {execution_order}")
        result = run_pass(base1, base2, execution_order, scenarios, b1_mapping, b2_mapping, pass_name,
                           excluded_b1=excluded_b1, excluded_b2=excluded_b2)
        all_matches.extend(result['matches'])
        all_doubles.extend(result['doubles'])
        all_scenario_stats.update(result['scenario_stats'])
        execution_order_list.extend(execution_order if isinstance(execution_order, list) else [])
        # Ce que cette passe a consommé ne doit plus être proposé aux passes suivantes.
        excluded_b1 |= set(m['b1_idx'] for m in result['matches']) | set(d['b1_idx'] for d in result['doubles'])
        excluded_b2 |= set(m['b2_idx'] for m in result['matches']) | set(d['b2_idx'] for d in result['doubles'])
        total_matched = len(result['matches'])
        total_doubles = len(result['doubles'])
        print(f"  Correspondances: {total_matched}, Doublons: {total_doubles}")
    matched_b1 = set(m['b1_idx'] for m in all_matches)
    matched_b2 = set(m['b2_idx'] for m in all_matches)
    double_b1 = set(d['b1_idx'] for d in all_doubles)
    double_b2 = set(d['b2_idx'] for d in all_doubles)
    final_unmatched_b1 = [idx for idx in base1['__original_idx__'] if idx not in matched_b1 and idx not in double_b1]
    final_unmatched_b2 = [idx for idx in base2['__original_idx__'] if idx not in matched_b2 and idx not in double_b2]
    print(f"\n=== R\u00c9SULTATS FINAUX ===")
    print(f"Correspondances totales: {len(all_matches)}")
    print(f"Doublons totaux: {len(all_doubles)}")
    print(f"Non appari\u00e9s Base 1: {len(final_unmatched_b1)}")
    print(f"Non appari\u00e9s Base 2: {len(final_unmatched_b2)}")
    print("\n--- Construction du Dashboard Annuel Base 1 ---")
    dashboard_df = build_annual_dashboard_base1(base1, b1_mapping)
    if not dashboard_df.empty:
        print(f"  Dashboard g\u00e9n\u00e9r\u00e9: {len(dashboard_df)-1} ann\u00e9es + ligne TOTAL")
        print(f"  Colonnes: {list(dashboard_df.columns)}")
    else:
        print("  Dashboard vide - v\u00e9rifiez les colonnes de date dans Base 1")
    output_path = config.get('output', 'reconciliation_output.xlsx')
    print(f"\n\u00c9criture du fichier de sortie: {output_path}")
    write_results_to_excel(
        output_path, base1, base2, b1_mapping, b2_mapping,
        all_matches, all_doubles, final_unmatched_b1, final_unmatched_b2,
        all_scenario_stats, dashboard_df, execution_order_list, scenarios
    )
    print(f"\nTermin\u00e9! Fichier g\u00e9n\u00e9r\u00e9: {output_path}")
    print("=" * 80)


if __name__ == '__main__':
    main()