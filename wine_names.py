"""Wine-name rules shared by the Excel scripts and the PostgreSQL loader."""
import re


def standardize_name_final(name):
    """Standardizes wine names for consistent grouping across all files."""
    if name is None or name == "STOP_SIGNAL": return name
    name_str = str(name).replace('\xa0', ' ').strip()
    name_upper = name_str.upper()
    if name_upper == "AMR":
        name_str = "Ameritage Reserve"
    elif any(x in name_upper for x in ["CHARDONNAY - SS", "CHARDONNAY - 12 PEARLS", "12 PEARLS CHARD"]):
        name_str = "12 Pearls Chardonnay"
    elif name_upper == "CFR":
        name_str = "Cabernet Franc"
    replacements = {r'\bCab\b': 'Cabernet', r'\bSauv\b': 'Sauvignon', r'\bRes\b': 'Reserve', r'\bPetit\b': 'Petite'}
    for pattern, replacement in replacements.items():
        name_str = re.sub(pattern, replacement, name_str, flags=re.IGNORECASE)
    return " ".join(name_str.replace("Petitee", "Petite").split())
