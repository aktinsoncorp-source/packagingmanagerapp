"""Inventory report categories and suggestions for older product definitions."""
import re

CHEMICALS = 'CHEMICALS'
SCENT = 'HOUSEHOLD SCENT'
LIQUID = 'LIQUID COLORANT'
KITS = 'DIY KITS'
ESSENTIAL = 'ESSENTIAL OIL'
MALE = 'FRAGRANCE OIL MALE'
FEMALE = 'FRAGRANCE OIL FEMALE'
UNCATEGORIZED = 'UNCATEGORIZED'
CATEGORIES = (CHEMICALS, SCENT, LIQUID, KITS, ESSENTIAL, MALE, FEMALE, UNCATEGORIZED)

# Recognizable raw materials from the shop's inventory. A size alone does not
# identify a chemical. Finished products without a category can be reviewed.
CHEMICAL_NAMES = re.compile(
    r'\b(?:AOS|BETAINE|CARBOPOL|CARBOMER|CAUSTIC SODA|CFAS|CITRIC ACID|'
    r'CDEA|COCO DIETHANOLAMIDE|DPG|DIPROPYLENE GLYCOL|DMDM HYDANTOIN|EDTA|'
    r'ESTERQUAT|FABRIC SOFTENER PASTE|GLYCERIN(?:E)?|IPA|ISOPROPYL(?: ALCOHOL)?|'
    r'LABS|LABSA|MENTHOL CRYSTAL|MINERAL OIL|PHENOXYETHANOL|PREMIX ALCOHOL|'
    r'PROPYLENE GLYCOL|PG USP|SHEA BUTTER|SILICONE (?:EMULSION|OIL)|'
    r'SLES|SLS NEEDLES|SODA ASH|SODIUM (?:BENZOATE|BICARBONATE|METASILICATE|'
    r'PERCARBONATE|SULPHATE|SULFATE)|BAKING SODA|STPP|TALC|TERGITOL|NP-?10|SALT)\b'
)


def suggest_category(product):
    name = product.upper()
    if 'DIY KIT' in name:
        return KITS
    if 'LIQUID COLORANT' in name or 'COLORANT LIQUID' in name:
        return LIQUID
    if 'E.O.' in name or 'ESSENTIAL OIL' in name:
        return ESSENTIAL
    if any(label in name for label in ('P.O.', 'PERFUME OIL', 'FRAGRANCE OIL', 'PERFUME COLLECTION')):
        male = bool(re.search(r"\(M\)|\b(?:FOR MEN|MALE|MEN'S)\b", name))
        female = bool(re.search(r"\(W\)|\b(?:FOR WOMEN|FEMALE|WOMEN'S)\b", name))
        if male != female:
            return MALE if male else FEMALE
    if (name.endswith(' SCENT') or re.search(r'\bENCAP\b', name)
            or name.startswith('FLOWER GARDEN SCENT ') or 'HOUSEHOLD SCENT' in name):
        return SCENT
    return CHEMICALS if CHEMICAL_NAMES.search(name) else UNCATEGORIZED
