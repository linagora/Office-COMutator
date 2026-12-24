"""Polices d'un PDF : celles qui manquent au moteur, et les caractères qu'il n'imprimerait pas comme Word."""

import json

from checks import Unsupported

# Polices de Word que le moteur remplace par une police libre de mêmes largeurs, à condition de lire exactement ce nom.
SAME_WIDTHS = {"Arial", "Arial Narrow", "Calibri", "Cambria", "Courier New", "Times New Roman"}
# Polices dont chaque code désigne un dessin, et non une lettre.
SYMBOL_FONTS = {"marlett", "mt extra", "symbol", "webdings", "wingdings", "wingdings 2", "wingdings 3"}
# Codes que le moteur sait dessiner sans elles.
DRAWN_WITHOUT_FONT = {"Symbol": {168, 183}, "Wingdings": {108, 110, 111, 113, 118, 119, 161, 167, 216, 252}}
# Caractères que Word imprime, et que les moteurs cachent même quand la police est installée.
HIDDEN_BY_ENGINE = set("\u00ad\u2028\u2029")
# De même pour deux symboles : celui de code 160, écrit comme une espace insécable, et ↑ dans la police Symbol.
HIDDEN_SYMBOLS = dict.fromkeys(SYMBOL_FONTS, {"\u00a0"}) | {"symbol": {"\u00a0", "\uf0ad"}}


def read_index(path):
    """Renvoie le nom, en minuscules, de chaque police que docbuilder a relevée dans son index."""
    _, _, fonts = path.read_text(encoding="utf-8-sig").partition('window["__fonts_infos"] = ')
    return {name.lower() for name, *_ in json.JSONDecoder().raw_decode(fonts)[0]}


def check_characters(printed, installed):
    """Contrôle les caractères à imprimer, donnés par police.

    Renvoie les polices qui manquent et que rien ne remplace avec les mêmes largeurs. Lève `Unsupported` si le moteur
    n'imprimerait pas les mêmes caractères que Word.
    """
    missing, undrawn = [], []
    for font, characters in printed.items():
        if hidden := (HIDDEN_BY_ENGINE | HIDDEN_SYMBOLS.get(font.lower(), set())) & set(characters):
            code = f"U+{ord(min(hidden)):04X}"
            raise Unsupported(f"PDF d'un texte en {font} qui contient {code}, que le moteur n'imprime pas")
        if font.lower() in installed:
            continue
        if not all(is_drawn(font, character) for character in characters):
            undrawn.append(font)
        if font not in SAME_WIDTHS:
            missing.append(font)
    # Le journal reste court, même pour un modèle hostile. Windows limite lui aussi un nom de police à 31 caractères.
    missing = sorted(font[:31] for font in missing)[:20]
    if undrawn:
        raise Unsupported(f"PDF d'un symbole dont la police manque au moteur, {undrawn[0]}", missing)
    return missing


def is_drawn(font, character):
    """Dit si le moteur dessine ce caractère comme Word, alors que la police est absente."""
    # Caractères sans dessin convenu, sauf les derniers : Euro-Office coupe à 16 bits, et U+1F600 devient U+F600.
    is_private = "\ue000" <= character <= "\uf0ff"
    # Word range les symboles à partir de U+F000, mais accepte aussi leur code seul, comme « ü » pour ✓ en Wingdings.
    is_symbol = is_private or font.lower() in SYMBOL_FONTS and character > " "
    return not is_symbol or ord(character) % 0xF000 in DRAWN_WITHOUT_FONT.get(font, ())
