"""Polices et caractères d'un PDF : ce que le moteur n'imprimerait pas comme Word."""

import json

from checks import Unsupported

# Polices dont chaque code désigne un dessin, et non une lettre.
SYMBOL_FONTS = {"marlett", "mt extra", "symbol", "webdings", "wingdings", "wingdings 2", "wingdings 3"}
# Codes que le moteur sait dessiner sans elles.
DRAWN_WITHOUT_FONT = {"Symbol": {168, 183}, "Wingdings": {108, 110, 111, 113, 118, 119, 161, 167, 216, 252}}
# Caractères que Word imprime, et que les moteurs cachent.
HIDDEN_BY_ENGINE = set("\u00ad\u2028\u2029")


def read_index(path):
    """Renvoie le nom, en minuscules, de chaque police que docbuilder a relevée dans son index."""
    _, _, fonts = path.read_text(encoding="utf-8-sig").partition('window["__fonts_infos"] = ')
    return {name.lower() for name, *_ in json.JSONDecoder().raw_decode(fonts)[0]}


def check_characters(printed, installed):
    """Lève `Unsupported` si le moteur n'imprimerait pas comme Word ces caractères, donnés par police."""
    for font, characters in printed.items():
        if hidden := HIDDEN_BY_ENGINE & set(characters):
            raise Unsupported(f"PDF d'un texte qui contient U+{ord(min(hidden)):04X}, que le moteur n'imprime pas")
        if font.lower() not in installed and not all(is_drawn(font, character) for character in characters):
            raise Unsupported(f"PDF d'un symbole dont la police manque au moteur, {font}")


def is_drawn(font, character):
    """Dit si le moteur dessine ce caractère comme Word, alors que la police est absente."""
    if character.isspace():
        return True
    # Caractères sans dessin convenu, sauf les derniers : Euro-Office coupe à 16 bits, et U+1F600 devient U+F600.
    is_private = "\ue000" <= character <= "\uf0ff"
    # Word range les symboles à partir de U+F000, mais accepte aussi leur code seul, comme « ü » pour ✓ en Wingdings.
    is_symbol = is_private or font.lower() in SYMBOL_FONTS
    return not is_symbol or ord(character) % 0xF000 in DRAWN_WITHOUT_FONT.get(font, ())
