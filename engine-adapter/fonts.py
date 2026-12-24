"""Polices d'un PDF : celles qui manquent au moteur, et les caractères qu'il n'imprimerait pas comme Word."""

import json

from checks import Unsupported

# Polices de Word que le moteur remplace par une police libre de mêmes largeurs, à condition de lire exactement ce nom.
SAME_WIDTHS = {"Arial", "Arial Narrow", "Calibri", "Cambria", "Courier New", "Times New Roman"}
# Polices dont chaque code désigne un dessin, et non une lettre.
SYMBOL_FONTS = {"marlett", "mt extra", "symbol", "webdings", "wingdings", "wingdings 2", "wingdings 3"}
# Codes que le moteur sait dessiner sans elles.
DRAWN_WITHOUT_FONT = {"Symbol": {168, 183}, "Wingdings": {108, 110, 111, 113, 118, 119, 161, 167, 216, 252}}
# Dossier des polices ajoutées par le site. Les autres viennent du moteur.
SITE_FOLDER = "/usr/share/fonts/site/"
# Caractères que Word imprime, et que les moteurs cachent même quand la police est installée.
HIDDEN_BY_ENGINE = set("\u00ad\u2028\u2029")
# De même pour deux symboles : celui de code 160, écrit comme une espace insécable, et ↑ dans la police Symbol.
HIDDEN_SYMBOLS = dict.fromkeys(SYMBOL_FONTS, {"\u00a0"}) | {"symbol": {"\u00a0", "\uf0ad"}}


def read_index(path):
    """Renvoie un fichier de chaque police que docbuilder a relevée dans son index, d'après son nom en minuscules."""
    index = path.read_text(encoding="utf-8-sig")

    def read(variable):
        return json.JSONDecoder().raw_decode(index.partition(f'window["{variable}"] = ')[2])[0]

    files = read("__fonts_files")
    # Après le nom viennent, pour chaque style, le numéro du fichier et celui de la police dans ce fichier, ou -1.
    return {
        name.lower(): files[next(number for number in styles[::2] if number >= 0)]
        for name, *styles in read("__fonts_infos")
    }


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
        file = installed.get(font.lower(), "")
        if not all(is_drawn(font, file, character) for character in characters):
            undrawn.append(font)
        if not file and font not in SAME_WIDTHS:
            missing.append(font)
    # Le journal reste court, même pour un modèle hostile. Windows limite lui aussi un nom de police à 31 caractères.
    missing = sorted(font[:31] for font in missing)[:20]
    if undrawn:
        raise Unsupported(f"PDF d'un symbole en {undrawn[0]} que le moteur ne sait pas dessiner", missing)
    return missing


def is_drawn(font, file, character):
    """Dit si le moteur dessine ce caractère comme Word. Le fichier de la police vaut "" si elle est absente."""
    if file:
        # Le site répond des polices qu'il ajoute. Celles du moteur ont rarement ces caractères : il en prend une autre.
        return file.startswith(SITE_FOLDER) or not is_private(character)
    # Word range les symboles à partir de U+F000, mais accepte aussi leur code seul, comme « ü » pour ✓ en Wingdings.
    is_symbol = is_private(character) or font.lower() in SYMBOL_FONTS and character > " "
    return not is_symbol or ord(character) % 0xF000 in DRAWN_WITHOUT_FONT.get(font, ())


def is_private(character):
    """Dit si Unicode laisse à chaque police le dessin de ce caractère."""
    # Sauf pour les derniers : Euro-Office coupe à 16 bits, et U+1F600 devient U+F600.
    return "\ue000" <= character <= "\uf0ff"
