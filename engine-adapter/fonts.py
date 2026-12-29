"""Polices d'un PDF : celles qui manquent au moteur, et les caractères qu'il ne dessinerait pas comme Word."""

import json

from checks import Unsupported

# Polices de Word que le moteur remplace par une police libre de mêmes largeurs, à condition de lire exactement ce nom.
SAME_WIDTHS = {"Arial", "Arial Narrow", "Calibri", "Cambria", "Courier New", "Times New Roman"}
# Polices dont chaque code désigne un dessin, et non une lettre.
SYMBOL_FONTS = {"marlett", "mt extra", "symbol", "webdings", "wingdings", "wingdings 2", "wingdings 3"}
# Dossiers des polices ajoutées par le site et de celles du projet Wine. Les autres viennent du moteur.
SITE_FOLDER, WINE_FOLDER = "/usr/share/fonts/site/", "/usr/share/fonts/wine/"
# Codes où Wine donne le même symbole que Word, avec la même largeur. docs/findings.md dit ce qui écarte les autres.
DRAWN_BY_WINE = {
    "symbol": {*range(32, 127), *range(161, 230), 241, 242} - {110, 162},
    "webdings": {*range(48, 55)},
    "wingdings": {32, 108, 167, 168, 252, 254}.union(
        range(110, 120), range(158, 166), range(183, 195), range(215, 219), range(223, 227), range(231, 235)
    ),
}
# Caractères que Word dessine, et que les moteurs cachent même quand la police est installée.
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
    """Contrôle les caractères à dessiner, donnés par paires : une police, qui peut revenir, et ses caractères.

    Renvoie les polices qui manquent et que rien ne remplace avec les mêmes largeurs. Lève `Unsupported` si le moteur
    ne dessinerait pas les mêmes caractères que Word.
    """
    missing, undrawn = set(), []
    for font, characters in printed:
        name = font.lower()
        if hidden := (HIDDEN_BY_ENGINE | HIDDEN_SYMBOLS.get(name, set())) & set(characters):
            code = f"U+{ord(min(hidden)):04X}"
            raise Unsupported(f"PDF d'un texte en {font} qui contient {code}, que le moteur ne dessine pas")
        file = installed.get(name, "")
        # Une tabulation ou une fin de ligne ne se dessine pas.
        lacking = [character for character in characters if character >= " " and not is_drawn(name, file, character)]
        if any(is_symbol(name, character) for character in lacking):
            undrawn.append(font)
        if lacking and font not in SAME_WIDTHS:
            # Windows aussi limite un nom de police à 31 caractères.
            missing.add(font[:31])
    # Le journal reste court, même pour un modèle hostile.
    missing = sorted(missing)[:20]
    if undrawn:
        raise Unsupported(f"PDF d'un symbole en {undrawn[0]} que le moteur ne sait pas dessiner", missing)
    return missing


def is_drawn(name, file, character):
    """Dit si cette police, dont le fichier vaut "" si elle manque, dessine ce caractère comme Word."""
    if file.startswith(WINE_FOLDER):
        return symbol_code(character) in DRAWN_BY_WINE[name]
    # Le site répond des polices qu'il ajoute. Celles du moteur ont rarement ces caractères : il en prend une autre.
    return file.startswith(SITE_FOLDER) or bool(file) and not is_private(character)


def symbol_code(character):
    """Word range les symboles à partir de U+F000, mais accepte aussi leur code seul, comme « ü » pour ✓."""
    return ord(character) - 0xF000 if character >= "\uf000" else ord(character)


def is_symbol(name, character):
    return is_private(character) or name in SYMBOL_FONTS and character != " "


def is_private(character):
    """Dit si Unicode laisse à chaque police le dessin de ce caractère."""
    # Sauf pour les derniers : Euro-Office coupe à 16 bits, et U+1F600 devient U+F600.
    return "\ue000" <= character <= "\uf0ff"
