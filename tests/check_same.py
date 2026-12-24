"""Vérifie que deux séries sont identiques : python3 tests/check_same.py DOSSIER_A DOSSIER_B

Seuls les dates, la durée d'édition et les identifiants que Word tire au hasard sont ignorés.
"""

import re
import sys
import zipfile
from pathlib import Path

VOLATILE = re.compile(
    rb' w(?:p?14)?:(?:rsid\w*|paraId|textId|anchorId|editId)="[0-9A-F]{8}"'
    rb'|<w:(?:nsid|tmpl) w:val="[0-9A-F]{8}"/>| w16cid:durableId="\d+"'
    rb"|<w:rsids>.*?</w:rsids>"
    rb"|<w1[45]:docId [^>]*/>"
    rb"|<dcterms:(?:created|modified)[ >].*?</dcterms:\w+>"
    rb"|<TotalTime>\d+</TotalTime>",
    re.S,
)


def content(path):
    with zipfile.ZipFile(path) as archive:
        return {name: VOLATILE.sub(b"", archive.read(name)) for name in archive.namelist()}


def main(*folders):
    first, second = ({path.name: content(path) for path in Path(folder).glob("*.docx")} for folder in folders)
    if not first or first.keys() != second.keys():
        sys.exit(f"ÉCHEC\nséries différentes : {sorted(first)} et {sorted(second)}")
    errors = [
        f"{name} : {part}"
        for name in sorted(first)
        for part in sorted(first[name].keys() | second[name].keys())
        if first[name].get(part) != second[name].get(part)
    ]
    if errors:
        sys.exit("ÉCHEC\n" + "\n".join(errors))
    print(f"{len(first)}/{len(first)} documents identiques entre {folders[0]} et {folders[1]}")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(*sys.argv[1:])
