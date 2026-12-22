"""Pilote le docbuilder livré avec ONLYOFFICE Docs Community et avec Euro-Office.

Bibliothèque standard uniquement. Un processus docbuilder par document, sans serveur
ni réseau. Les valeurs passent par un script temporaire privé : elles n'apparaissent
ni dans la ligne de commande, ni dans les messages d'erreur.
"""

import json
import re
import shutil
import subprocess
import tempfile
from pathlib import Path

DOCBUILDER = "/opt/engine/server/FileConverter/bin/docbuilder"
TIMEOUT_SECONDS = 60

# Sur une seule ligne : docbuilder lit son script ligne par ligne.
REPLACE_ALL = (
    "var found = replacements.map(function (r) {"
    " var document = Api.GetDocument(); var count = document.Search(r[0], true).length;"
    ' if (count > 0) { document.SearchAndReplace({"searchString": r[0], "replaceString": r[1], "matchCase": true}); }'
    " return count; });"
    ' console.log("COMUTATOR:" + JSON.stringify(found));'
)


class EngineError(Exception):
    """Échec du moteur. Le message ne contient jamais de valeur remplacée."""


def render(template, output, replacements):
    """Copie `template` vers `output` en remplaçant toutes les occurrences.

    `replacements` est une liste de couples (texte cherché, texte de remplacement),
    appliqués dans l'ordre. Renvoie le nombre d'occurrences trouvées pour chacun.
    """
    template, output = Path(template), Path(output)
    if not template.is_file():
        raise EngineError("modèle introuvable")

    with tempfile.TemporaryDirectory(prefix="comutator-") as workdir:
        source, target, script = (Path(workdir, name) for name in ("source.docx", "target.docx", "job.docbuilder"))
        shutil.copyfile(template, source)
        # json.dumps produit de l'ASCII échappé : une valeur ne peut pas sortir de sa chaîne.
        script.write_text(
            f'builder.OpenFile({json.dumps(str(source))}, "");\n'
            f"var replacements = {json.dumps(replacements)};\n"
            f"{REPLACE_ALL}\n"
            f'builder.SaveFile("docx", {json.dumps(str(target))});\n'
            "builder.CloseFile();\n",
            encoding="ascii",
        )
        try:
            result = subprocess.run(
                [DOCBUILDER, script],
                cwd=workdir,
                stdout=subprocess.PIPE,
                stderr=subprocess.STDOUT,
                timeout=TIMEOUT_SECONDS,
            )
        except subprocess.TimeoutExpired:
            raise EngineError(f"moteur interrompu après {TIMEOUT_SECONDS} s") from None

        found = re.search(rb"COMUTATOR:(\[[\d,]*\])", result.stdout)
        if result.returncode != 0 or not found or not target.is_file():
            code = re.search(rb"error \((\d+)\)", result.stdout)
            detail = f", erreur {code[1].decode()}" if code else ""
            raise EngineError(f"échec du moteur (code de sortie {result.returncode}{detail})")

        output.parent.mkdir(parents=True, exist_ok=True)
        shutil.copyfile(target, output)
        return json.loads(found[1])
