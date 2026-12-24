"""Récriture de quelques parties d'un DOCX."""

import io
import zipfile


def with_parts(docx, contents):
    """Renvoie le même DOCX, avec ces contenus : {partie: contenu}. Une partie qu'il n'a pas n'est pas ajoutée."""
    if not contents:
        return docx
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(docx)) as archive, zipfile.ZipFile(output, "w") as changed:
        for part in archive.infolist():
            content = contents[part.filename] if part.filename in contents else archive.read(part)
            changed.writestr(part.filename, content, part.compress_type)
    return output.getvalue()
