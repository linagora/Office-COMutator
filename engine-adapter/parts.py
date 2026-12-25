"""Récriture de quelques parties d'un DOCX."""

import io
import zipfile

CONTENT_TYPES = "[Content_Types].xml"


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


def as_docx(dotx):
    """Renvoie le DOCX de même contenu que ce DOTX : seul le type du corps les distingue."""
    with zipfile.ZipFile(io.BytesIO(dotx)) as archive:
        types = archive.read(CONTENT_TYPES)
    return with_parts(dotx, {CONTENT_TYPES: types.replace(b".template.main+xml", b".document.main+xml")})
