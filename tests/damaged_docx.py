"""Modèles abîmés, pour comparer le service à Word."""

import io
import warnings
import zipfile
import zlib


def damaged(docx, name, change=lambda content: None):
    """Récrit un DOCX en changeant une partie. Sans changement donné, la partie est retirée."""
    output = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(docx)) as source, zipfile.ZipFile(output, "w") as target:
        for part in source.namelist():
            content = change(source.read(part)) if part == name else source.read(part)
            if content is not None:
                target.writestr(part, content)
    return output.getvalue()


def with_zeros(docx, *sizes, announced=None, summed=None, compression=zipfile.ZIP_DEFLATED):
    """Ajoute à un DOCX des parties pleines de zéros, qui se compressent presque entièrement.

    Avec `announced`, l'archive leur donne cette taille. Avec `summed`, leur somme de contrôle s'arrête à cette taille.
    """
    output = io.BytesIO(docx)
    with zipfile.ZipFile(output, "a", compression) as package:
        for number, size in enumerate(sizes):
            package.writestr(f"word/media/{number}.png", bytes(size))
            part = package.getinfo(f"word/media/{number}.png")
            part.file_size, part.CRC = announced or size, zlib.crc32(bytes(summed or size))
    return output.getvalue()


def with_second_body(docx, name):
    """Ajoute à un DOCX une autre version du corps, sous un nom que les moteurs confondent avec celui de la première."""
    output = io.BytesIO(docx)
    # Python avertit quand les deux noms sont identiques.
    with zipfile.ZipFile(output, "a") as package, warnings.catch_warnings(action="ignore"):
        package.writestr(name, package.read("word/document.xml").replace(b"Compte rendu", b"Autre texte"))
    return output.getvalue()


def with_doctype(part, title=b"Compte rendu"):
    """Ajoute à une partie une DTD, dont une entité donne le titre du modèle."""
    return part.replace(title, b"&titre;").replace(b"?>", b'?><!DOCTYPE x [<!ENTITY titre "%b">]>' % title, 1)


def corrupted_bytes(docx):
    """Quelques octets compressés du corps, et leur version abîmée."""
    with zipfile.ZipFile(io.BytesIO(docx)) as archive:
        part = archive.getinfo("word/document.xml")
    middle = part.header_offset + 30 + len(part.filename) + part.compress_size // 2
    original = docx[middle : middle + 8]
    return original, bytes(byte ^ 0xFF for byte in original)


def workbook():
    """Un classeur minimal, avec un graphique : une archive valide, mais pas un document Word."""
    relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    package = "http://schemas.openxmlformats.org/package/2006"
    kind = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w") as target:
        for name, content in {
            "[Content_Types].xml": f'<Types xmlns="{package}/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{kind}.sheet.main+xml"/>'
            f'<Override PartName="/xl/sheet1.xml" ContentType="{kind}.worksheet+xml"/></Types>',
            "_rels/.rels": f'<Relationships xmlns="{package}/relationships">'
            f'<Relationship Id="r1" Type="{relations}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
            "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{package}/relationships">'
            f'<Relationship Id="r1" Type="{relations}/worksheet" Target="sheet1.xml"/>'
            f'<Relationship Id="r2" Type="{relations}/chart" Target="chart1.xml"/></Relationships>',
            "xl/workbook.xml": f'<workbook xmlns="{main}" xmlns:r="{relations}">'
            '<sheets><sheet name="A" sheetId="1" r:id="r1"/></sheets></workbook>',
            "xl/sheet1.xml": f'<worksheet xmlns="{main}"><sheetData/></worksheet>',
            "xl/chart1.xml": '<chartSpace xmlns="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
        }.items():
            target.writestr(name, content)
    return output.getvalue()


def as_kind(docx, kind):
    """Fait d'un DOCX un « dotx », un « docm » ou un « dotm », qui n'en diffère que par le type du corps."""
    usual = b"vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
    other = {
        "dotx": usual.replace(b"document.main", b"template.main"),
        "docm": b"vnd.ms-word.document.macroEnabled.main+xml",
        "dotm": b"vnd.ms-word.template.macroEnabledTemplate.main+xml",
    }[kind]
    return damaged(docx, "[Content_Types].xml", lambda part: part.replace(usual, other))


def damaged_templates(template, hard_cases):
    """Renvoie {cas: contenu}, à partir de template.docx et de template-limites.docx."""

    def half(part):
        return part[: len(part) // 2]

    return {
        "vide": b"",
        "pas un DOCX": b"pas un zip",
        "fichier tronqué": half(template),
        "types absents": damaged(template, "[Content_Types].xml"),
        "classeur": workbook(),
        "contenu d'un modèle DOTX": as_kind(template, "dotx"),
        "corps absent": damaged(template, "word/document.xml"),
        "corps tronqué": damaged(template, "word/document.xml", half),
        "styles tronqués": damaged(template, "word/styles.xml", half),
        "octets abîmés": template.replace(*corrupted_bytes(template)),
        "en-tête absent": damaged(hard_cases, "word/header1.xml"),
        "pied de page absent": damaged(hard_cases, "word/footer1.xml"),
        "notes de bas de page absentes": damaged(hard_cases, "word/footnotes1.xml"),
        "notes de fin absentes": damaged(
            hard_cases, "word/document.xml", lambda part: part.replace(b"footnoteReference", b"endnoteReference")
        ),
        "relations absentes": damaged(hard_cases, "word/_rels/document.xml.rels"),
        **{
            f"corps en double, {name}": with_second_body(template, name)
            for name in ("word/document.xml", "Word/Document.xml", "word\\document.xml", "/word//x/../document.xml")
        },
        "DTD du corps": damaged(template, "word/document.xml", with_doctype),
        "DTD des styles": damaged(template, "word/styles.xml", with_doctype),
    }
