"""Génère les fixtures DOCX avec la seule bibliothèque standard.

Usage : python3 scripts/make_fixtures.py

- template.docx         : modèle du MVP, chaque repère présent trois fois dans le corps.
- template-limites.docx : cas difficiles, un marqueur CAS-xxx par emplacement.

Toutes les données sont fictives.
"""

import zipfile
from pathlib import Path

FIXTURES = Path(__file__).resolve().parent.parent / "fixtures"
XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
OOXML = "http://schemas.openxmlformats.org"
CONTENT = "application/vnd.openxmlformats-officedocument.wordprocessingml"
NAMESPACES = " ".join(
    f'xmlns:{prefix}="{uri}"'
    for prefix, uri in {
        "w": f"{OOXML}/wordprocessingml/2006/main",
        "r": f"{OOXML}/officeDocument/2006/relationships",
        "wp": f"{OOXML}/drawingml/2006/wordprocessingDrawing",
        "a": f"{OOXML}/drawingml/2006/main",
        "mc": f"{OOXML}/markup-compatibility/2006",
        "wps": "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
    }.items()
)

STYLES = f"""{XML}<w:styles {NAMESPACES}>
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:color w:val="1F3864"/><w:sz w:val="32"/></w:rPr></w:style>
<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>
<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>{"".join(f'<w:{side} w:val="single" w:sz="4" w:space="0" w:color="auto"/>' for side in ("top", "left", "bottom", "right", "insideH", "insideV"))}</w:tblBorders></w:tblPr></w:style>
</w:styles>"""


def run(text, properties=""):
    properties = f"<w:rPr>{properties}</w:rPr>" if properties else ""
    return f'<w:r>{properties}<w:t xml:space="preserve">{text}</w:t></w:r>'


def paragraph(*runs, style=""):
    style = f'<w:pPr><w:pStyle w:val="{style}"/></w:pPr>' if style else ""
    return f"<w:p>{style}{''.join(r if r.startswith('<') else run(r) for r in runs)}</w:p>"


def table(rows, width):
    columns = len(rows[0])
    grid = f'<w:gridCol w:w="{width}"/>' * columns
    body = "".join(
        "<w:tr>"
        + "".join(f'<w:tc><w:tcPr><w:tcW w:w="{width}" w:type="dxa"/></w:tcPr>{cell}</w:tc>' for cell in row)
        + "</w:tr>"
        for row in rows
    )
    return (
        f'<w:tbl><w:tblPr><w:tblStyle w:val="TableGrid"/><w:tblW w:w="{width * columns}" w:type="dxa"/></w:tblPr>'
        f"<w:tblGrid>{grid}</w:tblGrid>{body}</w:tbl>"
    )


def text_box(text):
    return (
        '<w:p><w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing>'
        '<wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="3600000" cy="720000"/>'
        '<wp:docPr id="1003" name="Zone de texte"/><wp:cNvGraphicFramePr/><a:graphic>'
        '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3600000" cy="720000"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></wps:spPr>'
        f"<wps:txbx><w:txbxContent>{paragraph(text)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
        "</a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>"
    )


def deleted(text):
    return (
        '<w:del w:id="1004" w:author="Demo" w:date="2026-01-01T00:00:00Z"><w:r>'
        f'<w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>'
    )


def footnotes(text):
    separators = "".join(
        f'<w:footnote w:type="{kind}" w:id="{number}"><w:p><w:r><w:{kind}/></w:r></w:p></w:footnote>'
        for number, kind in enumerate(("separator", "continuationSeparator"))
    )
    return f'{separators}<w:footnote w:id="2">{paragraph(text)}</w:footnote>'


def save(name, body, header="", footer="", footnote=""):
    """Écrit un DOCX minimal et valide, avec des dates fixes."""
    optional = {
        "header": ("hdr", header and paragraph(header)),
        "footer": ("ftr", footer and paragraph(footer)),
        "footnotes": ("footnotes", footnote and footnotes(footnote)),
    }
    extras = {
        kind: f"{XML}<w:{tag} {NAMESPACES}>{content}</w:{tag}>" for kind, (tag, content) in optional.items() if content
    }
    references = "".join(
        f'<w:{kind}Reference w:type="default" r:id="rId-{kind}"/>' for kind in extras if kind != "footnotes"
    )
    parts = {
        "[Content_Types].xml": f'{XML}<Types xmlns="{OOXML}/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f'<Override PartName="/word/document.xml" ContentType="{CONTENT}.document.main+xml"/>'
        f'<Override PartName="/word/styles.xml" ContentType="{CONTENT}.styles+xml"/>'
        + "".join(f'<Override PartName="/word/{kind}1.xml" ContentType="{CONTENT}.{kind}+xml"/>' for kind in extras)
        + "</Types>",
        "_rels/.rels": f'{XML}<Relationships xmlns="{OOXML}/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{OOXML}/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>',
        "word/_rels/document.xml.rels": f'{XML}<Relationships xmlns="{OOXML}/package/2006/relationships">'
        f'<Relationship Id="rId-styles" Type="{OOXML}/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        + "".join(
            f'<Relationship Id="rId-{kind}" Type="{OOXML}/officeDocument/2006/relationships/{kind}" Target="{kind}1.xml"/>'
            for kind in extras
        )
        + "</Relationships>",
        "word/styles.xml": STYLES,
        "word/document.xml": f"{XML}<w:document {NAMESPACES}><w:body>{body}<w:sectPr>{references}"
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1418" w:right="1418" w:bottom="1418" w:left="1418" w:header="709" w:footer="709" w:gutter="0"/>'
        "</w:sectPr></w:body></w:document>",
    }
    parts |= {f"word/{kind}1.xml": content for kind, content in extras.items()}
    with zipfile.ZipFile(FIXTURES / name, "w") as package:
        for path, content in parts.items():
            info = zipfile.ZipInfo(path, date_time=(2026, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            package.writestr(info, content.encode("utf-8"))
    print(FIXTURES / name)


def main():
    FIXTURES.mkdir(exist_ok=True)
    fields = (("Prénom", "prenom"), ("Nom", "nom"), ("Téléphone", "telephone"))
    save(
        "template.docx",
        paragraph("Compte rendu de consultation", style="Heading1")
        + paragraph("Clinique imaginaire, document de démonstration.")
        + paragraph("Patient : ", run("{{prenom}} {{nom}}", "<w:b/>"))
        + paragraph("Téléphone : {{telephone}}")
        + paragraph(
            "Nous avons reçu {{prenom}} {{nom}} en consultation. Pour toute question, nous appellerons le {{telephone}}."
        )
        + table([[paragraph(label), paragraph("{{%s}}" % field)] for label, field in fields], 4500)
        + paragraph("Document produit à partir de données fictives."),
    )
    nested = table([[paragraph("CAS-TABLEAU-IMBRIQUE {{nom}}")]], 6000) + paragraph("")
    save(
        "template-limites.docx",
        paragraph("Cas limites", style="Heading1")
        + paragraph("CAS-SIMPLE {{nom}}")
        + paragraph("CAS-RUNS ", run("{{n", "<w:b/>"), run("o", "<w:i/>"), run("m}}"))
        + paragraph("CAS-CASSE {{NOM}}")
        + table([[nested]], 9000)
        + '<w:sdt><w:sdtPr><w:tag w:val="nom"/><w:id w:val="1001"/></w:sdtPr><w:sdtContent>'
        + paragraph("CAS-CONTROLE {{nom}}")
        + "</w:sdtContent></w:sdt>"
        + '<w:p><w:ins w:id="1002" w:author="Demo" w:date="2026-01-01T00:00:00Z">'
        + run("CAS-REVISION {{nom}}")
        + "</w:ins></w:p>"
        + text_box("CAS-ZONE-TEXTE {{nom}}")
        + paragraph("CAS-SUPPRESSION ", deleted("{{nom}}"), " fin")
        + paragraph("CAS-COUPE {{n", deleted("XX"), "om}}")
        + paragraph("Fin des cas limites.", '<w:r><w:footnoteReference w:id="2"/></w:r>'),
        header="CAS-ENTETE {{nom}}",
        footer="CAS-PIED {{nom}}",
        footnote="CAS-NOTE {{nom}}",
    )


if __name__ == "__main__":
    main()
