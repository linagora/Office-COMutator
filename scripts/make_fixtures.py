"""Génère les fixtures DOCX avec la seule bibliothèque standard.

Usage : python3 scripts/make_fixtures.py

- template.docx              : modèle du MVP, chaque repère présent trois fois dans le corps.
- template-limites.docx      : cas difficiles, un marqueur CAS-xxx par emplacement.
- template-emplacements.docx : un repère par emplacement et par mise en forme, sous un titre CAS-xxx.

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


def paragraph(*runs, style="", properties=""):
    if style:
        properties = f'<w:pStyle w:val="{style}"/>{properties}'
    properties = f"<w:pPr>{properties}</w:pPr>" if properties else ""
    return f"<w:p>{properties}{''.join(r if r.startswith('<') else run(r) for r in runs)}</w:p>"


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


def inserted(text, properties=""):
    return f'<w:ins w:id="1002" w:author="Demo" w:date="2026-01-01T00:00:00Z">{run(text, properties)}</w:ins>'


def deleted(text):
    return (
        '<w:del w:id="1004" w:author="Demo" w:date="2026-01-01T00:00:00Z"><w:r>'
        f'<w:delText xml:space="preserve">{text}</w:delText></w:r></w:del>'
    )


def control(content, properties="", number=1001):
    return (
        f'<w:sdt><w:sdtPr><w:tag w:val="nom"/><w:id w:val="{number}"/>{properties}</w:sdtPr>'
        f"<w:sdtContent>{content}</w:sdtContent></w:sdt>"
    )


def field(code, result):
    """Un champ tel que Word l'enregistre : son code, puis le dernier résultat calculé."""
    begin, separate, end = (f'<w:r><w:fldChar w:fldCharType="{kind}"/></w:r>' for kind in ("begin", "separate", "end"))
    return f'{begin}<w:r><w:instrText xml:space="preserve"> {code} </w:instrText></w:r>{separate}{result}{end}'


def link(content):
    return f'<w:hyperlink w:anchor="signet">{content}</w:hyperlink>'


def footnotes(text):
    separators = "".join(
        f'<w:footnote w:type="{kind}" w:id="{number}"><w:p><w:r><w:{kind}/></w:r></w:p></w:footnote>'
        for number, kind in enumerate(("separator", "continuationSeparator"))
    )
    return f'{separators}<w:footnote w:id="2">{paragraph(text)}</w:footnote>'


def bullets():
    level = '<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/></w:lvl>'
    return (
        f'<w:abstractNum w:abstractNumId="0">{level}</w:abstractNum>'
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
    )


BOLD, ITALIC, HIGHLIGHTED = "<w:b/>", "<w:i/>", '<w:highlight w:val="yellow"/>'
RICH = (
    '<w:rFonts w:ascii="Courier New" w:hAnsi="Courier New"/><w:strike/><w:color w:val="FF0000"/><w:sz w:val="40"/>'
    f'{HIGHLIGHTED}<w:u w:val="single"/>'
)
CENTERED = '<w:spacing w:before="240"/><w:ind w:left="720"/><w:jc w:val="center"/>'
LISTED = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
CHOICES = '<w:listItem w:displayText="un" w:value="1"/><w:listItem w:displayText="deux" w:value="2"/>'
MATH = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"'

# Contenu de chaque emplacement : @ y tient la place d'un repère du même nom, @1 et @2 celle de ses deux moitiés.
PLACES = {
    "titre": paragraph("@", style="Heading1"),
    "titre_milieu": paragraph("avant @ après", style="Heading1"),
    "debut": paragraph("@ après"),
    "milieu": paragraph("avant @ après"),
    "fin": paragraph("avant @"),
    "seul": paragraph("@"),
    "plusieurs": paragraph("avant @ puis @@ après"),
    "retrait": paragraph("avant @ après", properties=CENTERED),
    "liste": paragraph("avant @ après", properties=LISTED),
    "cellule": table([[paragraph("avant @"), paragraph("@")]], 4500),
    "gras": paragraph("avant ", run("@", BOLD), " après"),
    "mise_en_forme": paragraph("avant ", run("@", RICH), " après"),
    "mises_en_forme": paragraph("avant ", run("@1", BOLD), run("@2", ITALIC), " après"),
    "droite_a_gauche": paragraph("avant ", run("@", "<w:rtl/>"), " après"),
    # Word découpe ainsi un repère que son correcteur a souligné.
    "correcteur": paragraph(
        "avant @1", '<w:proofErr w:type="spellStart"/>', "@2", '<w:proofErr w:type="spellEnd"/>', " après"
    ),
    "signet": paragraph(
        "avant @1", '<w:bookmarkStart w:id="1" w:name="signet"/>', "@2", '<w:bookmarkEnd w:id="1"/>', " après"
    ),
    "saut_de_page": paragraph("avant ", "<w:r><w:t>@1</w:t><w:lastRenderedPageBreak/><w:t>@2</w:t></w:r>", " après"),
    "tabulation": paragraph("avant", "<w:r><w:tab/><w:t>@</w:t><w:br/></w:r>", "après"),
    # Le repère du modèle porte ici un caractère que Word trouve quand il cherche le caractère ordinaire.
    "trait-d-union": paragraph(
        "avant ", "<w:r><w:t>{{trait</w:t><w:noBreakHyphen/><w:t>d-union}}</w:t></w:r>", " après"
    ),
    "l'apostrophe": paragraph("avant {{l’apostrophe}} après"),
    "une espace": paragraph("avant {{une\u00a0espace}} après"),
    "lien": paragraph("avant ", link(run("@")), " après"),
    "bord_de_lien": paragraph("avant @1", link(run("@2 après"))),
    "champ": paragraph("avant ", field("AUTHOR", run("@")), " après"),
    "champ_simple": paragraph("avant ", f'<w:fldSimple w:instr=" AUTHOR ">{run("@")}</w:fldSimple>', " après"),
    "champ_au_milieu": paragraph("avant @1", field("AUTHOR", run("x")), "@2 après"),
    "code_de_champ": paragraph("avant ", field('QUOTE "@"', run("x")), " après"),
    "controle": paragraph("avant ", control(run("@"), number=1), " après"),
    "controle_partiel": paragraph("avant ", control(run("x @ y"), number=2), " après"),
    "controle_bloc": control(paragraph("@"), number=3),
    "controles_imbriques": paragraph(
        "avant ", control(run("x ") + control(run("@"), number=4) + run(" y"), number=5), " après"
    ),
    "bord_de_controle": paragraph("avant @1", control(run("@2 x"), number=6), " après"),
    "texte_brut": paragraph("avant ", control(run("@"), "<w:text/>", 7), " après"),
    "date": paragraph("avant ", control(run("@"), '<w:date><w:dateFormat w:val="dd/MM/yyyy"/></w:date>', 8), " après"),
    "liste_modifiable": paragraph("avant ", control(run("@"), f"<w:comboBox>{CHOICES}</w:comboBox>", 9), " après"),
    "liste_deroulante": paragraph(
        "avant ", control(run("@"), f"<w:dropDownList>{CHOICES}</w:dropDownList>", 10), " après"
    ),
    "texte_d_attente": paragraph("avant ", control(run("@"), "<w:showingPlcHdr/>", 11), " après"),
    "controle_verrouille": paragraph("avant ", control(run("@"), '<w:lock w:val="sdtContentLocked"/>', 12), " après"),
    "insertion": paragraph(inserted("avant @ après")),
    "suppression": paragraph("avant ", deleted("@"), " après"),
    "insertion_partielle": paragraph("avant @1", inserted("@2"), " après"),
    "insertion_surlignee": paragraph("avant ", inserted("@", HIGHLIGHTED), " après"),
    "suppression_au_milieu": paragraph("avant @1", deleted("XX"), "@2 après"),
    "texte_masque": paragraph("avant ", run("@", "<w:vanish/>"), " après"),
    "formule": paragraph("avant ", f"<m:oMath {MATH}><m:r><m:t>@</m:t></m:r></m:oMath>", " après"),
    "apres_formule": paragraph("avant ", f"<m:oMath {MATH}><m:r><m:t>x</m:t></m:r></m:oMath>", " puis @ après"),
    "zone_de_texte": text_box("@"),
    "dernier": paragraph("avant @"),
}


def fill(name, content):
    """Met en place le repère d'un emplacement, sous un titre qui permet de le retrouver."""
    marker = "{{%s}}" % name
    content = content.replace("@1", marker[:4]).replace("@2", marker[4:]).replace("@", marker)
    return paragraph(f"CAS-{name}") + content


def save(name, body, header="", footer="", footnote="", numbering=""):
    """Écrit un DOCX minimal et valide, avec des dates fixes."""
    optional = {
        "header": ("hdr", header and paragraph(header)),
        "footer": ("ftr", footer and paragraph(footer)),
        "footnotes": ("footnotes", footnote and footnotes(footnote)),
        "numbering": ("numbering", numbering),
    }
    extras = {
        kind: f"{XML}<w:{tag} {NAMESPACES}>{content}</w:{tag}>" for kind, (tag, content) in optional.items() if content
    }
    references = "".join(
        f'<w:{kind}Reference w:type="default" r:id="rId-{kind}"/>' for kind in ("header", "footer") if kind in extras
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
        + control(paragraph("CAS-CONTROLE {{nom}}"))
        + paragraph(inserted("CAS-REVISION {{nom}}"))
        + text_box("CAS-ZONE-TEXTE {{nom}}")
        + paragraph("CAS-SUPPRESSION ", deleted("{{nom}}"), " fin")
        + paragraph("CAS-COUPE {{n", deleted("XX"), "om}}")
        + paragraph("Fin des cas limites.", '<w:r><w:footnoteReference w:id="2"/></w:r>'),
        header="CAS-ENTETE {{nom}}",
        footer="CAS-PIED {{nom}}",
        footnote="CAS-NOTE {{nom}}",
    )
    save(
        "template-emplacements.docx",
        "".join(fill(name, content) for name, content in PLACES.items()),
        numbering=bullets(),
    )


if __name__ == "__main__":
    main()
