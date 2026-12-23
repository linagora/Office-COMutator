"""Modèles que le service refuse : leur contenu ne reviendrait pas du moteur comme il revient de Word."""

import io
import zipfile

from damaged_docx import damaged

RUN = "<w:r><w:t>{{nom}}</w:t></w:r>"
REVISION = 'w:id="9" w:author="Demo" w:date="2026-01-01T00:00:00Z"'
CELL = f'<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p>{RUN}</w:p></w:tc>'
OPEN_TABLE = '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>'
RUBY = (
    '<w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="10"/>'
    '<w:hpsBaseText w:val="24"/><w:lid w:val="fr-FR"/></w:rubyPr>'
    f"<w:rt>{RUN}</w:rt><w:rubyBase>{RUN}</w:rubyBase></w:ruby>"
)


def control(content, properties=""):
    return f'<w:sdt><w:sdtPr><w:id w:val="9"/>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>'


def field(*code, attributes=""):
    """Un champ composé, dont le résultat enregistré est RUN. Son code peut contenir un autre champ."""
    pieces = (
        piece if piece.startswith("<") else f'<w:r><w:instrText xml:space="preserve">{piece}</w:instrText></w:r>'
        for piece in code
    )
    return (
        f'<w:r><w:fldChar w:fldCharType="begin"{attributes}/></w:r>{"".join(pieces)}'
        f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{RUN}<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def simple_field(code, attributes=""):
    return f'<w:fldSimple w:instr="{code}"{attributes}>{RUN}</w:fldSimple>'


# Motif du refus, et contenu à ajouter au corps.
BODIES = {
    "un balisage XML personnalisé": f'<w:p><w:customXml w:uri="urn:x" w:element="y">{RUN}</w:customXml></w:p>',
    "un déplacement suivi": f"<w:p><w:moveTo {REVISION}>{RUN}</w:moveTo></w:p>",
    "un guide phonétique": f"<w:p><w:r>{RUBY}</w:r></w:p>",
    "un sens d'écriture imposé": f'<w:p><w:bdo w:val="rtl">{RUN}</w:bdo></w:p>',
    "un trait d'union conditionnel": "<w:p><w:r><w:t>{{n</w:t><w:softHyphen/><w:t>om}}</w:t></w:r></w:p>",
    "une tabulation d'alignement": '<w:p><w:r><w:t>A</w:t><w:ptab w:relativeTo="margin" w:alignment="center"'
    f' w:leader="none"/></w:r>{RUN}</w:p>',
    "un numéro de page d'un ancien format": f"<w:p><w:r><w:pgNum/></w:r>{RUN}</w:p>",
    "une date d'un ancien format": f"<w:p><w:r><w:dayLong/></w:r>{RUN}</w:p>",
    "un groupe verrouillé": control(f"<w:p>{RUN}</w:p>", "<w:group/>"),
    "un contrôle de contenu lié à une propriété ou à des données XML": control(
        f"<w:p>{RUN}</w:p>", '<w:dataBinding w:xpath="/nom" w:storeItemID="{00000000-0000-0000-0000-000000000009}"/>'
    ),
    "un champ que Word met à jour à l'ouverture": f"<w:p>{field(' DATE ')}</w:p>",
    "un contrôle de contenu inséré ou supprimé en suivi des modifications": f"<w:p><w:del {REVISION}>"
    + control("<w:r><w:delText>{{nom}}</w:delText></w:r>")
    + "</w:del></w:p>",
    "un contrôle de contenu autour d'une ligne de tableau": f"{OPEN_TABLE}{control(f'<w:tr>{CELL}</w:tr>')}</w:tbl>",
    "un contrôle de contenu autour d'une cellule de tableau": f"{OPEN_TABLE}<w:tr>{control(CELL)}</w:tr></w:tbl>",
    "une ligne de tableau masquée": f"{OPEN_TABLE}<w:tr><w:trPr><w:hidden/></w:trPr>{CELL}</w:tr></w:tbl>",
    "une cellule de tableau insérée en suivi des modifications": f"{OPEN_TABLE}<w:tr>"
    + CELL.replace("</w:tcPr>", f"<w:cellIns {REVISION}/></w:tcPr>")
    + "</w:tr></w:tbl>",
    "une cellule de tableau supprimée en suivi des modifications": f"{OPEN_TABLE}<w:tr>"
    + CELL.replace("</w:tcPr>", f"<w:cellDel {REVISION}/></w:tcPr>")
    + "</w:tr></w:tbl>",
}
# Motif du refus, et réglage du document.
SETTINGS = {
    "le suivi des modifications activé": "<w:trackRevisions/>",
    "une protection contre les modifications": '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>',
    "le réglage qui met à jour tous les champs à l'ouverture": "<w:updateFields/>",
}


def with_body(template, content):
    """Ajoute un contenu à la fin du corps."""
    return damaged(
        template, "word/document.xml", lambda part: part.replace(b"<w:sectPr", content.encode() + b"<w:sectPr")
    )


def with_settings(template, content):
    """Ajoute à un DOCX qui n'en a pas la partie qui porte ses réglages."""
    kind = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
    relation = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
    for part, end, link in (
        ("[Content_Types].xml", b"</Types>", f'<Override PartName="/word/settings.xml" ContentType="{kind}"/>'),
        (
            "word/_rels/document.xml.rels",
            b"</Relationships>",
            f'<Relationship Id="settings" Type="{relation}" Target="settings.xml"/>',
        ),
    ):
        template = damaged(template, part, lambda xml, end=end, link=link: xml.replace(end, link.encode() + end))
    output = io.BytesIO(template)
    with zipfile.ZipFile(output, "a") as package:
        namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        package.writestr("word/settings.xml", f'<w:settings xmlns:w="{namespace}">{content}</w:settings>')
    return output.getvalue()


def unsupported_templates(template):
    """Renvoie {motif du refus: contenu}, à partir de template.docx."""
    return {reason: with_body(template, content) for reason, content in BODIES.items()} | {
        reason: with_settings(template, content) for reason, content in SETTINGS.items()
    }
