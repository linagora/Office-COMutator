"""Modèles que le service refuse : leur contenu ne reviendrait pas du moteur comme il revient de Word."""

import io
import posixpath
import re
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
# Dessin d'un ancien format.
SHAPE = '<w:pict><v:rect xmlns:v="urn:schemas-microsoft-com:vml" style="width:9pt;height:9pt"/></w:pict>'


def formula(content="<m:t>x</m:t>"):
    namespace = "http://schemas.openxmlformats.org/officeDocument/2006/math"
    return f'<m:oMath xmlns:m="{namespace}"><m:r>{content}</m:r></m:oMath>'


def text_box(content):
    """Le même dessin, avec des paragraphes dedans."""
    box = f"<v:textbox><w:txbxContent>{content}</w:txbxContent></v:textbox>"
    return SHAPE.replace("/></w:pict>", f">{box}</v:rect></w:pict>")


def versions(recent, old, prefix="w14", namespace="2010/wordml"):
    """Un contenu, et ce que Word enregistre à côté pour les logiciels qui n'en connaissent pas l'espace de noms."""
    return (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
        f'<mc:Choice xmlns:{prefix}="http://schemas.microsoft.com/office/word/{namespace}" Requires="{prefix}">'
        f"{recent}</mc:Choice><mc:Fallback>{old}</mc:Fallback></mc:AlternateContent>"
    )


# Résultat d'un champ de date, tel que Word l'a enregistré un autre jour.
OLD_DATE = '<w:r><w:rPr><w:color w:val="112233"/></w:rPr><w:t>12 mars 2024</w:t></w:r>'

# Tel que Word l'enregistre quand on le choisit dans le panneau de Windows.
EMOJI = versions(
    '<w16se:symEx w16se:font="Segoe UI Emoji" w16se:char="1F600"/>', "<w:t>😀</w:t>", "w16se", "2015/wordml/symex"
)


def control(content, properties=""):
    return f'<w:sdt><w:sdtPr><w:id w:val="9"/>{properties}</w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>'


# Ce qui fait d'un contrôle de contenu une case à cocher.
CHECK_BOX = '<w14:checkbox xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"/>'


def field(*code, attributes="", result=RUN):
    """Un champ composé. Son code peut contenir un autre champ."""
    pieces = (
        piece if piece.startswith("<") else f'<w:r><w:instrText xml:space="preserve">{piece}</w:instrText></w:r>'
        for piece in code
    )
    return (
        f'<w:r><w:fldChar w:fldCharType="begin"{attributes}/></w:r>{"".join(pieces)}'
        f'<w:r><w:fldChar w:fldCharType="separate"/></w:r>{result}<w:r><w:fldChar w:fldCharType="end"/></w:r>'
    )


def simple_field(code, attributes="", result=RUN):
    return f'<w:fldSimple w:instr="{code}"{attributes}>{result}</w:fldSimple>'


def in_font(name, capitals=""):
    return f'<w:rPr><w:rFonts w:ascii="{name}" w:hAnsi="{name}"/>{capitals}</w:rPr>'


def text_in(font, text="Bonjour", capitals=""):
    return f"<w:r>{in_font(font, capitals)}<w:t>{text}</w:t></w:r>"


def symbol(font, code, capitals=""):
    return f'<w:r><w:rPr>{capitals}</w:rPr><w:sym w:font="{font}" w:char="{code}"/></w:r>'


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
    "un champ que Word met à jour à l'ouverture": f"<w:p>{field(' SAVEDATE ')}</w:p>",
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
    "DOCVARIABLE": f"<w:p>{field(' DOCVARIABLE nom ')}</w:p>",
    "du texte en plusieurs versions, comme un emoji": f"<w:p><w:r>{EMOJI}</w:r></w:p>",
    "du texte dans un balisage étranger à Word": '<w:p xmlns:x="urn:x" mc:Ignorable="x" mc:ProcessContent="x:y">'
    f"<x:y>{RUN}</x:y></w:p>",
}
# Motif du refus, et réglage du document.
SETTINGS = {
    "le suivi des modifications activé": "<w:trackRevisions/>",
    "une protection contre les modifications": '<w:documentProtection w:edit="readOnly" w:enforcement="1"/>',
    "le réglage qui met à jour tous les champs à l'ouverture": "<w:updateFields/>",
}
# Préfixes XML du corps que les moteurs ne reconnaissent que sous leur nom habituel. Un SmartArt en a un de plus, `dgm`.
PREFIXES = ("w", "r", "wp", "a", "mc", "m", "v")
# Début des espaces de noms des dessins, puis de ceux d'une forme, d'un groupe et d'une zone de dessin.
DRAWINGML = "http://schemas.openxmlformats.org/drawingml/2006"
WORD_2010 = "http://schemas.microsoft.com/office/word/2010/wordprocessing"
SQUARE = 'cx="900000" cy="900000"'
# Zone de texte d'un dessin récent, puis d'un ancien format, avec « %s » à la place de ses paragraphes.
TEXT_SHAPE = (
    f'<wps:wsp xmlns:wps="{WORD_2010}Shape"><wps:cNvSpPr txBox="1"/>'
    f'<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {SQUARE}/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr>'
    "<wps:txbx><w:txbxContent>%s</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>"
)
OLD_SIZE = 'style="width:90pt;height:90pt"'
OLD_TEXT_SHAPE = f"<v:rect {OLD_SIZE}><v:textbox><w:txbxContent>%s</w:txbxContent></v:textbox></v:rect>"
# Étiquettes de graphique prises dans des cellules.
CELL_LABELS = (
    '<c:extLst><c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}"'
    ' xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"><c15:datalabelsRange/></c:ext></c:extLst>'
)


def drawing(namespace, content):
    """Un paragraphe avec un dessin récent : une forme, un groupe, une zone de dessin ou un graphique."""
    return (
        f'<w:p><w:r><w:drawing><wp:inline xmlns:wp="{DRAWINGML}/wordprocessingDrawing"><wp:extent {SQUARE}/>'
        f'<wp:docPr id="9" name="9"/><a:graphic xmlns:a="{DRAWINGML}/main"><a:graphicData uri="{namespace}">'
        f"{content}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>"
    )


def picture(link):
    """Un paragraphe avec une image. L'attribut `link` désigne son fichier."""
    namespace, relations = f"{DRAWINGML}/picture", "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    return drawing(
        namespace,
        f'<pic:pic xmlns:pic="{namespace}" xmlns:r="{relations}"><pic:nvPicPr><pic:cNvPr id="8" name="8"/>'
        f"<pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip {link}/><a:stretch><a:fillRect/></a:stretch>"
        f'</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext {SQUARE}/></a:xfrm><a:prstGeom prst="rect"/>'
        "</pic:spPr></pic:pic>",
    )


def old_picture(link):
    """La même image dans un ancien format."""
    relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    return old_drawing(f'<v:rect {OLD_SIZE}><v:imagedata xmlns:r="{relations}" {link}/></v:rect>')


def group(name, content):
    """Un groupe de dessins récents : « wgp », ou « grpSp » s'il est dans un autre."""
    frame = f'<a:off x="0" y="0"/><a:ext {SQUARE}/><a:chOff x="0" y="0"/><a:chExt {SQUARE}/>'
    return (
        f'<wpg:{name} xmlns:wpg="{WORD_2010}Group"><wpg:cNvPr id="8" name="8"/><wpg:cNvGrpSpPr/>'
        f"<wpg:grpSpPr><a:xfrm>{frame}</a:xfrm></wpg:grpSpPr>{content}</wpg:{name}>"
    )


def old_drawing(content):
    return f'<w:p><w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml">{content}</w:pict></w:r></w:p>'


# Contour d'un rectangle, tel que Word l'écrit.
OUTLINE = "-50 0 -50 21555 21600 21555 21600 0 -50 0"


def wrapped_drawing(wrap, outline):
    """Un dessin d'un ancien format, avec cet habillage et ce contour, à gauche d'un long texte."""
    shape = (
        '<v:rect style="position:absolute;margin-left:0;margin-top:0;width:380pt;height:400pt" '
        f'wrapcoords="{outline}"><w10:wrap xmlns:w10="urn:schemas-microsoft-com:office:word" type="{wrap}"/></v:rect>'
    )
    return f"{old_drawing(shape)}<w:p>{text_in('Arial', 'mot ' * 250)}</w:p>"


# Zones de texte, seules ou groupées, avec « %s » à la place de leurs paragraphes.
IN_GROUP = drawing(f"{WORD_2010}Group", group("wgp", TEXT_SHAPE))
TEXT_BOXES = {
    "zone seule": drawing(f"{WORD_2010}Shape", TEXT_SHAPE),
    "groupe": IN_GROUP,
    "groupe dans un groupe": drawing(f"{WORD_2010}Group", group("wgp", group("grpSp", TEXT_SHAPE))),
    "groupe dans une zone groupée": drawing(
        f"{WORD_2010}Group", group("wgp", TEXT_SHAPE % f"<w:p>{RUN}</w:p>{IN_GROUP}")
    ),
    "zone de dessin": drawing(
        f"{WORD_2010}Canvas", f'<wpc:wpc xmlns:wpc="{WORD_2010}Canvas"><wpc:bg/><wpc:whole/>{TEXT_SHAPE}</wpc:wpc>'
    ),
    "zone VML": old_drawing(OLD_TEXT_SHAPE),
    "groupe VML": old_drawing(f"<v:group {OLD_SIZE}>{OLD_TEXT_SHAPE}</v:group>"),
}
# Contenus que Word imprime autrement que les moteurs, par motif du refus.
RECALCULATED = "un champ que Word recalcule à l'impression"
HIDDEN = "un texte masqué"
UNPRINTABLE = {
    "une modification suivie": [
        f"<w:p><w:ins {REVISION}>{RUN}</w:ins></w:p>",
        f"<w:p><w:del {REVISION}><w:r><w:delText>supprimé</w:delText></w:r></w:del>{RUN}</w:p>",
        f"<w:p><w:pPr><w:rPr><w:del {REVISION}/></w:rPr></w:pPr>{RUN}</w:p>",
        f"<w:p><w:pPr><w:pPrChange {REVISION}><w:pPr/></w:pPrChange></w:pPr>{RUN}</w:p>",
    ],
    "un commentaire": [f'<w:p>{RUN}<w:r><w:commentReference w:id="9"/></w:r></w:p>'],
    HIDDEN: [
        f"<w:p>{RUN}<w:r><w:rPr><w:vanish/></w:rPr><w:t>masqué</w:t></w:r></w:p>",
        f"<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>{RUN}</w:p>",
    ],
    RECALCULATED: [
        f"<w:p>{content}</w:p>"
        for content in (
            field(" PAGE "),
            field(" RE", "F signet \\h "),
            field("signet"),
            simple_field("SEQ Figure \\* ARABIC"),
            field(" IF ", field("NUMPAGES"), ' = 1 "" "" '),
            field(" FORMDROPDOWN "),
        )
    ],
    f"{RECALCULATED}, comme DATE": [f"<w:p>{field(' date ', result=OLD_DATE)}</w:p>"],
    f"{RECALCULATED}, comme TIME": [f"<w:p>{simple_field('TIME', result=OLD_DATE)}</w:p>"],
}
# Dans un pied de page, Word recalcule aussi la plupart des champs dont il imprime ailleurs le résultat enregistré.
UNPRINTABLE_IN_FOOTER = [field(" TITLE "), simple_field("PAGE \\* CardText"), field(' PAGE \\# "000" ')]
# Contenus proches, que Word et les moteurs impriment de la même façon.
PRINTABLE = (
    f"<w:p>{field(' TITLE ')}{simple_field('IF 1 = 1 A B')}{field('=1+1')}{field(' FORMTEXT ')}</w:p>"
    '<w:p><w:r><w:rPr><w:vanish w:val="0"/><w:webHidden/></w:rPr><w:t>visible</w:t></w:r></w:p>'
)
PRINTABLE_IN_FOOTER = (
    f"<w:p>{field(' PAGE   \\* MERGEFORMAT ')}{simple_field('numpages \\* ROMAN')}</w:p>"
    f"<w:p>{field(' HYPERLINK &quot;http://exemple.invalid&quot; ')}</w:p>"
)


def with_body(template, content):
    """Ajoute un contenu à la fin du corps."""
    return damaged(
        template, "word/document.xml", lambda part: part.replace(b"<w:sectPr", content.encode() + b"<w:sectPr")
    )


def with_every_prefix(template):
    """Ajoute à template-limites.docx une formule et un dessin d'un ancien format, qui complètent PREFIXES."""
    return with_body(template, f"<w:p>{formula()}</w:p><w:p><w:r>{SHAPE}</w:r></w:p>")


def with_other_prefix(template, prefix, part="word/document.xml"):
    """Change un préfixe XML dans toute une partie, ce qui ne change rien pour Word."""
    pattern = rf"(?<=[</ ]){prefix}(?=:)|(?<=xmlns:){prefix}(?==)".encode()
    return damaged(template, part, lambda xml: re.sub(pattern, b"autre", xml))


def add_part(template, path, content_type, relations, relation, xml):
    """Ajoute une partie à un DOCX, avec son type et la relation qui y mène."""
    name = path.rpartition("/")[2].removesuffix(".xml")
    target = posixpath.relpath(path, posixpath.dirname(posixpath.dirname(relations)))
    for part, end, link in (
        ("[Content_Types].xml", b"</Types>", f'<Override PartName="/{path}" ContentType="{content_type}"/>'),
        (relations, b"</Relationships>", f'<Relationship Id="{name}" Type="{relation}" Target="{target}"/>'),
    ):
        template = damaged(template, part, lambda xml, end=end, link=link: xml.replace(end, link.encode() + end))
    return add_file(template, path, xml)


def add_file(template, path, content):
    output = io.BytesIO(template)
    with zipfile.ZipFile(output, "a") as package:
        package.writestr(path, content)
    return output.getvalue()


def with_part(template, kind, root, content):
    """Ajoute au texte d'un DOCX une partie d'un genre qu'il n'a pas, comme « settings »."""
    word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    return add_part(
        template,
        f"word/{kind}.xml",
        f"application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml",
        "word/_rels/document.xml.rels",
        f"http://schemas.openxmlformats.org/officeDocument/2006/relationships/{kind}",
        f'<w:{root} xmlns:w="{word}">{content}</w:{root}>',
    )


def drawing_paragraph(text, font="", settings="", capitals=""):
    """Un paragraphe d'un graphique ou d'un SmartArt, avec ses réglages, comme une puce."""
    run = f'<a:r><a:rPr lang="fr-FR"{capitals}>{font}</a:rPr><a:t>{text}</a:t></a:r>'
    return f"<a:p><a:pPr>{settings}</a:pPr>{run}</a:p>"


def with_smartart_text(template, paragraph):
    """Ajoute la partie où Word range le texte d'un SmartArt, sans le SmartArt."""
    text = f"<dgm:t><a:bodyPr/>{paragraph}</dgm:t>"
    return add_part(
        template,
        "word/diagrams/data.xml",
        "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
        "word/_rels/document.xml.rels",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData",
        f'<dgm:dataModel xmlns:dgm="{DRAWINGML}/diagram" xmlns:a="{DRAWINGML}/main">'
        f'<dgm:ptLst><dgm:pt modelId="1">{text}</dgm:pt></dgm:ptLst></dgm:dataModel>',
    )


def with_chart(template, workbook='<c:externalData r:id="workbook"/>', kind="pieChart", labels="", title=""):
    """Ajoute un graphique à une seule valeur, lié à un classeur."""
    schemas = "http://schemas.openxmlformats.org"
    relations, namespace = f"{schemas}/officeDocument/2006/relationships", f"{DRAWINGML}/chart"
    link = f'<Relationship Id="workbook" Type="{relations}/oleObject" Target="ventes.xlsx" TargetMode="External"/>'
    names = f'xmlns:c="{namespace}" xmlns:a="{DRAWINGML}/main" xmlns:r="{relations}"'
    values = '<c:{0}Lit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:{0}Lit>'
    return add_part(
        add_file(
            with_body(template, drawing(namespace, f'<c:chart {names} r:id="chart"/>')),
            "word/charts/_rels/chart.xml.rels",
            f'<Relationships xmlns="{schemas}/package/2006/relationships">{link}</Relationships>',
        ),
        "word/charts/chart.xml",
        "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
        "word/_rels/document.xml.rels",
        f"{relations}/chart",
        f"<c:chartSpace {names}><c:chart><c:title><c:tx><c:rich><a:bodyPr/>{title or drawing_paragraph('Ventes')}"
        f'</c:rich></c:tx></c:title><c:plotArea><c:{kind}><c:varyColors val="1"/>'
        f'<c:ser><c:idx val="0"/><c:order val="0"/><c:cat>{values.format("str")}</c:cat>'
        f"<c:val>{values.format('num')}</c:val>{labels}</c:ser></c:{kind}></c:plotArea></c:chart>"
        f"{workbook}</c:chartSpace>",
    )


def with_picture(template, content, link='r:embed="image"'):
    """Ajoute une image. Son nom ne dit pas son format : Word et les moteurs le lisent dans le fichier."""
    return add_part(
        with_body(template, picture(link)),
        "word/media/image",
        "image/png",
        "word/_rels/document.xml.rels",
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        content,
    )


def with_recent_chart(template):
    """Ajoute la seule partie d'un graphique que Word ne connaît que depuis 2016, comme une cascade."""
    schemas = "http://schemas.microsoft.com/office"
    return add_part(
        template,
        "word/charts/chartEx.xml",
        "application/vnd.ms-office.chartex+xml",
        "word/_rels/document.xml.rels",
        f"{schemas}/2014/relationships/chartEx",
        f'<cx:chartSpace xmlns:cx="{schemas}/drawing/2014/chartex"/>',
    )


# Titre, sujet, auteur et mots-clés d'un modèle, à lui donner par `with_properties`.
CORE_PROPERTIES = "Titre du dossier", "Sujet du dossier", "Autrice du dossier", "Mots du dossier"


def with_properties(template, title, subject, creator, keywords):
    """Ajoute des propriétés à un DOCX qui n'en a pas."""
    package = "http://schemas.openxmlformats.org/package/2006"
    return add_part(
        template,
        "docProps/core.xml",
        "application/vnd.openxmlformats-package.core-properties+xml",
        "_rels/.rels",
        f"{package}/relationships/metadata/core-properties",
        f'<cp:coreProperties xmlns:cp="{package}/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">'
        f"<dc:title>{title}</dc:title><dc:subject>{subject}</dc:subject><dc:creator>{creator}</dc:creator>"
        f"<cp:keywords>{keywords}</cp:keywords></cp:coreProperties>",
    )


def with_xml_data(template, data):
    """Ajoute des données XML à un DOCX, dans l'ordre de `data` : {numéro de partie: contenu}."""
    schemas = "http://schemas.openxmlformats.org"
    office = f"{schemas}/officeDocument/2006"
    for number, content in data.items():
        template = add_part(
            template,
            f"customXml/item{number}.xml",
            "application/xml",
            "word/_rels/document.xml.rels",
            f"{office}/relationships/customXml",
            content,
        )
        relations = f"customXml/_rels/item{number}.xml.rels"
        no_relation = f'<Relationships xmlns="{schemas}/package/2006/relationships"></Relationships>'
        template = add_part(
            add_file(template, relations, no_relation),
            f"customXml/itemProps{number}.xml",
            "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
            relations,
            f"{office}/relationships/customXmlProps",
            f'<ds:datastoreItem xmlns:ds="{office}/customXml"'
            f' ds:itemID="{{00000000-0000-4000-8000-{number:012}}}"><ds:schemaRefs>'
            f'<ds:schemaRef ds:uri="urn:schéma-{number}"/></ds:schemaRefs></ds:datastoreItem>',
        )
    return template


def with_settings(template, content):
    return with_part(template, "settings", "settings", content)


def with_compatibility_mode(template, mode):
    """Donne un mode de compatibilité à un DOCX sans réglages : 15 est celui de Word 2013 et des suivants."""
    setting = f'w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{mode}"'
    return with_settings(template, f"<w:compat><w:compatSetting {setting}/></w:compat>")


def with_header(template, content):
    """Ajoute un en-tête à un DOCX qui n'en a pas."""
    return with_margin(template, "header", "hdr", content)


def with_footer(template, content):
    """Ajoute un pied de page à un DOCX qui n'en a pas."""
    return with_margin(template, "footer", "ftr", content)


def with_margin(template, kind, root, content):
    relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    section = f'<w:sectPr><w:{kind}Reference xmlns:r="{relations}" w:type="default" r:id="{kind}"/>'.encode()
    template = damaged(template, "word/document.xml", lambda part: part.replace(b"<w:sectPr>", section))
    return with_part(template, kind, root, content)


def with_note(template, content):
    """Ajoute une note de bas de page à un DOCX qui n'en a pas."""
    template = with_body(template, '<w:p><w:r><w:footnoteReference w:id="1"/></w:r></w:p>')
    return with_part(template, "footnotes", "footnotes", f'<w:footnote w:id="1">{content}</w:footnote>')


def with_text_box(template, content):
    return with_body(template, f"<w:p><w:r>{text_box(content)}</w:r></w:p>")


# Endroits où un champ peut se trouver.
FIELD_PLACES = {
    "corps": with_body,
    "zone de texte": with_text_box,
    "note": with_note,
    "en-tête": with_header,
    "pied de page": with_footer,
}
# Un champ de chaque sorte. FILLIN n'y est pas, car Word ouvrirait une fenêtre. « ici » est un signet.
FIELDS = (
    *("= 1 + 1", "ADDRESSBLOCK", "ADVANCE \\d 0", "ASK question x", "AUTHOR", "AUTOTEXT absent", "AUTOTEXTLIST a"),
    *("BIBLIOGRAPHY", "CITATION x", "COMMENTS", "COMPARE a = a", "CREATEDATE", "DATABASE \\d C:\\\\absent.mdb"),
    *("DOCPROPERTY Title", "DOCVARIABLE a", "EDITTIME", "EQ \\f(1,2)", "FILENAME", "FILESIZE", "FORMCHECKBOX"),
    *("FORMDROPDOWN", "FORMTEXT", "GOTOBUTTON a b", "GREETINGLINE", "HYPERLINK http://localhost/", "IF 1 = 1 a b"),
    *("INCLUDEPICTURE C:\\\\absent.png", "INCLUDETEXT C:\\\\absent.docx", "INDEX", "INFO Title", "KEYWORDS"),
    *("LASTSAVEDBY", "LINK Excel.Sheet.12 C:\\\\absent.xlsx a", "LISTNUM", "MACROBUTTON a b", "MERGEFIELD Nom"),
    *("MERGEREC", "MERGESEQ", "NEXT", "NOTEREF ici", "NUMCHARS", "NUMPAGES", "NUMWORDS", "PAGE", "PAGEREF ici"),
    *("QUOTE a", "REF ici", "REVNUM", "SECTION", "SECTIONPAGES", "SEQ Figure", "SET signet a", "STYLEREF 1"),
    *("SUBJECT", "SYMBOL 65", "TEMPLATE", "TITLE", "TOA \\c 1", "TOC \\o 1-3", "USERADDRESS", "USERINITIALS"),
    "USERNAME",
)
# À part des autres : dans un document qui en a une, Word recalcule aussi IF, même en l'ouvrant.
DATES = ("DATE", "PRINTDATE", "SAVEDATE", "TIME")


def with_style(template, kind, name, content):
    """Ajoute un style : « paragraph », « character » ou « table »."""
    end = b"</w:styles>"
    style = f'<w:style w:type="{kind}" w:styleId="{name}"><w:name w:val="{name}"/>{content}</w:style>'.encode()
    return damaged(template, "word/styles.xml", lambda part: part.replace(end, style + end))


def with_table(template, *rows):
    """Ajoute un tableau d'une colonne, dont le style met la première ligne en majuscules."""
    title = '<w:tblStylePr w:type="firstRow"><w:rPr><w:caps/></w:rPr></w:tblStylePr>'
    table = OPEN_TABLE.replace("<w:tblPr/>", '<w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1"/></w:tblPr>')
    cells = "".join(f"<w:tr>{CELL.replace(RUN, content)}</w:tr>" for content in rows)
    return with_body(with_style(template, "table", "T", title), f"{table}{cells}</w:tbl>")


def with_list(template, level, content, style="", mark=""):
    """Ajoute à un DOCX sans liste un paragraphe précédé d'une puce ou d'un numéro."""
    definition = f'<w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0">{level}</w:lvl></w:abstractNum>'
    numbering = f'{definition}<w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>'
    template = with_part(template, "numbering", "numbering", numbering)
    in_list = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
    return with_body(template, f"<w:p><w:pPr>{style}{in_list}{mark}</w:pPr>{content}</w:p>")


def with_bullet(template, font, bullet, capitals="", mark=""):
    level = f'<w:numFmt w:val="bullet"/><w:lvlText w:val="{bullet}"/>{in_font(font, capitals)}'
    return with_list(template, level, RUN, mark=mark)


def with_number(template, *fonts):
    """Ajoute à un DOCX sans liste un paragraphe numéroté, avec un signet, comme un titre cité dans un sommaire.

    Les polices sont celles du style, puis de la marque de paragraphe, puis de la liste. Les dernières peuvent manquer.
    """
    of_style, of_mark, of_list = [*map(in_font, fonts), "", ""][:3]
    template = with_style(template, "paragraph", "N", of_style)
    title = f'<w:bookmarkStart w:id="9" w:name="_Toc9"/>{text_in("Arial")}<w:bookmarkEnd w:id="9"/>'
    level = f'<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>{of_list}'
    return with_list(template, level, title, '<w:pStyle w:val="N"/>', of_mark)


def unsupported_templates(template):
    """Renvoie {motif du refus: contenu}, à partir de template.docx."""
    return {reason: with_body(template, content) for reason, content in BODIES.items()} | {
        reason: with_settings(template, content) for reason, content in SETTINGS.items()
    }


def unprintable_templates(template):
    """Donne des paires (motif du refus, contenu), à partir de template.docx."""
    for reason, bodies in UNPRINTABLE.items():
        for body in bodies:
            yield reason, with_body(template, body)
    for content in UNPRINTABLE_IN_FOOTER:
        yield RECALCULATED, with_footer(template, f"<w:p>{content}</w:p>")
    yield HIDDEN, with_style(template, "character", "M", "<w:rPr><w:vanish/></w:rPr>")
    yield "un graphique", with_chart(template)


def printable_template(template):
    """Renvoie un modèle dont les champs et les textes s'impriment dans les moteurs comme dans Word."""
    return with_footer(with_body(template, PRINTABLE), PRINTABLE_IN_FOOTER)
