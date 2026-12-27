/* Exécuté par docbuilder tant qu'un document est ouvert : attend dans un dossier les commandes de l'adaptateur
   moteur, des fichiers numérotés, et répond sur la sortie standard. Sans dossier, ne fait que relever les
   caractères du document. docbuilder lit son script ligne par ligne : l'adaptateur moteur réunit donc ce
   fichier en une seule ligne. Pas de commentaire « // » ici, et un point-virgule après chaque instruction. */
(function (symbolFonts, folder, dates, notInDates, isNew) {
  const doc = Api.GetDocument();
  const pause = new Int32Array(new SharedArrayBuffer(4));
  const answer = (value) => console.log("COMUTATOR:" + JSON.stringify(value));
  /* Search et SearchAndReplace interprètent « ^ », sauf s'il est doublé. */
  const literal = (text) => text.replace(/\^/g, "^^");

  /* Dans une case à cocher, les moteurs prennent ☐, ☑, ○ et ◉ en Segoe UI Symbol dans une police à eux. L'image ne l'a
     pas : ils imprimeraient un autre signe. Sans la fonction qui le décide, ils les dessinent comme partout ailleurs.
     Elle n'est pas documentée, et ONLYOFFICE en change le nom : on la reconnaît donc à son code. */
  for (const [name, content] of Object.entries(AscCommon)) {
    if (typeof content === "function" && String(content).includes("Segoe UI Symbol")) {
      AscCommon[name] = () => false;
    }
  }

  /* native.GetFileString n'est pas documentée : elle rend les octets du fichier, ou rien s'il n'existe pas. */
  const read = (path) => {
    const bytes = native.GetFileString(path);
    return bytes && Array.from(bytes, (byte) => String.fromCharCode(byte)).join("");
  };

  /* D'un lien, le moteur ne donne que les morceaux de texte : rien pour un signet ou un contrôle de contenu. */
  const elements = (parent) => Array.from({length: parent.GetElementsCount()}, (_, i) => parent.GetElement(i))
    .filter(Boolean);

  /* Paragraphes du corps, dans l'ordre, avec ceux des tableaux et des contrôles de contenu, sans zones de texte ni
     notes. */
  function* bodyParagraphs(content) {
    for (const element of elements(content)) {
      const type = element.GetClassType();
      if (type === "paragraph") {
        yield element;
      } else if (type === "blockLvlSdt") {
        yield* bodyParagraphs(element.GetContent());
      } else if (type === "table") {
        for (let r = 0; r < element.GetRowsCount(); r++) {
          const row = element.GetRow(r);
          for (let c = 0; c < row.GetCellsCount(); c++) {
            yield* bodyParagraphs(row.GetCell(c).GetContent());
          }
        }
      }
    }
  }

  /* Texte du corps ou d'un paragraphe, avec les mêmes caractères de fin de paragraphe, de cellule et de ligne que dans
     Word. */
  const wordText = (content) => content.GetText({
    Numbering: false, Math: false, ParaSeparator: "\r", TableCellSeparator: "\u0007", TableRowSeparator: "\u0007",
    NewLineSeparator: "\v", TabSymbol: "\t"
  });
  const bodyText = () => wordText(doc);

  /* Le GetText d'Euro-Office coupe à 16 bits le code d'un caractère qui en a plus, comme un emoji. */
  const sixteenBits = (text) => text
    .replace(/[\u{10000}-\u{10ffff}]/gu, (one) => String.fromCharCode(one.codePointAt(0)));

  /* Texte d'un élément de paragraphe, avec « \n » aux deux bords d'un lien ou d'un contrôle de contenu. */
  const textOf = (element) => {
    switch (element.GetClassType()) {
      case "run":
        return element.GetText();
      case "hyperlink":
      case "inlineLvlSdt":
        return `\n${elements(element).map(textOf).join("")}\n`;
      case "unsupported": /* Un signet. */
        return "";
      default:
        return element.GetText ? `\n${element.GetText()}\n` : "\n";
    }
  };

  /* Dit si un élément de paragraphe est une formule, ou un contrôle de contenu qui en contient une. */
  const hasFormula = (element) => element.GetClassType() === "math"
    || Boolean(element.GetElementsCount) && elements(element).some(hasFormula);

  /* Contrôles de contenu en ligne qui contiennent un repère, y compris l'un dans l'autre. */
  const controlsAround = (parent, count) => elements(parent)
    .filter((element) => /Sdt|Form/.test(element.GetClassType()) && count(textOf(element)))
    .flatMap((control) => [control, ...(control.GetElementsCount ? controlsAround(control, count) : [])]);

  /* Une liste et une date n'ont pas de ToJSON. IsEditable distingue la liste où l'on peut aussi écrire. */
  const isFilledFromList = (control) => {
    if (!control.ToJSON) {
      return control.IsEditable && !control.IsEditable();
    }
    const {dropDownList, showingPlcHdr} = JSON.parse(control.ToJSON()).sdtPr;
    return dropDownList || showingPlcHdr;
  };

  /* Morceaux de texte d'une même mise en forme, y compris dans un lien ou un contrôle de contenu. */
  const runsOf = (piece) => piece.type === "run" ? [piece] : (piece.content || []).flatMap(runsOf);

  /* Dit si une partie du repère a été insérée ou supprimée en suivi des modifications. */
  const isRevised = (runs) => runs.some((run) => run.reviewType !== "common");

  /* Dit pourquoi Word donnerait un autre document que le moteur, ou rien si les deux font de même. */
  const obstacle = (found, count, paragraphs, reusesText) => {
    const several = paragraphs.length > 1;
    const empty = !several && !paragraphs[0];
    const places = new Map();
    let readable = 0;
    for (const range of found) {
      const paragraph = range.GetParagraph(0);
      places.set(paragraph.GetInternalId(), paragraph);
      if (JSON.parse(range.GetTextPr().ToJSON()).vanish !== false) {
        return "un repère est masqué";
      }
      let runs;
      try {
        runs = runsOf(JSON.parse(range.ToJSON()));
      } catch (error) { /* Les moteurs ne savent pas décrire une plage qui commence au bout d'un champ. */
        return "un repère suit immédiatement un champ, ou suit une formule placée dans un champ";
      }
      if (reusesText && (runs.length !== 1 || isRevised(runs))) {
        return "la valeur reprend un repère qui a plusieurs mises en forme, ou qui porte une révision";
      }
      if (isRevised(runs) && runs[0].rPr.highlight) {
        return "un repère surligné porte une révision";
      }
    }
    for (const paragraph of places.values()) {
      const pieces = elements(paragraph);
      const formula = pieces.findIndex(hasFormula);
      if (formula >= 0 && count(pieces.slice(formula).map(textOf).join(""))) {
        /* ONLYOFFICE écrirait la valeur quelques caractères à côté. */
        return "un repère suit une formule dans le même paragraphe";
      }
      readable += count(pieces.map(textOf).join(""));
      const inline = controlsAround(paragraph, count);
      const block = paragraph.GetParentContentControl();
      try {
        if ([...inline, ...(block ? [block] : [])].some(isFilledFromList)) {
          return "un repère est le choix d'une liste déroulante, ou le texte d'attente d'un contrôle de contenu";
        }
      } catch (error) { /* Ni un contrôle placé dans un paragraphe, s'il contient un champ. */
        return "un repère est dans un contrôle de contenu qui contient aussi un champ";
      }
      if (inline.length && (several || empty) || block && empty) {
        return "un repère est dans un contrôle de contenu, et la valeur est vide ou compte plusieurs paragraphes";
      }
    }
    return readable === found.length ? null : "un repère chevauche le bord d'un lien ou d'un contrôle de contenu";
  };

  const escaped = (text) => text.replace(/[\\^$.*+?()[\]{}|\/]/g, "\\$&");

  /* Dit si Word pourrait trouver le texte cherché en partie ou en entier dans une date du corps. Il y met celle du jour
     dès l'ouverture, et le moteur garde l'ancienne : ici, une date vaut toute suite de caractères possibles. */
  const couldBeInDate = (text, find, positions) => {
    if (dates.some((date) => !text.includes(date))) {
      return true; /* Une tabulation dans la date, par exemple, empêche de la situer. */
    }
    const longestFirst = [...dates].sort((one, other) => other.length - one.length).map(escaped);
    const mark = "\ue000";
    let marked = "";
    let end = 0;
    /* Dans « 111 », la date « 11 » est au début ou à la fin : une seule marque pour tous les endroits possibles. */
    for (const {index, 1: date} of text.matchAll(new RegExp(`(?=(${longestFirst.join("|")}))`, "g"))) {
      if (index >= end) {
        marked += text.slice(end, index) + mark;
      }
      end = Math.max(end, index + date.length);
    }
    marked += text.slice(end);
    const orDate = find.map((characters, i) => Array.from(characters).every((one) => notInDates.includes(one))
      ? positions[i] : `(?:${positions[i]}|${mark}|(?<=${mark}))`);
    return new RegExp(`(?=[^]{0,${find.length - 1}}${mark})${orDate.join("")}`).test(marked);
  };

  /* Cherche, dans le texte du corps, ceux dont les caractères sont, position par position, parmi ceux de `find`.
     Renvoie le texte, le motif et les occurrences, ou la raison de ne pas chercher. */
  const searchText = (find) => {
    const positions = find.map((characters) => `(?:${Array.from(characters, escaped).join("|")})`);
    const pattern = new RegExp(positions.join(""), "g");
    const before = bodyText();
    if (dates.length && couldBeInDate(before, find, positions)) {
      return "le texte cherché pourrait se trouver dans une date, que Word met à jour à l'ouverture";
    }
    const matches = before.match(pattern) || [];
    /* Word passe par-dessus certains caractères sans largeur, mais pas tous. Euro-Office ne connaît pas \p{…}. */
    const zeroWidth = "[\u00ad\u0300-\u036f\u061c\u180b-\u180e\u1ab0-\u1aff\u1dc0-\u1dff\u200b-\u200f\u202a-\u202e"
      + "\u2060-\u206f\u20d0-\u20ff\ufe00-\ufe0f\ufe20-\ufe2f\ufeff]*";
    const around = new RegExp(zeroWidth + positions.join(zeroWidth) + zeroWidth, "g");
    if ((before.match(around) || []).join() !== matches.join()) {
      return "un repère contient ou touche un caractère invisible, ou un accent séparé de sa lettre";
    }
    return {before, pattern, matches};
  };

  /* Donne les plages que trouve `search` pour les `total` occurrences d'un motif, ou la raison de ne pas écrire la
     valeur à leur place. */
  const writableRanges = (search, total, pattern, paragraphs, reusesText) => {
    let found;
    try {
      found = search();
    } catch (error) { /* Euro-Office ne sait pas chercher un texte présent à ces endroits. */
      return "un repère se trouve dans une formule, la suit dans le même paragraphe, ou touche un signet dans un lien";
    }
    if (found.length !== total) {
      return "un repère se trouve dans une formule ou dans un contrôle de contenu verrouillé";
    }
    return obstacle(found, (text) => (text.match(pattern) || []).length, paragraphs, reusesText) || found;
  };

  /* Search trouve U+2005 quand il cherche une espace, et seulement ainsi. */
  const searchable = (text) => text.replace(/\u2005/g, " ");

  /* Plages d'un texte dans le document ou dans un paragraphe, sauf dans un contrôle verrouillé : là, une plage n'a pas
     de paragraphe. */
  const rangesOf = (text, content) => content.Search(literal(text), true).filter((range) => range.GetParagraph(0));

  /* Situe dans tout le corps ce que cherche `find`. Renvoie de quoi écrire la valeur à la place de chaque occurrence,
     ou la raison de ne pas le faire. */
  const locate = (find, paragraphs, reusesText) => {
    const searched = searchText(find);
    if (typeof searched === "string") {
      return searched;
    }
    const {pattern, matches} = searched;
    const variants = [...new Set(matches.map(searchable))];
    const body = new Set(Array.from(bodyParagraphs(doc), (paragraph) => paragraph.GetInternalId()));
    const search = (text) => rangesOf(text, doc).filter((range) => body.has(range.GetParagraph(0).GetInternalId()));
    const found = writableRanges(() => variants.flatMap(search), matches.length, pattern, paragraphs, reusesText);
    return typeof found === "string" ? found : {...searched, variants, search};
  };

  /* Écrit une valeur à la place de chaque plage que `search` donne pour ces variantes d'un texte. `expected` est le
     texte que doit alors avoir le corps. */
  const write = (variants, search, paragraphs, marker, expected) => {
    /* EnterText altère les apostrophes, les espaces et la mise en forme. Seul SearchAndReplace écrit donc la valeur,
       à la place des repères du corps, qu'un marqueur distingue de ceux des en-têtes, des pieds et des notes. */
    const end = marker + "E";
    /* Un marqueur par paragraphe de la valeur, le même pour deux paragraphes égaux. */
    const marks = paragraphs.map((text) => `${marker}${paragraphs.indexOf(text)}P`);
    const draft = marks.join("");
    const swap = (searched, value) => {
      doc.SearchAndReplace({searchString: literal(searched), replaceString: literal(value), matchCase: true});
    };
    for (const variant of variants) {
      /* Un ajout décale les occurrences suivantes : d'où une recherche par variante, et de la fin vers le début. */
      for (const range of search(variant).reverse()) {
        if (isRevised(runsOf(JSON.parse(range.ToJSON())))) {
          /* Word sort la valeur de l'insertion ou de la suppression suivie, comme le fait la saisie. */
          range.Select();
          doc.EnterText(end);
        } else {
          range.AddText(end, "after");
        }
      }
      swap(variant + end, draft);
    }
    swap(end, draft);
    if (marks.length > 1) {
      /* InsertParagraphBreak agit comme la touche Entrée : au bout d'un titre, le paragraphe suivant perdrait
         son style. Il y a donc toujours un marqueur de chaque côté du curseur. Une seule plage par occurrence,
         car chaque plage créée ralentit toutes les modifications qui suivent. */
      for (const range of doc.Search(draft, true).reverse()) {
        /* GetStartPos compte depuis le début du document, et MoveCursorToPos depuis celui du paragraphe. */
        let position = range.GetEndPos() - range.GetParagraph(0).GetRange().GetStartPos();
        for (const mark of marks.slice(1).reverse()) {
          position -= mark.length;
          range.MoveCursorToPos(position);
          doc.InsertParagraphBreak();
        }
      }
    }
    for (const mark of new Set(marks)) {
      swap(mark, paragraphs[marks.indexOf(mark)]);
    }
    if (sixteenBits(bodyText()) !== sixteenBits(expected) || doc.Search(marker, true).length) {
      throw new Error("Le moteur a écrit un autre texte que la valeur demandée.");
    }
  };

  /* La sélection : ses deux bords dans `bodyText`, ou null si un remplacement a pu la déplacer. */
  let selection;
  const goToStart = () => {
    selection = {start: 0, end: 0};
    return true;
  };
  goToStart();
  const isAtStart = () => Boolean(selection) && selection.end === 0;
  const notAtStart = "la sélection n'est pas au début du document";
  const lost = "un remplacement a changé le texte depuis la dernière recherche : revenir d'abord au début du document";

  /* Remplace tout ce que trouve `locate`. Renvoie le nombre d'occurrences, ou la raison de n'avoir rien remplacé. */
  const replace = (find, paragraphs, reusesText, fromSelection, marker) => {
    if (fromSelection && !isAtStart()) {
      return notAtStart;
    }
    const located = locate(find, paragraphs, reusesText);
    if (typeof located === "string") {
      return located;
    }
    const {before, pattern, matches, variants, search} = located;
    write(variants, search, paragraphs, marker, before.replace(pattern, () => paragraphs.join("\r")));
    if (matches.length && !isAtStart()) {
      selection = null;
    }
    return matches.length;
  };

  /* Donne la plage d'un texte du corps, situé par ses bords dans `before`, ou la raison de ne pas écrire cette valeur à
     sa place. Ne cherche que dans son paragraphe : dès qu'un paragraphe est ajouté, `doc.Search` ne suit plus l'ordre
     du texte. Elle créerait aussi une plage par occurrence, qui ralentirait la suite. */
  const rangeAt = (before, {start, end}, paragraphs) => {
    const text = searchable(before.slice(start, end));
    const pattern = new RegExp(escaped(text).replace(/ /g, "[ \u2005]"), "g");
    let rank = [...before.matchAll(pattern)].findIndex(({index}) => index === start);
    if (rank < 0) {
      return "le texte trouvé en chevauche un autre semblable";
    }
    for (const paragraph of bodyParagraphs(doc)) {
      const total = (wordText(paragraph).match(pattern) || []).length;
      if (rank < total) {
        const found = writableRanges(() => rangesOf(text, paragraph), total, pattern, paragraphs, false);
        return typeof found === "string" ? found : found[rank];
      }
      rank -= total;
    }
    throw new Error("Aucun paragraphe du corps ne contient ce texte.");
  };

  /* Cherche un texte vers l'avant, à partir de la sélection, et le sélectionne. `wraps` demande de reprendre au début
     du corps une fois la fin atteinte. Renvoie s'il est trouvé, ou la raison de ne pas le chercher. */
  const findNext = (find, wraps) => {
    if (!selection) {
      return lost;
    }
    if (wraps && !isAtStart()) {
      return notAtStart;
    }
    const searched = searchText(find);
    if (typeof searched === "string") {
      return searched;
    }
    const {before, pattern} = searched;
    const selected = before.slice(selection.start, selection.end);
    /* Comme Word, part de la fin du texte sélectionné si c'est le texte cherché. Sinon, ne cherche que dedans. */
    const isMatch = selected.length === find.length && selected.search(pattern) === 0;
    const start = isMatch ? selection.end : selection.start;
    const end = selected && !isMatch ? selection.end : before.length;
    const index = before.slice(start, end).search(pattern);
    if (index < 0) {
      return false;
    }
    const next = {start: start + index, end: start + index + find.length};
    /* Mêmes emplacements refusés que pour un remplacement par une valeur simple, ici « x ». */
    const range = rangeAt(before, next, ["x"]);
    if (typeof range === "string") {
      return range;
    }
    selection = next;
    return true;
  };

  /* Écrit une valeur à la place du texte sélectionné, et met la sélection juste après. Renvoie true, ou la raison de
     n'avoir rien écrit. */
  const type = (paragraphs, marker) => {
    if (!selection) {
      return lost;
    }
    const {start, end} = selection;
    if (start === end) {
      return "aucun texte trouvé par une recherche n'est sélectionné";
    }
    const before = bodyText();
    const range = rangeAt(before, selection, paragraphs);
    if (typeof range === "string") {
      return range;
    }
    if (runsOf(JSON.parse(range.ToJSON())).some(({rPr}) => rPr.rtl || rPr.cs || (rPr.rFonts || {}).hint)) {
      return "un repère est écrit de droite à gauche, ou a un réglage de police que Word retire du texte tapé";
    }
    const expected = before.slice(0, start) + paragraphs.join("\r") + before.slice(end);
    write([searchable(before.slice(start, end))], () => [range], paragraphs, marker, expected);
    /* Compté depuis la fin : Euro-Office ne donne pas toujours à la valeur la longueur qu'elle a ici. */
    const position = bodyText().length - (before.length - end);
    selection = {start: position, end: position};
    return true;
  };

  /* Morceaux de texte d'un paragraphe, d'un lien ou d'un contrôle de contenu, y compris l'un dans l'autre. Un contrôle
     autour de paragraphes entiers n'en a pas : GetAllParagraphs donne ces paragraphes à part. */
  const textRuns = (element) => {
    if (element.GetClassType() === "run") {
      return [element];
    }
    return element.GetElementsCount ? elements(element).flatMap(textRuns) : [];
  };

  /* GetText dit la puce ou le numéro d'un paragraphe, mais pas sa police. Le moteur la prend dans la liste, sinon dans
     la marque de paragraphe, sinon dans le style. */
  const numberFont = (paragraph, level) => {
    const [ofList, ofMark] = [level.GetTextPr(), paragraph.GetParagraphMarkTextPr()]
      .map((properties) => properties.GetFontFamily("ascii"));
    /* GetFontNames échoue dans Euro-Office si le paragraphe contient un signet. L'objet interne qu'elle emploie
       d'abord donne la même police ; ONLYOFFICE le nomme autrement. */
    const ofStyle = () => paragraph.Paragraph
      ? paragraph.Paragraph.Get_CompiledPr().TextPr.RFonts.Ascii.Name
      : paragraph.GetFontNames()[0];
    return ofList || ofMark || ofStyle();
  };

  /* Grandes, puis petites majuscules : true, false, ou undefined si rien n'est dit ou si seule une partie en a. */
  const capitals = (one) => [one.GetTextPr().GetCaps(), one.GetTextPr().GetSmallCaps()];

  /* Dit si un morceau de texte est en majuscules, style compris. Seule une plage le sait, et chaque plage créée
     ralentit les suivantes : `cache` garde donc leurs réponses. Hors d'un tableau, le style suffit à distinguer deux
     morceaux. Dans un tableau, chaque case peut différer : on ne lit ses morceaux un à un que s'il a des majuscules. */
  const isInCapitals = (run, paragraph, cache) => {
    const readRange = (one, key) => {
      if (!cache.has(key)) {
        cache.set(key, capitals(one.GetRange()));
      }
      return cache.get(key);
    };
    const table = run.GetParentTable();
    if (table && readRange(table, table.GetInternalId()).every((one) => one === false)) {
      return false;
    }
    const styles = [paragraph, run].map((one) => one.GetStyle() && one.GetStyle().GetName());
    return readRange(run, table ? run : JSON.stringify([styles, capitals(run)])).includes(true);
  };

  /* De même pour une puce, dans le doute si une partie du paragraphe est en majuscules. */
  const isNumberInCapitals = (paragraph, level) => capitals(level).includes(true)
    || capitals(paragraph.GetRange()).some((one) => one !== false);

  /* Caractères de tout le document, puces, en-têtes et notes compris, par police des lettres latines. Il y manque
     ceux des groupes de dessins, que le moteur ne donne pas.
     Renvoie plutôt la raison de ne pas l'imprimer si les majuscules en changeraient un symbole. */
  const charactersByFont = () => {
    const found = {};
    const cache = new Map();
    for (const paragraph of doc.GetAllParagraphs()) {
      /* GetElement ne donne ni les morceaux de texte d'une case à cocher, d'une liste ou d'une date, ni un contrôle de
         contenu placé dans un lien. GetAllContentControls donne tous ceux du paragraphe, avec leurs morceaux. */
      const pieces = [paragraph, ...paragraph.GetAllContentControls()].flatMap(textRuns).map((run) => ({
        font: run.GetFontNames()[0],
        text: run.GetText(),
        inCapitals: () => isInCapitals(run, paragraph, cache),
      }));
      const level = paragraph.GetNumbering();
      if (level) {
        const [numbered, bare] = [true, false].map((Numbering) => paragraph.GetText({Numbering}));
        pieces.push({
          font: numberFont(paragraph, level),
          text: numbered.slice(0, numbered.length - bare.length),
          inCapitals: () => isNumberInCapitals(paragraph, level),
        });
      }
      for (const {font, text, inCapitals} of pieces.filter((piece) => piece.text)) {
        found[font] = [...new Set((found[font] || "") + text)].join("");
        /* Un symbole a souvent le code d'une lettre, comme « ü » pour ✓ en Wingdings. */
        if (symbolFonts.includes(font.toLowerCase()) && text !== text.toUpperCase() && inCapitals()) {
          return "PDF d'un symbole en majuscules, que le moteur remplace par un autre";
        }
      }
    }
    return found;
  };

  /* Propriétés du document que les moteurs recopient dans un PDF, avec leur valeur. */
  const readProperties = (core) => {
    try {
      return ["Title", "Subject", "Creator", "Keywords"].map((name) => [name, core[`Get${name}`]()]);
    } catch (error) { /* Le document n'a pas de propriétés. */
      return [];
    }
  };

  const save = (extension, path, withProperties) => {
    const core = doc.GetCore();
    const hidden = withProperties ? [] : readProperties(core);
    hidden.forEach(([name]) => core[`Set${name}`](""));
    const saved = builderJS.SaveFile(extension, path);
    hidden.forEach(([name, value]) => core[`Set${name}`](value));
    return saved;
  };

  if (!folder) {
    answer(charactersByFont());
    return;
  }
  const core = doc.GetCore();
  if (isNew && readProperties(core).length) {
    /* Un nouveau document n'a pas l'auteur de son modèle. Word y met son utilisateur, que le service ne connaît pas. */
    core.SetCreator("");
    core.SetCreated(new Date());
    core.SetRevision("0");
  }
  const actions = {replace, goToStart, findNext, type, charactersByFont, save};
  answer(true);
  for (let number = 1; ; number++) {
    let command;
    while (!(command = read(`${folder}/${number}.json`))) {
      Atomics.wait(pause, 0, 0, 5);
    }
    const [action, ...parameters] = JSON.parse(command);
    answer(actions[action](...parameters));
  }
})
