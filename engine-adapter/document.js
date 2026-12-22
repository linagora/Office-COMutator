/* Exécuté par docbuilder tant qu'un document est ouvert : attend les commandes de l'adaptateur moteur,
   des fichiers numérotés, et répond sur la sortie standard. docbuilder lit son script ligne par ligne :
   l'adaptateur moteur réunit donc ce fichier en une seule ligne. Pas de commentaire « // » ici, et un
   point-virgule après chaque instruction. */
(function (folder) {
  const doc = Api.GetDocument();
  const pause = new Int32Array(new SharedArrayBuffer(4));
  const answer = (value) => console.log("COMUTATOR:" + JSON.stringify(value));
  /* Search et SearchAndReplace interprètent « ^ », sauf s'il est doublé. */
  const literal = (text) => text.replace(/\^/g, "^^");

  /* native.GetFileString n'est pas documentée : elle rend les octets du fichier, ou rien s'il n'existe pas. */
  const read = (path) => {
    const bytes = native.GetFileString(path);
    return bytes && Array.from(bytes, (byte) => String.fromCharCode(byte)).join("");
  };

  /* Paragraphes du corps, tableaux et contrôles de contenu compris, sans les zones de texte ni les notes. */
  function* paragraphs(content) {
    for (let i = 0; i < content.GetElementsCount(); i++) {
      const element = content.GetElement(i);
      const type = element.GetClassType();
      if (type === "paragraph") {
        yield element.GetInternalId();
      } else if (type === "blockLvlSdt") {
        yield* paragraphs(element.GetContent());
      } else if (type === "table") {
        for (let r = 0; r < element.GetRowsCount(); r++) {
          const row = element.GetRow(r);
          for (let c = 0; c < row.GetCellsCount(); c++) {
            yield* paragraphs(row.GetCell(c).GetContent());
          }
        }
      }
    }
  }

  /* EnterText altère les apostrophes et les espaces : il ne saisit qu'un marqueur, remplacé ensuite par
     la valeur exacte. */
  const replace = (find, value, marker) => {
    const body = new Set(paragraphs(doc));
    const found = doc.Search(literal(find), true).filter((range) => {
      const paragraph = range.GetParagraph(0);
      return paragraph && body.has(paragraph.GetInternalId());
    });
    for (const range of found.reverse()) {
      if (value === "") {
        range.Delete();
      } else {
        range.Select();
        doc.EnterText(marker);
      }
    }
    if (found.length > 0 && value !== "") {
      doc.SearchAndReplace({searchString: marker, replaceString: literal(value), matchCase: true});
    }
    return found.length;
  };

  const save = (path) => builderJS.SaveFile("docx", path);

  const actions = {replace, save};
  answer("ready");
  for (let number = 1; ; number++) {
    let command;
    while (!(command = read(`${folder}/${number}.json`))) {
      Atomics.wait(pause, 0, 0, 5);
    }
    const [action, ...parameters] = JSON.parse(command);
    answer(actions[action](...parameters));
  }
})
