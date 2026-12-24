// Pages et mots de chaque PDF, avec les seuls outils de macOS. Voir pdf_words.py.
// Usage : osascript -l JavaScript tests/pdf_words.js FICHIER.pdf…
// Donne pour chaque PDF la largeur et la hauteur de ses pages, puis ses mots : leur texte, leur page et les bords de
// leur encre, à gauche, à droite, en haut et en bas. Tout est en points, depuis le coin en haut à gauche de la page.
// Un PDF illisible donne null.
ObjC.import("PDFKit");

function words(page, number, height) {
  const text = page.string.isNil() ? "" : page.string.js;
  return Array.from(text.matchAll(/\S+/g), ({ 0: word, index }) => {
    // Pour donner la place d'une lettre, PDFKit ne compte pas les retours à la ligne.
    const first = text.slice(0, index).replaceAll("\n", "").length;
    const letters = Array.from({ length: word.length }, (_, i) => page.characterBoundsAtIndex(first + i));
    return [
      word,
      number + 1,
      Math.min(...letters.map(({ origin }) => origin.x)),
      Math.max(...letters.map(({ origin, size }) => origin.x + size.width)),
      height - Math.max(...letters.map(({ origin, size }) => origin.y + size.height)),
      height - Math.min(...letters.map(({ origin }) => origin.y)),
    ];
  });
}

function run(paths) {
  return JSON.stringify(
    paths.map((path) => {
      const pdf = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(path));
      if (pdf.isNil()) return null;
      const pages = Array.from({ length: Number(pdf.pageCount) }, (_, number) => pdf.pageAtIndex(number));
      const sizes = pages.map((page) => page.boundsForBox($.kPDFDisplayBoxMediaBox).size);
      return [
        sizes.map(({ width, height }) => [width, height]),
        pages.flatMap((page, number) => words(page, number, sizes[number].height)),
      ];
    }),
  );
}
