// Texte d'un PDF, page par page, avec les seuls outils de macOS.
// Usage : osascript -l JavaScript tests/pdf_text.js FICHIER.pdf
ObjC.import("PDFKit");

function run(argv) {
  const pdf = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(argv[0]));
  return JSON.stringify(Array.from({ length: Number(pdf.pageCount) }, (_, page) => pdf.pageAtIndex(page).string.js));
}
