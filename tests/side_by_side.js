// Met des PDF côte à côte dans une image, avec les seuls outils de macOS. Une colonne par PDF, une rangée par page.
// Usage : osascript -l JavaScript tests/side_by_side.js IMAGE.png TITRE FICHIER.pdf [TITRE FICHIER.pdf…]
// Ici, `objet.méthode` sans parenthèses appelle déjà une méthode sans argument : `move.concat;` agit.
ObjC.import("AppKit");
ObjC.import("PDFKit");

const SCALE = 1.5; // Pixels par point : assez pour lire le texte.
const MARGIN = 16;
const HEADER = 32;

function run([output, ...pairs]) {
  const columns = [];
  while (pairs.length) {
    const [title, path] = pairs.splice(0, 2);
    const pdf = $.PDFDocument.alloc.initWithURL($.NSURL.fileURLWithPath(path));
    // Un PDF illisible laisse sa colonne vide.
    const count = pdf.isNil() ? 0 : Number(pdf.pageCount);
    columns.push({ title, pages: Array.from({ length: count }, (_, number) => pdf.pageAtIndex(number)) });
  }
  const sizes = columns.flatMap(({ pages }) => pages).map((page) => page.boundsForBox($.kPDFDisplayBoxMediaBox).size);
  const cell = {
    width: Math.ceil(Math.max(...sizes.map(({ width }) => width)) * SCALE),
    height: Math.ceil(Math.max(...sizes.map(({ height }) => height)) * SCALE),
  };
  const rows = Math.max(...columns.map(({ pages }) => pages.length));
  const width = columns.length * (cell.width + MARGIN) + MARGIN;
  const height = HEADER + rows * (cell.height + MARGIN);

  const init =
    "initWithBitmapDataPlanesPixelsWidePixelsHighBitsPerSampleSamplesPerPixel" +
    "HasAlphaIsPlanarColorSpaceNameBytesPerRowBitsPerPixel";
  const image = $.NSBitmapImageRep.alloc[init](
    ...[null, width, height, 8, 4, true, false, $.NSDeviceRGBColorSpace, 0, 0],
  );
  const context = $.NSGraphicsContext.graphicsContextWithBitmapImageRep(image);
  $.NSGraphicsContext.setCurrentContext(context);
  $.NSColor.lightGrayColor.setFill;
  $.NSRectFill($.NSMakeRect(0, 0, width, height));
  const font = $.NSDictionary.dictionaryWithObjectForKey($.NSFont.boldSystemFontOfSize(16), $.NSFontAttributeName);
  columns.forEach(({ title, pages }, column) => {
    const left = MARGIN + column * (cell.width + MARGIN);
    $(title).drawAtPointWithAttributes($.NSMakePoint(left, height - HEADER + 6), font);
    pages.forEach((page, row) => {
      const { width: wide, height: high } = page.boundsForBox($.kPDFDisplayBoxMediaBox).size;
      const bottom = height - HEADER - row * (cell.height + MARGIN) - high * SCALE;
      $.NSColor.whiteColor.setFill;
      $.NSRectFill($.NSMakeRect(left, bottom, wide * SCALE, high * SCALE));
      context.saveGraphicsState;
      const move = $.NSAffineTransform.transform;
      move.translateXByYBy(left, bottom);
      move.scaleBy(SCALE);
      move.concat;
      page.drawWithBoxToContext($.kPDFDisplayBoxMediaBox, context.CGContext);
      context.restoreGraphicsState;
    });
  });
  context.flushGraphics;
  const png = image.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $.NSDictionary.dictionary);
  if (!png.writeToFileAtomically(output, true)) throw new Error(`Image impossible à écrire : ${output}`);
}
