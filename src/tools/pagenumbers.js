// Page numbers: write "1", "1 / 5" or "Page 1 of 5" on every page, in a chosen corner or the middle.
import { StandardFonts, rgb } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { loadPdf, pdfBlob } from '../lib/pdflib.js';
import { viewOf, drawUpright } from '../lib/stamp.js';

const FORMATS = {
  plain: (n) => `${n}`,
  slash: (n, total) => `${n} / ${total}`,
  words: (n, total) => `Page ${n} of ${total}`,
};
const POSITIONS = ['bottom-center', 'bottom-right', 'bottom-left', 'top-center', 'top-right', 'top-left'];

export async function addPageNumbers(inputId, positionId, formatId) {
  const [file] = getFiles(inputId);
  const position = document.getElementById(positionId).value;
  const format = FORMATS[document.getElementById(formatId).value];
  if (!POSITIONS.includes(position) || !format) throw new Error('Pick a position and a style');

  setStatus(`Numbering ${file.name}…`);
  const doc = await loadPdf(file);
  const font = await doc.embedFont(StandardFonts.Helvetica);
  const pages = doc.getPages();
  const total = pages.length;
  const [vert, horiz] = position.split('-');

  pages.forEach((page, i) => {
    const view = viewOf(page);
    const text = format(i + 1, total);
    // Size and margin follow the page, so a business card and an A0 poster both look right.
    const size = Math.min(Math.max(Math.min(view.width, view.height) / 50, 7), 24);
    const margin = size * 2.4;
    const width = font.widthOfTextAtSize(text, size);
    const u = horiz === 'left' ? margin : horiz === 'right' ? view.width - margin - width : (view.width - width) / 2;
    const v = vert === 'top' ? view.height - margin - size * 0.7 : margin;
    drawUpright(page, view, text, u, v, { size, font, color: rgb(0.1, 0.1, 0.1) });
  });

  const name = `${baseName(file.name)}-numbered.pdf`;
  download(await pdfBlob(doc), name);
  setStatus(`Done: numbered ${total} pages → ${name}`);
}
