// Watermark: a word like DRAFT or CONFIDENTIAL across the middle of every page, see-through.
import { StandardFonts, rgb } from 'pdf-lib';
import { setStatus, download, getFiles, baseName } from '../lib/ui.js';
import { loadPdf, pdfBlob } from '../lib/pdflib.js';
import { viewOf, drawUpright, checkDrawable } from '../lib/stamp.js';

const MAX_CHARS = 40;
const STRENGTH = { light: 0.15, medium: 0.3, strong: 0.5 };

export async function addWatermark(inputId, textId, strengthId) {
  const [file] = getFiles(inputId);
  const text = document.getElementById(textId).value.trim().replace(/\s+/g, ' ');
  const opacity = STRENGTH[document.getElementById(strengthId).value];
  if (!text) throw new Error('Type the watermark text first');
  if (text.length > MAX_CHARS) throw new Error(`Watermark text is too long (max ${MAX_CHARS} characters)`);
  if (!opacity) throw new Error('Pick how strong the watermark should be');

  setStatus(`Adding watermark to ${file.name}…`);
  const doc = await loadPdf(file);
  const font = await doc.embedFont(StandardFonts.HelveticaBold);
  checkDrawable(font, text, 'Watermark text');

  const pages = doc.getPages();
  for (const page of pages) {
    const view = viewOf(page);
    // Corner to corner, sized to fill about 70% of the diagonal.
    const angleRad = Math.atan2(view.height, view.width);
    const diagonal = Math.hypot(view.width, view.height);
    const size = Math.min((diagonal * 0.7) / font.widthOfTextAtSize(text, 1), view.height / 4);
    const width = font.widthOfTextAtSize(text, size);
    const capHeight = font.heightAtSize(size, { descender: false });
    // Start of the baseline, so the text's centre lands on the page's centre.
    const [cos, sin] = [Math.cos(angleRad), Math.sin(angleRad)];
    const u = view.width / 2 - (width / 2) * cos + (capHeight / 2) * sin;
    const v = view.height / 2 - (width / 2) * sin - (capHeight / 2) * cos;
    drawUpright(page, view, text, u, v, {
      size,
      font,
      color: rgb(0.45, 0.45, 0.45),
      opacity,
      angle: (angleRad * 180) / Math.PI,
    });
  }

  const name = `${baseName(file.name)}-watermarked.pdf`;
  download(await pdfBlob(doc), name);
  setStatus(`Done: watermarked ${pages.length} pages → ${name}`);
}
