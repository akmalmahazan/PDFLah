// Drawing text on a page the way the reader sees it, even when the page has a /Rotate.
// Shared by the page-number and watermark tools.
import { degrees } from 'pdf-lib';

// The page as it is shown: its visible box (CropBox), its rotation, and its on-screen size.
export function viewOf(page) {
  const box = page.getCropBox();
  const rot = (((page.getRotation().angle || 0) % 360) + 360) % 360;
  const sideways = rot === 90 || rot === 270;
  return {
    box,
    rot,
    width: sideways ? box.height : box.width,
    height: sideways ? box.width : box.height,
  };
}

// Point (u, v) in on-screen coordinates (origin bottom-left of what the reader sees)
// -> point in the page's own user space.
export function toPageSpace(view, u, v) {
  const { box, rot } = view;
  let x, y;
  if (rot === 90) [x, y] = [box.width - v, u];
  else if (rot === 180) [x, y] = [box.width - u, box.height - v];
  else if (rot === 270) [x, y] = [v, box.height - u];
  else [x, y] = [u, v];
  return { x: box.x + x, y: box.y + y };
}

// Draw `text` with its baseline starting at on-screen (u, v), tilted by `angle` degrees
// on screen (counter-clockwise). Upright for the reader whatever the page's rotation.
export function drawUpright(page, view, text, u, v, { angle = 0, ...opts }) {
  const { x, y } = toPageSpace(view, u, v);
  page.drawText(text, { ...opts, x, y, rotate: degrees(view.rot + angle) });
}

// The built-in PDF fonts only cover Latin text (WinAnsi). Catch that here with a clear message
// instead of pdf-lib's "WinAnsi cannot encode" error.
export function checkDrawable(font, text, what) {
  try {
    font.encodeText(text);
  } catch {
    throw new Error(`${what} can only use basic Latin letters, numbers and punctuation`);
  }
}
