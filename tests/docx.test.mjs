// Fast checks of the PDF -> Word writer (no browser, no build): node --test tests/
import { test } from 'node:test';
import assert from 'node:assert/strict';
import JSZip from 'jszip';
import { buildDocx } from '../src/lib/docx.js';

const line = (str, y, x = 45, size = 7) => ({ y, size, segments: [{ x, x1: x + 80, y, size, runs: [{ str, family: 'Arial', size, color: '000000' }] }] });
const table = (y0, y1) => {
  const cell = (c) => ({ r: 0, c0: c, c1: c + 1, x0: 40 + 250 * c, x1: 290 + 250 * c, y0, y1, lines: [] });
  return { x0: 40, x1: 540, y0, y1, xs: [40, 290, 540], ys: [y0, y1], rows: [[cell(0), cell(1)]], style: { border: { pt: 0.5, color: '000000' }, around: 'ffffff' } };
};
const page = (lines, tables = [table(100, 770)]) => ({ width: 595, height: 842, items: [], lines, tables, background: null });
async function build(...pages) {
  const zip = await JSZip.loadAsync(await (await buildDocx(pages)).arrayBuffer());
  const read = (f) => zip.file(f)?.async('string');
  return { doc: await read('word/document.xml'), types: await read('[Content_Types].xml'), rels: await read('word/_rels/document.xml.rels'), file: read, footer: (n) => read(`word/footer${n}.xml`) };
}

test('a footer under a table becomes a real Word footer, so a growing table cannot push it', async () => {
  const d = await build(page([line('Title', 60), line('Confidential', 790), line('Page 1', 798)]));
  const footer = await d.footer(1);
  assert.match(footer, /Confidential[\s\S]*Page 1/);
  assert.doesNotMatch(d.doc, /Confidential|Page 1/);
  assert.match(d.doc, /Title/);
  assert.match(d.doc, /<w:sectPr[^>]*><w:footerReference w:type="default" r:id="rIdFooter1"\/><w:pgSz/);
  assert.match(d.rels, /Id="rIdFooter1"[^>]*Target="footer1.xml"/);
  assert.match(d.types, /PartName="\/word\/footer1.xml"/);
});

test('each page keeps its own footer, and a page without one does not repeat the previous page\'s', async () => {
  const d = await build(page([line('Page 1', 798)]), page([line('Body', 60)]), page([line('Page 3', 798)]));
  assert.match(await d.footer(1), /Page 1/);
  assert.doesNotMatch(await d.footer(2), /<w:t[ >][^<]*\S/);
  assert.match(await d.footer(3), /Page 3/);
  assert.equal(d.doc.match(/<w:footerReference/g).length, 3);
});

test('body text that runs down to the bottom of the page is not a footer', async () => {
  const running = Array.from({ length: 10 }, (_, i) => line(`Row ${i}`, 700 + 12 * i, 45, 10));
  const d = await build(page(running, [table(100, 600)]));
  assert.equal(await d.footer(1), undefined);
  assert.match(d.doc, /Row 9/);
});

test('text above a table comes before it, so it stays put when the table grows onto another page', async () => {
  const d = await build(page([line('Heading', 60), line('Below', 720)], [table(100, 600)]));
  const at = (s) => d.doc.indexOf(s);
  assert.ok(at('Heading') < at('<w:tbl>') && at('<w:tbl>') < at('Below'));
});

test('the page picture is cut at the footer: the footer gets its own strip, or the picture would hide its text', async () => {
  const p = { ...page([line('Page 1', 798)]), background: { bytes: new Uint8Array([1]), type: 'png' } };
  const d = await build(p);
  const footer = await d.footer(1);
  assert.match(d.doc, /<a:srcRect b="\d+"\/>/);
  assert.match(footer, /<a:srcRect t="\d+"\/>/);
  assert.match(footer, /r:embed="rIdImg1"/);
  assert.match(await d.file('word/_rels/footer1.xml.rels'), /Id="rIdImg1"[^>]*Target="media\/page1.png"/);
});
