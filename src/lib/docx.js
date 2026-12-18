// DOCX writer for PDF -> Word.
//   "layout" mode: every page keeps its exact look. Non-text content is a background picture,
//                  each text line is an ordinary paragraph placed at its exact position (no text frames).
//   "flow" mode:   normal flowing paragraphs (easy to edit), keeping fonts, sizes and colours.
import JSZip from 'jszip';
import { esc, XML_HEAD, NS, REL, rels, contentTypes, pt2twip, pt2emu } from './ooxml.js';

const DOC_NS = `xmlns:w="${NS.w}" xmlns:r="${NS.r}" xmlns:wp="${NS.wp}" xmlns:a="${NS.a}" xmlns:pic="${NS.pic}"`;

function runXml(run, extra = '') {
  const f = esc(run.family);
  const half = Math.max(2, Math.round(run.size * 2)); // Word sizes are in half-points
  return `<w:r><w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/>` +
    (run.bold ? '<w:b/><w:bCs/>' : '') + (run.italic ? '<w:i/><w:iCs/>' : '') +
    (run.color && run.color !== '000000' ? `<w:color w:val="${run.color}"/>` : '') +
    extra + `<w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr>` +
    `<w:t xml:space="preserve">${esc(run.str)}</w:t></w:r>`;
}

// `footer`: { relId, bottom } (bottom: pt from the page's bottom edge to the footer's last line).
function sectPr(page, margins = { t: 0, r: 0, b: 0, l: 0 }, footer = null) {
  const portrait = page.height >= page.width;
  const ref = footer ? `<w:footerReference w:type="default" r:id="${footer.relId}"/>` : '';
  return `<w:sectPr>${ref}<w:pgSz w:w="${pt2twip(page.width)}" w:h="${pt2twip(page.height)}"${portrait ? '' : ' w:orient="landscape"'}/>` +
    `<w:pgMar w:top="${pt2twip(margins.t)}" w:right="${pt2twip(margins.r)}" w:bottom="${pt2twip(margins.b)}" w:left="${pt2twip(margins.l)}" w:header="0" w:footer="${pt2twip(footer?.bottom || 0)}" w:gutter="0"/></w:sectPr>`;
}

// The page picture from `y0` to `y1` (pt from the top), at its place on the page. `id` is unique in the document.
function backgroundXml(page, relId, n, id = n, y0 = 0, y1 = page.height) {
  const cx = pt2emu(page.width), cy = pt2emu(y1 - y0);
  const cut = (pt) => Math.round((pt / page.height) * 100000); // srcRect is in 1/1000 of a percent
  const crop = (y0 > 0 ? ` t="${cut(y0)}"` : '') + (y1 < page.height ? ` b="${cut(page.height - y1)}"` : '');
  return '<w:r><w:drawing>' +
    `<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="${id}" behindDoc="1" locked="1" layoutInCell="1" allowOverlap="1">` +
    '<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>' +
    `<wp:positionV relativeFrom="page"><wp:posOffset>${pt2emu(y0)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/>` +
    `<wp:docPr id="${id}" name="Page ${n} background"/><wp:cNvGraphicFramePr/>` +
    `<a:graphic><a:graphicData uri="${NS.pic}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name="page${n}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${relId}"/>${crop && `<a:srcRect${crop}/>`}<a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    '</pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>';
}

// Exact line height (x font size), and where Word puts the baseline inside an "exact" line:
// ~79.75% of the line height, whatever the font (measured by round-tripping through Word:
// PDF -> DOCX -> Word's own PDF export).
const LINE = 1.2;
const WORD_BASELINE = 0.7975;
const MIN_LINE = 0.8; // tightest line height (x font size) we shrink to before giving up and using a frame

// Line height and space before for a paragraph whose baseline must land at `y`, below a line with baseline
// `prevY` (null: the first line, measured from `top`). Lines packed tighter than LINE (a small footer) get a
// shorter line instead of overlapping the one above. `before` < 0 means it can't fit even at MIN_LINE.
// The first line keeps its full height: nothing above it to collide with, and Word clips the tops of letters
// in a shortened line (text touching a cell's top edge lost its tops).
function placeLine(y, size, prevY, prevSpacing, top = 0) {
  const room = prevY === null ? y - top : y - prevY - (1 - WORD_BASELINE) * prevSpacing;
  const spacing = prevY === null ? LINE * size : Math.max(MIN_LINE * size, Math.min(LINE * size, room / WORD_BASELINE));
  return { spacing, before: room - WORD_BASELINE * spacing };
}

// A line pinned at an absolute spot. Only used as a fallback (Word shows a frame's outline while you edit it).
function frameXml(line) {
  return line.segments.map((seg) => {
    const lineH = seg.size * LINE;
    const top = seg.y - lineH * WORD_BASELINE;
    return '<w:p><w:pPr>' +
      `<w:framePr w:hSpace="0" w:vSpace="0" w:wrap="around" w:hAnchor="page" w:vAnchor="page" w:x="${pt2twip(seg.x)}" w:y="${pt2twip(Math.max(0, top))}"/>` +
      `<w:spacing w:before="0" w:after="0" w:line="${pt2twip(lineH)}" w:lineRule="exact"/><w:ind w:left="0" w:right="0"/>` +
      '</w:pPr>' + seg.runs.map((r) => runXml(r)).join('') + '</w:p>';
  }).join('');
}

// "layout" mode: one ordinary paragraph per line (no frames, so it edits like a normal document).
// Each line's left indent and "space before" are computed so its baseline lands exactly where it was in the
// PDF; several pieces on one line (bullet + text, table columns) are separated by tab stops at their positions.
// Lines that would need a negative space before (two columns with offset baselines) fall back to a frame.
function layoutMargins(page) {
  const xs = page.lines.flatMap((l) => l.segments.map((s) => s.x));
  return { t: 0, r: 0, b: 0, l: xs.length ? Math.max(0, Math.min(...xs)) : 36 };
}

// ---------- tables (layout mode) ----------
// A ruled table in the PDF becomes a real Word table lying exactly on the drawn grid, page-positioned.
// Text inside a cell goes in the cell, so the empty cells of a form can be filled in.

const SPACER = '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/></w:rPr></w:pPr></w:p>';
const ANCHOR_PT = 1; // height of the empty paragraphs that hold a layout page's tables and background

// Lines of text inside a cell, placed like layout-mode paragraphs but measured from the cell's top-left corner.
function cellParas(cell, empty) {
  if (!cell.lines?.length) {
    const f = esc(empty.family), half = Math.max(2, Math.round(empty.size * 2));
    // Line no taller than the cell, so an empty row that may grow keeps its PDF height.
    const line = pt2twip(Math.min(empty.size * LINE, cell.y1 - cell.y0));
    return `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${line}" w:lineRule="exact"/><w:ind w:left="60" w:right="0"/>` +
      `<w:rPr><w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}" w:eastAsia="${f}"/><w:sz w:val="${half}"/><w:szCs w:val="${half}"/></w:rPr></w:pPr></w:p>`;
  }
  let prevY = null, prevSpacing = 0, xml = '';
  for (const line of cell.lines) {
    const { spacing, before } = placeLine(line.y, line.size, prevY, prevSpacing, cell.y0);
    prevY = line.y;
    prevSpacing = spacing;
    const segs = line.segments;
    const tabs = segs.length > 1
      ? `<w:tabs>${segs.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - cell.x0)}"/>`).join('')}</w:tabs>` : '';
    const runs = segs.map((seg, si) => (si ? '<w:r><w:tab/></w:r>' : '') + seg.runs.map((r) => runXml(r)).join('')).join('');
    xml += `<w:p><w:pPr>${tabs}<w:spacing w:before="${pt2twip(Math.max(0, before))}" w:after="0" w:line="${pt2twip(spacing)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${pt2twip(Math.max(0, segs[0].x - cell.x0))}" w:right="0"/></w:pPr>${runs}</w:p>`;
  }
  return xml;
}

// Font and size for typing into an empty cell: the most common ones in the table, else the page's.
function typingFont(table, page) {
  const pick = (items) => {
    const count = new Map();
    for (const it of items) {
      const k = `${it.family}|${Math.round(it.size * 2) / 2}`;
      count.set(k, (count.get(k) || 0) + it.str.length);
    }
    const best = [...count].sort((a, b) => b[1] - a[1])[0];
    return best && { family: best[0].split('|')[0], size: Math.min(12, Number(best[0].split('|')[1])) };
  };
  return pick(table.rows.flat().flatMap((c) => c.items || [])) || pick(page.items || []) || { family: 'Arial', size: 10 };
}

// Two kinds of table (see tableStyle in tables.js):
//   self-drawn (table.style): Word draws the borders and shading; rows are "at least" their PDF height, so text
//     that Word wraps makes the row taller instead of being cut off, and the table can be resized.
//   on the picture: no borders of its own, exact row heights, so it stays on the lines drawn in the picture.
function tableXml(table, page) {
  const X = table.xs.map(pt2twip), Y = table.ys.map(pt2twip);
  const empty = typingFont(table, page);
  const masters = new Set(table.rows.flat().filter((c) => c.mergeUp).map((c) => c.master));
  const style = table.style;
  const rows = table.rows.map((row, r) => {
    const cells = row.map((c) => {
      const span = c.c1 - c.c0 > 1 ? `<w:gridSpan w:val="${c.c1 - c.c0}"/>` : '';
      const merge = c.mergeUp ? '<w:vMerge/>' : masters.has(c) ? '<w:vMerge w:val="restart"/>' : '';
      const fill = (c.mergeUp ? c.master : c).fill;
      const shd = fill ? `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>` : '';
      const valign = c.mergeUp || c.lines?.length ? '' : '<w:vAlign w:val="center"/>';
      const body = c.mergeUp ? SPACER : cellParas(c, empty);
      return `<w:tc><w:tcPr><w:tcW w:w="${X[c.c1] - X[c.c0]}" w:type="dxa"/>${span}${merge}${shd}${valign}</w:tcPr>${body}</w:tc>`;
    }).join('');
    // Word adds the border's width on top of an "at least" height.
    const h = Y[r + 1] - Y[r] - (style ? pt2twip(style.border.pt) : 0);
    return `<w:tr><w:trPr><w:trHeight w:val="${Math.max(1, h)}" w:hRule="${style ? 'atLeast' : 'exact'}"/></w:trPr>${cells}</w:tr>`;
  }).join('');
  const line = style
    ? `w:val="single" w:sz="${Math.min(96, Math.max(2, Math.round(style.border.pt * 8)))}" w:space="0" w:color="${style.border.color}"`
    : 'w:val="nil"'; // Word border width is in eighths of a point (2..96)
  const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((b) => `<w:${b} ${line}/>`).join('');
  return '<w:tbl><w:tblPr>' +
    `<w:tblpPr w:leftFromText="0" w:rightFromText="0" w:topFromText="0" w:bottomFromText="0" w:horzAnchor="page" w:vertAnchor="page" w:tblpX="${X[0]}" w:tblpY="${Y[0]}"/>` +
    `<w:tblOverlap w:val="overlap"/><w:tblW w:w="${X.at(-1) - X[0]}" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
    `<w:tblBorders>${borders}</w:tblBorders><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>` +
    `<w:tblLook w:val="0000"/></w:tblPr><w:tblGrid>${X.slice(1).map((x, k) => `<w:gridCol w:w="${x - X[k]}"/>`).join('')}</w:tblGrid>${rows}</w:tbl>`;
}

// Where the page's footer starts in `page.lines` (lines.length: no footer). Only for pages with tables: a table
// grows when its cells are filled in, and would push footer lines that are page text onto the next page.
// A footer is in the bottom tenth of the page, below every table, with a clear gap above it.
function footerStart(page) {
  const { lines, tables = [], height } = page;
  if (!tables.length) return lines.length;
  const tablesEnd = Math.max(...tables.map((t) => t.y1));
  const i = lines.findIndex((l, k) => l.y > height * 0.9 && l.y - l.size * LINE * WORD_BASELINE >= tablesEnd &&
    (k === 0 || l.y - lines[k - 1].y >= 2 * l.size));
  return i < 0 ? lines.length : i;
}

// Paragraph or frame for each line, the first one measured from `top`. `tablesAt[i]`: tables held just above line i.
// Word moves text out of the way of a floating table, so a line that would touch one is pinned in a frame.
function placeLines(lines, tables, top, tablesAt = []) {
  let prevY = null, prevSpacing = 0;
  let held = 0; // height of the table anchors since the last paragraph
  return lines.map((line, i) => {
    held += (tablesAt[i]?.length || 0) * ANCHOR_PT;
    const y0 = line.y - WORD_BASELINE * line.size * LINE, y1 = y0 + line.size * LINE;
    if (tables.some((t) => y1 > t.y0 && y0 < t.y1)) return { line, frame: true };
    const { spacing, before } = placeLine(line.y - held, line.size, prevY, prevSpacing, top);
    if (before < -0.5) return { line, frame: true };
    prevY = line.y;
    prevSpacing = spacing;
    held = 0;
    return { line, spacing, before: Math.max(0, before) };
  });
}

// One paragraph: a line of text, or (no `line`) an empty 1 pt anchor that holds a floating table or the page picture.
// A table must never be held by a text paragraph: Word lets that paragraph wrap beside the table.
function paraXml({ line, spacing = ANCHOR_PT, table = '', picture = '' }, left, after, sect) {
  const segs = line?.segments || [];
  const tabs = segs.length > 1
    ? `<w:tabs>${segs.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - left)}"/>`).join('')}</w:tabs>` : '';
  const runs = line
    ? segs.map((seg, si) => (si ? '<w:r><w:tab/></w:r>' : '') + seg.runs.map((r) => runXml(r)).join('')).join('')
    : '<w:r><w:rPr><w:sz w:val="2"/></w:rPr><w:t></w:t></w:r>';
  return `${table}<w:p><w:pPr>${tabs}<w:spacing w:before="0" w:after="${pt2twip(after)}" w:line="${pt2twip(spacing)}" w:lineRule="exact"/>` +
    `<w:ind w:left="${line ? pt2twip(segs[0].x - left) : 0}" w:right="0"/>${sect}</w:pPr>${picture}${runs}</w:p>`;
}

// Writes a page's (or footer's) paragraphs and frames in order; `sect` goes on the last paragraph.
// The gap above each line goes in the paragraph above as "space after", not in its own "space before":
// Word treats space before as part of the paragraph, so when it runs past a floating table Word moves the
// paragraph (beside the table, or below it and onto the next page).
function blocksXml(blocks, left, sect = '') {
  const last = blocks.findLastIndex((b) => !b.frame);
  // Frames after the paragraph that ends the section would land on the next page: put them before it.
  const ordered = [...blocks.slice(0, last), ...blocks.slice(last + 1), blocks[last]];
  return ordered.map((b, i) => (b.frame
    ? frameXml(b.line)
    : paraXml(b, left, ordered.slice(i + 1).find((n) => !n.frame)?.before || 0, b === blocks[last] ? sect : ''))).join('');
}

// The page's footer as a real Word footer: { xml, top, bottom } (pt from the page's top / bottom edge), or null.
function layoutFooter(page, bgRelId, n) {
  const lines = page.lines.slice(footerStart(page));
  if (!lines.length) return null;
  const top = lines[0].y - lines[0].size * LINE * WORD_BASELINE;
  const items = placeLines(lines, [], top);
  // Word draws footers under the page's own content: the page picture would hide the text, so cut it here.
  if (bgRelId) items.find((it) => !it.frame).picture = backgroundXml(page, bgRelId, n, 10000 + n, top);
  const last = items.findLast((it) => !it.frame);
  return {
    xml: blocksXml(items, layoutMargins(page).l),
    top,
    bottom: Math.max(0, page.height - last.line.y - (1 - WORD_BASELINE) * last.spacing),
  };
}

// `footer`: from layoutFooter, plus its relId; null when no page of the document has one.
function layoutPage(page, bgRelId, n, isLast, footer) {
  const tables = page.tables || [];
  const margins = layoutMargins(page);
  if (footer?.xml) margins.b = page.height - footer.top;
  const bg = bgRelId ? backgroundXml(page, bgRelId, n, n, 0, footer?.xml ? footer.top : page.height) : '';
  const sect = sectPr(page, margins, footer);

  // Text above a table comes before it: when the table grows onto another page, whatever follows it goes along.
  const lines = page.lines.slice(0, footerStart(page));
  const tablesAt = Array.from({ length: lines.length + 1 }, () => []);
  for (const t of tables) tablesAt[lines.filter((l) => l.y <= t.y0).length].push(t);
  const items = placeLines(lines, tables, ANCHOR_PT, tablesAt);
  const blocks = [{ picture: bg }];
  tablesAt.forEach((list, i) => {
    for (const t of list) blocks.push({ table: tableXml(t, page) });
    if (items[i]) blocks.push(items[i]);
  });
  return isLast ? blocksXml(blocks, margins.l) + sect : blocksXml(blocks, margins.l, sect);
}

// ---------- flow mode ----------

// Page margins for flowing text: around the text, with a little extra room on the right so a
// slightly different line-break decision in Word doesn't push words to the next line.
function flowMargins(page) {
  const lines = page.lines;
  if (!lines.length) return { t: 36, r: 36, b: 36, l: 36 };
  const left = Math.min(...lines.flatMap((l) => l.segments.map((s) => s.x)));
  const right = Math.max(...lines.flatMap((l) => l.segments.map((s) => s.x1)));
  const first = lines[0];
  return { t: Math.max(0, first.y - first.size * LINE * WORD_BASELINE), l: left, r: Math.max(12, page.width - right - 6), b: 24 };
}

function flowPage(page, isLast) {
  const lines = page.lines;
  if (!lines.length) return `<w:p><w:pPr>${isLast ? '' : sectPr(page, flowMargins(page))}</w:pPr></w:p>`;
  const margins = flowMargins(page);
  const left = margins.l;

  // Merge lines into paragraphs: same left edge, similar size, normal line gap.
  const paras = [];
  for (const line of lines) {
    const prev = paras.at(-1);
    const lastLine = prev?.lines.at(-1);
    const gap = lastLine ? line.y - lastLine.y : 0;
    const sameBlock = prev && line.segments.length === 1 && lastLine.segments.length === 1 &&
      Math.abs(line.segments[0].x - lastLine.segments[0].x) < 3 && Math.abs(line.size - lastLine.size) < 0.6 &&
      gap > 0 && gap < line.size * 1.6;
    if (sameBlock) prev.lines.push(line);
    else paras.push({ lines: [line] });
  }
  // Line spacing per paragraph, then the space before it, so every baseline lands where it was:
  // Word puts a baseline at WORD_BASELINE of an exact line, so
  //   first baseline = previous line's baseline + (1 - WORD_BASELINE) * prevSpacing + before + WORD_BASELINE * spacing
  let prevY = null, prevSpacing = 0;
  for (const p of paras) {
    const first = p.lines[0];
    p.spacing = p.lines.length > 1 ? (p.lines.at(-1).y - first.y) / (p.lines.length - 1) : first.size * LINE;
    p.before = prevY === null
      ? first.y - p.spacing * WORD_BASELINE - margins.t
      : first.y - prevY - (1 - WORD_BASELINE) * prevSpacing - WORD_BASELINE * p.spacing;
    p.before = Math.max(0, p.before);
    prevY = p.lines.at(-1).y;
    prevSpacing = p.spacing;
  }

  let xml = '';
  for (const p of paras) {
    const first = p.lines[0];
    const spacing = p.spacing;
    const indent = first.segments[0].x - left;
    // Several segments on one line (table-like): tab stops at each segment's position.
    const tabs = first.segments.length > 1
      ? `<w:tabs>${first.segments.slice(1).map((s) => `<w:tab w:val="left" w:pos="${pt2twip(s.x - left)}"/>`).join('')}</w:tabs>` : '';
    let runs = '';
    p.lines.forEach((line, li) => {
      line.segments.forEach((seg, si) => {
        if (si > 0) runs += '<w:r><w:tab/></w:r>';
        const segRuns = seg.runs.map((r) => ({ ...r }));
        if (li < p.lines.length - 1 && si === line.segments.length - 1) {
          const last = segRuns.at(-1);
          // Join wrapped lines: keep a hyphen-split word together, otherwise add a space.
          if (/[-­]$/.test(last.str)) last.str = last.str.replace(/[-­]$/, '');
          else if (!/\s$/.test(last.str)) last.str += ' ';
        }
        runs += segRuns.map((r) => runXml(r)).join('');
      });
    });
    xml += `<w:p><w:pPr>${tabs}<w:spacing w:before="${pt2twip(p.before)}" w:after="0" w:line="${pt2twip(spacing)}" w:lineRule="exact"/>` +
      `<w:ind w:left="${pt2twip(Math.max(0, indent))}"/></w:pPr>${runs}</w:p>`;
  }
  return xml + (isLast ? '' : `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/>${sectPr(page, margins)}</w:pPr></w:p>`);
}

/**
 * pages: [{ width, height, lines, background: { bytes, type } | null }]
 * mode: 'layout' | 'flow'
 */
export async function buildDocx(pages, mode = 'layout') {
  const zip = new JSZip();
  const docRels = [['rIdStyles', REL.styles, 'styles.xml'], ['rIdSettings', REL.settings, 'settings.xml']];
  const parts = [];
  // Word repeats the previous section's footer when a section has none, so one footer means one for every page.
  const imgId = (i) => (pages[i].background ? `rIdImg${i + 1}` : null);
  const footers = mode === 'layout' ? pages.map((p, i) => layoutFooter(p, imgId(i), i + 1)) : [];
  const hasFooters = footers.some(Boolean);
  let body = '';
  pages.forEach((page, i) => {
    const isLast = i === pages.length - 1;
    if (mode === 'flow') {
      body += flowPage(page, isLast);
      return;
    }
    const relId = imgId(i);
    const image = relId && [relId, REL.image, `media/page${i + 1}.${page.background.type}`];
    if (image) {
      zip.file(`word/${image[2]}`, page.background.bytes);
      docRels.push(image);
    }
    let footer = null;
    if (hasFooters) {
      const file = `footer${i + 1}.xml`;
      footer = { ...footers[i], relId: `rIdFooter${i + 1}` };
      zip.file(`word/${file}`, `${XML_HEAD}<w:ftr ${DOC_NS}>${footer.xml || SPACER}</w:ftr>`);
      if (image && footer.xml) zip.file(`word/_rels/${file}.rels`, rels([image]));
      docRels.push([footer.relId, REL.footer, file]);
      parts.push([`/word/${file}`, 'application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml']);
    }
    body += layoutPage(page, relId, i + 1, isLast, footer);
  });
  if (mode === 'flow') body += sectPr(pages.at(-1), flowMargins(pages.at(-1)));

  zip.file('[Content_Types].xml', contentTypes([
    ['/word/document.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'],
    ['/word/styles.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml'],
    ['/word/settings.xml', 'application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml'],
    ...parts,
  ]));
  zip.file('_rels/.rels', rels([['rId1', REL.doc, 'word/document.xml']]));
  zip.file('word/_rels/document.xml.rels', rels(docRels));
  zip.file('word/document.xml', `${XML_HEAD}<w:document ${DOC_NS}><w:body>${body}</w:body></w:document>`);
  zip.file('word/styles.xml', `${XML_HEAD}<w:styles xmlns:w="${NS.w}"><w:docDefaults>` +
    '<w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault>' +
    '</w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>');
  // Word's "compatibility mode" off; no auto-kerning surprises.
  zip.file('word/settings.xml', `${XML_HEAD}<w:settings xmlns:w="${NS.w}"><w:defaultTabStop w:val="720"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>`);
  return zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', compression: 'DEFLATE' });
}
