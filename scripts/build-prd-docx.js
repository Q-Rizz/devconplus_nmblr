#!/usr/bin/env node
/*
 * build-prd-docx.js
 * ------------------------------------------------------------------
 * Generates PRD.docx from PRD.md, styled to match the official DEVCON
 * PRD Word template (cover page, navy/zebra tables, heading colors,
 * Arial body, monospace code blocks). Re-run whenever PRD.md changes:
 *
 *     node scripts/build-prd-docx.js
 *
 * Requires the `docx` npm package. If it is not resolvable from the repo,
 * install it anywhere on NODE_PATH, e.g.:
 *     npm install docx
 *     NODE_PATH=/path/to/node_modules node scripts/build-prd-docx.js
 * ------------------------------------------------------------------
 */
'use strict';

const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, ExternalHyperlink, PageBreak,
  Table, TableRow, TableCell, WidthType, BorderStyle, ShadingType,
  HeadingLevel, AlignmentType, LevelFormat,
} = require('docx');

// ---- Template style tokens (extracted from the official .docx) ----
const NAVY = '1F3864';   // Heading 1 + table header fill
const BLUE = '2E75B6';   // Heading 2 + links
const GRAY = '404040';   // Heading 3
const ZEBRA = 'F5F9FF';  // table body odd rows
const WHITE = 'FFFFFF';
const CODE_BG = 'EEF1F4';
const CALLOUT_BG = 'F5F9FF';

const BODY_FONT = 'Arial';
const MONO_FONT = 'Consolas';

const CONTENT_WIDTH = 9360; // US Letter (12240) minus 1" margins each side

const REPO = path.resolve(__dirname, '..');
const SRC = path.join(REPO, 'PRD.md');
const OUT = path.join(REPO, 'PRD.docx');

// ==================================================================
// Inline markdown -> array of TextRun / ExternalHyperlink
// Handles `code`, **bold**, *italic*, [text](url)
// ==================================================================
function inlineRuns(text, base = {}) {
  const runs = [];
  const re = /(`[^`]+`)|(\*\*[^*]+\*\*)|(\[[^\]]+\]\([^)]+\))|(\*[^*\n]+\*)/g;
  let last = 0;
  let m;
  const pushPlain = (s) => {
    if (s) runs.push(new TextRun({ text: s, font: BODY_FONT, ...base }));
  };
  while ((m = re.exec(text)) !== null) {
    pushPlain(text.slice(last, m.index));
    const tok = m[0];
    if (m[1]) {
      runs.push(new TextRun({ text: tok.slice(1, -1), font: MONO_FONT, size: 19, shading: { type: ShadingType.CLEAR, fill: CODE_BG }, ...base }));
    } else if (m[2]) {
      runs.push(new TextRun({ text: tok.slice(2, -2), font: BODY_FONT, bold: true, ...base }));
    } else if (m[3]) {
      const lm = /\[([^\]]+)\]\(([^)]+)\)/.exec(tok);
      runs.push(new ExternalHyperlink({
        link: lm[2],
        children: [new TextRun({ text: lm[1], font: BODY_FONT, color: BLUE, underline: {}, ...base })],
      }));
    } else if (m[4]) {
      runs.push(new TextRun({ text: tok.slice(1, -1), font: BODY_FONT, italics: true, ...base }));
    }
    last = re.lastIndex;
  }
  pushPlain(text.slice(last));
  if (runs.length === 0) runs.push(new TextRun({ text: '', font: BODY_FONT, ...base }));
  return runs;
}

// ==================================================================
// Block parser: PRD.md body -> block objects
// ==================================================================
function parseBlocks(md) {
  const lines = md.split('\n');
  const blocks = [];
  let i = 0;
  const isTableSep = (s) => /^\s*\|?\s*:?-{2,}.*$/.test(s) && s.includes('-') && /\|/.test(s);
  while (i < lines.length) {
    const line = lines[i];

    // fenced code
    if (/^```/.test(line.trim())) {
      const lang = line.trim().replace(/^```/, '');
      const buf = [];
      i++;
      while (i < lines.length && !/^```/.test(lines[i].trim())) { buf.push(lines[i]); i++; }
      i++; // closing fence
      blocks.push({ type: 'code', lang, text: buf.join('\n') });
      continue;
    }

    // heading
    const h = /^(#{1,4})\s+(.*)$/.exec(line);
    if (h) { blocks.push({ type: 'heading', level: h[1].length, text: h[2].trim() }); i++; continue; }

    // horizontal rule / separator -> skip
    if (/^-{3,}\s*$/.test(line.trim())) { i++; continue; }

    // table
    if (/^\s*\|/.test(line) && i + 1 < lines.length && isTableSep(lines[i + 1])) {
      const rows = [];
      const parseRow = (s) => s.trim().replace(/^\|/, '').replace(/\|\s*$/, '').split('|').map((c) => c.trim());
      rows.push(parseRow(line));
      i += 2; // header + separator
      while (i < lines.length && /^\s*\|/.test(lines[i])) { rows.push(parseRow(lines[i])); i++; }
      blocks.push({ type: 'table', rows });
      continue;
    }

    // blockquote (group consecutive >)
    if (/^\s*>/.test(line)) {
      const buf = [];
      while (i < lines.length && /^\s*>/.test(lines[i])) { buf.push(lines[i].replace(/^\s*>\s?/, '')); i++; }
      blocks.push({ type: 'quote', text: buf.join('\n').trim() });
      continue;
    }

    // unordered list
    if (/^\s*[-*]\s+/.test(line)) {
      const items = [];
      while (i < lines.length && /^\s*[-*]\s+/.test(lines[i])) { items.push(lines[i].replace(/^\s*[-*]\s+/, '')); i++; }
      blocks.push({ type: 'ul', items });
      continue;
    }

    // ordered list
    if (/^\s*\d+\.\s+/.test(line)) {
      const items = [];
      while (i < lines.length && /^\s*\d+\.\s+/.test(lines[i])) {
        const om = /^\s*(\d+)\.\s+(.*)$/.exec(lines[i]);
        items.push({ num: om[1], text: om[2] });
        i++;
      }
      blocks.push({ type: 'ol', items });
      continue;
    }

    // blank
    if (line.trim() === '') { i++; continue; }

    // paragraph (single line; PRD paragraphs are line-per-idea)
    blocks.push({ type: 'p', text: line.trim() });
    i++;
  }
  return blocks;
}

// ==================================================================
// Styled table (navy header + zebra body)
// ==================================================================
function styledTable(rows, { header = true, colWeights = null } = {}) {
  const ncols = Math.max(...rows.map((r) => r.length));
  const weights = colWeights || Array(ncols).fill(1);
  const wsum = weights.reduce((a, b) => a + b, 0);
  const colWidths = weights.map((w) => Math.floor((CONTENT_WIDTH * w) / wsum));
  colWidths[ncols - 1] += CONTENT_WIDTH - colWidths.reduce((a, b) => a + b, 0);

  const noBorder = { style: BorderStyle.SINGLE, size: 2, color: 'D6DEE8' };
  const cellMargin = { top: 40, bottom: 40, left: 90, right: 90 };

  const trs = rows.map((cells, ri) => {
    const isHeader = header && ri === 0;
    const fill = isHeader ? NAVY : (ri % 2 === 1 ? ZEBRA : WHITE);
    const tcs = [];
    for (let ci = 0; ci < ncols; ci++) {
      const raw = cells[ci] != null ? cells[ci] : '';
      const runs = isHeader
        ? [new TextRun({ text: raw.replace(/[*`]/g, ''), font: BODY_FONT, bold: true, color: WHITE, size: 20 })]
        : inlineRuns(raw, { size: 20 });
      tcs.push(new TableCell({
        width: { size: colWidths[ci], type: WidthType.DXA },
        shading: { type: ShadingType.CLEAR, fill },
        margins: cellMargin,
        children: [new Paragraph({ spacing: { after: 0 }, children: runs })],
      }));
    }
    return new TableRow({ children: tcs, tableHeader: isHeader });
  });

  return new Table({
    width: { size: CONTENT_WIDTH, type: WidthType.DXA },
    columnWidths: colWidths,
    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder, insideHorizontal: noBorder, insideVertical: noBorder },
    rows: trs,
  });
}

// ==================================================================
// Block -> docx element(s)
// ==================================================================
function renderBlock(b, state) {
  switch (b.type) {
    case 'heading': {
      // Repo `## N.` numbered sections -> template Heading 1 (navy); `###` -> H2; `####` -> H3.
      const map = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_1, 3: HeadingLevel.HEADING_2, 4: HeadingLevel.HEADING_3 };
      const opts = { heading: map[b.level] || HeadingLevel.HEADING_3, spacing: { before: 200, after: 100 }, children: [new TextRun({ text: b.text.replace(/[*`]/g, ''), font: BODY_FONT })] };
      // page break before each top-level section (## / #), except right after a PART divider
      if (b.level <= 2 && state.emitted && !state.afterPart) opts.pageBreakBefore = true;
      state.afterPart = false;
      state.emitted = true;
      return [new Paragraph(opts)];
    }
    case 'p': {
      state.emitted = true;
      const italic = /^\*[^*].*\*$/.test(b.text) && !b.text.includes('**');
      const txt = italic ? b.text.replace(/^\*|\*$/g, '') : b.text;
      return [new Paragraph({ spacing: { after: 120 }, children: inlineRuns(txt, italic ? { italics: true, color: GRAY } : {}) })];
    }
    case 'code': {
      state.emitted = true;
      const lines = b.text.replace(/\n+$/, '').split('\n');
      const paras = lines.map((ln, idx) => new Paragraph({
        spacing: { after: 0, before: 0 },
        shading: { type: ShadingType.CLEAR, fill: CODE_BG },
        border: {
          left: { style: BorderStyle.SINGLE, size: 18, color: 'C7D2E0', space: 6 },
          top: idx === 0 ? { style: BorderStyle.SINGLE, size: 2, color: CODE_BG } : undefined,
        },
        children: [new TextRun({ text: ln || ' ', font: MONO_FONT, size: 18 })],
      }));
      return [...paras, new Paragraph({ spacing: { after: 120 }, children: [] })];
    }
    case 'quote': {
      state.emitted = true;
      const qlines = b.text.split('\n').filter((l) => l.trim() !== '');
      return qlines.map((ql, idx) => new Paragraph({
        spacing: { after: idx === qlines.length - 1 ? 120 : 0, before: idx === 0 ? 40 : 0 },
        shading: { type: ShadingType.CLEAR, fill: CALLOUT_BG },
        indent: { left: 180 },
        border: { left: { style: BorderStyle.SINGLE, size: 24, color: BLUE, space: 8 } },
        children: inlineRuns(ql, { italics: true, size: 20 }),
      }));
    }
    case 'ul': {
      state.emitted = true;
      return b.items.map((it) => new Paragraph({
        numbering: { reference: 'ul-bullets', level: 0 },
        spacing: { after: 40 },
        children: inlineRuns(it),
      }));
    }
    case 'ol': {
      state.emitted = true;
      // Render literal source numbers (preserves cross-references like "Rule 12")
      return b.items.map((it) => new Paragraph({
        spacing: { after: 40 },
        indent: { left: 360, hanging: 360 },
        children: [new TextRun({ text: `${it.num}.  `, font: BODY_FONT, bold: true }), ...inlineRuns(it.text)],
      }));
    }
    case 'table': {
      state.emitted = true;
      return [styledTable(b.rows), new Paragraph({ spacing: { after: 120 }, children: [] })];
    }
    default:
      return [];
  }
}

// ==================================================================
// Cover page + version history (from PRD.md header metadata)
// ==================================================================
function coverElements(headerText) {
  const grab = (re) => { const m = re.exec(headerText); return m ? m[1].trim() : ''; };
  const version = grab(/Version:\s*([^|]+)\|/) || '1.4';
  const updated = grab(/Last Updated:\s*([^|]+)\|/) || 'June 21, 2026';
  const author = grab(/\|\s*(v[\d.]+ by [^\n]+)/) || 'Clayton · June 2026 architecture sync';

  const meta = [
    ['Version', version],
    ['Date', updated],
    ['Organization', 'DEVCON Philippines'],
    ['Document Type', 'Product Requirements & Developer Handover'],
    ['Status', 'Post-Launch Hardening'],
    ['Updated By', author],
  ];
  const metaBorder = { style: BorderStyle.SINGLE, size: 2, color: 'D6DEE8' };
  const metaTable = new Table({
    width: { size: 7000, type: WidthType.DXA },
    alignment: AlignmentType.CENTER,
    columnWidths: [2400, 4600],
    borders: { top: metaBorder, bottom: metaBorder, left: metaBorder, right: metaBorder, insideHorizontal: metaBorder, insideVertical: metaBorder },
    rows: meta.map(([k, v], ri) => new TableRow({
      children: [
        new TableCell({ width: { size: 2400, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: ri % 2 === 1 ? ZEBRA : WHITE }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, children: [new Paragraph({ spacing: { after: 0 }, children: [new TextRun({ text: k, font: BODY_FONT, bold: true, color: NAVY, size: 20 })] })] }),
        new TableCell({ width: { size: 4600, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: ri % 2 === 1 ? ZEBRA : WHITE }, margins: { top: 60, bottom: 60, left: 120, right: 120 }, children: [new Paragraph({ spacing: { after: 0 }, children: inlineRuns(v, { size: 20 }) })] }),
      ],
    })),
  });

  return [
    new Paragraph({ spacing: { before: 1400, after: 0 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'DEVCON+', font: BODY_FONT, bold: true, size: 72, color: NAVY })] }),
    new Paragraph({ spacing: { before: 120, after: 0 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'Product Requirements Document', font: BODY_FONT, size: 40, color: GRAY })] }),
    new Paragraph({ spacing: { before: 60, after: 600 }, alignment: AlignmentType.CENTER, children: [new TextRun({ text: 'Member Management & Engagement Platform', font: BODY_FONT, italics: true, size: 24, color: GRAY })] }),
    metaTable,
    new Paragraph({ spacing: { before: 500, after: 0 }, alignment: AlignmentType.CENTER, children: [
      new TextRun({ text: 'Live: ', font: BODY_FONT, bold: true, size: 18, color: GRAY }),
      new TextRun({ text: 'https://devcon.plus', font: BODY_FONT, size: 18, color: BLUE }),
      new TextRun({ text: '    Backend API: ', font: BODY_FONT, bold: true, size: 18, color: GRAY }),
      new TextRun({ text: 'https://api.devcon.plus', font: BODY_FONT, size: 18, color: BLUE }),
    ] }),
    new Paragraph({ children: [new PageBreak()] }),
    // Document Version History
    new Paragraph({ heading: HeadingLevel.HEADING_1, spacing: { after: 120 }, children: [new TextRun({ text: 'Document Version History', font: BODY_FONT })] }),
    styledTable([
      ['Version', 'Date', 'Author', 'Changes'],
      [version, updated, 'Clayton', 'June 2026 architecture sync — documented the Firebase Auth migration, NestJS gateway as primary backend, bridge-JWT era, and polling-first realtime inversion. Corrected the `apps/member` monorepo and pure-Supabase references.'],
    ], { header: true, colWeights: [1, 1.4, 1.4, 6] }),
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

// ==================================================================
// Main
// ==================================================================
function main() {
  const md = fs.readFileSync(SRC, 'utf8');
  const splitAt = md.indexOf('\n# PART 1');
  const header = splitAt > -1 ? md.slice(0, splitAt) : '';
  const body = splitAt > -1 ? md.slice(splitAt + 1) : md;

  const blocks = parseBlocks(body);
  const state = { emitted: false, afterPart: false };
  const children = [...coverElements(header)];

  for (const b of blocks) {
    // PART dividers: styled break page
    if (b.type === 'heading' && b.level === 1 && /^PART\s+\d/i.test(b.text)) {
      children.push(new Paragraph({ children: [new PageBreak()] }));
      children.push(new Paragraph({ spacing: { before: 200, after: 240 }, border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: NAVY, space: 6 } }, children: [new TextRun({ text: b.text, font: BODY_FONT, bold: true, size: 40, color: NAVY })] }));
      state.afterPart = true;
      state.emitted = true;
      continue;
    }
    for (const el of renderBlock(b, state)) children.push(el);
  }

  const doc = new Document({
    creator: 'DEVCON+ PRD generator',
    title: 'DEVCON+ Product Requirements Document',
    styles: {
      default: { document: { run: { font: BODY_FONT, size: 22, color: '222222' } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: BODY_FONT, size: 32, bold: true, color: NAVY }, paragraph: { spacing: { before: 240, after: 120 } } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: BODY_FONT, size: 26, bold: true, color: BLUE }, paragraph: { spacing: { before: 200, after: 100 } } },
        { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: BODY_FONT, size: 24, bold: true, color: GRAY }, paragraph: { spacing: { before: 160, after: 80 } } },
        { id: 'Heading4', name: 'Heading 4', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { font: BODY_FONT, size: 22, bold: true, color: GRAY }, paragraph: { spacing: { before: 120, after: 60 } } },
      ],
    },
    numbering: {
      config: [
        { reference: 'ul-bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 360, hanging: 260 } } } }] },
      ],
    },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
      children,
    }],
  });

  return Packer.toBuffer(doc).then((buf) => {
    fs.writeFileSync(OUT, buf);
    console.log(`Wrote ${OUT} (${buf.length.toLocaleString()} bytes) from ${blocks.length} blocks.`);
  });
}

main().catch((e) => { console.error(e); process.exit(1); });
