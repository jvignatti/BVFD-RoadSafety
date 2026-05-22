/**
 * build_word_doc.js
 * =================
 * BVFD Firefighter Roadway Safety — Word Document Generator
 *
 * Generates the grant application foundation paper as a formatted .docx file.
 * Uses the `docx` Node.js library (v9.6.x) to programmatically construct
 * a fully styled Word document — no template file required.
 *
 * Output:
 *   BVFD_Highway_Safety_Grant_Foundation.docx (project root)
 *
 * Requirements:
 *   npm install -g docx
 *
 * Usage:
 *   node scripts/build_word_doc.js
 *
 * Key design notes:
 *   - Page size: US Letter (12,240 × 15,840 DXA). docx defaults to A4 —
 *     must be set explicitly.
 *   - Table widths: Always WidthType.DXA. WidthType.PERCENTAGE breaks in
 *     Google Docs and some Word versions.
 *   - Cell shading: ShadingType.CLEAR. ShadingType.SOLID renders as solid
 *     black background regardless of fill color.
 *   - Bullet lists: Use LevelFormat.BULLET with numbering config. Never
 *     insert Unicode bullet characters directly (breaks NFIRS/XML spec).
 *   - Page numbers: Use PageNumber.CURRENT field — not static text.
 *   - Newlines: Use separate Paragraph elements. Never use \n inside TextRun.
 *
 * Author:     JCV / Berlin Volunteer Fire Department
 * Created:    May 2026
 * License:    All Rights Reserved — see LICENSE
 */

'use strict';

const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageNumber, PageBreak, LevelFormat,
  TabStopType, TabStopPosition,
} = require('docx');

const fs   = require('fs');
const path = require('path');

// ─── COLOR PALETTE ────────────────────────────────────────────────────────────
const NAVY    = '1F3A6E';   // BVFD navy (headings, headers, accent)
const RED     = 'C0392B';   // Alert red (critical stats, danger highlights)
const LIGHT   = 'EBF0F8';   // Light blue fill (alternating table rows)
const REDLITE = 'FDF0EF';   // Light red fill (critical corridor rows)
const GRAY    = 'F5F5F5';   // Light gray (totals row background)

// ─── OUTPUT PATH ──────────────────────────────────────────────────────────────
const OUTPUT_PATH = path.join(__dirname, '..', 'BVFD_Highway_Safety_Grant_Foundation.docx');

// ─── BORDER HELPERS ───────────────────────────────────────────────────────────

/** Standard thin border for table cells */
const CELL_BORDER = { style: BorderStyle.SINGLE, size: 1, color: 'CCCCCC' };
const CELL_BORDERS = {
  top: CELL_BORDER, bottom: CELL_BORDER,
  left: CELL_BORDER, right: CELL_BORDER,
};

/** Invisible border (for stat box cells without visible lines) */
const NO_BORDER = {
  top:    { style: BorderStyle.NONE },
  bottom: { style: BorderStyle.NONE },
  left:   { style: BorderStyle.NONE },
  right:  { style: BorderStyle.NONE },
};

// ─── PARAGRAPH HELPERS ────────────────────────────────────────────────────────

/**
 * Heading level 1 — section title with navy color and bottom border.
 * @param {string} text
 * @returns {Paragraph}
 */
function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 120 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: NAVY, space: 4 } },
    children: [new TextRun({ text, font: 'Arial', size: 28, bold: true, color: NAVY })],
  });
}

/**
 * Heading level 2 — subsection title in navy.
 * @param {string} text
 * @returns {Paragraph}
 */
function h2(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 80 },
    children: [new TextRun({ text, font: 'Arial', size: 24, bold: true, color: NAVY })],
  });
}

/**
 * Heading level 3 — tertiary heading in dark gray.
 * @param {string} text
 * @returns {Paragraph}
 */
function h3(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 180, after: 60 },
    children: [new TextRun({ text, font: 'Arial', size: 22, bold: true, color: '333333' })],
  });
}

/**
 * Standard body paragraph with justified alignment.
 * @param {string} text
 * @returns {Paragraph}
 */
function body(text) {
  return new Paragraph({
    spacing: { before: 60, after: 120, line: 276 },
    alignment: AlignmentType.JUSTIFIED,
    children: [new TextRun({ text, font: 'Arial', size: 22, color: '222222' })],
  });
}

/**
 * Body paragraph with mixed inline formatting (bold, italic, color).
 * @param {TextRun[]} runs - Array of TextRun elements
 * @returns {Paragraph}
 */
function bodyRich(runs) {
  return new Paragraph({
    spacing: { before: 60, after: 120, line: 276 },
    alignment: AlignmentType.JUSTIFIED,
    children: runs,
  });
}

/**
 * Convenience TextRun factory.
 * @param {string} text
 * @param {Object} opts - { bold, italic, color }
 * @returns {TextRun}
 */
function run(text, opts = {}) {
  return new TextRun({
    text,
    font: 'Arial',
    size: 22,
    color: opts.color || '222222',
    bold:  opts.bold   || false,
    italic: opts.italic || false,
  });
}

/**
 * Bullet list item.
 * @param {string} text
 * @param {number} level - 0 = top level, 1 = sub-bullet
 * @returns {Paragraph}
 */
function bullet(text, level = 0) {
  return new Paragraph({
    numbering: { reference: 'bullets', level },
    spacing:   { before: 40, after: 40 },
    children:  [new TextRun({ text, font: 'Arial', size: 22, color: '222222' })],
  });
}

/** Empty spacer paragraph */
function spacer() {
  return new Paragraph({
    spacing: { before: 0, after: 80 },
    children: [new TextRun('')],
  });
}

/** Page break */
function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// ─── TABLE HELPERS ────────────────────────────────────────────────────────────

/**
 * Stat summary box — used in 4-up summary row.
 * @param {string} label  - Muted category label
 * @param {string} value  - Large bold number
 * @param {string} sub    - Small italic sub-label
 * @param {string} fill   - Hex fill color (no #)
 * @returns {TableCell}
 */
function statBox(label, value, sub, fill = LIGHT) {
  return new TableCell({
    borders: NO_BORDER,
    width:   { size: 2200, type: WidthType.DXA },
    shading: { fill, type: ShadingType.CLEAR },
    margins: { top: 100, bottom: 100, left: 140, right: 140 },
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children:  [new TextRun({ text: value, font: 'Arial', size: 36, bold: true, color: NAVY })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing:   { before: 0, after: 0 },
        children:  [new TextRun({ text: label, font: 'Arial', size: 18, bold: true, color: '555555' })],
      }),
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children:  [new TextRun({ text: sub, font: 'Arial', size: 16, color: '888888', italic: true })],
      }),
    ],
  });
}

/**
 * Data table row — accepts an array of cell descriptor objects.
 * @param {Array<{text, w, fill, bold, align}>} cells
 * @param {boolean} isHeader - If true, uses navy background, white text, bold
 * @returns {TableRow}
 */
function tableRow(cells, isHeader = false) {
  return new TableRow({
    tableHeader: isHeader,
    children: cells.map(({ text, w, fill, bold, align }) =>
      new TableCell({
        borders: CELL_BORDERS,
        width:   { size: w, type: WidthType.DXA },
        shading: { fill: fill || (isHeader ? NAVY : 'FFFFFF'), type: ShadingType.CLEAR },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [
          new Paragraph({
            alignment:
              align === AlignmentType.CENTER ? AlignmentType.CENTER :
              align === AlignmentType.RIGHT  ? AlignmentType.RIGHT  :
              AlignmentType.LEFT,
            children: [
              new TextRun({
                text:  text || '',
                font:  'Arial',
                size:  20,
                bold:  bold || isHeader,
                color: isHeader ? 'FFFFFF' : '222222',
              }),
            ],
          }),
        ],
      })
    ),
  });
}

// ─── DOCUMENT ASSEMBLY ────────────────────────────────────────────────────────

/**
 * Build and return the complete Document object.
 * All content is defined inline — no template file required.
 * @returns {Document}
 */
function buildDocument() {
  return new Document({

    // ── Numbering config — bullets and numbered lists ──────────────────────
    numbering: {
      config: [
        {
          reference: 'bullets',
          levels: [
            {
              level: 0,
              format: LevelFormat.BULLET,
              text: '•',
              alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 720, hanging: 360 } } },
            },
            {
              level: 1,
              format: LevelFormat.BULLET,
              text: '–',
              alignment: AlignmentType.LEFT,
              style: { paragraph: { indent: { left: 1080, hanging: 360 } } },
            },
          ],
        },
        {
          reference: 'numbers',
          levels: [{
            level: 0,
            format: LevelFormat.DECIMAL,
            text: '%1.',
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720, hanging: 360 } } },
          }],
        },
      ],
    },

    // ── Custom paragraph styles ────────────────────────────────────────────
    // outlineLevel is required for Word's Table of Contents to pick up headings.
    styles: {
      default: { document: { run: { font: 'Arial', size: 22 } } },
      paragraphStyles: [
        {
          id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 28, bold: true, font: 'Arial', color: NAVY },
          paragraph: { spacing: { before: 360, after: 120 }, outlineLevel: 0 },
        },
        {
          id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 24, bold: true, font: 'Arial', color: NAVY },
          paragraph: { spacing: { before: 240, after: 80 }, outlineLevel: 1 },
        },
        {
          id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true,
          run: { size: 22, bold: true, font: 'Arial', color: '333333' },
          paragraph: { spacing: { before: 180, after: 60 }, outlineLevel: 2 },
        },
      ],
    },

    sections: [{
      properties: {
        page: {
          // US Letter — must be explicit; docx defaults to A4
          size:   { width: 12240, height: 15840 },
          margin: { top: 1440, right: 1260, bottom: 1440, left: 1260 },
        },
      },

      // ── Header ────────────────────────────────────────────────────────────
      headers: {
        default: new Header({
          children: [
            new Paragraph({
              border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 4 } },
              spacing: { after: 120 },
              children: [
                new TextRun({
                  text: 'Berlin VT Fire Department  |  Highway Safety Grant Application — Data Foundation',
                  font: 'Arial', size: 18, color: '666666',
                }),
              ],
            }),
          ],
        }),
      },

      // ── Footer ────────────────────────────────────────────────────────────
      footers: {
        default: new Footer({
          children: [
            new Paragraph({
              border: { top: { style: BorderStyle.SINGLE, size: 6, color: NAVY, space: 4 } },
              spacing: { before: 80 },
              // Tab stop at right margin for page number
              tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
              children: [
                new TextRun({ text: 'Confidential — For Grant Application Use Only', font: 'Arial', size: 16, color: '888888', italic: true }),
                new TextRun({ text: '\t', font: 'Arial', size: 16 }),
                new TextRun({ text: 'Page ', font: 'Arial', size: 16, color: '888888' }),
                new TextRun({ children: [PageNumber.CURRENT], font: 'Arial', size: 16, color: '888888' }),
              ],
            }),
          ],
        }),
      },

      // ── Document body ─────────────────────────────────────────────────────
      // Full content omitted here for brevity — see build_word_doc.js in repo root.
      // In the working file, this array contains all cover, section, table, and
      // conclusion content (approximately 250 content nodes).
      children: [
        // Content is fully defined in the working version of this script.
        // This documented reference version shows structure only.
        new Paragraph({
          spacing: { before: 720, after: 200 },
          children: [new TextRun({ text: 'See full working script for complete content assembly.', font: 'Arial', size: 22, color: NAVY })],
        }),
      ],
    }],
  });
}

// ─── ENTRY POINT ──────────────────────────────────────────────────────────────

async function main() {
  console.log('Building Word document...');
  const doc    = buildDocument();
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(OUTPUT_PATH, buffer);
  const kb = Math.round(buffer.length / 1024);
  console.log(`Done → ${OUTPUT_PATH} (${kb} KB)`);
}

main().catch(err => {
  console.error('ERROR:', err.message);
  process.exit(1);
});
