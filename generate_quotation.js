"use strict";

/**
 * generate_quotation.js
 * ---------------------
 * Generates a 2-page MOH tender cover letter (.docx) for
 * Al Sultan United Medical Co. (SUMC), Kuwait.
 *
 * Usage: node generate_quotation.js input.json [output-base-name]
 * Output path: C:\Users\intern.sumc\Desktop\Converter 1\watched_word\
 */

const fs   = require("fs");
const path = require("path");
require("dotenv").config();

const {
  Document,
  Packer,
  Paragraph,
  Table,
  TableRow,
  TableCell,
  TextRun,
  ImageRun,
  AlignmentType,
  WidthType,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  PageBreak,
  UnderlineType,
  Tab,
  TabStopType,
  TabStopPosition,
} = require("docx");

// ─── constants ────────────────────────────────────────────────────────────────

const FONT      = "Calibri";
const SZ        = 22;   // 11 pt  (half-points)
const SZ_SM     = 18;   // 9 pt
const SZ_MD     = 20;   // 10 pt

const MARGIN_DXA = 1440;  // all four page margins

// Table column widths (DXA)
const CW = [600, 4200, 800, 1850, 1850];   // total = 9300
const TABLE_W = CW.reduce((a, b) => a + b, 0);

const CELL_MARGINS = { top: 80, bottom: 80, left: 120, right: 120 };

const BD_SINGLE  = { style: BorderStyle.SINGLE, size: 6, color: "000000" };
const ALL_BORDS  = { top: BD_SINGLE, bottom: BD_SINGLE, left: BD_SINGLE, right: BD_SINGLE, insideH: BD_SINGLE, insideV: BD_SINGLE };
const CELL_BORDS = { top: BD_SINGLE, bottom: BD_SINGLE, left: BD_SINGLE, right: BD_SINGLE };

const HDR_SHADE  = { type: ShadingType.CLEAR, color: "auto", fill: "BDD7EE" };

// Logo dimensions (logo_word.png is 2582x1632 — scale to 160x101)
const LOGO_PATH = path.join(__dirname, "logo_word.png");
const LOGO_W    = 160;
const LOGO_H    = 101;

// ─── helpers ──────────────────────────────────────────────────────────────────

/** Format a number with comma thousands and 3 decimal places, e.g. 4950 → "4,950.000" */
function fmtKWD(num) {
  if (num === undefined || num === null || num === "") return "";
  const n = Number(num);
  if (Number.isNaN(n)) return "";
  const fixed = n.toFixed(3);
  const [int, dec] = fixed.split(".");
  const intFmt = int.replace(/\B(?=(\d{3})+(?!\d))/g, ",");
  return `${intFmt}.${dec}`;
}

/** Load the logo buffer once at startup */
let _logoBuf = null;
function logoBuf() {
  if (!_logoBuf) {
    _logoBuf = fs.readFileSync(LOGO_PATH);
  }
  return _logoBuf;
}

/** Centered paragraph containing the logo image */
function logoPara() {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing:   { before: 0, after: 100 },
    children:  [
      new ImageRun({
        data:           logoBuf(),
        transformation: { width: LOGO_W, height: LOGO_H },
      }),
    ],
  });
}

/** Empty paragraph */
function blank(space = 0) {
  return new Paragraph({
    children: [new TextRun({ text: "", font: FONT, size: SZ })],
    spacing:  { before: space, after: 0 },
  });
}

/** Generic TextRun */
function r(text, opts = {}) {
  return new TextRun({
    text,
    font:      FONT,
    size:      opts.sz        ?? SZ,
    bold:      opts.bold      ?? false,
    underline: opts.ul        ?? undefined,
    color:     opts.color     ?? undefined,
    // Disable spell-check/auto-hyperlink via noProof flag
  });
}

const UL = { type: UnderlineType.SINGLE };

/** Simple single-run paragraph */
function p(text, opts = {}) {
  return new Paragraph({
    alignment: opts.align ?? AlignmentType.LEFT,
    spacing:   { before: opts.before ?? 0, after: opts.after ?? 0 },
    children:  [r(text, opts)],
  });
}

/** Bold-only paragraph */
function bold(text, align = AlignmentType.LEFT) {
  return p(text, { bold: true, align });
}

/** Subject line: "LABEL:" [tab] underlined-bold content — label is bold, no underline */
function subjectLine(label, content) {
  return new Paragraph({
    tabStops: [{ type: TabStopType.LEFT, position: TabStopPosition.MAX }],
    spacing: { before: 0, after: 0 },
    children: [
      r(label, { bold: true }),
      new Tab(),
      r("", { bold: true }),           // tiny reset
    ].concat(
      // We embed the tab as a real Tab object then the underlined content
      []
    ),
  });
}

/**
 * Subject block — two lines:
 *   SUBJECT:      <tender>     (bold label, bold+ul content, uses tab)
 *                 CLOSING DATE: <date>   (indented, bold+ul)
 */
function subjectBlock(tender_no, closing_date) {
  // Tab stop from paragraph start (1100 is roughly 0.76 inches, tight against "SUBJECT:")
  const TAB_POS = 1100;
  return [
    new Paragraph({
      tabStops: [{ type: TabStopType.LEFT, position: TAB_POS }],
      spacing:  { before: 0, after: 0 },
      children: [
        r("SUBJECT:", { bold: true }),
        new Tab(),
        r(`MOH Tender No. ${tender_no}`, { bold: true, ul: UL }),
      ],
    }),
    new Paragraph({
      indent:   { left: TAB_POS },
      spacing:  { before: 0, after: 0 },
      children: [
        r(`CLOSING DATE:  ${closing_date}`, { bold: true, ul: UL }),
      ],
    }),
  ];
}

/** Justified paragraph — mixed runs */
function justifiedPara(runs) {
  return new Paragraph({
    alignment: AlignmentType.JUSTIFIED,
    spacing:   { before: 0, after: 0 },
    children:  runs,
  });
}

/** Table cell helper */
function tc(children, opts = {}) {
  return new TableCell({
    width:         { size: opts.w ?? CW[0], type: WidthType.DXA },
    verticalAlign: opts.va      ?? VerticalAlign.CENTER,
    shading:       opts.shade   ?? undefined,
    columnSpan:    opts.span    ?? 1,
    margins:       CELL_MARGINS,
    borders:       CELL_BORDS,
    children,
  });
}

// ─── PAGE 1 ───────────────────────────────────────────────────────────────────

function page1(d) {
  const today = new Date();
  const dateStr = `${String(today.getDate()).padStart(2, "0")}/${String(today.getMonth() + 1).padStart(2, "0")}/${today.getFullYear()}`;

  return [
    // Logo
    logoPara(),

    // REF and DATE — right-aligned
    p(`REF. POC/01-${d.ref_number}/${d.year}`, { align: AlignmentType.RIGHT }),
    p(`DATE: ${dateStr}`,                      { align: AlignmentType.RIGHT }),

    blank(),

    // Addressee — bold
    bold("THE DIRECTOR"),
    bold("BIO-MEDICAL ENGINEERING ADMINISTRATION"),
    bold("MINISTRY OF HEALTH"),
    bold("KUWAIT"),

    blank(),

    // Subject block
    ...subjectBlock(d.tender_no, d.closing_date),

    blank(),

    // Dear Sir,
    p("Dear Sir,"),

    blank(),

    // Mixed-run body paragraph (justified)
    justifiedPara([
      r("Based on the above-mentioned subject, "),
      r(process.env.COMPANY_NAME_LONG || "AL SULTAN UNITED MEDICAL COMPANY", { bold: true }),
      r(` is pleased to submit their offer for `),
      r(`${d.product_category}.`, { bold: true }),
    ]),

    blank(),

    justifiedPara([
      r("We hope the above offer will meet with your requirements and favor us with your valuable order."),
    ]),

    blank(),

    justifiedPara([
      r("Thank you for your co-operation and assistance."),
    ]),

    blank(),

    // Sign-off
    p("Best regards,", { bold: true }),
    blank(),
    blank(),
    blank(),
    p(process.env.SIGNATORY_NAME || "Hussam Al-Saffouri", { bold: true }),
    p(process.env.SIGNATORY_TITLE || "Manager | Operations", { bold: true }),

    // Page break
    new Paragraph({ children: [new PageBreak()] }),
  ];
}

// ─── PAGE 2 ───────────────────────────────────────────────────────────────────

function page2(d) {
  const contStr = `Cont./………………… POC/01-${d.ref_number}/${d.year}………………… Page 2/2`;

  // ── Header row ──────────────────────────────────────────────────────────────
  const hdrRow = new TableRow({
    tableHeader: true,
    children: [
      tc(
        [new Paragraph({ alignment: AlignmentType.CENTER, children: [r("NO.", { bold: true })] })],
        { w: CW[0], shade: HDR_SHADE }
      ),
      tc(
        [new Paragraph({ alignment: AlignmentType.CENTER, children: [r("DESCRIPTION", { bold: true })] })],
        { w: CW[1], shade: HDR_SHADE }
      ),
      tc(
        [new Paragraph({ alignment: AlignmentType.CENTER, children: [r("QTY", { bold: true })] })],
        { w: CW[2], shade: HDR_SHADE }
      ),
      // "Unit Price" / "KWD" — two separate paragraphs
      tc(
        [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [r("Unit Price", { bold: true })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, children: [r("KWD",        { bold: true })] }),
        ],
        { w: CW[3], shade: HDR_SHADE }
      ),
      // "Total Price" / "KWD" — two separate paragraphs
      tc(
        [
          new Paragraph({ alignment: AlignmentType.CENTER, children: [r("Total Price", { bold: true })] }),
          new Paragraph({ alignment: AlignmentType.CENTER, children: [r("KWD",         { bold: true })] }),
        ],
        { w: CW[4], shade: HDR_SHADE }
      ),
    ],
  });

  // ── Data rows ───────────────────────────────────────────────────────────────
  const dataRows = (d.items || []).map((item) =>
    new TableRow({
      children: [
        tc(
          [new Paragraph({ alignment: AlignmentType.CENTER, children: [r(String(item.sl_no ?? ""))] })],
          { w: CW[0] }
        ),
        tc(
          [
            new Paragraph({ children: [r(String(item.description ?? ""), { bold: true, sz: SZ_MD })] }),
            new Paragraph({ children: [r(`SMN NO: ${item.smn_no ?? ""}`, { sz: SZ_SM })] }),
          ],
          { w: CW[1] }
        ),
        tc(
          [new Paragraph({ alignment: AlignmentType.CENTER, children: [r(String(item.quantity ?? ""))] })],
          { w: CW[2] }
        ),
        tc(
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [r(fmtKWD(item.unit_price_kwd))] })],
          { w: CW[3] }
        ),
        tc(
          [new Paragraph({ alignment: AlignmentType.RIGHT, children: [r(fmtKWD(item.total_price_kwd))] })],
          { w: CW[4] }
        ),
      ],
    })
  );

  // ── Total row — cols 1–4 merged with label, col 5 has value ────────────────
  const totalRow = new TableRow({
    children: [
      // Columns 1–4 merged: "TOTAL PRICE KWD" right-aligned, bold
      tc(
        [new Paragraph({ alignment: AlignmentType.RIGHT, children: [r("TOTAL PRICE KWD", { bold: true })] })],
        { w: CW[0] + CW[1] + CW[2] + CW[3], span: 4 }
      ),
      // Column 5: grand total value, right-aligned, bold
      tc(
        [new Paragraph({ alignment: AlignmentType.RIGHT, children: [r(fmtKWD(d.total_price_kwd), { bold: true })] })],
        { w: CW[4] }
      ),
    ],
  });

  // ── Terms ───────────────────────────────────────────────────────────────────
  const termLines = [
    `-  Price               :   Franco in Kuwaiti Dinars`,
    `-  Validity            :   ${d.validity ?? ""}`,
    `-  Delivery            :   ${d.delivery ?? ""}`,
    `-  Manufacturer        :   ${d.manufacturer ?? ""}`,
    `-  Method of Shipment  :   ${d.shipment_method ?? ""}`,
  ];

  return [
    // Logo
    logoPara(),

    // Continuation line — centered
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing:   { before: 0, after: 0 },
      children:  [r(contStr)],
    }),

    blank(),

    // Subject block (repeated)
    ...subjectBlock(d.tender_no, d.closing_date),

    blank(),

    // "SUMMARY OF PRICES & TERMS" — centered, bold, underlined
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing:   { before: 0, after: 0 },
      children:  [r("SUMMARY OF PRICES & TERMS", { bold: true, ul: UL })],
    }),

    blank(),

    // Price summary table
    new Table({
      width:        { size: TABLE_W, type: WidthType.DXA },
      borders:      ALL_BORDS,
      columnWidths: CW,
      rows:         [hdrRow, ...dataRows, totalRow],
    }),

    blank(),

    // "Terms & Conditions:" — bold + underlined
    new Paragraph({
      spacing: { before: 0, after: 0 },
      children: [r("Terms & Conditions:", { bold: true, ul: UL })],
    }),

    // Term lines
    ...termLines.map((t) => p(t)),
  ];
}

// ─── Document assembly ────────────────────────────────────────────────────────

function buildDocument(d) {
  return new Document({
    styles: {
      default: {
        document: {
          run:       { font: FONT, size: SZ },
          paragraph: { spacing: { after: 0 } },
        },
      },
    },
    sections: [
      {
        properties: {
          page: {
            size:   { width: 11906, height: 16838 },   // A4 in DXA (20ths of a pt)
            margin: { top: MARGIN_DXA, right: MARGIN_DXA, bottom: MARGIN_DXA, left: MARGIN_DXA },
          },
        },
        children: [...page1(d), ...page2(d)],
      },
    ],
  });
}

// ─── Entry point ──────────────────────────────────────────────────────────────

async function main() {
  const inputJsonPath = process.argv[2];
  if (!inputJsonPath) {
    process.stderr.write("Usage: node generate_quotation.js <path-to-input.json> [output-base-name]\n");
    process.exit(1);
  }

  // Read + parse (strip BOM for PowerShell compat)
  let data;
  try {
    const raw = fs.readFileSync(inputJsonPath, "utf-8").replace(/^\uFEFF/, "");
    data = JSON.parse(raw);
  } catch (err) {
    process.stderr.write(`ERROR: Cannot read/parse input JSON: ${err.message}\n`);
    process.exit(1);
  }

  // Output path
  const baseNameArg = process.argv[3];
  let outName = (baseNameArg && baseNameArg.trim() !== "") 
    ? baseNameArg.trim() 
    : "Quotation_Fallback";

  if (!outName.toLowerCase().endsWith(".docx")) {
    outName += ".docx";
  }

  const outDir = process.env.WATCHED_WORD_DIR || path.join(__dirname, "watched_word");
  const outPath = path.join(outDir, outName);

  // Build + write
  try {
    const doc    = buildDocument(data);
    const buffer = await Packer.toBuffer(doc);
    fs.writeFileSync(outPath, buffer);
    process.stdout.write(`SUCCESS: ${outPath}\n`);
  } catch (err) {
    process.stderr.write(`ERROR: Failed to generate document: ${err.message}\n`);
    process.exit(1);
  }
}

main();
