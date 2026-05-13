/**
 * Shared docx-builder helpers.
 *
 * Wraps the `docx` library (loaded as an ES module from a CDN) with
 * convenience functions tuned for safety-program documents.
 *
 * The browser-side `docx` library exposes the same classes as the Node
 * package; we import what we need. Pinning the version to 8.5.0 keeps
 * the API stable.
 */

import {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, PageOrientation, LevelFormat,
  HeadingLevel, BorderStyle, WidthType, ShadingType, VerticalAlign,
  PageNumber, PageBreak, TabStopType, TabStopPosition
} from "https://cdn.jsdelivr.net/npm/docx@8.5.0/+esm";

/* ===== Constants ===== */
export const COLORS = {
  NAVY: "0F2742",
  GOLD: "C9A55C",
  NAVY_TINT: "E8EEF5",
  GREY: "555555",
  LINE: "CCCCCC",
};

/* ===== Base style block (shared across programs) ===== */
export function baseStyles() {
  return {
    default: { document: { run: { font: "Arial", size: 22 } } }, // 11pt body
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: COLORS.NAVY },
        paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 0 },
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: COLORS.NAVY },
        paragraph: {
          spacing: { before: 240, after: 120 },
          outlineLevel: 1,
          border: { bottom: { color: COLORS.NAVY, space: 2, style: BorderStyle.SINGLE, size: 8 } },
        },
      },
      {
        id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 24, bold: true, font: "Arial", color: COLORS.NAVY },
        paragraph: { spacing: { before: 180, after: 80 }, outlineLevel: 2 },
      },
      {
        id: "Heading4", name: "Heading 4", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 22, bold: true, italics: true, font: "Arial", color: COLORS.NAVY },
        paragraph: { spacing: { before: 120, after: 60 }, outlineLevel: 3 },
      },
      {
        id: "Citation", name: "Citation", basedOn: "Normal", next: "Normal",
        run: { size: 18, italics: true, color: COLORS.GREY, font: "Arial" },
        paragraph: { spacing: { before: 60, after: 120 }, indent: { left: 360 } },
      },
    ],
  };
}

/* ===== Numbering config (bullets + numbers) ===== */
export function baseNumbering() {
  return {
    config: [
      {
        reference: "bullets",
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: "•",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
      {
        reference: "numbers",
        levels: [{
          level: 0, format: LevelFormat.DECIMAL, text: "%1.",
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } } },
        }],
      },
    ],
  };
}

/* ===== Page setup (US Letter, 1" margins) ===== */
export const PAGE_PROPS = {
  page: {
    size: { width: 12240, height: 15840 }, // US Letter DXA
    margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
  },
};

/* ===== Header / footer ===== */
export function buildHeader(orgName, programTitle) {
  return new Header({
    children: [
      new Paragraph({
        alignment: AlignmentType.RIGHT,
        border: { bottom: { color: COLORS.NAVY, space: 4, style: BorderStyle.SINGLE, size: 6 } },
        children: [
          new TextRun({ text: orgName || "", bold: true, size: 18, color: COLORS.NAVY, font: "Arial" }),
          new TextRun({ text: orgName ? "  |  " : "", size: 18, color: COLORS.GREY, font: "Arial" }),
          new TextRun({ text: programTitle || "", italics: true, size: 18, color: COLORS.GREY, font: "Arial" }),
        ],
      }),
    ],
  });
}

export function buildFooter(documentId) {
  return new Footer({
    children: [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        border: { top: { color: COLORS.NAVY, space: 4, style: BorderStyle.SINGLE, size: 6 } },
        children: [
          new TextRun({ text: documentId || "", size: 16, color: COLORS.GREY, font: "Arial" }),
          new TextRun({ text: documentId ? "  |  Page " : "Page ", size: 16, color: COLORS.GREY, font: "Arial" }),
          new TextRun({ children: [PageNumber.CURRENT], size: 16, color: COLORS.GREY, font: "Arial" }),
          new TextRun({ text: " of ", size: 16, color: COLORS.GREY, font: "Arial" }),
          new TextRun({ children: [PageNumber.TOTAL_PAGES], size: 16, color: COLORS.GREY, font: "Arial" }),
        ],
      }),
    ],
  });
}

/* ===== Title block ===== */
export function titleBlock({ title, subtitle, orgName, docId, revision, effectiveDate, preparedBy }) {
  const children = [];
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 80 },
    children: [new TextRun({ text: orgName || "", bold: true, size: 28, color: COLORS.NAVY, font: "Arial" })],
  }));
  children.push(new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 80 },
    children: [new TextRun({ text: title || "", bold: true, size: 40, color: COLORS.NAVY, font: "Arial" })],
  }));
  if (subtitle) {
    children.push(new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 240 },
      children: [new TextRun({ text: subtitle, italics: true, size: 22, color: COLORS.GREY, font: "Arial" })],
    }));
  }

  // Meta table
  const metaRows = [];
  const addMeta = (label, val) => {
    if (!val) return;
    metaRows.push(new TableRow({
      children: [
        cell({ text: label, width: 2700, bold: true, fill: COLORS.NAVY_TINT }),
        cell({ text: val, width: 6660 }),
      ],
    }));
  };
  addMeta("Document ID", docId);
  addMeta("Revision", revision);
  addMeta("Effective Date", effectiveDate);
  addMeta("Prepared By", preparedBy);

  if (metaRows.length) {
    children.push(new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2700, 6660],
      rows: metaRows,
    }));
  }

  children.push(new Paragraph({ children: [new PageBreak()] }));
  return children;
}

/* ===== Simple paragraph helpers ===== */
export function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text, font: "Arial" })] });
}

export function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text, font: "Arial" })] });
}

export function h3(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun({ text, font: "Arial" })] });
}

export function h4(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_4, children: [new TextRun({ text, font: "Arial" })] });
}

export function p(text, opts = {}) {
  const runs = (Array.isArray(text) ? text : [text]).map(t =>
    typeof t === "string"
      ? new TextRun({ text: t, font: "Arial" })
      : new TextRun({ ...t, font: t.font || "Arial" })
  );
  return new Paragraph({
    alignment: opts.align || AlignmentType.JUSTIFIED,
    spacing: { after: 120 },
    children: runs,
    ...(opts.indent ? { indent: opts.indent } : {}),
  });
}

/** Convert plain multi-paragraph text to paragraph array. */
export function paragraphsFrom(text) {
  if (!text) return [];
  return String(text).split(/\n\s*\n/).map(chunk => p(chunk.replace(/\n/g, " ")));
}

/** Bullet list from array of strings. */
export function bullets(items) {
  return (items || []).filter(Boolean).map(item =>
    new Paragraph({
      numbering: { reference: "bullets", level: 0 },
      children: [new TextRun({ text: item, font: "Arial" })],
      spacing: { after: 60 },
    })
  );
}

/** Numbered list from array of strings. */
export function numbered(items) {
  return (items || []).filter(Boolean).map(item =>
    new Paragraph({
      numbering: { reference: "numbers", level: 0 },
      children: [new TextRun({ text: item, font: "Arial" })],
      spacing: { after: 60 },
    })
  );
}

/** Citation/regulatory reference block. */
export function citation(text) {
  return new Paragraph({
    style: "Citation",
    border: { left: { color: COLORS.NAVY, space: 4, style: BorderStyle.SINGLE, size: 12 } },
    indent: { left: 240 },
    children: [new TextRun({ text, italics: true, color: COLORS.GREY, font: "Arial", size: 18 })],
  });
}

/* ===== Tables ===== */
const STD_BORDER = { style: BorderStyle.SINGLE, size: 4, color: COLORS.LINE };
const ALL_BORDERS = { top: STD_BORDER, bottom: STD_BORDER, left: STD_BORDER, right: STD_BORDER };

export function cell({ text, width, bold = false, fill, align = AlignmentType.LEFT }) {
  return new TableCell({
    borders: ALL_BORDERS,
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    verticalAlign: VerticalAlign.CENTER,
    shading: fill ? { fill, type: ShadingType.CLEAR } : undefined,
    children: [new Paragraph({
      alignment: align,
      children: [new TextRun({ text: text || "", bold, font: "Arial", size: 20 })],
    })],
  });
}

/**
 * Build a simple table from a 2D string array. First row is the header.
 * `colWidths` must sum to total table width (default 9360 DXA).
 */
export function table(rows, colWidths) {
  if (!rows || !rows.length) return new Paragraph({ children: [] });
  const widths = colWidths || rows[0].map(() => Math.floor(9360 / rows[0].length));
  const total = widths.reduce((a, b) => a + b, 0);
  return new Table({
    width: { size: total, type: WidthType.DXA },
    columnWidths: widths,
    rows: rows.map((row, ri) =>
      new TableRow({
        children: row.map((c, ci) => cell({
          text: c,
          width: widths[ci],
          bold: ri === 0,
          fill: ri === 0 ? COLORS.NAVY_TINT : undefined,
        })),
        tableHeader: ri === 0,
      })
    ),
  });
}

/* ===== Signature block ===== */
export function signatureBlock(roles) {
  // roles: array of { title, name }
  const out = [];
  out.push(new Paragraph({ children: [new TextRun({ text: "" })], spacing: { before: 360 } }));
  out.push(new Paragraph({
    children: [new TextRun({ text: "Approvals", bold: true, font: "Arial", size: 24, color: COLORS.NAVY })],
    spacing: { after: 120 },
    border: { bottom: { color: COLORS.NAVY, space: 2, style: BorderStyle.SINGLE, size: 8 } },
  }));

  for (const role of roles) {
    if (!role || (!role.title && !role.name)) continue;
    out.push(new Paragraph({
      spacing: { before: 200, after: 40 },
      children: [new TextRun({ text: role.title || "", bold: true, font: "Arial" })],
    }));
    out.push(new Paragraph({
      spacing: { after: 40 },
      children: [new TextRun({ text: role.name || "_____________________________", font: "Arial" })],
    }));
    out.push(new Paragraph({
      children: [
        new TextRun({ text: "Signature: _________________________________   Date: _____________", font: "Arial", size: 20 }),
      ],
    }));
  }
  return out;
}

/* ===== Build & pack ===== */
export async function buildAndPack({ children, orgName, programTitle, docId }) {
  const doc = new Document({
    creator: orgName || "Safety Program Builder",
    title: programTitle,
    styles: baseStyles(),
    numbering: baseNumbering(),
    sections: [{
      properties: PAGE_PROPS,
      headers: { default: buildHeader(orgName, programTitle) },
      footers: { default: buildFooter(docId) },
      children,
    }],
  });
  return await Packer.toBlob(doc);
}

export { Paragraph, TextRun, PageBreak };
