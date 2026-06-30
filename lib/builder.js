/**
 * Word 文档构建器（纯逻辑，无 Express 依赖）
 * 从 coze-docx-template.js 提取，供 server.js 调用
 */
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel,
  BorderStyle, WidthType, ShadingType, PageNumber, PageBreak,
  LevelFormat, TableOfContents
} = require("docx");

const STYLE = {
  font: "微软雅黑",
  fontSize: 22,
  titleSize: 44,
  h1Size: 32,
  h2Size: 28,
  h3Size: 24,
  color: "333333",
  titleColor: "1A1A2E",
  accentColor: "2E86C1",
  lineSpacing: 360,
};

const PAGE_SIZES = {
  A4:       { width: 11906, height: 16838 },
  USLetter: { width: 12240, height: 15840 },
};

function tr(text, opts = {}) {
  return new TextRun({
    text: String(text ?? ""),
    font: opts.font || STYLE.font,
    size: opts.size || STYLE.fontSize,
    color: opts.color || STYLE.color,
    bold: opts.bold || false,
    italics: opts.italics || false,
    underline: opts.underline || false,
  });
}

function buildParagraph(p) {
  const runs = [];
  if (typeof p.text === "string") {
    runs.push(tr(p.text, { bold: p.bold, color: p.color, size: p.size, italics: p.italics, underline: p.underline }));
  } else if (Array.isArray(p.runs)) {
    p.runs.forEach(r => runs.push(tr(r.text, r)));
  }
  return new Paragraph({
    alignment: p.align === "center" ? AlignmentType.CENTER : p.align === "right" ? AlignmentType.RIGHT : AlignmentType.LEFT,
    spacing: { line: p.lineSpacing || STYLE.lineSpacing, before: p.spaceBefore || 120, after: p.spaceAfter || 120 },
    children: runs,
    ...(p.pageBreakBefore ? { pageBreakBefore: true } : {}),
  });
}

function buildHeading(h) {
  const map = { 1: HeadingLevel.HEADING_1, 2: HeadingLevel.HEADING_2, 3: HeadingLevel.HEADING_3 };
  const sz = { 1: STYLE.h1Size, 2: STYLE.h2Size, 3: STYLE.h3Size };
  return new Paragraph({
    heading: map[h.level] || HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 200 },
    children: [tr(h.text, { bold: true, size: sz[h.level] || STYLE.h1Size, color: STYLE.titleColor })],
  });
}

function buildTableElements(t, pageSizeKey) {
  if (!t.headers || !t.rows) return [];
  const colCount = t.headers.length;
  const ps = PAGE_SIZES[pageSizeKey] || PAGE_SIZES.A4;
  const cw = Math.floor((ps.width - 2880) / colCount);
  const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
  const borders = { top: border, bottom: border, left: border, right: border };
  const m = { top: 60, bottom: 60, left: 100, right: 100 };
  const els = [];
  if (t.caption) {
    els.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 100 },
      children: [tr(t.caption, { bold: true, size: 22, color: STYLE.titleColor })] }));
  }
  els.push(new Table({
    width: { size: ps.width - 2880, type: WidthType.DXA },
    columnWidths: Array(colCount).fill(cw),
    rows: [
      new TableRow({ children: t.headers.map(h => new TableCell({ borders, width: { size: cw, type: WidthType.DXA },
        shading: { fill: "E8F0FE", type: ShadingType.CLEAR }, margins: m, verticalAlign: "center",
        children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [tr(h, { bold: true, size: 22, color: STYLE.titleColor })] })]
      })) }),
      ...t.rows.map((row, ri) => new TableRow({ children: row.map(c => new TableCell({ borders,
        width: { size: cw, type: WidthType.DXA },
        shading: ri % 2 === 0 ? { fill: "FFFFFF", type: ShadingType.CLEAR } : { fill: "F8F9FA", type: ShadingType.CLEAR },
        margins: m, children: [new Paragraph({ children: [tr(String(c ?? ""))] })]
      })) }))
    ]
  }));
  els.push(new Paragraph({ spacing: { after: 200 }, children: [] }));
  return els;
}

function buildLists(block) {
  const els = [];
  const numbering = { config: [] };
  const ref = block.listType === "number" ? "numbers" : "bullets";
  const fmt  = block.listType === "number" ? LevelFormat.DECIMAL : LevelFormat.BULLET;
  const txt  = block.listType === "number" ? "%1." : "\u2022";
  numbering.config.push({ reference: ref, levels: [{ level: 0, format: fmt, text: txt,
    alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] });
  els.push(numbering);
  (block.items || []).forEach(item => {
    els.push(new Paragraph({
      numbering: { reference: ref, level: 0 },
      spacing: { line: STYLE.lineSpacing },
      children: [tr(item.text || item, { bold: item.bold, color: item.color })],
    }));
  });
  els.push(new Paragraph({ spacing: { after: 200 }, children: [] }));
  return els;
}

async function buildDocument(params) {
  const p = params || {};
  const ps = PAGE_SIZES[p.pageSize] || PAGE_SIZES.A4;
  const children = [];
  const numberingConfigs = [];

  // 标题
  if (p.title) {
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 2400, after: 120 },
      children: [tr(p.title, { bold: true, size: STYLE.titleSize, color: STYLE.titleColor })] }));
  }
  if (p.subtitle) {
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 240 },
      children: [tr(p.subtitle, { size: 28, color: "666666", italics: true })] }));
  }
  if (p.author || p.date) {
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 600 },
      children: [tr([p.author, p.date].filter(Boolean).join("  |  "), { size: 22, color: "999999" })] }));
  }

  // 目录
  if (p.showTOC) {
    children.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 200, after: 200 },
      children: [tr("目  录", { bold: true, size: 28, color: STYLE.titleColor })] }));
    children.push(new TableOfContents("目录", { hyperlink: true, headingStyleRange: "1-3" }));
    children.push(new Paragraph({ children: [new PageBreak()] }));
  }

  // contentBlocks
  const blocks = p.contentBlocks || [];
  if (blocks.length === 0 && p.sections) {
    // sections 模式：简化输入，每个 section 有 type + heading + content
    for (const s of p.sections) {
      if (s.heading) children.push(buildHeading({ level: s.level || 1, text: s.heading }));
      if (s.content) {
        if (Array.isArray(s.content)) {
          s.content.forEach(item => {
            if (typeof item === "string") children.push(buildParagraph({ text: item }));
            else if (item.list) {
              const lels = buildLists({ listType: item.list, items: item.items || [] });
              lels.forEach(el => el.config ? numberingConfigs.push(el) : children.push(el));
            }
          });
        } else {
          children.push(buildParagraph({ text: String(s.content) }));
        }
      }
    }
  } else {
    // contentBlocks 模式
    for (const b of blocks) {
      switch (b.type) {
        case "heading": children.push(buildHeading(b)); break;
        case "paragraph": children.push(buildParagraph(b)); break;
        case "table":
          buildTableElements(b, p.pageSize).forEach(el => children.push(el));
          break;
        case "pageBreak":
          children.push(new Paragraph({ children: [new PageBreak()] }));
          break;
        case "list": {
          const lels = buildLists(b);
          lels.forEach(el => el.config ? numberingConfigs.push(el) : children.push(el));
          break;
        }
      }
    }
  }

  // numbering
  const numbering = numberingConfigs.length > 0
    ? numberingConfigs.reduce((acc, cfg) => { acc.config.push(...cfg.config); return acc; }, { config: [] })
    : undefined;

  const doc = new Document({
    ...(numbering && numbering.config.length > 0 ? { numbering } : {}),
    styles: {
      default: { document: { run: { font: STYLE.font, size: STYLE.fontSize, color: STYLE.color } } },
      paragraphStyles: [
        { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: STYLE.h1Size, bold: true, font: STYLE.font, color: STYLE.titleColor },
          paragraph: { spacing: { before: 360, after: 200 }, outlineLevel: 0 } },
        { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: STYLE.h2Size, bold: true, font: STYLE.font, color: STYLE.titleColor },
          paragraph: { spacing: { before: 280, after: 160 }, outlineLevel: 1 } },
        { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
          run: { size: STYLE.h3Size, bold: true, font: STYLE.font, color: STYLE.titleColor },
          paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 } },
      ],
    },
    sections: [{
      properties: { page: { size: { width: ps.width, height: ps.height }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      headers: { default: p.headerText ? new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [tr(p.headerText, { size: 18, color: "AAAAAA" })] })] }) : undefined },
      footers: { default: p.showPageNumber !== false ? new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [tr("第 ", { size: 18, color: "AAAAAA" }), new TextRun({ children: [PageNumber.CURRENT], size: 18, color: "AAAAAA" }), tr(" 页", { size: 18, color: "AAAAAA" })] })] }) : undefined },
      children,
    }],
  });
  return doc;
}

module.exports = { buildDocument };
