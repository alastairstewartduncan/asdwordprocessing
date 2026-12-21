// Converts the editor's document (ProseMirror JSON) into a Word .docx file.
// Pure apart from the image-size lookup, so it runs in tests under Node too.
import type { JSONContent } from "@tiptap/core";
import {
  AlignmentType, BorderStyle, Comment, CommentRangeEnd, CommentRangeStart, CommentReference,
  DeletedTextRun, Document, ExternalHyperlink, Footer, FootnoteReferenceRun, Header, HeadingLevel, ImageRun,
  InsertedTextRun, LevelFormat, LineRuleType, Packer, PageBreak, PageNumber, PageOrientation, Paragraph,
  ShadingType, Tab, Table, TableCell, TableLayoutType, TableOfContents, TableRow, TextRun, WidthType,
  type IParagraphOptions, type IPropertiesOptions,
  type IRunOptions, type ParagraphChild, type FileChild, HorizontalPositionAlign, HorizontalPositionRelativeFrom, TextWrappingSide, TextWrappingType, VerticalPositionRelativeFrom,
} from "docx";
import {
  blockStyle, collectComments, collectFootnotes, footerText, hfLayout, themeOf, DEFAULT_SPACE_AFTER, LIST_SPACE_AFTER, PAGE_SIZES_MM,
  STYLE_KEYS, type DocSettings, type HfLayout, type ImageInfo, type TocItem,
} from "../doc/model";
import { parseChart, parseShape } from "../doc/graphics";
import { latexToOmml } from "../doc/math";
import { WordParts } from "./docx-parts";
import { dataUrlToBytes, firstFont, mmToTwip, toHex, toPoints } from "./style-utils";

export type ImageSizer = (src: string) => ImageInfo | undefined;

const HEADINGS = [
  HeadingLevel.HEADING_1, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6,
];

const ALIGN: Record<string, (typeof AlignmentType)[keyof typeof AlignmentType]> = {
  left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED,
};

type NumberingConfig = NonNullable<IPropertiesOptions["numbering"]>["config"][number];

interface Ctx {
  sizer: ImageSizer;
  commentIds: Map<string, number>;
  /** How many pieces of text each comment still covers, to know where it ends. */
  commentLeft: Map<string, number>;
  commentOpen: Set<string>;
  footnote: number;
  numbering: Map<string, NumberingConfig>;
  changeId: number;
  listInstance: number;
  contentWidthPx: number;
  bold: boolean;
  parts: WordParts;
  /** Pictures with text round them, waiting for the paragraph they belong to. */
  floating: ParagraphChild[];
}

export async function exportDocx(doc: JSONContent, settings: DocSettings, sizer: ImageSizer): Promise<string> {
  const parts = new WordParts();
  const file = buildDocument(doc, settings, sizer, parts);
  return parts.finish(await Packer.toBase64String(file));
}

function buildDocument(doc: JSONContent, settings: DocSettings, sizer: ImageSizer, parts: WordParts): Document {
  const theme = themeOf(settings);
  const [wMm, hMm] = PAGE_SIZES_MM[settings.page.size];
  const landscape = settings.page.orientation === "landscape";
  const m = settings.page.margins;
  const contentWidthMm = (landscape ? hMm : wMm) - m.left - m.right;

  const comments = collectComments(doc);
  const ctx: Ctx = {
    sizer,
    commentIds: new Map(comments.map((c, i) => [c.id, i])),
    commentLeft: countCommented(doc),
    commentOpen: new Set(),
    footnote: 0,
    numbering: new Map(),
    changeId: 1,
    listInstance: 0,
    contentWidthPx: (contentWidthMm / 25.4) * 96 / Math.max(1, settings.columns),
    bold: false,
    parts,
    floating: [],
  };

  const children = blocks(doc.content ?? [], ctx, { listLevel: -1 });

  const twips = (pt: number) => Math.round(pt * 20);
  const paragraphStyle = (key: (typeof STYLE_KEYS)[number]) => {
    const st = blockStyle(theme, key);
    const heading = key[0] === "h";
    return {
      id: heading ? `Heading${key[1]}` : key === "title" ? "Title" : "Subtitle",
      name: heading ? `heading ${key[1]}` : key === "title" ? "Title" : "Subtitle",
      basedOn: "Normal", next: "Normal", quickFormat: true,
      run: { font: st.font, size: Math.round(st.size * 2), bold: st.bold, italics: st.italic, color: toHex(st.color) },
      paragraph: {
        spacing: { before: twips(st.before), after: twips(st.after), line: Math.round(st.line * 240), lineRule: LineRuleType.AUTO }, keepNext: heading,
        ...(heading ? { outlineLevel: +key[1] - 1 } : {}),
      },
    };
  };
  const footnotes = collectFootnotes(doc);
  const hf = (kind: "header" | "footer", first: boolean) => hfParagraphs(hfLayout(settings, kind, first), kind === "header" ? 0 : (landscape ? wMm : hMm) - m.bottom);
  const pageHeader = (first: boolean) => new Header({ children: hf("header", first) });
  const pageFooter = (first: boolean) => new Footer({ children: hf("footer", first) });
  const uses = (kind: "header" | "footer") => { const l = hfLayout(settings, kind); return !!(l.text || l.picture); };
  // With a picture, the header starts (and the footer ends) where it's drawn on screen.
  const lay = { header: hfLayout(settings, "header"), footer: hfLayout(settings, "footer") };
  const hfMargins = {
    ...(lay.header.picture ? { header: mmToTwip(lay.header.picture.top) } : {}),
    ...(lay.footer.picture ? { footer: mmToTwip(Math.max(2, m.bottom - lay.footer.bottom!)) } : {}),
  };

  return new Document({
    creator: settings.author || "A.S.D Wordprocessing",
    title: settings.title || undefined,
    styles: {
      default: {
        document: {
          run: { font: theme.bodyFont, size: Math.round(theme.bodySize * 2) },
          paragraph: { spacing: { after: twips(theme.spaceAfter ?? DEFAULT_SPACE_AFTER), line: Math.round(theme.lineHeight * 240), lineRule: LineRuleType.AUTO } },
        },
      },
      paragraphStyles: [
        ...STYLE_KEYS.map(paragraphStyle),
        {
          id: "TOCHeading", name: "TOC Heading", basedOn: "Normal", next: "Normal",
          run: { font: theme.headingFont, size: 32, bold: true, color: toHex(theme.headingColor) },
          paragraph: { spacing: { before: 240, after: 120 }, keepNext: true },
        },
        {
          id: "Quote", name: "Quote", basedOn: "Normal", next: "Normal",
          run: { italics: true, color: "555555" },
          paragraph: { indent: { left: 720, right: 720 } },
        },
        {
          id: "CodeBlock", name: "Code Block", basedOn: "Normal", next: "Normal",
          run: { font: "Consolas", size: 20 },
          paragraph: { spacing: { after: 0 } },
        },
      ],
    },
    numbering: { config: [...ctx.numbering.values()] },
    footnotes: Object.fromEntries(footnotes.map((t, i) => [i + 1, { children: [new Paragraph({ children: textRuns(` ${t}`, { size: 20 }) })] }])),
    comments: {
      children: comments.map((c, i) => ({
        id: i,
        author: c.author || "Author",
        initials: initials(c.author),
        date: c.date ? new Date(c.date) : new Date(),
        children: c.text.split("\n").map((t) => new Paragraph({ children: [new TextRun(t)] })),
      })),
    },
    features: { trackRevisions: false },
    sections: [
      {
        properties: {
          page: {
            size: {
              width: mmToTwip(wMm),
              height: mmToTwip(hMm),
              orientation: landscape ? PageOrientation.LANDSCAPE : PageOrientation.PORTRAIT,
            },
            margin: { top: mmToTwip(m.top), right: mmToTwip(m.right), bottom: mmToTwip(m.bottom), left: mmToTwip(m.left), ...hfMargins },
          },
          column: settings.columns > 1 ? { count: settings.columns, space: 708, equalWidth: true } : undefined,
          titlePage: settings.differentFirst || undefined,
        },
        headers: uses("header") || settings.differentFirst ? { default: pageHeader(false), first: settings.differentFirst ? pageHeader(true) : undefined } : undefined,
        footers: uses("footer") || settings.differentFirst ? { default: pageFooter(false), first: settings.differentFirst ? pageFooter(true) : undefined } : undefined,
        children: children.length ? children : [new Paragraph({})],
      },
    ],
  });
}

/** Number styles are made as the lists that need them are met. */
function numberingFor(ctx: Ctx, n: JSONContent, level: number): string {
  const bullet = n.type !== "orderedList";
  const type = bullet ? "bullet" : (n.attrs?.type as string) || ["1", "a", "i"][level % 3];
  const start = bullet ? 1 : Number(n.attrs?.start ?? 1);
  const reference = `list-${level}-${type}-${start}`;
  if (!ctx.numbering.has(reference)) {
    const formats: Record<string, (typeof LevelFormat)[keyof typeof LevelFormat]> = {
      "1": LevelFormat.DECIMAL, a: LevelFormat.LOWER_LETTER, A: LevelFormat.UPPER_LETTER, i: LevelFormat.LOWER_ROMAN, I: LevelFormat.UPPER_ROMAN,
    };
    ctx.numbering.set(reference, {
      reference,
      levels: Array.from({ length: 9 }, (_x, l) => ({
        level: l,
        format: bullet ? LevelFormat.BULLET : l === level ? formats[type] ?? LevelFormat.DECIMAL : formats[["1", "a", "i"][l % 3]],
        text: bullet ? ["•", "◦", "▪"][l % 3] : `%${l + 1}.`,
        start: l === level ? start : 1,
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720 * (l + 1), hanging: 360 } } },
      })),
    });
  }
  return reference;
}

function countCommented(doc: JSONContent): Map<string, number> {
  const left = new Map<string, number>();
  const walk = (n: JSONContent) => {
    for (const m of n.marks ?? []) if (m.type === "comment") left.set(m.attrs?.id, (left.get(m.attrs?.id) ?? 0) + 1);
    n.content?.forEach(walk);
  };
  walk(doc);
  return left;
}

/** Text with real Word tabs in place of tab characters. */
function textChildren(text: string): (string | Tab)[] {
  return text.split(/(\t)/).filter(Boolean).map((t) => (t === "\t" ? new Tab() : t));
}
function textRuns(text: string, opts: IRunOptions): TextRun[] {
  return [new TextRun({ ...opts, children: textChildren(text) })];
}

function initials(name: string) {
  return (name || "A").split(/\s+/).map((p) => p[0]).join("").slice(0, 3).toUpperCase();
}

/** The paragraphs of a header or footer. `offset` is how far down the page its margin starts, in millimetres. */
function hfParagraphs(l: HfLayout, offset: number): Paragraph[] {
  const align = ALIGN[l.align];
  if (!l.picture) return [hfParagraph(l.text, align)];
  const parsed = dataUrlToBytes(l.picture.src);
  const type = parsed && IMAGE_TYPES[parsed.mime];
  if (!type) return [hfParagraph(l.text, align)];
  const p = l.picture;
  const under = l.textTop !== undefined || !l.text;
  const emu = (mm: number) => Math.round(mm * 36000);
  const run = new ImageRun({
    type, data: parsed.bytes,
    transformation: { width: Math.round((p.width / 25.4) * 96), height: Math.round((p.height / 25.4) * 96) },
    ...(under ? {} : {
      floating: {
        horizontalPosition: { relative: HorizontalPositionRelativeFrom.MARGIN, align: p.align as (typeof HorizontalPositionAlign)[keyof typeof HorizontalPositionAlign] },
        verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: emu(offset + p.top) },
        wrap: { type: TextWrappingType.NONE },
        allowOverlap: true,
      },
    }),
  });
  const single = { before: 0, after: 0, line: 240, lineRule: LineRuleType.AUTO };
  if (under) return [new Paragraph({ alignment: ALIGN[p.align], spacing: single, children: [run] }), ...(l.text ? [hfParagraph(l.text, align)] : [])];
  return [hfParagraph(l.text, align, [run])];
}

function hfParagraph(text: string, alignment: (typeof AlignmentType)[keyof typeof AlignmentType], before: ParagraphChild[] = []) {
  const parts: (string | (typeof PageNumber)[keyof typeof PageNumber])[] = [];
  for (const piece of text.split(/(\{PAGE\}|\{PAGES\})/)) {
    if (piece === "{PAGE}") parts.push(PageNumber.CURRENT);
    else if (piece === "{PAGES}") parts.push(PageNumber.TOTAL_PAGES);
    else if (piece) parts.push(piece);
  }
  return new Paragraph({ alignment, children: [...before, new TextRun({ children: parts, size: 18, color: "666666" })] });
}

interface BlockOpts {
  listLevel: number;
  list?: { reference: string; instance: number };
  style?: string;
  /** Inside a list item, or a table cell. */
  within?: "list" | "cell";
}

/** Alignment, indents and spacing set on the paragraph itself. */
function layout(n: JSONContent, opts: BlockOpts): Pick<IParagraphOptions, "alignment" | "indent" | "spacing" | "pageBreakBefore" | "shading" | "border"> {
  const a = n.attrs ?? {};
  const tw = (v: unknown) => (typeof v === "number" ? Math.round(v * 20) : undefined);
  const first = tw(a.firstLine);
  const continued = opts.within === "list" && !opts.list ? 720 * (opts.listLevel + 1) : undefined;
  const left = tw(a.indentLeft) ?? continued;
  const indent = {
    ...(left !== undefined ? { left } : {}),
    ...(a.indentRight != null ? { right: tw(a.indentRight) } : {}),
    ...(first !== undefined ? (first < 0 ? { hanging: -first } : { firstLine: first }) : {}),
  };
  const inherited = n.type === "paragraph" && !opts.style ? ({ list: LIST_SPACE_AFTER * 20, cell: 0 } as Record<string, number>)[opts.within ?? ""] : undefined;
  const line = String(a.lineSpacing ?? "");
  const spacing = {
    ...(a.spaceBefore != null ? { before: tw(a.spaceBefore) } : {}),
    ...(a.spaceAfter != null ? { after: tw(a.spaceAfter) } : inherited !== undefined ? { after: inherited } : {}),
    ...(line ? (/pt$/.test(line) ? { line: Math.round(parseFloat(line) * 20), lineRule: LineRuleType.EXACT } : { line: Math.round(+line * 240), lineRule: LineRuleType.AUTO }) : {}),
  };
  return {
    alignment: a.textAlign ? ALIGN[a.textAlign] : undefined,
    indent: Object.keys(indent).length ? indent : undefined,
    spacing: Object.keys(spacing).length ? spacing : undefined,
    pageBreakBefore: a.pageBreakBefore || undefined,
    shading: toHex(a.shade) ? { type: ShadingType.CLEAR, fill: toHex(a.shade), color: "auto" } : undefined,
    border: toHex(a.lineBelow) ? { bottom: { style: BorderStyle.SINGLE, size: 6, color: toHex(a.lineBelow), space: 1 } } : undefined,
  };
}

function blocks(nodes: JSONContent[], ctx: Ctx, opts: BlockOpts): FileChild[] {
  const out: FileChild[] = [];
  // A picture with text round it is anchored to the paragraph that follows it.
  const settle = () => { if (ctx.floating.length) out.push(new Paragraph({ children: ctx.floating.splice(0) })); };
  for (const n of nodes) {
    if (OBJECTS.has(n.type ?? "") && n.attrs?.wrap) {
      const run = objectRun(n, ctx);
      if (run) ctx.floating.push(run);
      continue;
    }
    if (!TAKES_FLOATS.has(n.type ?? "")) settle();
    out.push(...block(n, ctx, opts));
  }
  settle();
  return out;
}

function block(n: JSONContent, ctx: Ctx, opts: BlockOpts): FileChild[] {
  switch (n.type) {
    case "paragraph":
      return [
        new Paragraph({
          children: [...ctx.floating.splice(0), ...inlines(n.content ?? [], ctx)],
          ...layout(n, opts),
          style: n.attrs?.styleName === "title" ? "Title" : n.attrs?.styleName === "subtitle" ? "Subtitle" : opts.style,
          numbering: opts.list ? { reference: opts.list.reference, level: opts.listLevel, instance: opts.list.instance } : undefined,
        }),
      ];
    case "heading":
      return [
        new Paragraph({
          children: [...ctx.floating.splice(0), ...inlines(n.content ?? [], ctx)],
          heading: HEADINGS[Math.min(6, Math.max(1, n.attrs?.level ?? 1))],
          ...layout(n, opts),
        }),
      ];
    case "blockquote":
      return blocks(n.content ?? [], ctx, { ...opts, style: "Quote" });
    case "codeBlock": {
      const lines = (n.content ?? []).map((c) => c.text ?? "").join("").split("\n");
      return lines.map((line) => new Paragraph({ style: "CodeBlock", children: [new TextRun(line)] }));
    }
    case "bulletList":
    case "orderedList":
    case "taskList": {
      const level = Math.min(8, opts.listLevel + 1);
      const list = { reference: numberingFor(ctx, n, level), instance: ++ctx.listInstance };
      const out: FileChild[] = [];
      for (const item of n.content ?? []) {
        const [first, ...rest] = item.content ?? [];
        if (first) out.push(...block(first, ctx, { listLevel: level, list, within: "list" }));
        // Nested lists and further paragraphs keep the indent, without a second bullet.
        for (const r of rest) out.push(...block(r, ctx, { listLevel: level, within: "list" }));
      }
      return out;
    }
    case "horizontalRule":
      return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 1 } }, children: [] })];
    case "pageBreak":
      return [new Paragraph({ children: [new PageBreak()] })];
    case "image":
    case "chart":
    case "shape":
      return [new Paragraph({ alignment: ALIGN[n.attrs?.align] ?? AlignmentType.LEFT, children: [objectRun(n, ctx)].filter(Boolean) as ParagraphChild[] })];
    case "table":
      return [table(n, ctx)];
    case "tableOfContents":
      return tocParagraphs(n);
    default:
      if (n.content) return blocks(n.content, ctx, opts);
      return [];
  }
}

// A real Word contents table, filled in with the headings and pages shown here, so Word can update it.
function tocParagraphs(n: JSONContent): FileChild[] {
  const items: TocItem[] = n.attrs?.items ?? [];
  return [
    new Paragraph({ style: "TOCHeading", children: [new TextRun("Contents")] }),
    new TableOfContents("Contents", {
      hyperlink: true,
      headingStyleRange: "1-6",
      cachedEntries: items.map((it) => ({ title: it.text, level: it.level, page: it.page })),
    }),
  ];
}

function table(n: JSONContent, ctx: Ctx): Table {
  // Work out the column grid: set widths where there are any, otherwise equal columns.
  const rowsIn = n.content ?? [];
  const cols = Math.max(1, ...rowsIn.map((r) => (r.content ?? []).reduce((a, c) => a + (c.attrs?.colspan ?? 1), 0)));
  const grid: number[] = [];
  const covered: number[] = Array(cols).fill(0);
  const place: number[][] = [];
  for (const r of rowsIn) {
    let col = 0;
    const starts: number[] = [];
    for (const c of r.content ?? []) {
      while (covered[col] > 0) col++;
      const span = c.attrs?.colspan ?? 1;
      starts.push(col);
      for (let i = 0; i < span; i++) {
        const w = c.attrs?.colwidth?.[i];
        if (w && !grid[col + i]) grid[col + i] = Math.round(w * 15);
        covered[col + i] = c.attrs?.rowspan ?? 1;
      }
      col += span;
    }
    for (let i = 0; i < cols; i++) if (covered[i] > 0) covered[i]--;
    place.push(starts);
  }
  const full = Math.round(ctx.contentWidthPx * 15);
  const known = grid.reduce((a, w) => a + (w || 0), 0);
  const unknown = Array.from({ length: cols }, (_x, i) => i).filter((i) => !grid[i]);
  for (const i of unknown) grid[i] = Math.max(300, Math.round((full - known) / unknown.length));
  const exact = !unknown.length;

  const rows = rowsIn.map((row, ri) => {
    const isHeader = (row.content ?? []).length > 0 && (row.content ?? []).every((c) => c.type === "tableHeader");
    return new TableRow({
      tableHeader: isHeader,
      children: (row.content ?? []).map((cell, ci) => {
        const span = cell.attrs?.colspan ?? 1;
        const fill = toHex(cell.attrs?.background) ?? (cell.type === "tableHeader" ? "F2F2F2" : undefined);
        const from = place[ri][ci];
        const outer = ctx.contentWidthPx;
        const wasBold = ctx.bold;
        const width = grid.slice(from, from + span).reduce((a, w) => a + w, 0);
        ctx.bold = cell.type === "tableHeader";
        ctx.contentWidthPx = Math.max(20, width / 15 - 14);
        const inner = blocks(cell.content ?? [], ctx, { listLevel: -1, within: "cell" }) as (Paragraph | Table)[];
        ctx.bold = wasBold;
        ctx.contentWidthPx = outer;
        return new TableCell({
          columnSpan: span > 1 ? span : undefined,
          rowSpan: (cell.attrs?.rowspan ?? 1) > 1 ? cell.attrs!.rowspan : undefined,
          width: { size: width, type: WidthType.DXA },
          shading: fill ? { type: ShadingType.CLEAR, fill, color: "auto" } : undefined,
          children: inner.length ? inner : [new Paragraph({})],
        });
      }),
    });
  });
  const none = { style: BorderStyle.NONE, size: 0, color: "auto" };
  return new Table({
    rows,
    columnWidths: grid,
    layout: exact ? TableLayoutType.FIXED : undefined,
    width: exact ? { size: known, type: WidthType.DXA } : { size: 100, type: WidthType.PERCENTAGE },
    borders: n.attrs?.borders === false ? { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none } : undefined,
  });
}

const OBJECTS = new Set(["image", "chart", "shape"]);
const TAKES_FLOATS = new Set(["paragraph", "heading", "bulletList", "orderedList", "taskList", "blockquote"]);
const IMAGE_TYPES: Record<string, "png" | "jpg" | "gif" | "bmp"> = {
  "image/png": "png", "image/jpeg": "jpg", "image/jpg": "jpg", "image/gif": "gif", "image/bmp": "bmp",
};

/** A picture, chart or shape. */
function objectRun(n: JSONContent, ctx: Ctx): ParagraphChild | null {
  if (n.type === "image") return imageRun(n, ctx);
  const a = n.attrs ?? {};
  const scale = Math.min(1, ctx.contentWidthPx / (Number(a.width) || 1));
  const placed = { width: Number(a.width) * scale, height: Number(a.height) * scale, alt: a.alt ?? "", wrap: a.wrap };
  const data = JSON.stringify(a.data);
  return new TextRun(n.type === "chart" ? ctx.parts.chart(parseChart(data), placed) : ctx.parts.shape(parseShape(data), placed));
}

function imageRun(n: JSONContent, ctx: Ctx): ImageRun | null {
  const src: string = n.attrs?.src ?? "";
  const parsed = dataUrlToBytes(src);
  if (!parsed) return null;
  const type = IMAGE_TYPES[parsed.mime];
  if (!type) return null;
  const natural = ctx.sizer(src) ?? { width: 400, height: 300 };
  let width = Number(n.attrs?.width) || natural.width;
  let height = (width / natural.width) * natural.height;
  if (width > ctx.contentWidthPx) {
    height = (ctx.contentWidthPx / width) * height;
    width = ctx.contentWidthPx;
  }
  return new ImageRun({
    type,
    data: parsed.bytes,
    transformation: { width: Math.round(width), height: Math.round(height) },
    ...(n.attrs?.wrap ? {
      floating: {
        horizontalPosition: { relative: HorizontalPositionRelativeFrom.COLUMN, align: n.attrs.wrap },
        verticalPosition: { relative: VerticalPositionRelativeFrom.PARAGRAPH, offset: 0 },
        wrap: { type: TextWrappingType.SQUARE, side: TextWrappingSide.BOTH_SIDES },
        margins: { top: 0, bottom: 0, left: 133350, right: 133350 },
        allowOverlap: true,
      },
    } : {}),
    altText: n.attrs?.alt ? { name: n.attrs.alt, description: n.attrs.alt, title: n.attrs.alt } : undefined,
  });
}

function runOptions(marks: NonNullable<JSONContent["marks"]>): IRunOptions {
  const o: Record<string, unknown> = {};
  for (const m of marks) {
    switch (m.type) {
      case "bold": o.bold = true; break;
      case "italic": o.italics = true; break;
      case "underline": o.underline = {}; break;
      case "strike": o.strike = true; break;
      case "subscript": o.subScript = true; break;
      case "superscript": o.superScript = true; break;
      case "caps": o[m.attrs?.kind === "small" ? "smallCaps" : "allCaps"] = true; break;
      case "code": o.font = "Consolas"; break;
      case "highlight": {
        const fill = toHex(m.attrs?.color) ?? "FFFF00";
        o.shading = { type: ShadingType.CLEAR, fill, color: "auto" };
        break;
      }
      case "textStyle": {
        const font = firstFont(m.attrs?.fontFamily);
        const pt = toPoints(m.attrs?.fontSize);
        const color = toHex(m.attrs?.color);
        const bg = toHex(m.attrs?.backgroundColor);
        if (font) o.font = font;
        if (pt) o.size = Math.round(pt * 2);
        if (color) o.color = color;
        if (bg) o.shading = { type: ShadingType.CLEAR, fill: bg, color: "auto" };
        break;
      }
    }
  }
  return o as IRunOptions;
}

function inlines(nodes: JSONContent[], ctx: Ctx): ParagraphChild[] {
  const out: ParagraphChild[] = [];
  for (const n of nodes) {
    const marks = n.marks ?? [];
    const commented = marks.filter((m) => m.type === "comment" && ctx.commentIds.has(m.attrs?.id)).map((m) => m.attrs!.id as string);
    for (const id of commented) {
      if (ctx.commentOpen.has(id)) continue;
      ctx.commentOpen.add(id);
      out.push(new CommentRangeStart(ctx.commentIds.get(id)!));
    }
    inline(n, marks, ctx, out);
    // Each comment is closed once, after the last text it covers, even across paragraphs.
    for (const id of commented) {
      const left = ctx.commentLeft.get(id)! - 1;
      ctx.commentLeft.set(id, left);
      if (left > 0) continue;
      const c = ctx.commentIds.get(id)!;
      out.push(new CommentRangeEnd(c), new TextRun({ children: [new CommentReference(c)] }));
    }
  }
  return out;
}

function inline(n: JSONContent, marks: NonNullable<JSONContent["marks"]>, ctx: Ctx, out: ParagraphChild[]) {
  if (n.type === "hardBreak") {
    out.push(new TextRun({ break: 1 }));
    return;
  }
  if (n.type === "image") {
    const img = imageRun(n, ctx);
    if (img) out.push(img);
    return;
  }
  if (n.type === "equation") {
    out.push(new TextRun(ctx.parts.equation(latexToOmml(n.attrs?.latex ?? "", n.attrs?.display), !!n.attrs?.display)));
    return;
  }
  if (n.type === "footnote") {
    out.push(new FootnoteReferenceRun(++ctx.footnote));
    return;
  }
  if (n.type !== "text" || !n.text) return;

  const opts = { ...runOptions(marks), ...(ctx.bold ? { bold: true } : {}) };
  const ins = marks.find((m) => m.type === "insertion");
  const del = marks.find((m) => m.type === "deletion");
  const link = marks.find((m) => m.type === "link");

  let run: ParagraphChild;
  if (del) {
    run = new DeletedTextRun({ ...opts, text: n.text, id: ctx.changeId++, author: del.attrs?.author || "Author", date: del.attrs?.date || new Date().toISOString() });
  } else if (ins) {
    run = new InsertedTextRun({ ...opts, children: textChildren(n.text), id: ctx.changeId++, author: ins.attrs?.author || "Author", date: ins.attrs?.date || new Date().toISOString() });
  } else {
    run = new TextRun({ ...opts, children: textChildren(n.text), style: link ? "Hyperlink" : undefined });
  }

  if (link && !del && typeof link.attrs?.href === "string" && /^(https?:|mailto:)/i.test(link.attrs.href)) {
    out.push(new ExternalHyperlink({ link: link.attrs.href, children: [run as TextRun] }));
  } else {
    out.push(run);
  }
}
