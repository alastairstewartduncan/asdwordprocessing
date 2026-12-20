// Converts the editor's document (ProseMirror JSON) into a Word .docx file.
// Pure apart from the image-size lookup, so it runs in tests under Node too.
import type { JSONContent } from "@tiptap/core";
import {
  AlignmentType, BorderStyle, Comment, CommentRangeEnd, CommentRangeStart, CommentReference,
  DeletedTextRun, Document, ExternalHyperlink, Footer, Header, HeadingLevel, ImageRun,
  InsertedTextRun, LevelFormat, Packer, PageBreak, PageNumber, PageOrientation, Paragraph,
  ShadingType, Table, TableCell, TableRow, TextRun, WidthType,
  type IRunOptions, type ParagraphChild, type FileChild,
} from "docx";
import { collectComments, themeById, PAGE_SIZES_MM, type DocSettings, type ImageInfo } from "../doc/model";
import { dataUrlToBytes, firstFont, mmToTwip, toHex, toPoints } from "./style-utils";

export type ImageSizer = (src: string) => ImageInfo | undefined;

const HEADINGS = [
  HeadingLevel.HEADING_1, HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3,
  HeadingLevel.HEADING_4, HeadingLevel.HEADING_5, HeadingLevel.HEADING_6,
];

const ALIGN: Record<string, (typeof AlignmentType)[keyof typeof AlignmentType]> = {
  left: AlignmentType.LEFT, center: AlignmentType.CENTER, right: AlignmentType.RIGHT, justify: AlignmentType.JUSTIFIED,
};

interface Ctx {
  sizer: ImageSizer;
  commentIds: Map<string, number>;
  changeId: number;
  listInstance: number;
  contentWidthPx: number;
  bold: boolean;
}

export async function exportDocx(doc: JSONContent, settings: DocSettings, sizer: ImageSizer): Promise<string> {
  const file = buildDocument(doc, settings, sizer);
  return Packer.toBase64String(file);
}

export function buildDocument(doc: JSONContent, settings: DocSettings, sizer: ImageSizer): Document {
  const theme = themeById(settings.theme);
  const [wMm, hMm] = PAGE_SIZES_MM[settings.page.size];
  const landscape = settings.page.orientation === "landscape";
  const m = settings.page.margins;
  const contentWidthMm = (landscape ? hMm : wMm) - m.left - m.right;

  const comments = collectComments(doc);
  const ctx: Ctx = {
    sizer,
    commentIds: new Map(comments.map((c, i) => [c.id, i])),
    changeId: 1,
    listInstance: 0,
    contentWidthPx: (contentWidthMm / 25.4) * 96 / Math.max(1, settings.columns),
    bold: false,
  };

  const children = blocks(doc.content ?? [], ctx, { listLevel: -1 });

  const headingColor = toHex(theme.headingColor);
  const headingStyle = (id: string, name: string, size: number) => ({
    id, name, basedOn: "Normal", next: "Normal", quickFormat: true,
    run: { font: theme.headingFont, size: size * 2, bold: true, color: headingColor },
    paragraph: { spacing: { before: 240, after: 120 }, keepNext: true },
  });

  return new Document({
    creator: settings.author || "A.S.D Wordprocessing",
    title: settings.title || undefined,
    styles: {
      default: {
        document: {
          run: { font: theme.bodyFont, size: Math.round(theme.bodySize * 2) },
          paragraph: { spacing: { after: 120, line: Math.round(theme.lineHeight * 240) } },
        },
      },
      paragraphStyles: [
        headingStyle("Heading1", "Heading 1", 20),
        headingStyle("Heading2", "Heading 2", 16),
        headingStyle("Heading3", "Heading 3", 14),
        headingStyle("Heading4", "Heading 4", 12),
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
    numbering: {
      config: [
        {
          reference: "bullets",
          levels: [0, 1, 2, 3, 4, 5].map((level) => ({
            level,
            format: LevelFormat.BULLET,
            text: ["•", "◦", "▪", "•", "◦", "▪"][level],
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
          })),
        },
        {
          reference: "numbers",
          levels: [0, 1, 2, 3, 4, 5].map((level) => ({
            level,
            format: [LevelFormat.DECIMAL, LevelFormat.LOWER_LETTER, LevelFormat.LOWER_ROMAN][level % 3],
            text: `%${level + 1}.`,
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: 720 * (level + 1), hanging: 360 } } },
          })),
        },
      ],
    },
    comments: {
      children: comments.map((c, i) => ({
        id: i,
        author: c.author || "Author",
        initials: initials(c.author),
        date: c.date ? new Date(c.date) : new Date(),
        children: [new Paragraph({ children: [new TextRun(c.text)] })],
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
            margin: { top: mmToTwip(m.top), right: mmToTwip(m.right), bottom: mmToTwip(m.bottom), left: mmToTwip(m.left) },
          },
          column: settings.columns > 1 ? { count: settings.columns, space: 708, equalWidth: true } : undefined,
        },
        headers: settings.header ? { default: new Header({ children: [hfParagraph(settings.header, AlignmentType.CENTER)] }) } : undefined,
        footers:
          settings.footer || settings.pageNumbers
            ? {
                default: new Footer({
                  children: [hfParagraph(settings.footer || "Page {PAGE} of {PAGES}", AlignmentType.CENTER)],
                }),
              }
            : undefined,
        children: children.length ? children : [new Paragraph({})],
      },
    ],
  });
}

function initials(name: string) {
  return (name || "A").split(/\s+/).map((p) => p[0]).join("").slice(0, 3).toUpperCase();
}

function hfParagraph(text: string, alignment: (typeof AlignmentType)[keyof typeof AlignmentType]) {
  const parts: (string | (typeof PageNumber)[keyof typeof PageNumber])[] = [];
  for (const piece of text.split(/(\{PAGE\}|\{PAGES\})/)) {
    if (piece === "{PAGE}") parts.push(PageNumber.CURRENT);
    else if (piece === "{PAGES}") parts.push(PageNumber.TOTAL_PAGES);
    else if (piece) parts.push(piece);
  }
  return new Paragraph({ alignment, children: [new TextRun({ children: parts, size: 18, color: "666666" })] });
}

interface BlockOpts {
  listLevel: number;
  list?: { reference: "bullets" | "numbers"; instance: number };
  style?: string;
}

function blocks(nodes: JSONContent[], ctx: Ctx, opts: BlockOpts): FileChild[] {
  const out: FileChild[] = [];
  for (const n of nodes) out.push(...block(n, ctx, opts));
  return out;
}

function block(n: JSONContent, ctx: Ctx, opts: BlockOpts): FileChild[] {
  const align = n.attrs?.textAlign ? ALIGN[n.attrs.textAlign] : undefined;
  switch (n.type) {
    case "paragraph":
      return [
        new Paragraph({
          children: inlines(n.content ?? [], ctx),
          alignment: align,
          style: opts.style,
          numbering: opts.list ? { reference: opts.list.reference, level: opts.listLevel, instance: opts.list.instance } : undefined,
        }),
      ];
    case "heading":
      return [
        new Paragraph({
          children: inlines(n.content ?? [], ctx),
          heading: HEADINGS[Math.min(6, Math.max(1, n.attrs?.level ?? 1))],
          alignment: align,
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
      const reference = n.type === "orderedList" ? "numbers" : "bullets";
      const list = { reference, instance: ++ctx.listInstance } as const;
      const level = opts.listLevel + 1;
      const out: FileChild[] = [];
      for (const item of n.content ?? []) {
        const [first, ...rest] = item.content ?? [];
        if (first) out.push(...block(first, ctx, { listLevel: level, list }));
        // Nested lists and further paragraphs keep the indent, without a second bullet.
        for (const r of rest) out.push(...block(r, ctx, { listLevel: level }));
      }
      return out;
    }
    case "horizontalRule":
      return [new Paragraph({ border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: "999999", space: 1 } }, children: [] })];
    case "pageBreak":
      return [new Paragraph({ children: [new PageBreak()] })];
    case "image":
      return [new Paragraph({ alignment: align ?? AlignmentType.CENTER, children: [imageRun(n, ctx)].filter(Boolean) as ParagraphChild[] })];
    case "table":
      return [table(n, ctx)];
    case "tableOfContents":
      return tocParagraphs(ctx, n);
    default:
      if (n.content) return blocks(n.content, ctx, opts);
      return [];
  }
}

// The TOC node stores a snapshot of the headings when it was last refreshed.
function tocParagraphs(_ctx: Ctx, n: JSONContent): FileChild[] {
  const items: { level: number; text: string }[] = n.attrs?.items ?? [];
  const out: FileChild[] = [new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun("Contents")] })];
  for (const it of items) {
    out.push(new Paragraph({ indent: { left: 360 * (it.level - 1) }, children: [new TextRun(it.text)] }));
  }
  return out;
}

function table(n: JSONContent, ctx: Ctx): Table {
  const rows = (n.content ?? []).map((row) => {
    const isHeader = (row.content ?? []).every((c) => c.type === "tableHeader");
    return new TableRow({
      tableHeader: isHeader,
      children: (row.content ?? []).map(
        (cell) =>
          new TableCell({
            columnSpan: (cell.attrs?.colspan ?? 1) > 1 ? cell.attrs!.colspan : undefined,
            rowSpan: (cell.attrs?.rowspan ?? 1) > 1 ? cell.attrs!.rowspan : undefined,
            shading: cell.type === "tableHeader" ? { type: ShadingType.CLEAR, fill: "F2F2F2", color: "auto" } : undefined,
            children: (() => {
              ctx.bold = cell.type === "tableHeader";
              const kids = blocks(cell.content ?? [], ctx, { listLevel: -1 }) as (Paragraph | Table)[];
              ctx.bold = false;
              return kids.length ? kids : [new Paragraph({})];
            })(),
          }),
      ),
    });
  });
  return new Table({ rows, width: { size: 100, type: WidthType.PERCENTAGE } });
}

function imageRun(n: JSONContent, ctx: Ctx): ImageRun | null {
  const src: string = n.attrs?.src ?? "";
  const parsed = dataUrlToBytes(src);
  if (!parsed) return null;
  const typeMap: Record<string, "png" | "jpg" | "gif" | "bmp"> = {
    "image/png": "png", "image/jpeg": "jpg", "image/jpg": "jpg", "image/gif": "gif", "image/bmp": "bmp",
  };
  const type = typeMap[parsed.mime];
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
  let openComment: number | null = null;

  const closeComment = () => {
    if (openComment !== null) {
      out.push(new CommentRangeEnd(openComment));
      out.push(new TextRun({ children: [new CommentReference(openComment)] }));
      openComment = null;
    }
  };

  for (const n of nodes) {
    const marks = n.marks ?? [];
    const comment = marks.find((m) => m.type === "comment");
    const cid = comment ? ctx.commentIds.get(comment.attrs?.id) ?? null : null;
    if (cid !== openComment) {
      closeComment();
      if (cid !== null) {
        out.push(new CommentRangeStart(cid));
        openComment = cid;
      }
    }

    if (n.type === "hardBreak") {
      out.push(new TextRun({ break: 1 }));
      continue;
    }
    if (n.type === "image") {
      const img = imageRun(n, ctx);
      if (img) out.push(img);
      continue;
    }
    if (n.type !== "text" || !n.text) continue;

    const opts = { ...runOptions(marks), ...(ctx.bold ? { bold: true } : {}) };
    const ins = marks.find((m) => m.type === "insertion");
    const del = marks.find((m) => m.type === "deletion");
    const link = marks.find((m) => m.type === "link");

    let run: ParagraphChild;
    if (del) {
      run = new DeletedTextRun({ ...opts, text: n.text, id: ctx.changeId++, author: del.attrs?.author || "Author", date: del.attrs?.date || new Date().toISOString() });
    } else if (ins) {
      run = new InsertedTextRun({ ...opts, text: n.text, id: ctx.changeId++, author: ins.attrs?.author || "Author", date: ins.attrs?.date || new Date().toISOString() });
    } else {
      run = new TextRun({ ...opts, text: n.text, style: link ? "Hyperlink" : undefined });
    }

    if (link && !del && typeof link.attrs?.href === "string" && /^(https?:|mailto:)/i.test(link.attrs.href)) {
      out.push(new ExternalHyperlink({ link: link.attrs.href, children: [run as TextRun] }));
    } else {
      out.push(run);
    }
  }
  closeComment();
  return out;
}
