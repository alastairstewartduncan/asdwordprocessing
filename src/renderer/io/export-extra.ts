// Word template (.dotx) and EPUB e-book export.
import JSZip from "jszip";
import { themeOf, themeCss, type DocSettings } from "../doc/model";
import { dataUrlToBytes, escapeXml } from "./style-utils";

/** A Word template is a .docx whose main part is marked as a template. */
export async function docxToDotx(docxBase64: string): Promise<string> {
  const zip = await JSZip.loadAsync(docxBase64, { base64: true });
  const types = await zip.file("[Content_Types].xml")!.async("string");
  zip.file("[Content_Types].xml", types.replace("wordprocessingml.document.main+xml", "wordprocessingml.template.main+xml"));
  return zip.generateAsync({ type: "base64", compression: "DEFLATE" });
}

/** EPUB 3 e-book: one chapter per top-level heading, with a table of contents. */
export async function exportEpub(bodyHtml: string, settings: DocSettings): Promise<string> {
  const t = themeOf(settings);
  const title = settings.title || "Document";
  const zip = new JSZip();
  zip.file("mimetype", "application/epub+zip", { compression: "STORE" });
  zip.file("META-INF/container.xml", `<?xml version="1.0" encoding="UTF-8"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles><rootfile full-path="OEBPS/content.opf" media-type="application/oebps-package+xml"/></rootfiles>
</container>`);

  // Images become files; the HTML becomes XHTML.
  const doc = new DOMParser().parseFromString(`<body>${bodyHtml}</body>`, "text/html");
  const images: { href: string; mime: string }[] = [];
  doc.querySelectorAll("img").forEach((img) => {
    const parsed = dataUrlToBytes(img.getAttribute("src") ?? "");
    if (!parsed) return img.remove();
    const ext = parsed.mime.split("/")[1]?.replace("jpeg", "jpg").replace("svg+xml", "svg") ?? "png";
    const href = `images/image${images.length + 1}.${ext}`;
    zip.file(`OEBPS/${href}`, parsed.bytes);
    images.push({ href, mime: parsed.mime });
    img.setAttribute("src", href);
    if (!img.getAttribute("alt")) img.setAttribute("alt", "");
  });
  doc.querySelectorAll("[data-page-break]").forEach((el) => el.replaceWith(doc.createElement("hr")));

  // Split into chapters at each top-level heading 1.
  const chapters: { title: string; nodes: Node[] }[] = [{ title, nodes: [] }];
  for (const node of Array.from(doc.body.childNodes)) {
    if (node instanceof HTMLElement && node.tagName === "H1" && chapters[chapters.length - 1].nodes.length) {
      chapters.push({ title: node.textContent?.trim() || `Chapter ${chapters.length + 1}`, nodes: [] });
    } else if (node instanceof HTMLElement && node.tagName === "H1" && chapters.length === 1) {
      chapters[0].title = node.textContent?.trim() || title;
    }
    chapters[chapters.length - 1].nodes.push(node);
  }
  const ser = new XMLSerializer();
  const xhtml = (heading: string, body: string) => `<?xml version="1.0" encoding="UTF-8"?>
<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml" xmlns:epub="http://www.idpf.org/2007/ops" xml:lang="en-GB" lang="en-GB">
<head><meta charset="UTF-8"/><title>${escapeXml(heading)}</title><link rel="stylesheet" type="text/css" href="style.css"/></head>
<body>${body}</body>
</html>`;
  chapters.forEach((c, i) => {
    const wrapper = doc.createElement("div");
    c.nodes.forEach((n) => wrapper.appendChild(n));
    const body = Array.from(wrapper.childNodes).map((n) => ser.serializeToString(n).replace(/ xmlns="http:\/\/www\.w3\.org\/1999\/xhtml"/g, "")).join("\n");
    zip.file(`OEBPS/chapter${i + 1}.xhtml`, xhtml(c.title, body));
  });
  zip.file("OEBPS/style.css", `body { font-family: "${t.bodyFont}", serif; line-height: ${t.lineHeight}; }
${themeCss(t, "body")}
table[data-no-borders] td, table[data-no-borders] th { border: 0 !important; }
table { border-collapse: collapse; } td, th { border: 1px solid #999; padding: 4px; }
img { max-width: 100%; } blockquote { font-style: italic; margin-left: 2em; }`);
  zip.file("OEBPS/nav.xhtml", xhtml("Contents", `<nav epub:type="toc" id="toc"><h1>Contents</h1><ol>${chapters.map((c, i) => `<li><a href="chapter${i + 1}.xhtml">${escapeXml(c.title)}</a></li>`).join("")}</ol></nav>`));
  const id = `urn:uuid:${crypto.randomUUID()}`;
  const modified = new Date().toISOString().replace(/\.\d+Z$/, "Z");
  zip.file("OEBPS/content.opf", `<?xml version="1.0" encoding="UTF-8"?>
<package xmlns="http://www.idpf.org/2007/opf" version="3.0" unique-identifier="bookid" xml:lang="en-GB">
  <metadata xmlns:dc="http://purl.org/dc/elements/1.1/">
    <dc:identifier id="bookid">${id}</dc:identifier>
    <dc:title>${escapeXml(title)}</dc:title>
    <dc:language>en-GB</dc:language>
    ${settings.author ? `<dc:creator>${escapeXml(settings.author)}</dc:creator>` : ""}
    <meta property="dcterms:modified">${modified}</meta>
  </metadata>
  <manifest>
    <item id="nav" href="nav.xhtml" media-type="application/xhtml+xml" properties="nav"/>
    <item id="css" href="style.css" media-type="text/css"/>
    ${chapters.map((_, i) => `<item id="c${i + 1}" href="chapter${i + 1}.xhtml" media-type="application/xhtml+xml"/>`).join("\n    ")}
    ${images.map((im, i) => `<item id="img${i + 1}" href="${im.href}" media-type="${im.mime}"/>`).join("\n    ")}
  </manifest>
  <spine>
    ${chapters.map((_, i) => `<itemref idref="c${i + 1}"/>`).join("\n    ")}
  </spine>
</package>`);
  return zip.generateAsync({ type: "base64", compression: "DEFLATE", mimeType: "application/epub+zip" });
}
