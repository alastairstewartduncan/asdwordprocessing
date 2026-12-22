import { beforeAll, describe, expect, it } from "vitest";
import { DOMParser as XmlParser } from "@xmldom/xmldom";
import { latexError, latexToMathml, latexToOmml, latexToText, ommlToLatex } from "../src/renderer/doc/math";
import { axisTicks, chartSvg, parseChart, parseShape, shapeSvg, defaultShape, SHAPES, CHART_KINDS } from "../src/renderer/doc/graphics";

beforeAll(() => { (globalThis as Record<string, unknown>).DOMParser = XmlParser; });

const NS = 'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const back = (latex: string) => ommlToLatex(new DOMParser().parseFromString(`<m:oMath ${NS}>${latexToOmml(latex)}</m:oMath>`, "text/xml").documentElement);
/** Two ways of writing an equation are the same if they draw the same. */
const drawn = (l: string) => latexToMathml(l).replace(/<annotation.*<\/annotation>/s, "").replace(/<\/?mrow>/g, "").replace(/ (class|style)="[^"]*"/g, "").replace(/<mspace[^>]*><\/mspace>|<mspace[^>]*\/>/g, "").replace(/<mo>⁡<\/mo>/g, "");

describe("equations", () => {
  it.each([
    "\\frac{-b \\pm \\sqrt{b^{2}-4ac}}{2a}", "E=mc^{2}", "x_{i}^{2}+y_{1}", "\\sqrt[3]{x+1}", "\\int_{0}^{1} x^{2}dx=\\frac{1}{3}", "\\left(\\frac{a}{b}\\right)^{n}",
    "\\begin{pmatrix}a & b \\\\ c & d\\end{pmatrix}", "\\hat{x}+\\vec{v}", "\\alpha \\le \\beta \\to \\infty", "\\sin \\theta", "\\overline{AB}", "50\\%",
  ])("survives being saved to Word: %s", (latex) => {
    expect(latexError(back(latex))).toBeNull();
    expect(drawn(back(latex))).toBe(drawn(latex));
  });
  it("gives a sum the term it applies to", () => {
    const x = latexToOmml("\\sum_{i=1}^{n} i^2 + 1", true);
    expect(x).toMatch(/<m:nary>.*<m:chr m:val="∑"\/>.*<m:sub>.*<m:sup>.*<m:e><m:sSup>.*<\/m:e><\/m:nary><m:r>.*\+/);
    expect(back("\\sum_{i=1}^{n} i^2 + 1")).toBe("\\sum_{i=1}^{n} i^{2}+1");
  });
  it("explains mistakes and falls back to text", () => {
    expect(latexError("\\frac{1}")).toBeTruthy();
    expect(latexToText("\\frac{a+b}{2}=x^2")).toBe("(a + b)/2 = x^2");
  });
});

describe("charts and shapes", () => {
  it("picks round axis numbers", () => {
    expect(axisTicks(0, 97)).toEqual([0, 20, 40, 60, 80, 100]);
    expect(axisTicks(-3, 4)).toEqual([-4, -2, 0, 2, 4]);
    expect(axisTicks(0, 0)[0]).toBe(0);
  });
  it("draws every kind as sound XML, whatever the data", () => {
    for (const { id } of CHART_KINDS)
      for (const labels of [["A & B", "<C>"], []]) {
        const svg = chartSvg(parseChart(JSON.stringify({ kind: id, title: "T\"<", labels, series: [{ name: "x", values: [3, -1] }, { name: "y", values: ["bad"] }], stacked: true })), 480, 288);
        expect(svg).not.toMatch(/NaN|Infinity|undefined/);
        expect(new XmlParser().parseFromString(svg, "text/xml").documentElement!.nodeName).toBe("svg");
      }
    for (const { id, width, height } of SHAPES) expect(shapeSvg({ ...defaultShape(id), text: "Hello <there>" }, width, height)).not.toMatch(/NaN|undefined|<there>/);
  });
  it("doesn't trust pasted values", () => {
    expect(parseShape('{"kind":"evil","fill":"url(x)","lineWidth":-4}')).toMatchObject({ kind: "rect", fill: "#dbe7f6", lineWidth: 1.5 });
    expect(parseChart("nonsense")).toMatchObject({ kind: "column", labels: [], series: [] });
  });
});
