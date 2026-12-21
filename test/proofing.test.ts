import { describe, expect, it } from "vitest";
import { checkAccessibility, checkWriting } from "../src/renderer/features/proofing";

const fixes = (t: string, uk = true) => checkWriting([t], { uk }).map((f) => [f.text, f.fix]);

describe("offline writing check", () => {
  it("finds clear mistakes", () => {
    expect(fixes("I could of gone to the the shop.")).toEqual([["could of", "could have"], ["the the", "the"]]);
    expect(fixes("It was a hour late , sadly.  we left.")).toEqual([["a hour", "an hour"], [" ,", ","], ["  ", " "]]);
    expect(fixes("She said i was right. then she left.")).toEqual([["i", "I"], ["then", "Then"]]);
    expect(fixes("Alot of people came.")).toEqual([["Alot", "A lot"]]);
  });
  it("suggests plainer words and UK spelling", () => {
    expect(fixes("In order to win, utilise color.")).toEqual([["In order to", "To"], ["utilise", "use"], ["color", "colour"]]);
    expect(fixes("My favorite color", false)).toEqual([]);
  });
  it("leaves good writing alone", () => {
    for (const t of ["She had had enough.", "A university, an umbrella, an MP and a one-off.", "Vitamin A is good, e.g. in carrots.", "Use a B or an A in maths.", "It is constructor and valueOf.", "Ms. Jones paid £3.50 (i.e. too much)."]) expect(fixes(t), t).toEqual([]);
  });
  it("reports positions that match the text, and long sentences", () => {
    const t = "Fine. We should of known.";
    const [f] = checkWriting(["", t], { uk: true });
    expect(f.block).toBe(1);
    expect(t.slice(f.from, f.to)).toBe("should of");
    expect(checkWriting([`${"word ".repeat(40)}end.`], { uk: true }).some((x) => /long sentence \(41/i.test(x.reason))).toBe(true);
  });
  it("checks accessibility", () => {
    const out = checkAccessibility({ headings: [{ level: 1, text: "A" }, { level: 3, text: "B" }], imagesWithoutAlt: 2, tablesWithoutHeader: 0, vagueLinks: ["click here"] });
    expect(out).toHaveLength(3);
  });
});
