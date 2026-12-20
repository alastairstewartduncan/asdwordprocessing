// Small helpers for converting editor style values into other formats.

/** Returns a 6-digit hex colour without '#', or undefined. */
export function toHex(color: string | null | undefined): string | undefined {
  if (!color) return undefined;
  const c = color.trim();
  let m = /^#([0-9a-f]{3})$/i.exec(c);
  if (m) return m[1].split("").map((x) => x + x).join("").toUpperCase();
  m = /^#([0-9a-f]{6})$/i.exec(c);
  if (m) return m[1].toUpperCase();
  m = /^rgba?\(\s*(\d+)[,\s]+(\d+)[,\s]+(\d+)/i.exec(c);
  if (m) return [m[1], m[2], m[3]].map((x) => Number(x).toString(16).padStart(2, "0")).join("").toUpperCase();
  const named: Record<string, string> = {
    black: "000000", white: "FFFFFF", red: "FF0000", green: "008000", blue: "0000FF",
    yellow: "FFFF00", orange: "FFA500", purple: "800080", gray: "808080", grey: "808080",
  };
  return named[c.toLowerCase()];
}

/** Converts a CSS font size ("12pt", "16px", "12") to points. */
export function toPoints(size: string | null | undefined): number | undefined {
  if (!size) return undefined;
  const m = /^([\d.]+)\s*(pt|px)?$/i.exec(size.trim());
  if (!m) return undefined;
  const n = parseFloat(m[1]);
  if (!isFinite(n) || n <= 0) return undefined;
  return (m[2] ?? "pt").toLowerCase() === "px" ? n * 0.75 : n;
}

/** First family from a CSS font-family list, without quotes. */
export function firstFont(family: string | null | undefined): string | undefined {
  if (!family) return undefined;
  const f = family.split(",")[0].trim().replace(/^["']|["']$/g, "");
  return f || undefined;
}

export function mmToTwip(mm: number) {
  return Math.round((mm / 25.4) * 1440);
}

export function dataUrlToBytes(src: string): { bytes: Uint8Array; mime: string } | null {
  const m = /^data:([^;,]+)?(;base64)?,(.*)$/s.exec(src);
  if (!m) return null;
  const mime = m[1] ?? "application/octet-stream";
  const raw = m[2] ? atob(m[3]) : decodeURIComponent(m[3]);
  const bytes = new Uint8Array(raw.length);
  for (let i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
  return { bytes, mime };
}

export function escapeXml(s: string) {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}
