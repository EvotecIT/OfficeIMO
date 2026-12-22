import type { CellPresentation } from "../../core/index.js";
import { copyCellPresentation } from "../../core/presentation.js";
import { colorArgb } from "../../xlsx/style-xml.js";

/** Document colours of one tone: text on its background, plus lighter bar and scale colours that keep dark text readable. */
interface CanopyToneColors { readonly background?: string; readonly foreground: string; readonly bar: string; readonly scale: string; }

/** Stable document palette for CanopyX's standard tones. Browser CSS variables are never interpreted.
 * Each foreground keeps at least a 4.5:1 contrast ratio on its background. */
const palette: ReadonlyMap<string, CanopyToneColors> = new Map(Object.entries({
  info: { background: "DDEBF7", foreground: "1F4E78", bar: "9DC3E6", scale: "9DC3E6" },
  success: { background: "E2F0D9", foreground: "375623", bar: "A9D18E", scale: "63BE7B" },
  warning: { background: "FFF2CC", foreground: "7F5000", bar: "FFD966", scale: "FFEB84" },
  danger: { background: "FFC7CE", foreground: "9C0006", bar: "F4A7A7", scale: "F8696B" },
  // Muted tones dim the text rather than painting the cell.
  muted: { foreground: "595959", bar: "D0CECE", scale: "D9D9D9" }
}));
// Only formatting rules paint a neutral tone; a neutral cell or row keeps its ordinary style.
const neutral: CanopyToneColors = { background: "F2F2F2", foreground: "404040", bar: "BFBFBF", scale: "E7E6E6" };

const channels = (hex: string): number[] => [0, 2, 4].map(at => Number.parseInt(hex.slice(at, at + 2), 16));
const hex = (values: readonly number[]): string => values.map(value => Math.round(value).toString(16).toUpperCase().padStart(2, "0")).join("");
/** The colour `fraction` of the way from one hex colour to another. */
export function mixColors(from: string, to: string, fraction: number): string {
  const end = channels(to);
  return hex(channels(from).map((value, index) => value + (end[index]! - value) * fraction));
}
function luminance(color: string): number {
  const [red, green, blue] = channels(color).map(value => { const part = value / 255; return part <= 0.04045 ? part / 12.92 : ((part + 0.055) / 1.055) ** 2.4; });
  return 0.2126 * red! + 0.7152 * green! + 0.0722 * blue!;
}
/** A host tone supplies one colour. Its tint, readable text and visual colours follow from it. */
function derive(color: string): CanopyToneColors {
  const background = mixColors(color, "FFFFFF", 0.82), light = luminance(background) + 0.05;
  let foreground = color;
  for (let step = 1; step <= 20 && light / (luminance(foreground) + 0.05) < 4.5; step++) foreground = mixColors(color, "000000", step / 20);
  return { background, foreground, bar: mixColors(color, "FFFFFF", 0.45), scale: mixColors(color, "FFFFFF", 0.45) };
}

/** @internal Resolves a tone name for one export: an explicit mapping, then the document palette, then a host colour. */
export interface CanopyTones {
  /** Cell presentation of a captured or rule tone. */
  style(name: string, rule?: boolean): Readonly<CellPresentation> | undefined;
  bar(name: string): string | undefined;
  scale(name: string): string | undefined;
}
export function canopyTones(mappings: Readonly<Record<string, CellPresentation>> | undefined, colors: Readonly<Record<string, string>> | undefined): CanopyTones {
  const explicit = new Map(Object.entries(mappings ?? {}).map(([name, style]) => {
    if (!style || typeof style !== "object" || Array.isArray(style)) throw new TypeError("Tone mappings must be portable presentation objects.");
    return [name, copyCellPresentation(style)] as const;
  }));
  // colorArgb validates; spreadsheets paint opaque cells, so an alpha channel is dropped.
  const host = new Map(Object.entries(colors ?? {}).map(([name, color]) => [name, derive(colorArgb(color).slice(2))] as const));
  const resolve = (name: string): CanopyToneColors | undefined => palette.get(name) ?? host.get(name) ?? (name === "neutral" ? neutral : undefined);
  const visual = (name: string, kind: "bar" | "scale"): string | undefined => {
    const mapping = explicit.get(name), color = mapping?.background ?? mapping?.color;
    return color === undefined ? resolve(name)?.[kind] : colorArgb(color).slice(2);
  };
  return Object.freeze({
    style(name: string, rule = false) {
      const mapping = explicit.get(name);
      if (mapping) return mapping;
      const tone = resolve(name);
      return !tone || tone === neutral && !rule ? undefined
        : Object.freeze({ ...(tone.background === undefined ? {} : { background: tone.background }), color: tone.foreground });
    },
    bar: (name: string) => visual(name, "bar"),
    scale: (name: string) => visual(name, "scale")
  });
}
