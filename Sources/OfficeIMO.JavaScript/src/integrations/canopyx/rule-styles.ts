import type { CellPresentation } from "../../core/index.js";
import type { ConditionalStyle } from "../../xlsx/index.js";
import { quoteNumberFormat } from "./presentation.js";

/** What the rules matched so far decided for one cell. The first matched rule that sets a field keeps it. */
export interface RulePaint {
  readonly tone?: string; readonly emphasis?: string; readonly icon?: string; readonly badge?: string; readonly cue?: string;
  readonly bar?: true; readonly scale?: true;
  /** A row rule's fields: its tone paints the row and its text cues go into the first cell. */
  readonly rowTone?: string | undefined; readonly rowIcon?: string; readonly rowBadge?: string; readonly rowCue?: string;
}
const icons: ReadonlyMap<string, string> = new Map(Object.entries({ up: "↑", down: "↓", check: "✓", cross: "✕", warning: "⚠", info: "ⓘ",
  dot: "●", circle: "○", triangle: "▲", square: "■", diamond: "◆", flag: "⚑", star: "★", minus: "−", plus: "+", clock: "◷" }));
const toneIcons: ReadonlyMap<string, string> = new Map(Object.entries({ danger: "cross", warning: "warning", success: "check", info: "info" }));
/** CanopyX gives a rule that only colours its tone's shape, so meaning never depends on colour alone. */
function glyph(icon: string | undefined, tone: string | undefined, labelled: boolean): string | undefined {
  const name = icon === undefined && tone !== undefined && !labelled || icon === "auto" ? toneIcons.get(tone ?? "") ?? "dot" : icon;
  return name === undefined || name === "none" ? undefined : icons.get(name) ?? name;
}
const separator = " · ";
export interface RuleCues { readonly before: string; readonly after: string; }
/** Excel draws a text variation selector as an empty box. */
const drawn = (glyph: string): string => glyph.replaceAll("\ufe0e", "");
export function joinCues(glyphs: readonly (string | undefined)[], labels: readonly (string | undefined)[]): RuleCues {
  return { before: glyphs.map(value => value === undefined ? "" : drawn(value) + " ").join(""), after: labels.map(value => value === undefined ? "" : separator + value).join("") };
}
export function paintCues(paint: RulePaint): RuleCues {
  return joinCues([glyph(paint.rowIcon, paint.rowTone, !!(paint.rowBadge ?? paint.rowCue)),
    glyph(paint.icon, paint.tone, !!(paint.badge ?? paint.cue ?? paint.bar ?? paint.scale))], [paint.rowBadge, paint.rowCue, paint.badge, paint.cue]);
}

/** Split native format sections outside quotes and escapes. Conditional sections have no place for the sign or text this adds. */
function sections(format: string): readonly string[] | undefined {
  const result: string[] = [];
  let start = 0;
  for (let index = 0; index < format.length; index++) {
    const character = format[index];
    if (character === '"') { const end = format.indexOf('"', index + 1); if (end < 0) return undefined; index = end; }
    else if (character === "\\" || character === "_" || character === "*") index++;
    else if (character === "[" && !/^\[(?:h+|m+|s+)\]/i.test(format.slice(index))) return undefined;
    else if (character === ";") { result.push(format.slice(start, index)); start = index + 1; }
  }
  result.push(format.slice(start));
  return result.length > 4 ? undefined : result;
}
/** Excel refuses a workbook whose number format is too large once compiled, long before 255 characters. These costs are upper
 * bounds measured in Excel 16: text takes two bytes a character, and every date part, placeholder run or symbol is one token. */
function fitsExcel(format: string): boolean {
  let size = 0, tokens = 0;
  for (const [part] of format.matchAll(/"[^"]*"|\\[\s\S]|General|([A-Za-z0#?])\1*|[\s\S]/gi)) {
    if (part.startsWith('"')) size += 2 * part.length - 2;
    else if (part === ";") size += 2;
    else if (part.startsWith("\\") || " -:/,.()".includes(part)) size += 3;
    else { size += /[ymdhs]/i.test(part) ? 2 : 8; tokens++; }
  }
  return size <= 246 && tokens <= 28 && format.length <= 255;
}
/** The longest text a decorated cell may hold. Excel shows #### instead of the whole cell once its text and the added text pass 255 characters. */
export function decoratedTextLimit(format: string | undefined, cues: RuleCues): number {
  // A format with its own text section may add text too; its length is an upper bound.
  return 255 - cues.before.length - cues.after.length - (format !== undefined && format.trim() !== "@" && format.includes("@") ? format.length : 0);
}
/** Draw text around a value through its number format, so the cell keeps its typed value. Sections that would repeat another are left out. */
export function decorateNumberFormat(format: string | undefined, cues: RuleCues, dates = false): string | undefined {
  const parts = sections(format || "General");
  if (!parts) return undefined;
  const before = quoteNumberFormat(cues.before), after = quoteNumberFormat(cues.after), wrap = (value: string): string => before + value + after;
  const text = parts.length === 1 && parts[0]!.trim() === "@";
  // Excel reads a last section with @ as the text section, wherever it comes.
  const labelled = parts.length === 4 || parts.length > 1 && parts.at(-1)!.replace(/"[^"]*"|[\\_*][\s\S]/g, "").includes("@");
  const numbers = text ? ["General"] : parts.slice(0, labelled ? -1 : undefined);
  // One section shows a negative number's sign before everything else; a section of its own puts it back beside the number.
  if (numbers.length === 1 && before && !dates) numbers.push('"-"' + numbers[0]);
  const result = [...numbers, labelled ? parts.at(-1)! : "@"].map(wrap).join(";");
  return fitsExcel(result) ? result : undefined;
}
/** Tone colours for one cell. Over a bar or a scale a tone colours only the text. */
export function tonePresentation(style: Readonly<CellPresentation> | undefined, emphasis: string | undefined, visual: boolean): CellPresentation {
  if (!style) return {};
  const { alignment: _alignment, wrapText: _wrapText, background, ...text } = style;
  return { ...text, ...(background === undefined || visual || emphasis === "text" ? {} : { background }),
    ...(emphasis === "strong" && !visual ? { bold: true } : {}) };
}
export function conditionalStyle(style: CellPresentation): ConditionalStyle | undefined {
  const { background, color, bold, italic, numberFormat } = style;
  const font = { ...(color === undefined ? {} : { color }), ...(bold === undefined ? {} : { bold }), ...(italic === undefined ? {} : { italic }) };
  const result = { ...(background === undefined ? {} : { fill: { color: background } }), ...(Object.keys(font).length ? { font } : {}),
    ...(numberFormat === undefined ? {} : { numberFormat }) };
  return Object.keys(result).length ? result : undefined;
}
