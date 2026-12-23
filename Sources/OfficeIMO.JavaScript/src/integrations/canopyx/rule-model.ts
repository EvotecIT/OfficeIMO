import { captureFields } from "../../internal/capture.js";
import type { CanopyCapture, CanopyFormatRule } from "./types.js";

type Style = CanopyFormatRule["style"];
/** @internal One enabled declaration with its nested style captured once. */
export interface CapturedRule {
  readonly id: string;
  readonly stop: boolean;
  readonly row: boolean;
  /** The column a bar, scale or band reads. */
  readonly column: string | undefined;
  /** The columns a cell rule paints. */
  readonly targets: readonly string[];
  readonly when: CanopyFormatRule["when"];
  readonly style: Style;
}
const styleFields = ["tone", "emphasis", "icon", "badge", "cue", "bar", "scale", "bands", "className", "css"] as const;

function captureStyle(input: Style, id: string): Style {
  if (!input || typeof input !== "object" || Array.isArray(input)) throw new TypeError("Canopy rule style must be an object.");
  const style = captureFields(input, styleFields);
  for (const name of ["tone", "emphasis", "icon", "badge", "cue"] as const)
    if (style[name] !== undefined && typeof style[name] !== "string") throw new TypeError("Canopy rule " + name + " must be text: " + id);
  if ([style.bar, style.scale, style.bands].filter(value => value !== undefined).length > 1) throw new TypeError("A Canopy rule draws one bar, scale or set of bands: " + id);
  const bar = style.bar && captureFields(style.bar, ["minimum", "maximum", "tone", "showValue"]);
  if (bar && ([bar.minimum, bar.maximum].some(value => value !== undefined && !Number.isFinite(value)) || bar.minimum !== undefined && bar.maximum !== undefined && bar.maximum <= bar.minimum))
    throw new TypeError("Canopy bar bounds must be finite and increasing.");
  const stops = style.scale && captureFields(style.scale, ["stops"]).stops;
  if (stops !== undefined && (!Array.isArray(stops) || stops.length < 2 || stops.length > 3)) throw new TypeError("Canopy colour scales need two or three stops.");
  if (style.bands !== undefined && (!Array.isArray(style.bands) || !style.bands.length || style.bands.length > 16)) throw new TypeError("Canopy threshold bands must be a list of 1 through 16 bands.");
  const bands = style.bands?.map(band => captureFields(band, ["upperBound", "tone", "label", "icon"]));
  if (bands?.some((band, index) => typeof band.tone !== "string" || band.upperBound === undefined ? index !== bands.length - 1 || typeof band.tone !== "string"
    : !Number.isFinite(band.upperBound) || index > 0 && bands[index - 1]!.upperBound! >= band.upperBound)) throw new TypeError("Canopy threshold bands must rise, and only the last may be open.");
  return { ...style, ...(bar ? { bar } : {}), ...(stops ? { scale: { stops: stops.map(stop => captureFields(stop, ["type", "value", "tone"])) } } : {}), ...(bands ? { bands } : {}) };
}

/** Capture and validate declarations before any asynchronous work. Disabled rules are dropped. */
export function captureRules(request: CanopyCapture["request"]): readonly CapturedRule[] {
  const inputs = request.formatRules;
  if (inputs === undefined) return [];
  if (!Array.isArray(inputs) || inputs.length > 1000) throw new TypeError("Canopy formatRules must be a bounded array of at most 1,000 declarations.");
  const ids = new Set<string>();
  return (inputs as readonly CanopyFormatRule[]).map(input => {
    if (!input || typeof input !== "object") throw new TypeError("Canopy rule declarations must be objects.");
    const rule = captureFields(input, ["id", "enabled", "stopIfTrue", "column", "when", "target", "columns", "style"]);
    if (typeof rule.id !== "string" || !rule.id || ids.has(rule.id)) throw new TypeError("Canopy rule IDs must be unique nonempty strings.");
    ids.add(rule.id);
    if (rule.enabled !== undefined && typeof rule.enabled !== "boolean" || rule.stopIfTrue !== undefined && typeof rule.stopIfTrue !== "boolean") throw new TypeError("Canopy rule flags must be boolean.");
    const target = rule.target ?? "cell";
    if (!["cell", "row", "columns"].includes(target)) throw new TypeError("Canopy rule targets are cell, row or columns: " + rule.id);
    if (target === "cell" && typeof rule.column !== "string" || target === "columns" && (!Array.isArray(rule.columns) || rule.columns.some(id => typeof id !== "string")))
      throw new TypeError("A Canopy rule names the columns it paints: " + rule.id);
    const style = captureStyle(rule.style, rule.id);
    if ((style.bar ?? style.scale ?? style.bands) !== undefined && (target === "row" || typeof rule.column !== "string")) throw new TypeError("Canopy bars, scales and bands read a column and paint cells: " + rule.id);
    return { enabled: rule.enabled !== false, id: rule.id, stop: rule.stopIfTrue === true, row: target === "row", column: rule.column,
      targets: target === "row" ? [] : target === "cell" ? [rule.column!] : rule.columns!, when: rule.when, style };
  }).filter(rule => rule.enabled);
}
