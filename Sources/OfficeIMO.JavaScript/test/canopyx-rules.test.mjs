import test from "node:test";
import assert from "node:assert/strict";
import { exportCanopy } from "../dist/integrations/canopyx/index.js";
import { conditionalView } from "./conditional-view.mjs";

const column = (id, kind = "text", extra = {}) => ({ id, title: id, kind, ...extra });
const cell = value => value !== null && typeof value === "object" ? value : { value, text: String(value ?? "") };
const row = (id, cells, extra = {}) => ({ id, cells: Object.fromEntries(Object.entries(cells).map(([key, value]) => [key, cell(value)])), ...extra });
const capture = (columns, rows, formatRules, request = {}) => ({
  request: { columns, recordCount: rows.length, values: "raw", presentation: "text", timeZone: "utc", revision: "rules", formatRules, ...request },
  async *rows({ signal } = {}) { for (const item of rows) { signal?.throwIfAborted(); yield item; } }
});
const all = (...filters) => ({ operator: "and", filters });
const where = (id, operator, ...values) => ({ column: id, operator, values });
const rule = (id, target, when, style, extra = {}) => ({ id, column: target, when, style, ...extra });
async function view(input, options = {}) {
  const codes = [], blob = await exportCanopy(input, "xlsx", { unsupportedPresentation: "text", onDiagnostic: item => codes.push(item.code), ...options });
  return { ...await conditionalView(blob), codes };
}
const paint = ({ fill, color, bold, format, bar, scale }) => JSON.parse(JSON.stringify({ fill, color, bold, format, bar, scale }));

test("Canopy conditions select the same rows as the grid", async () => {
  const quote = "say \"hi\"";
  const values = { text: ["Down", "DOWN", "Łódź", "=1+1", quote, "", null, true, 5], number: [1, 2.5, 90, -3, null], datetime: ["2026-03-01T00:00:00Z", "2026-03-02T12:30:00.250Z", "2026-03-05T00:00:00+01:00", null] };
  const now = Date.parse("2026-03-05T00:00:00Z");
  const cases = [
    ["text", where("c", "eq", "down"), [0, 1]], ["text", { ...where("c", "eq", "Down"), caseSensitive: true }, [0]], ["text", where("c", "ne", "down"), [2, 3, 4, 5, 7, 8]],
    ["text", where("c", "eq", "ŁÓDŹ"), [2]], ["text", where("c", "eq", "=1+1"), [3]], ["text", where("c", "eq", quote), [4]], ["text", where("c", "eq", ""), [5]],
    ["text", where("c", "isNull"), [6]], ["text", where("c", "isNotNull"), [0, 1, 2, 3, 4, 5, 7, 8]], ["text", where("c", "in", "DOWN", 5, true), [0, 1, 7, 8]], ["text", where("c", "notIn", "down", ""), [2, 3, 4, 7, 8]],
    ["text", where("c", "contains", "OW"), [0, 1], 7], ["text", where("c", "startsWith", "="), [3], 7], ["text", where("c", "endsWith", "+1"), [3], 7], ["text", where("c", "notContains", "o"), [2, 3, 4, 5], 7],
    ["text", where("c", "like", "do*"), [0, 1], 7], ["text", where("c", "like", "*1+*"), [3], 7], ["text", where("c", "notLike", "*n"), [2, 3, 4, 5], 7],
    ["number", where("c", "between", 1, 90), [0, 1, 2]], ["number", where("c", "betweenExclusive", 1, 90), [1]], ["number", where("c", "in", 1, "-3"), [0, 3]], ["number", where("c", "notIn", 1), [1, 2, 3]],
    ["number", { ...where("c", "le"), valueColumn: "other" }, [0, 3]], ["number", { ...where("c", "gt", 2), type: "number" }, [1, 2]],
    ["datetime", where("c", "ge", "2026-03-02"), [1, 2]], ["datetime", where("c", "eq", "2026-03-04T23:00:00Z"), [2]], ["datetime", where("c", "olderThan", 3), [0]], ["datetime", where("c", "withinLast", 3), [1, 2]],
    ["datetime", where("c", "between", "2026-03-01T00:00", "2026-03-02T12:30:00.250Z"), [0, 1]]
  ];
  for (const [kind, filter, expected, length] of cases) for (const timeZone of kind === "datetime" ? ["utc", "local"] : ["utc"]) {
    const rows = values[kind].slice(0, length).map((value, index) => row("r" + index, { c: value, other: index === 1 ? null : 1 }));
    for (const [name, when, matches] of [["plain", all(filter), expected], ["none", { operator: "none", filters: [filter] }, rows.map((_, index) => index).filter(index => !expected.includes(index))]]) {
      const input = capture([column("c", kind), column("other", "number")], rows, [rule("only", "other", when, { tone: "danger", icon: "none" })], { timeZone, formatContext: { now } });
      const { view: cells, codes } = await view(input);
      assert.deepEqual(codes, [], JSON.stringify(filter));
      assert.deepEqual(rows.map((_, index) => index).filter(index => cells.get("B" + (index + 2)).fill === "FFC7CE"), matches, name + " " + timeZone + " " + JSON.stringify(filter));
    }
  }
});

test("Canopy rule text reaches cells through number formats and leaves values typed", async () => {
  const columns = [column("name"), column("cost", "number", { format: { minimumFractionDigits: 2, maximumFractionDigits: 2, prefix: "$ " } })];
  const rows = [row("a", { name: "Web", cost: 95 }), row("b", { name: "Db", cost: -4 }), row("c", { name: "Idle", cost: null })];
  const { view: cells, xml } = await view(capture(columns, rows, [
    rule("high", "cost", all(where("cost", "gt", 90)), { tone: "danger", emphasis: "strong" }),
    rule("low", "cost", all(where("cost", "lt", 0)), { tone: "info", emphasis: "text", icon: "down", cue: "say \"check\"" }),
    { id: "row", target: "row", when: all(where("cost", "gt", 90)), style: { tone: "warning", badge: "Hot" } }
  ]));
  assert.deepEqual(paint(cells.get("B2")), { fill: "FFC7CE", color: "9C0006", bold: true, format: '"✕ ""$ "0.00;"✕ ""-""$ "0.00;"✕ "@' });
  const suffix = '" · say "\\""check"\\""';
  assert.equal(cells.get("B3").fill, undefined); assert.equal(cells.get("B3").color, "1F4E78");
  assert.ok(cells.get("B3").format.startsWith('"↓ ""$ "0.00' + suffix), cells.get("B3").format);
  // A row rule tints every cell; its text cues appear once, in the first exported column.
  assert.deepEqual(paint(cells.get("A2")), { fill: "FFF2CC", color: "7F5000", format: 'General" · Hot";@" · Hot"' });
  assert.match(xml, /<c r="B2"[^>]*><v>95<\/v>/); assert.deepEqual([cells.get("A2").value, cells.get("B3").value, cells.get("B4").fill], ["Web", -4, undefined]);
});

test("Canopy rules combine by field, in priority order, and stop where the grid stops", async () => {
  const columns = [column("name"), column("load", "number")], rows = [95, 70, 20, null].map((load, index) => row("r" + index, { name: "n" + index, load }));
  const icon = rule("icon", "load", all(where("load", "ge", 70)), { icon: "up" }), tone = rule("tone", "load", all(where("load", "ge", 90)), { tone: "danger" });
  const bands = { id: "bands", column: "load", style: { bands: [{ upperBound: 50, tone: "success", icon: "check" }, { upperBound: 80, tone: "warning" }, { tone: "danger" }], cue: "level" } };
  const combined = (await view(capture(columns, rows, [icon, tone, bands]))).view;
  const shown = [2, 3, 4, 5].map(index => { const { fill, format } = combined.get("B" + index); return [fill, format?.split(";")[0]]; });
  // The first rule keeps its icon, the first tone wins, and a cell without a number matches no band.
  assert.deepEqual(shown, [["FFC7CE", '"↑ "General" · level"'], ["FFF2CC", '"↑ "General" · level"'], ["E2F0D9", '"✓ "General" · level"'], [undefined, undefined]]);

  // Excel draws the text variation selector of CanopyX's warning sign as an empty box.
  const sign = (await view(capture(columns, rows, [rule("sign", "load", undefined, { icon: "⚠\ufe0e" })]))).view;
  assert.equal(sign.get("B2").format.split(";")[0], '"⚠ "General');

  const stopped = (await view(capture(columns, rows, [{ ...icon, stopIfTrue: true }, tone, bands]))).view;
  assert.deepEqual([2, 3, 4].map(index => stopped.get("B" + index).fill), [undefined, undefined, "E2F0D9"]);
  // A band rule stops its row even when the cell has no number to place in a band.
  const everyRow = (await view(capture(columns, rows, [{ ...bands, stopIfTrue: true }, rule("later", "name", all(where("name", "isNotNull")), { tone: "info" })]))).view;
  assert.equal(everyRow.get("A5").fill, undefined);
});

test("Canopy bars and scales keep the grid's bounds, conditions and column targets", async () => {
  const columns = [column("load", "number"), column("name"), column("cost", "number")];
  const rows = [[10, 1], [60, 2], [95, 3]].map(([load, cost], index) => row("r" + index, { load, name: "n" + index, cost }));
  const formatRules = [
    { id: "quiet", target: "row", when: all(where("load", "lt", 20)), style: { tone: "muted" }, stopIfTrue: true },
    { id: "bar", column: "load", style: { bar: { tone: "success" } } },
    { id: "scale", column: "cost", style: { scale: { stops: [{ type: "max", tone: "danger" }, { type: "percent", value: 50, tone: "warning" }, { type: "min", tone: "success" }] } } },
    rule("hot", "load", all(where("load", "gt", 90)), { tone: "danger" }), { id: "tint", target: "row", when: all(where("load", "gt", 90)), style: { tone: "info" } }
  ];
  const { view: cells, xml, codes } = await view(capture(columns, rows, formatRules, { formatContext: { bounds: { load: { minimum: -20, maximum: 200 }, cost: { minimum: 0, maximum: 8 } } } }));
  assert.deepEqual(codes, []);
  assert.match(xml, /<cfvo type="num" val="-20"\/><cfvo type="num" val="200"\/>/);
  assert.match(xml, /<colorScale><cfvo type="num" val="0"\/><cfvo type="num" val="4"\/><cfvo type="num" val="8"\/><color rgb="FF63BE7B"\/>/);
  assert.match(xml, /<x14:dataBar minLength="0" maxLength="100" showValue="1" gradient="0"/);
  assert.deepEqual(["A2", "A3", "A4"].map(reference => cells.get(reference).bar), [undefined, "A9D18E", "A9D18E"]);
  assert.deepEqual(["C2", "C3", "C4"].map(reference => cells.get(reference).fill), [undefined, "scale", "scale"], "The row tint must not cover a later scale");
  assert.equal(cells.get("C4").format, undefined, "A row's icon belongs in the first column only");
  assert.equal(cells.get("C4").color, undefined, "Row text colours are not readable on every shade of a scale");
  // Over a bar the tone colours the text, and the row tint shows behind it.
  assert.deepEqual([cells.get("A4").color, cells.get("A4").fill, cells.get("A4").format.split(";")[0]], ["9C0006", "DDEBF7", '"ⓘ "General']);
  assert.equal(cells.get("A2").color, "595959");

  const empty = await view(capture(columns, rows, formatRules.slice(1, 3), { formatContext: { bounds: { load: null, cost: null } } }));
  assert.deepEqual([empty.rules.length, empty.codes], [0, []]);
  const unknown = await view(capture(columns, rows, formatRules.slice(1, 3)));
  assert.deepEqual(unknown.codes, ["UNBOUNDED_CANOPY_BAR:bar"]); assert.deepEqual(unknown.rules.map(item => item.type), ["colorScale"]);
});

test("Canopy rules Excel cannot express become fixed styles only where they apply", async () => {
  const columns = [column("name"), column("load", "number"), column("state")];
  const format = { rules: ["match"], tone: "danger", icon: "✕", cue: "odd" }, scale = { from: "success", to: "danger", fraction: .5 };
  const rows = [row("a", { name: { value: "srv-1", text: "srv-1", format }, load: { value: 5, text: "5", format: { tone: "info", emphasis: "strong", icon: "↑" } }, state: "Down" }, { format: { tone: "warning", badge: "Row" } }),
    row("b", { name: "web", load: 6, state: "Up" })];
  const down = all(where("state", "eq", "down"));
  const rules = [rule("match", "name", all(where("name", "matches", "^srv-[0-9]+$")), { tone: "danger", cue: "odd" }), rule("native", "load", down, { tone: "info", icon: "up", emphasis: "strong" }),
    { id: "row", target: "row", when: down, style: { tone: "warning", badge: "Row" } }];
  const mixed = await view(capture(columns, rows, rules));
  assert.deepEqual(mixed.codes, ["UNSUPPORTED_RULE_FILTER:matches:match"]);
  assert.deepEqual(mixed.rules.map(item => item.range), ["B2:B3", "B2:C3"], "Only the unsupported column leaves the native ranges");
  assert.deepEqual([mixed.view.get("A2").fill, mixed.view.get("B2").fill, mixed.view.get("C2").fill], ["FFC7CE", "DDEBF7", "FFF2CC"]);
  assert.equal(mixed.view.get("A2").format.split(";").at(-1), '"✕ "@" · Row · odd"'); assert.equal(mixed.view.get("A2").value, "srv-1");

  // Every rule reads a column the export leaves out, or display text: the same look, without native rules.
  for (const [options, code] of [[{ columns: columns.slice(0, 2) }, "RULE_COLUMN_NOT_EXPORTED:state"], [{ values: "display" }, "NATIVE_RULE_REQUIRES_RAW_VALUES"]]) {
    const fixed = await view(capture(columns, rows, rules, options));
    assert.ok(fixed.codes.includes(code + ":native"), fixed.codes.join()); assert.equal(fixed.rules.length, 0);
    assert.deepEqual([fixed.view.get("A2").fill, fixed.view.get("B2").fill, fixed.view.get("B2").bold], ["FFC7CE", "DDEBF7", true]);
  }
  const visual = [{ id: "bar", column: "load", when: all(where("name", "matches", "^s")), style: { bar: { minimum: 0, maximum: 9 } } }, { id: "scale", column: "load", target: "columns", columns: ["state"], style: { scale: { stops: [{ type: "min", tone: "success" }, { type: "max", tone: "danger" }] } } }];
  const lost = await view(capture(columns, [row("a", { name: "srv", load: 5, state: { value: "Down", text: "Down", format: { scale } } })], visual));
  assert.deepEqual(lost.codes, ["UNSUPPORTED_RULE_FILTER:matches:bar", "UNSUPPORTED_VISUAL_SOURCE:load:scale"]);
  assert.equal(lost.view.get("C2").fill, "AE9473");
  await assert.rejects(exportCanopy(capture(columns, rows, rules), "xlsx"), /UNSUPPORTED_RULE_FILTER:matches:match/);
});

test("Canopy rules paint a cell themselves when its raw type defeats the native condition", async () => {
  const columns = [column("due", "datetime"), column("note")];
  const late = { tone: "danger", icon: "✕" }, precise = "2026-01-01T00:00:00.1234Z";
  const rows = [row("a", { due: { value: precise, text: precise, format: late }, note: "a" }), row("b", { due: "2026-01-01T00:00:00Z", note: "b" }), row("c", { due: precise, note: "c" })];
  const { view: cells, codes } = await view(capture(columns, rows, [rule("late", "due", { operator: "none", filters: [where("due", "gt", "2026-02-01")] }, { tone: "danger" })]));
  // Excel dates have no such precision, so the text stays; only the row the grid formatted is painted.
  assert.deepEqual(codes, ["UNSUPPORTED_NATIVE_RULE_CELL_TYPE:date"]);
  assert.deepEqual(["A2", "A3", "A4"].map(reference => cells.get(reference).fill), ["FFC7CE", "FFC7CE", undefined]);
});

test("Canopy rule limits fall back to fixed styles, and caller rules keep their place", async () => {
  const columns = [column("name"), column("load", "number")], format = { tone: "danger", icon: "✕" };
  const rows = [row("a", { name: "a", load: { value: 95, text: "95", format } })], user = { type: "cellIs", range: { column: 2 }, operator: "greaterThan", value: 1, style: { font: { italic: true } } };
  const stop = { ...rule("stop", "name", all(where("load", "lt", 0)), { tone: "muted" }), stopIfTrue: true };
  const input = capture(columns, rows, [stop, { id: "bar", column: "load", style: { bar: { minimum: 0, maximum: 100 } } }, rule("hot", "load", all(where("load", "gt", 90)), { tone: "danger" })]);
  const placed = await view(input, { xlsx: { sheet: { conditionalFormats: [user] } } });
  assert.deepEqual(placed.rules.map(item => item.type), ["expression", "expression", "expression", "cellIs", "expression", "dataBar"]);
  const limited = await view(input, { xlsx: { sheet: { conditionalFormats: [user] }, limits: { maxConditionalFormats: 3 } } });
  assert.deepEqual([limited.codes, limited.rules.map(item => item.type), limited.view.get("B2").fill], [["NATIVE_RULE_LIMIT:2"], ["cellIs"], "FFC7CE"]);

  // Many independent icons, badges and cues multiply; one column never writes an unbounded list of combinations.
  const names = ["tone", "emphasis", "icon", "badge", "cue"], looks = { tone: "danger", emphasis: "strong", icon: "up", badge: "b", cue: "c" };
  const many = names.flatMap(name => [1, 2, 3].map(at => rule(name + at, "load", all(where("load", "gt", at)), { [name]: looks[name], ...(name === "emphasis" ? { cue: undefined, tone: undefined, icon: "none" } : {}) })));
  const wide = await view(capture(columns, rows, many));
  assert.ok(wide.rules.length <= 64); assert.equal(wide.view.get("B2").fill, "FFC7CE");
  const long = rule("long", "load", all(where("name", "in", ...Array.from({ length: 200 }, (_, index) => "value " + index))), { tone: "danger" });
  assert.deepEqual((await view(capture(columns, rows, [long]))).codes, ["RULE_FORMULA_LIMIT:long"]);
});

test("Canopy host tones derive readable document colours", async () => {
  const luminance = color => { const [r, g, b] = [0, 2, 4].map(at => { const part = parseInt(color.slice(at, at + 2), 16) / 255; return part <= .04045 ? part / 12.92 : ((part + .055) / 1.055) ** 2.4; }); return .2126 * r + .7152 * g + .0722 * b; };
  const toneColors = { brand: "7c3aed", pale: "#FFE066" }, names = Object.keys(toneColors), columns = names.map(name => column(name, "number"));
  const rules = names.map(name => rule(name, name, undefined, { tone: name }));
  const { view: cells, codes } = await view(capture(columns, [row("a", { brand: 1, pale: 2 })], rules), { toneColors });
  assert.deepEqual(codes, []);
  for (const reference of ["A2", "B2"]) {
    const { fill, color, format } = cells.get(reference), pair = [luminance(fill), luminance(color)].sort((a, b) => b - a);
    assert.ok((pair[0] + .05) / (pair[1] + .05) >= 4.5, reference + " " + fill + " " + color); assert.ok(format.startsWith('"● "'));
  }
  assert.deepEqual((await view(capture(columns, [row("a", { brand: 1, pale: 2 })], rules))).codes, ["UNMAPPED_RULE_TONE:brand:brand", "UNMAPPED_RULE_TONE:pale:pale"]);
});

test("Canopy rules never match a cell whose raw type the grid reads differently", async () => {
  const danger = { tone: "danger", icon: "none" }, fills = async (kind, values, when, request) => {
    const { view: cells, codes } = await view(capture([column("c", kind), column("other", "number")], values.map((value, index) => row("r" + index, { c: value, other: 1 })), [rule("only", "other", when, danger)], request));
    return { filled: values.map((_, index) => index).filter(index => cells.get("B" + (index + 2)).fill === "FFC7CE"), codes };
  };
  const text = { ...where("c", "ne", "true"), type: "text" };
  assert.deepEqual(await fills("text", [true, "other"], all(text)), { filled: [1], codes: ["UNSUPPORTED_NATIVE_RULE_CELL_TYPE:text"] });
  assert.deepEqual((await fills("text", ["x".repeat(4096) + "a", "a"], all(where("c", "like", "*a*")))).filled, [1]);
  // Epoch milliseconds, before and after 1970, are not Excel day numbers.
  for (const operator of ["gt", "lt"]) assert.deepEqual((await fills("datetime", [1735689600000, -86400000], all(where("c", operator, "2026-02-01")))).filled, []);
  assert.deepEqual((await fills("datetime", ["1900-01-01T06:00:00Z"], all(where("c", "olderThan", 1)), { formatContext: { now: Date.UTC(1900, 0, 2, 12) } })).filled, [0]);
  const local = await fills("datetime", ["2026-03-01T00:00:00Z"], all({ ...where("c", "eq"), valueColumn: "c" }), { timeZone: "local" });
  assert.deepEqual(local.codes, ["UNSUPPORTED_RULE_COLUMN_COMPARISON:only"]);
});

test("Canopy local date rules stay native except beside a clock change", async () => {
  const offset = Date.prototype.getTimezoneOffset, change = Date.UTC(2026, 10, 1, 6);
  Date.prototype.getTimezoneOffset = function () { return this.getTime() < change ? 240 : 300; };
  try {
    for (const [value, codes] of [["2026-11-01T06:15:00Z", ["LOCAL_DATETIME_RULE_AT_CLOCK_CHANGE:only"]], ["2026-07-01T00:00:00Z", []]])
      assert.deepEqual((await view(capture([column("c", "datetime"), column("other", "number")], [], [rule("only", "other", all(where("c", "lt", value)), { tone: "danger" })], { timeZone: "local" }))).codes, codes);
  } finally { Date.prototype.getTimezoneOffset = offset; }
});

test("Canopy text conditions fold letters as the grid does, or say they cannot", async () => {
  const values = ["\u0130stanbul", "istanbul", "ISTANBUL", "\u212aiwi", "KIWI", "STRA\u1e9eE", "stra\u00dfe", "STRASSE", "_stanbul"], input = when => capture([column("c")], values.map((value, index) => row("r" + index, { c: value })), [rule("only", "c", when, { tone: "danger", icon: "none" })]);
  for (const [operator, value, expected] of [["eq", "Istanbul", [1, 2]], ["ne", "Istanbul", [0, 3, 4, 5, 6, 7, 8]], ["eq", "kiwi", [3, 4]], ["contains", "aße", [5, 6]], ["startsWith", "i", [1, 2]]]) {
    const { view: cells, codes } = await view(input(all(where("c", operator, value))));
    assert.deepEqual(codes, []); assert.deepEqual(values.map((_, index) => index).filter(index => cells.get("A" + (index + 2)).fill === "FFC7CE"), expected, operator + " " + value);
  }
  for (const value of ["\u039d\u0399\u039a\u039f\u03a3", "\u0130stanbul", "\u10a0", "\u2160"]) {
    assert.deepEqual((await view(input(all(where("c", "eq", value))))).codes, ["UNSUPPORTED_RULE_TEXT_CASE:only"]);
    assert.deepEqual((await view(input(all({ ...where("c", "eq", value), caseSensitive: true })))).codes, []);
  }
  assert.deepEqual((await view(input(all({ ...where("c", "eq"), valueColumn: "c" })))).codes, ["UNSUPPORTED_RULE_TEXT_CASE:only"]);
});

test("Canopy cues on empty cells are reported, because Excel draws none there", async () => {
  const columns = [column("name"), column("load", "number")], missing = { value: null, text: "", format: { icon: "\u2191", badge: "Missing" } };
  const marked = rule("missing", "load", undefined, { icon: "up", badge: "Missing" }), tinted = rule("tint", "load", undefined, { tone: "danger", icon: "none" });
  const rows = load => [row("a", { name: "a", load })];
  assert.deepEqual((await view(capture(columns, rows(missing), [marked]))).codes, ["RULE_CUE_ON_BLANK_CELL"]);
  await assert.rejects(exportCanopy(capture(columns, rows(missing), [marked]), "xlsx"), /RULE_CUE_ON_BLANK_CELL/);
  assert.deepEqual((await view(capture(columns, rows({ ...missing, value: 5 }), [marked]))).codes, []);
  assert.deepEqual((await view(capture(columns, rows({ value: null, text: "", format: { tone: "danger" } }), [tinted]))).codes, []);
  // A row's badge sits in the first column.
  const row1 = [row("a", { name: null, load: 5 }, { format: { badge: "New" } })], badge = { id: "new", target: "row", style: { badge: "New" } };
  assert.deepEqual((await view(capture(columns, row1, [badge]))).codes, ["RULE_CUE_ON_BLANK_CELL"]);
});

test("Canopy cues never hide long text, and text beside a hidden value is reported", async () => {
  // Excel shows #### for a cell whose text and added text pass 255 characters together.
  const format = { tone: "danger", icon: "\u2191", badge: "Hot" }, style = { tone: "danger", icon: "up", badge: "Hot" }, added = "\u2191  \u00b7 Hot".length;
  for (const when of [undefined, all(where("c", "matches", "."))]) {
    const values = [255 - added, 256 - added], rows = values.map((length, index) => row("r" + index, { c: { value: "x".repeat(length), text: "", format } }));
    const { view: cells, codes } = await view(capture([column("c")], rows, [rule("only", "c", when, style)]));
    assert.deepEqual(codes.filter(code => code.startsWith("RULE_CUE")), ["RULE_CUE_ON_LONG_TEXT"]);
    assert.deepEqual(["A2", "A3"].map(at => [cells.get(at).fill, cells.get(at).format]), [["FFC7CE", '"\u2191 "General" \u00b7 Hot";"\u2191 ""-"General" \u00b7 Hot";"\u2191 "@" \u00b7 Hot"'], ["FFC7CE", undefined]]);
  }
  const barred = showValue => capture([column("n", "number")], [row("a", { n: { value: 5, text: "5", format: { icon: "\u2191", bar: { fraction: .5, tone: "info" } } } })],
    [rule("bar", "n", undefined, { icon: "up", bar: { minimum: 0, maximum: 10, showValue } })]);
  assert.deepEqual((await view(barred(false))).codes, ["RULE_CUE_ON_HIDDEN_VALUE"]); assert.deepEqual((await view(barred(true))).codes, []);
});

test("Canopy text conditions allow for both ways Excel counts an emoji", async () => {
  for (const [operator, value, part] of [["startsWith", "\ud83d\udd25 a", "\ud83d\udd25 "], ["endsWith", "a \ud83d\udd25", " \ud83d\udd25"]]) {
    const { view: cells, rules } = await view(capture([column("c")], [row("a", { c: value }), row("b", { c: "a" })], [rule("only", "c", all(where("c", operator, part)), { tone: "danger", icon: "none" })]));
    assert.match(rules[0].formula, /OR\(EXACT\((LEFT|RIGHT)\(.*,3\),.*EXACT\(\1\(.*,2\),/); assert.deepEqual([cells.get("A2").fill, cells.get("A3").fill], ["FFC7CE", undefined]);
  }
});

test("Canopy tones that leave nothing to draw are reported", async () => {
  const input = capture([column("c")], [row("a", { c: { value: "a", text: "a", format: { tone: "flat", emphasis: "text" } } })], [rule("only", "c", undefined, { tone: "flat", emphasis: "text", icon: "none" })]);
  assert.deepEqual((await view(input, { tones: { flat: { background: "FFFF00" } } })).codes, ["UNSUPPORTED_RULE_TONE_STYLE:flat"]);
  const shaded = capture([column("n", "number")], [row("a", { n: 5 })], [rule("scale", "n", all(where("n", "matches", "5")), { scale: { stops: [{ type: "min", tone: "success" }, { type: "max", tone: "unknown" }] } })]);
  assert.deepEqual((await view(shaded)).codes, ["UNMAPPED_RULE_TONE:unknown:scale", "UNSUPPORTED_RULE_FILTER:matches:scale"]);
});

test("Canopy row tones stay under the tones of single cells", async () => {
  const columns = [column("a"), column("b")], format = { tone: "warning" }, hot = { value: "x", text: "x", tone: "danger" };
  const input = formatContext => capture(columns, [row("1", { a: "1", b: hot }, { format }), row("2", { a: "2", b: "y" }, { format })], [{ id: "row", target: "row", style: { tone: "warning", icon: "none" } }], { formatContext });
  const told = await view(input({ toned: ["b"] }));
  assert.deepEqual(told.codes, ["RULE_COLUMN_HAS_CELL_TONES"]); assert.deepEqual(told.rules.map(item => item.range), ["A2:A3"]);
  assert.deepEqual(["A2", "B2", "B3"].map(at => told.view.get(at).fill), ["FFF2CC", "FFC7CE", "FFF2CC"]);
  const untold = await view(input({}));
  assert.deepEqual([untold.codes, untold.rules.map(item => item.range)], [["RULE_ROW_TONE_OVER_CELL_TONE"], ["A2:B3"]]);
});

test("Canopy rules count against the rule and the style limits separately", async () => {
  const columns = [column("a", "number"), column("b", "number")], bar = id => rule(id, id, undefined, { bar: { minimum: 0, maximum: 10 } }), tone = (id, name) => rule(id, id, undefined, { tone: name, icon: "none" });
  const write = (rules, limits) => view(capture(columns, [row("1", { a: 5, b: 6 })], rules), { xlsx: { limits } });
  const bars = await write([bar("a"), bar("b")], { maxConditionalFormats: 2, maxDifferentialStyles: 1 });
  assert.deepEqual([bars.codes, bars.rules.length], [[], 2]);
  assert.deepEqual((await write([tone("a", "danger"), tone("b", "danger")], { maxDifferentialStyles: 1 })).codes, []);
  assert.deepEqual((await write([tone("a", "danger"), tone("b", "warning")], { maxDifferentialStyles: 1 })).codes, ["NATIVE_RULE_STYLE_LIMIT:1"]);
});

test("Canopy icons keep a number format's own sections and never overrun a formula", async () => {
  const input = capture([column("n", "number")], [row("a", { n: { value: -5, text: "@", format: { icon: "\u2191" } } })], [rule("up", "n", undefined, { icon: "up" })]);
  const { view: cells } = await view(input, { columnOptions: { n: { format: "0;\\@" } } });
  assert.equal(cells.get("A2").format, '"\u2191 "0;"\u2191 "\\@;"\u2191 "@');
  // The predicate alone fits Excel's 8,192 characters; the length test of the icon would pass them.
  for (let last = 200, fell = false; ; last++) {
    assert.ok(last <= 255);
    const when = all(...Array.from({ length: 24 }, (_, index) => ({ ...where("c", "eq", "x".repeat(index ? 246 : last)), caseSensitive: true })));
    const { codes } = await view(capture([column("c")], [row("a", { c: "a" })], [rule("long", "c", when, { icon: "up" })]));
    fell ||= codes.includes("RULE_FORMULA_LIMIT"); if (fell) break;
    if (codes.length) assert.fail(codes.join());
  }
});

test("Canopy date conditions compare whole milliseconds and large numbers fall back", async () => {
  const values = ["2026-12-15T09:59:59.999Z", "2026-12-15T10:00:00Z", "2026-12-15T10:00:00.001Z"];
  const input = when => capture([column("c", "datetime")], values.map((value, index) => row("r" + index, { c: value })), [rule("only", "c", when, { tone: "danger", icon: "none" })], { formatContext: { now: Date.parse("2026-12-22T10:00:00Z") } });
  for (const [when, expected] of [[where("c", "eq", values[1]), [1]], [where("c", "ne", values[1]), [0, 2]], [where("c", "le", values[1]), [0, 1]], [where("c", "gt", values[1]), [2]], [where("c", "olderThan", 7), [0]], [where("c", "withinLast", 7), [1, 2]]]) {
    const { view: cells, rules } = await view(input(all(when)));
    // Excel keeps 15 digits of a constant.
    for (const [number] of rules[0].formula.matchAll(/\d[\d.]*/g)) assert.ok(number.replace(".", "").length <= 15, number);
    assert.deepEqual(values.map((_, index) => index).filter(index => cells.get("A" + (index + 2)).fill === "FFC7CE"), expected, when.operator);
  }
  const { view: cells, codes } = await view(capture([column("n", "number")], [row("a", { n: { value: 5, text: "5", format: { tone: "danger", icon: "✕" } } })], [rule("large", "n", all(where("n", "lt", 1e16)), { tone: "danger" })]));
  assert.deepEqual(codes, ["UNSUPPORTED_NUMERIC_RULE_LITERAL:large"]); assert.equal(cells.get("A2").fill, "FFC7CE");
});

test("Canopy labels stay within the number formats Excel opens", async () => {
  // The longest badges Excel 16 opens for each shape. The estimate may stop a little earlier, never later.
  for (const [kind, style, opens] of [["number", {}, 59], ["number", { icon: "up" }, 34], ["datetime", {}, 55], ["text", {}, 59]]) {
    const attempt = async (length, fixed) => {
      const format = { tone: "danger", badge: "x".repeat(length), ...(style.icon ? { icon: "↑" } : {}) };
      const value = kind === "datetime" ? "2026-12-15T10:00:00Z" : kind === "text" ? "a" : 5;
      const when = fixed ? all(where("missing", "eq", 1)) : undefined;
      const result = await view(capture([column("c", kind)], [row("a", { c: { value, text: String(value), format } })], [rule("only", "c", when, { tone: "danger", badge: format.badge, ...style })]));
      assert.equal(result.view.get("A2").fill, "FFC7CE");
      return result.codes.includes("UNSUPPORTED_RULE_CUE_FORMAT") ? undefined : result.view.get("A2").format;
    };
    for (const fixed of [false, true]) {
      let longest = 0; while (await attempt(longest + 1, fixed)) longest++;
      assert.ok(longest >= opens - 12 && longest <= opens, kind + " " + longest);
    }
  }
});

test("Canopy bars and scales leave unreadable rows to the captured result", async () => {
  const columns = [column("due", "datetime"), column("load", "number")], format = { scale: { from: "success", to: "danger", fraction: 1 } };
  const scale = { scale: { stops: [{ type: "number", value: 0, tone: "success" }, { type: "number", value: 100, tone: "danger" }] } };
  const rows = [row("a", { due: "2026-01-01T00:00:00.1234Z", load: { value: 50, text: "50" } }), row("b", { due: "2026-03-01T00:00:00Z", load: { value: 50, text: "50" } })];
  const hidden = { operator: "none", filters: [where("due", "lt", "2026-02-01")] };
  const excluded = await view(capture(columns, rows, [rule("shade", "load", hidden, scale)]));
  assert.equal(excluded.view.get("B2").scale, undefined); assert.equal(excluded.view.get("B2").fill, undefined); assert.ok(excluded.view.get("B3").scale);
  assert.equal((await view(capture(columns, rows, [rule("bar", "load", hidden, { bar: { minimum: 0, maximum: 100 } })]))).view.get("B2").bar, undefined);
  rows[0] = row("a", { due: "2026-03-01T00:00:00.1234Z", load: { value: 50, text: "50", format } });
  const shaded = (await view(capture(columns, rows, [rule("shade", "load", all(where("due", "gt", "2026-02-01")), scale)]))).view.get("B2");
  assert.match(shaded.fill, /^\w{6}$/); assert.equal(shaded.scale, undefined);
  const mixed = { scale: { stops: [{ type: "number", value: 200, tone: "success" }, { type: "percent", value: 50, tone: "warning" }, { type: "max", tone: "danger" }] } };
  assert.deepEqual((await view(capture(columns, rows, [{ id: "mixed", column: "load", style: mixed }]))).codes.filter(code => code.includes("mixed")), ["UNSUPPORTED_SCALE_STOPS:mixed"]);
});

test("Canopy bars stay where one branch of a condition matches beside an unreadable one", async () => {
  const columns = [column("load", "number"), column("label")], when = operator => ({ operator, filters: [where("load", operator === "or" ? "gt" : "lt", 0), where("label", "contains", "x")] });
  for (const [operator, bar] of [["or", "DDEBF7"], ["none", undefined]]) {
    const cells = (await view(capture(columns, [row("a", { load: 50, label: true })], [rule("bar", "load", when(operator), { bar: { minimum: 0, maximum: 100 } })]))).view;
    assert.equal(!!cells.get("A2").bar, !!bar, operator);
  }
});

test("Canopy cues keep the number format a tone or a pivot supplies", async () => {
  const columns = [column("name"), column("cost", "number")], up = { id: "up", column: "cost", style: { icon: "up" } }, tones = { money: { numberFormat: '"$"0.00' } };
  const byRow = capture(columns, [row("a", { name: "a", cost: { value: 1.5, text: "1.5", format: { icon: "↑" } } }, { format: { tone: "money" } })], [{ id: "row", target: "row", style: { tone: "money", icon: "none" } }, up]);
  assert.ok((await view(byRow, { tones })).view.get("B2").format.startsWith('"↑ ""$"0.00'));
  const input = capture([column("name"), column("cost", "number")], [row("a", { name: "a", cost: { value: 1.2345, text: "1.2345", tone: "money", format: { icon: "↑" } } })], [{ id: "up", column: "cost", style: { icon: "up" } }]);
  const { view: cells, codes } = await view(input, { tones: { money: { numberFormat: '"$"0.00' } } });
  assert.deepEqual(codes, ["RULE_CUE_OVER_CELL_FORMAT"]); assert.ok(cells.get("B2").format.startsWith('"↑ ""$"0.00'), cells.get("B2").format);
});

test("Cancelling a Canopy export with rules stops reading records and writes nothing", async () => {
  const controller = new AbortController(); let read = 0;
  const input = capture([column("load", "number")], [], [rule("hot", "load", all(where("load", "matches", "1")), { tone: "danger" })], { recordCount: null });
  input.rows = async function* () { for (let index = 0; index < 1000; index++) { read++; if (index === 5) controller.abort(); yield row("r" + index, { load: index }); } };
  await assert.rejects(exportCanopy(input, "xlsx", { signal: controller.signal, unsupportedPresentation: "text" }), { name: "AbortError" });
  assert.ok(read < 10);
});

test("Canopy row tones leave a cell painted for a value its rule cannot read", async () => {
  const columns = [column("due", "datetime"), column("name"), column("load", "number")], late = { tone: "success" }, tint = { tone: "danger" };
  const rules = [rule("late", "name", all(where("due", "gt", "2026-01-01")), { tone: "success", icon: "none" }), { id: "row", target: "row", style: { tone: "danger", icon: "none" } }];
  const rows = [row("a", { due: "2026-03-01T00:00:00.1234567Z", name: { value: "a", text: "a", format: late }, load: 1 }, { format: tint }),
    row("b", { due: "2025-03-01T00:00:00.1234567Z", name: "b", load: 1 }, { format: tint }), row("c", { due: "2026-03-01T00:00:00Z", name: { value: "c", text: "c", format: late }, load: 1 }, { format: tint }),
    row("d", { due: "2025-03-01T00:00:00Z", name: "d", load: 1 }, { format: tint })];
  const { view: cells } = await view(capture(columns, rows, rules));
  assert.deepEqual(["B2", "B3", "B4", "B5", "A2", "C2"].map(at => cells.get(at).fill), ["E2F0D9", "FFC7CE", "E2F0D9", "FFC7CE", "FFC7CE", "FFC7CE"]);
  // A scale paints its own column, so an unread row takes its tint there as a fixed style.
  const scale = rule("shade", "load", all(where("due", "gt", "2026-01-01")), { scale: { stops: [{ type: "number", value: 0, tone: "success" }, { type: "number", value: 9, tone: "danger" }] } });
  assert.equal((await view(capture(columns, rows, [scale, rules[1]]))).view.get("C3").fill, "FFC7CE");
});

test("Canopy patterns see the Turkish capital as i and a dot", async () => {
  const values = ["\u0130stanbul", "istanbul", "Izmir", "Oslo"], input = when => capture([column("c")], values.map((value, index) => row("r" + index, { c: value })), [rule("only", "c", when, { tone: "danger", icon: "none" })]);
  for (const [operator, value, expected] of [["like", "i*", [0, 1, 2]], ["notLike", "I*", [3]], ["like", "i\u0307*", [0]], ["like", "istanbul", [1]], ["like", "*stanbul", [0, 1]], ["startsWith", "i", [1, 2]]]) {
    const { view: cells, codes } = await view(input(all(where("c", operator, value))));
    assert.deepEqual(codes, []); assert.deepEqual(values.map((_, index) => index).filter(index => cells.get("A" + (index + 2)).fill === "FFC7CE"), expected, operator + " " + value);
  }
  const escaped = await view(capture([column("c")], [row("a", { c: "_x0041_" }), row("b", { c: "A" })], [rule("only", "c", all(where("c", "eq", "_x0041_")), { tone: "danger", icon: "none" })]));
  assert.deepEqual(["A2", "A3"].map(at => escaped.view.get(at).fill), ["FFC7CE", undefined]);
});

test("Canopy colour scales give equal stops the colour the grid shows", async () => {
  const stop = (type, tone, value) => ({ type, tone, ...(value === undefined ? {} : { value }) }), low = stop("min", "success"), high = stop("max", "danger");
  const stops = async (list, minimum, maximum) => {
    const { rules, codes } = await view(capture([column("n", "number")], [row("a", { n: Math.min(maximum ?? 5, 1000) })], [rule("shade", "n", undefined, { scale: { stops: list } })], { formatContext: { bounds: minimum === undefined ? {} : { n: { minimum, maximum } } } }));
    return codes.length ? codes : [...rules[0].body.matchAll(/val="([^"]+)"/g)].map(match => Math.round(match[1] * 1e6) / 1e6).concat([...rules[0].body.matchAll(/rgb="FF(\w+)"/g)].map(match => match[1]));
  };
  // The number itself takes the second stop's tone.
  assert.deepEqual(await stops([low, stop("percent", "warning", 50), high], 5, 5), [5, 5, "FFEB84", "F8696B"]);
  assert.deepEqual(await stops([low, high], 5, 5), [5, 5, "F8696B", "F8696B"]);
  assert.deepEqual(await stops([low, stop("number", "warning", 90), high], 1, 90), [1, 90, 90, "63BE7B", "FFEB84", "F8696B"]);
  assert.deepEqual(await stops([low, stop("number", "warning", 1), high], 1, 90), [1, 90, "FFEB84", "F8696B"]);
  const last = await view(capture([column("n", "number")], [row("a", { n: 90 })], [rule("shade", "n", undefined, { scale: { stops: [low, stop("number", "warning", 90), high] } })], { formatContext: { bounds: { n: { minimum: 1, maximum: 90 } } } }));
  const [, middle, top] = [...last.rules[0].body.matchAll(/val="([^"]+)"/g)].map(match => +match[1]); assert.ok(middle === 90 && top > 90);
  assert.deepEqual(await stops([stop("percent", "success", 50), stop("percent", "danger", 50)]), ["UNSUPPORTED_SCALE_STOPS:shade"]);
  // No finite number lies after the largest one, and the extent of the whole number range is not finite either.
  const most = Number.MAX_VALUE;
  assert.deepEqual(await stops([stop("number", "success", most), stop("number", "danger", most)]), ["UNSUPPORTED_SCALE_STOPS:shade"]);
  assert.deepEqual(await stops([low, stop("percent", "warning", 50), high], -most, most), ["UNSUPPORTED_SCALE_STOPS:shade"]);
});

test("Canopy rule tones replace the fill a cell has of its own", async () => {
  for (const when of [undefined, all(where("c", "matches", "."))]) for (const [style, expected] of [[{ tone: "muted" }, [undefined, "595959"]], [{ tone: "danger", emphasis: "text" }, [undefined, "9C0006"]], [{ tone: "info" }, ["DDEBF7", "1F4E78"]]]) {
    const { view: cells, codes } = (await view(capture([column("c")], [row("a", { c: { value: "a", text: "a", tone: "success", format: style } }), row("b", { c: { value: null, text: "", tone: "success" } })], [rule("only", "c", when, { ...style, icon: "none" })])));
    assert.deepEqual([cells.get("A2").fill, cells.get("A2").color], expected);
    if (when) assert.equal(cells.get("A3").fill, "E2F0D9");
    // Only a live rule can stop matching later, and then the cell's own fill does not come back.
    assert.equal(codes.includes("RULE_TONE_OVER_CELL_TONE"), !when && !expected[0]);
  }
});

test("Canopy style limits count equal styles once, however they are written", async () => {
  const own = { type: "expression", range: { column: "a" }, formula: "ISNUMBER(INDEX($A:$A,ROW()))", style: { font: { color: "#9c0006" }, fill: { color: "FFFFC7CE" } } };
  const { codes, rules } = await view(capture([column("a", "number")], [row("1", { a: 5 })], [rule("tone", "a", undefined, { tone: "danger", icon: "none" })]), { xlsx: { limits: { maxDifferentialStyles: 1 }, sheet: { conditionalFormats: [own] } } });
  assert.deepEqual([codes, rules.length], [[], 2]);
});
