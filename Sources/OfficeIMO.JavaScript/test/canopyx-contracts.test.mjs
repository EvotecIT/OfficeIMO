import test from "node:test";
import assert from "node:assert/strict";
import { createCanopyExport, exportCanopy, writeCanopyTo } from "../dist/integrations/canopyx/index.js";
import { readZip } from "./zip-reader.mjs";
import { inspectPdf } from "./pdf-reader.mjs";

const column = (id, kind = "number") => ({ id, title: id, kind, width: { unit: "css-px", preferred: 160, minimum: 40 }, wrap: false, alignment: kind === "number" ? "right" : "left" });
const record = (id, values) => ({ id, cells: Object.fromEntries(Object.entries(values).map(([key, value]) => [key, { value, text: value === null ? "" : String(value) }])) });
function capture(columns, rows, request = {}) {
  return { request: { columns, recordCount: rows.length, presentation: "semantic", values: "raw", timeZone: "utc", revision: "contract-fixture", ...request },
    async *rows({ signal } = {}) { for (const row of rows) { signal?.throwIfAborted(); yield row; } } };
}
const predicate = (column, operator, value) => ({ operator: "and", filters: [{ column, operator, values: [value] }], groups: [] });
const highlight = (id, column, when, extra = {}) => ({ id, column, target: "cell", when, style: { tone: "warning" }, ...extra });
const decode = text => text.replace(/&(amp|lt|gt|quot|apos);/g, (_, key) => ({ amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" })[key]);
async function worksheet(input, options = {}) {
  const parts = await readZip(await exportCanopy(input, "xlsx", { ...options, xlsx: { compression: "store", ...options.xlsx } }));
  return { parts, xml: parts.get("xl/worksheets/sheet1.xml").content };
}
function nativeRules(xml) {
  return [...xml.matchAll(/<conditionalFormatting\b[^>]*sqref="([^"]+)"[^>]*>([\s\S]*?)<\/conditionalFormatting>/g)].flatMap(block =>
    [...block[2].matchAll(/<cfRule\b([^>]*)>([\s\S]*?)<\/cfRule>/g)].map(rule => ({ range: block[1], attributes: rule[1],
      formula: decode(/<formula>([\s\S]*?)<\/formula>/.exec(rule[2])?.[1] ?? "") })));
}
function largeAboutCases() {
  const ids = Array.from({ length: 2000 }, (_, index) => "selected-" + String(index).padStart(8, "0"));
  const query = { filters: [{ column: "name", operator: "in", values: ids }] }, revision = "r".repeat(32768);
  return [
    { name: "selection", ids, request: { scope: "selected", selection: ids }, text: JSON.stringify(ids) },
    { name: "query", ids, request: { scope: "filtered", query }, text: JSON.stringify(query) },
    { name: "revision", ids: ["one"], request: { revision }, text: revision }
  ];
}
function textCells(xml) {
  return [...xml.matchAll(/<c\b[^>]*\br="([^"]+)"[^>]*>([\s\S]*?)<\/c>/g)].map(cell => ({ ref: cell[1],
    text: [...cell[2].matchAll(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g)].map(part => decode(part[1])).join("") }));
}

test("native predicates preserve null guards, numeric operand kinds and typed UTC date serials", async () => {
  const columns = [column("amount"), column("due", "datetime"), column("mixed", "text")];
  const rows = [record("null", { amount: null, due: null, mixed: null }),
    record("zero", { amount: 0, due: "2026-11-01T09:00:00Z", mixed: false }),
    record("one", { amount: 1, due: "2026-11-01T10:00:00+01:00", mixed: "false" })];
  const formatRules = [highlight("not-one", "amount", predicate("amount", "ne", 1)),
    highlight("numeric-string", "amount", predicate("amount", "eq", "1.0")),
    highlight("same-instant", "due", predicate("due", "eq", "2026-11-01T09:00:00Z")),
    highlight("boolean-kind", "mixed", predicate("mixed", "eq", false)),
    highlight("boolean-ne", "mixed", predicate("mixed", "ne", false)),
    highlight("or-branches", "amount", { operator: "or", filters: [{ column: "amount", operator: "ne", values: [1] }, { column: "mixed", operator: "isNotNull", values: [] }], groups: [] })];
  const { xml } = await worksheet(capture(columns, rows, { formatRules }), { datetime: "typed", xlsx: { dateMode: "utc" } });
  // The icons of a text column have a rule of their own, for text short enough to show them.
  const written = nativeRules(xml), rules = written.filter(rule => !rule.formula.includes("LENB(INDEX($C:$C,ROW()))<="));
  assert.deepEqual([written.length, rules.length], [8, 6]);
  for (const rule of rules) assert.ok(rule.formula.includes("NOT(ISBLANK(INDEX("), "Null comparisons must remain false");
  assert.ok(rules[0].formula.includes("ISNUMBER(INDEX($A:$A,ROW()))"));
  assert.ok(rules[0].formula.includes("INDEX($A:$A,ROW())<>1"));
  assert.ok(rules[1].formula.includes("INDEX($A:$A,ROW())=1"));
  assert.ok(!rules[1].formula.includes('"1.0"'), "The numeric column's operand must not remain a text literal");
  assert.ok(rules[2].formula.includes("ROUND(N(INDEX($B:$B,ROW()))*86400000,0)=4002685200000"));
  assert.ok(!rules[2].formula.includes("2026-11-01"), "Typed native date values need a serial operand");
  for (const address of ["B3", "B4"]) assert.match(xml, new RegExp('<c r="' + address + '"[^>]*><v>46327\\.375<\\/v>'));
  assert.ok(rules[3].formula.includes("ISLOGICAL(INDEX($C:$C,ROW()))"));
  assert.ok(rules[4].formula.includes("OR(NOT(ISLOGICAL(INDEX($C:$C,ROW())))"));
  assert.ok(/^(?:OR\(|AND\(OR\()/.test(rules[5].formula), "Null guards remain inside the OR branches before any first-tone mask");
  assert.match(xml, /<c r="C3"[^>]*t="b"[^>]*><v>0<\/v>/);
  assert.match(xml, /<c r="C4"[^>]*t="inlineStr"[^>]*><is><t[^>]*>false<\/t>/);
  // This qualifies the emitted native formula/value contract, not execution by Excel.
});

test("unrepresentable predicate profiles report explicit loss instead of emitting a different comparison", async () => {
  const columns = [column("due", "datetime")], rows = [record("date", { due: "2026-11-01T09:00:00Z" })];
  const input = capture(columns, rows, { formatRules: [highlight("date", "due", predicate("due", "eq", "2026-11-01T09:00:00Z"))] });
  await assert.rejects(exportCanopy(input, "xlsx", { datetime: "text" }), /DATETIME_RULE_REQUIRES_TYPED_DATES/);
  const submillisecond = capture(columns, rows, { formatRules: [highlight("date", "due", predicate("due", "eq", 0.5))] });
  await assert.rejects(exportCanopy(submillisecond, "xlsx", { datetime: "typed" }), /UNSUPPORTED_DATETIME_RULE_LITERAL/);
  const diagnostics = [];
  const { xml } = await worksheet(input, { datetime: "text", unsupportedPresentation: "text", onDiagnostic: value => diagnostics.push(value.code) });
  assert.deepEqual(diagnostics, ["DATETIME_RULE_REQUIRES_TYPED_DATES:date"]); assert.equal(nativeRules(xml).length, 0);
  const numeric = capture([column("amount")], [record("number", { amount: 1000 })], {
    formatRules: [highlight("separators", "amount", predicate("amount", "eq", "1'000"))] });
  await assert.rejects(exportCanopy(numeric, "xlsx"), /UNSUPPORTED_NUMERIC_RULE_LITERAL/);
  const text = capture([column("name", "text")], [record("text", { name: "Ada" })], {
    formatRules: [highlight("name", "name", predicate("name", "matches", "^A"))] });
  await assert.rejects(exportCanopy(text, "xlsx"), /UNSUPPORTED_RULE_FILTER:matches:name/);
});

test("native predicate profiles diagnose incompatible raw cells without changing flat capture values", async () => {
  const epoch = Date.parse("2026-11-01T09:00:00Z");
  for (const scenario of [
    { column: column("amount"), value: "1", operand: 1, type: "number" },
    { column: column("due", "datetime"), value: epoch, operand: "2026-11-01T09:00:00Z", type: "date" }
  ]) {
    const rows = [record("raw", { [scenario.column.id]: scenario.value })], options = { datetime: "typed", xlsx: { dateMode: "utc" } };
    const input = capture([scenario.column], rows), flat = createCanopyExport(input, "xlsx", options);
    const projected = []; for await (const row of flat.rows()) projected.push(row);
    assert.equal(projected[0][0].value, scenario.value, "Native predicate restrictions must not coerce the flat source");
    const styled = capture([scenario.column], rows, { formatRules: [highlight("raw-type", scenario.column.id, predicate(scenario.column.id, "eq", scenario.operand))] });
    const expected = new RegExp("UNSUPPORTED_NATIVE_RULE_CELL_TYPE:" + scenario.type);
    await assert.rejects(exportCanopy(styled, "xlsx", options), expected);
    const diagnostics = [];
    const lossy = exportCanopy(styled, "xlsx", { ...options, unsupportedPresentation: "text", onDiagnostic: value => diagnostics.push(value.code) });
    // A typed numeric column still refuses text; a date column keeps the value it cannot convert.
    if (scenario.type === "number") await assert.rejects(lossy, /does not match column type number/);
    else assert.match((await readZip(await lossy)).get("xl/worksheets/sheet1.xml").content, new RegExp("<v>" + epoch + "</v>"));
    assert.deepEqual(diagnostics, ["UNSUPPORTED_NATIVE_RULE_CELL_TYPE:" + scenario.type]);
  }
  const columns = [column("mixed", "text")], rows = [record("number", { mixed: 1 }), record("boolean", { mixed: true }), record("string", { mixed: "1" }), record("null", { mixed: null })];
  const { xml } = await worksheet(capture(columns, rows, { formatRules: [highlight("number-kind", "mixed", predicate("mixed", "eq", 1)), highlight("boolean-kind", "mixed", predicate("mixed", "eq", true))] }));
  const rules = nativeRules(xml).filter(rule => !rule.formula.includes("LENB("));
  assert.ok(rules[0].formula.includes("ISNUMBER(INDEX($A:$A,ROW()))"));
  assert.ok(rules[1].formula.includes("ISLOGICAL(INDEX($A:$A,ROW()))"));
  assert.match(xml, /<c r="A2"[^>]*><v>1<\/v>/);
  assert.match(xml, /<c r="A3"[^>]*t="b"[^>]*><v>1<\/v>/);
  assert.match(xml, /<c r="A4"[^>]*t="inlineStr"[^>]*><is><t[^>]*>1<\/t>/);
});

function groupedCapture(values, operation, expected) {
  const rows = values.map((value, index) => record("detail-" + index, { region: "A", amount: value }));
  return capture([column("region", "text"), column("amount")], rows, { grouping: {
    levels: [{ column: "region", direction: "asc", title: "Region" }],
    aggregates: [{ id: "metric", column: "amount", operation, label: "Metric" }], totals: { metric: expected },
    groups: [{ key: '["string","A"]', value: "A", text: "A", offset: 0, count: rows.length, aggregates: { metric: expected } }]
  } });
}
// The grid's own accumulation: inline CanopyX summaries and CanopyX.Data's in-memory provider add this way.
function gridTotal(operation, values) {
  let sum = 0, correction = 0, count = 0;
  for (const value of values) {
    if (value === null) continue;
    const total = sum + value;
    correction += Math.abs(sum) >= Math.abs(value) ? sum - total + value : value - total + sum;
    sum = total; count++;
  }
  return !count ? null : operation === "sum" ? sum + correction : (sum + correction) / count;
}
const plainSum = values => values.reduce((sum, value) => sum + (value ?? 0), 0);
const cents = Array.from({ length: 2000 }, (_, index) => (index * 7919 % 100003 - 40000) / 100);
const summaryCells = xml => [...xml.matchAll(/<f>([^<]*)<\/f>(?:<v>([^<]*)<\/v>)?/g)].map(([, formula, value]) => ({ formula, value: value ? Number(value) : null }));

test("grouped Canopy totals equal the grid's in the workbook, the PDF and label callbacks", async () => {
  const large = Number.MAX_SAFE_INTEGER;
  for (const [operation, values, total = gridTotal(operation, values)] of [
    ["sum", [1e15, 0.1, -1e15], 0.1],
    ["sum", [0.1, 0.2, 0.3], 0.6],
    ["sum", [large, 0.5, -large, 1e-300, null]],
    ["sum", cents],
    ["sum", [null, null], null],
    ["average", [1e15, 0.1, -1e15]],
    ["average", [0.1, null, 0.2, 0.3]],
    ["average", cents],
    ["average", [null], null],
    ["count", [null, 2, 1, null], 2],
    ["minimum", [null, 2, -large], -large],
    ["maximum", [null, 2, 1, null], 2],
    // Hosted summaries: a store adds doubles in its own order, and an empty store sum can be zero.
    ["sum", [0.1, 0.2, 0.3], 0.1 + 0.2 + 0.3],
    ["sum", [1e15, 0.1, -1e15], 1e15 + 0.1 - 1e15],
    ["sum", cents, plainSum([...cents].reverse())],
    ["average", cents, plainSum(cents) / cents.length],
    ["sum", [null, null], 0],
    ...[Array(10).fill(1e-308), [2.2e-308, 2.2e-308, 2e-309, 2e-309], [...Array(9).fill(2e-308), ...Array(8).fill(-2e-308)], Array(100).fill(1e-309)].flatMap(values => {
      const hosted = plainSum([...values].reverse());
      return [["sum", values, hosted], ["average", values, hosted / values.length]];
    })
  ]) {
    const name = operation + " of " + values.slice(0, 5) + " as " + total;
    for (const format of ["xlsx", "pdf"]) {
      const labelled = [], note = event => { labelled.push(event.totals[1]); return "Total"; };
      const options = { grouped: { subtotalLabel: note, grandTotalLabel: note } };
      if (format === "xlsx") {
        const summaries = summaryCells((await worksheet(groupedCapture(values, operation, total), options)).xml);
        assert.deepEqual(summaries.map(cell => cell.value), [total, total], name);
        // Excel recalculates on load: a blank grid total needs a formula that stays blank, not an empty sum's zero.
        if (total === null) assert.ok(summaries.every(cell => cell.formula.startsWith("IF(SUBTOTAL(2,")), name);
      } else {
        const lines = (await inspectPdf(await exportCanopy(groupedCapture(values, operation, total), format, options))).pages.flatMap(page => page.lines);
        if (total !== null) assert.ok(lines.filter(line => line === String(total)).length >= 2, name);
        else assert.ok(!lines.includes("0"), name);
      }
      assert.deepEqual(labelled, [total, total], name + " labels in " + format);
    }
  }
});

test("nested Canopy groups verify every level against its own records", async () => {
  const members = [["A", "x", [1e15, 0.1, -1e15]], ["A", "y", [10.1, 20.2]], ["B", "x", [30.3, null, 70.7]]];
  const rows = members.flatMap(([region, site, values]) => values.map((amount, index) => record(region + site + index, { region, site, amount })));
  const of = (...picked) => ({ metric: gridTotal("sum", picked.flatMap(index => members[index][2])) });
  const group = (value, offset, count, aggregates, groups) => ({ key: value + offset, value, text: value, offset, count, aggregates, ...(groups ? { groups } : {}) });
  const nested = change => {
    const grouping = { levels: ["region", "site"].map(name => ({ column: name, direction: "asc", title: name })),
      aggregates: [{ id: "metric", column: "amount", operation: "sum", label: "Metric" }], totals: of(0, 1, 2),
      groups: [group("A", 0, 5, of(0, 1), [group("x", 0, 3, of(0)), group("y", 3, 2, of(1))]), group("B", 5, 3, of(2), [group("x", 5, 3, of(2))])] };
    change?.(grouping);
    return capture([column("region", "text"), column("site", "text"), column("amount")], rows, { grouping });
  };
  const expected = [of(0), of(1), of(0, 1), of(2), of(2), of(0, 1, 2)].map(item => item.metric);
  const { xml } = await worksheet(nested());
  assert.deepEqual(summaryCells(xml).map(cell => cell.value), expected);
  const observed = [], note = event => { observed.push(event.totals[2]); return "Total"; };
  await exportCanopy(nested(), "pdf", { grouped: { subtotalLabel: note, grandTotalLabel: note } });
  assert.deepEqual(observed, expected);
  // Another group's total is a wrong capture and not rounding.
  for (const change of [grouping => { grouping.groups[0].aggregates = of(2); }, grouping => { grouping.groups[0].groups[1].aggregates = of(2); }, grouping => { grouping.totals = of(0, 1); }])
    for (const format of ["xlsx", "pdf"]) await assert.rejects(exportCanopy(nested(change), format), /captured aggregate differs/);
});

test("a grand average combined from integer group averages is accepted within that rounding", async () => {
  const members = { A: [1, 0], B: [15, ...Array(10).fill(0)] }, direct = 16 / 13, combined = (1 / 2 * 2 + 15 / 11 * 11) / 13;
  const rows = Object.entries(members).flatMap(([region, values]) => values.map((amount, index) => record(region + index, { region, amount })));
  const input = (grand, second = 15 / 11) => capture([column("region", "text"), column("amount")], rows, { grouping: {
    levels: [{ column: "region", direction: "asc", title: "Region" }],
    aggregates: [{ id: "metric", column: "amount", operation: "average", label: "Metric" }], totals: { metric: grand },
    groups: [{ key: "A", value: "A", text: "A", offset: 0, count: 2, aggregates: { metric: 1 / 2 } }, { key: "B", value: "B", text: "B", offset: 2, count: 11, aggregates: { metric: second } }]
  } });
  assert.notEqual(combined, direct);
  for (const format of ["xlsx", "pdf"]) {
    for (const grand of [direct, combined]) await exportCanopy(input(grand), format);
    for (const wrong of [input(direct + 2e-15), input(direct, 15 / 11 + 1e-15)]) await assert.rejects(exportCanopy(wrong, format), /captured aggregate differs/);
  }
});

test("a Canopy total outside its rows' rounding error rejects the export", async () => {
  const total = gridTotal("sum", cents), rejected = async (values, operation, wrong) => {
    for (const part of ["group", "grand"]) for (const format of ["xlsx", "pdf"]) {
      const input = groupedCapture(values, operation, gridTotal(operation, values) ?? 0);
      if (!["sum", "average"].includes(operation)) input.request.grouping.totals.metric = input.request.grouping.groups[0].aggregates.metric = { count: 2, minimum: 1, maximum: 2 }[operation];
      if (part === "group") input.request.grouping.groups[0].aggregates.metric = wrong; else input.request.grouping.totals.metric = wrong;
      await assert.rejects(exportCanopy(input, format), /captured aggregate differs/, operation + " " + part + " " + format);
    }
  };
  await rejected(cents, "sum", total + 1e-6);
  await rejected(cents, "average", total / cents.length + 1e-9);
  await rejected([0.1, 0.2, 0.3], "sum", 0.6 + 1e-14);
  await rejected([0.1, 0.2, 0.3], "sum", null);
  await rejected(Array(10).fill(1e-308), "sum", 1e-307 * (1 + 1e-14));
  await rejected([1e-320, 1e-320], "sum", 2e-320 + Number.MIN_VALUE);
  // Integers within the safe range add exactly in any order; only an average's division rounds.
  await rejected([1e15, -1e15], "sum", 1);
  await rejected([1e15, -1e15], "average", 0.5);
  await rejected([1, 1, 2], "average", 4 / 3 + 1e-15);
  await rejected([null, null], "sum", 1e-300);
  await rejected([1, 2], "count", 2 + 1e-15 * 2);
  await rejected([1, 2], "minimum", 1 - Number.EPSILON);
  await rejected([1, 2], "maximum", 2 + 2 * Number.EPSILON);
  const range = groupedCapture([0.1, 0.2, 0.3], "sum", 0.6);
  range.request.grouping.groups[0].count = 2;
  await assert.rejects(exportCanopy(range, "xlsx"), /complete exported detail range/);
  const textCount = groupedCapture([1, 2], "count", 2);
  textCount.request.columns[1].kind = "text";
  await assert.rejects(exportCanopy(textCount, "xlsx"), /raw numeric column/);
});

test("a stop masks later columns and gates a later bar with one native stop rule", async () => {
  const columns = [column("a"), column("b")], rows = [record("stopped", { a: 1, b: 2 })];
  const stop = highlight("stop-a", "a", predicate("a", "gt", 0), { stopIfTrue: true });
  const later = highlight("later-b", "b", predicate("b", "gt", 0), { style: { tone: "info" } });
  const { xml } = await worksheet(capture(columns, rows, { formatRules: [stop, later] }));
  const rules = nativeRules(xml);
  assert.deepEqual(rules.map(rule => rule.range), ["A2:A2", "B2:B2"]);
  assert.ok(rules.every(rule => !rule.attributes.includes("stopIfTrue")));
  assert.ok(rules[1].formula.includes("NOT(OR(" + rules[0].formula + "))"));
  const disabled = { ...stop, enabled: false };
  const withoutStop = nativeRules((await worksheet(capture(columns, rows, { formatRules: [disabled, later] }))).xml);
  assert.equal(withoutStop.length, 1); assert.ok(!withoutStop[0].formula.includes("NOT(OR("));
  const mixed = capture(columns, rows, { formatRules: [stop, { id: "bar-b", column: "b", style: { bar: { minimum: 0, maximum: 10, tone: "info" } } }] });
  const barred = nativeRules((await worksheet(mixed)).xml);
  assert.deepEqual(barred.map(rule => [/type="(\w+)"/.exec(rule.attributes)[1], rule.range]), [["expression", "A2:A2"], ["expression", "B2:B2"], ["dataBar", "B2:B2"]]);
  assert.equal(barred[1].formula, "NOT(AND(OR(ISBLANK(INDEX($A:$A,ROW())),ISNUMBER(INDEX($A:$A,ROW()))),NOT(OR(" + barred[0].formula + "))))");
  assert.match(barred[1].attributes, /stopIfTrue="1"/); assert.doesNotMatch(barred[1].attributes, /dxfId/);
});

test("native rule ranges follow zero, one and multiple data headers through flat, About and grouped routes", async () => {
  for (const grouped of [false, true]) for (const about of [false, true]) for (const headers of [0, 1, 2]) {
    const columns = [{ ...column("region", "text"), pinned: "left" }, column("name", "text"), column("amount")];
    const rows = [record("one", { region: "A", name: "detail-one", amount: 1 }), record("two", { region: "A", name: "detail-two", amount: 2 })];
    const formatRules = [{ id: "bar", column: "amount", style: { bar: { minimum: 0, maximum: 10, tone: "info" } } },
      { id: "row", target: "row", when: predicate("amount", "gt", 0), style: { tone: "warning", icon: "none" } }];
    const grouping = grouped ? { levels: [{ column: "region", direction: "asc", title: "Region" }],
      aggregates: [{ id: "metric", column: "amount", operation: "sum", label: "Metric" }], totals: { metric: 3 },
      groups: [{ key: '["string","A"]', value: "A", text: "A", offset: 0, count: 2, aggregates: { metric: 3 } }] } : undefined;
    const input = capture(columns, rows, { formatRules, ...(grouping === undefined ? {} : { grouping }) });
    const sheet = headers === 0 ? { includeHeader: false } : headers === 2 && !grouped ? {
      headerRows: [[{ value: "Captured", columnSpan: 3 }, null, null], [{ value: "region" }, { value: "name" }, { value: "amount" }]]
    } : {};
    const columnOptions = headers === 2 && grouped ? Object.fromEntries(columns.map(column => [column.id, { groups: ["Captured"] }])) : undefined;
    const { parts, xml } = await worksheet(input, { about, ...(columnOptions === undefined ? {} : { columnOptions }), xlsx: { sheet } });
    const details = [...xml.matchAll(/<row r="(\d+)"[^>]*>([\s\S]*?)<\/row>/g)].filter(row => /detail-(?:one|two)/.test(row[2])).map(row => Number(row[1]));
    const first = headers + (grouped ? 2 : 1), last = first + 1, amount = grouped ? "D" : "C", firstColumn = grouped ? "B" : "A";
    assert.deepEqual(details, [first, last]);
    const rules = nativeRules(xml);
    assert.deepEqual(rules.map(rule => rule.range), [amount + first + ":" + amount + last, firstColumn + first + ":" + amount + last]);
    assert.ok(rules[1].formula.includes("INDEX($" + amount + ":$" + amount + ",ROW())>0"));
    assert.match(xml, new RegExp('xSplit="' + (grouped ? 2 : 1) + '"'));
    if (headers) assert.match(xml, new RegExp('ySplit="' + headers + '"'));
    else assert.ok(!/<pane[^>]*ySplit=/.test(xml));
    assert.equal(parts.has("xl/worksheets/sheet2.xml"), about);
  }
  const explicit = capture([column("amount")], [record("one", { amount: 1 })]);
  await assert.rejects(exportCanopy(explicit, "xlsx", { xlsx: { sheet: { includeHeader: false, freezeHeader: true } } }), /requires a header row/);
});

test("a data sheet named About retains its detail progress while actual metadata rows remain excluded", async () => {
  const input = capture([column("name", "text")], [record("one", { name: "detail-one" })]);
  const named = [];
  await exportCanopy(input, "xlsx", { xlsx: { sheet: { name: "About" } }, onProgress: value => named.push(value) });
  const namedRows = named.filter(value => value.phase === "rows" && value.sheetName === "About");
  assert.ok(namedRows.length > 0); assert.equal(namedRows.at(-1).sheetRows, 1);
  assert.equal(named.at(-1).rows, 1); assert.equal(named.at(-1).totalRows, 1);
  const metadata = [];
  await exportCanopy(input, "xlsx", { about: true, onProgress: value => metadata.push(value) });
  const aboutRows = metadata.filter(value => value.phase === "rows" && value.sheetName === "About");
  assert.ok(aboutRows.length > 0); assert.ok(aboutRows.every(value => value.sheetRows === 0));
  assert.equal(metadata.at(-1).rows, 1); assert.equal(metadata.at(-1).totalRows, 1);
  assert.ok(metadata.filter(value => value.sheetName === "Data").some(value => value.sheetRows === 1));
});

test("Canopy About records every captured scope, including a tree's visible rows", async () => {
  for (const scope of ["filtered", "visible", "selected", "all"]) {
    const input = capture([column("name", "text")], [record("one", { name: "one" })], { scope });
    const parts = await readZip(await exportCanopy(input, "xlsx", { about: true, xlsx: { compression: "store" } }));
    const about = parts.get("xl/worksheets/sheet2.xml").content;
    assert.match(about, /<t[^>]*>scope<\/t>/, scope);
    assert.match(about, new RegExp("<t[^>]*>" + scope + "<\\/t>"), scope);
  }
  const unknown = capture([column("name", "text")], [record("one", { name: "one" })], { scope: "expanded" });
  await assert.rejects(exportCanopy(unknown, "xlsx", { about: true }), /Invalid Canopy export scope/);
});

test("Canopy About rejects invalid XLSX cells before source enumeration or sink writes", async () => {
  async function rejectUpfront(request, ids, xlsx, expected, label) {
    const original = capture([column("name", "text")], ids.map(id => record(id, { name: id })), request);
    const observed = { enumerations: 0, rows: 0, writes: 0, bytes: 0 };
    const input = { request: original.request, async *rows(options) {
      observed.enumerations++;
      for await (const row of original.rows(options)) { observed.rows++; yield row; }
    } };
    const sink = { write(bytes) { observed.writes++; observed.bytes += bytes.length; } };
    await assert.rejects(writeCanopyTo(input, "xlsx", sink, { about: true, xlsx: { compression: "store", ...xlsx } }), expected, label);
    assert.deepEqual(observed, { enumerations: 0, rows: 0, writes: 0, bytes: 0 }, label);
  }
  for (const scenario of largeAboutCases()) for (const oversizedText of [undefined, "reject"]) {
    await rejectUpfront(scenario.request, scenario.ids, { oversizedText }, /Excel cell text exceeds 32,767/,
      scenario.name + " with " + (oversizedText ?? "default") + " text policy");
  }
  await rejectUpfront({ revision: "r" + "\u0001".repeat(33000) }, ["one"], { invalidCharacterPolicy: "reject" },
    { code: "INVALID_XML" }, "Invalid XML in known About metadata must reject upfront");
  const selected = Array.from({ length: 4000 }, (_, index) => "selected-" + String(index).padStart(8, "0"));
  await rejectUpfront({ scope: "selected", selection: selected }, selected, { oversizedText: "preserve" },
    /Canopy About metadata exceeds 65,536/, "Preserve does not waive the aggregate captured metadata cap");
});

test("Canopy About preserves long text through canonical cleaning, overflow and resource budgets", async () => {
  const scenarios = largeAboutCases();
  for (const scenario of scenarios) {
    const input = capture([column("name", "text")], scenario.ids.map(id => record(id, { name: id })), scenario.request);
    const parts = await readZip(await exportCanopy(input, "xlsx", { about: true,
      xlsx: { compression: "store", oversizedText: "preserve" } }));
    assert.match(parts.get("xl/worksheets/sheet2.xml").content, /Full text: Text overflow!/);
    const overflow = parts.get("xl/worksheets/sheet3.xml").content;
    const restored = textCells(overflow).filter(cell => /^D\d+$/.test(cell.ref) && cell.ref !== "D1").map(cell => cell.text).join("");
    assert.equal(restored, scenario.text, scenario.name + " must retain every captured character");
  }
  const dirty = "r" + "\u0001".repeat(33000);
  for (const oversizedText of [undefined, "preserve"]) {
    const input = capture([column("name", "text")], [record("one", { name: "one" })], { revision: dirty });
    const parts = await readZip(await exportCanopy(input, "xlsx", { about: true,
      xlsx: { compression: "store", oversizedText, limits: { maxOverflowCharacters: 0 } } }));
    assert.ok(textCells(parts.get("xl/worksheets/sheet2.xml").content).some(cell => /^B\d+$/.test(cell.ref) && cell.text === "r"));
    assert.equal(parts.has("xl/worksheets/sheet3.xml"), false, "Cleaning below the cell boundary requires no overflow sheet");
  }
  const selection = scenarios[0];
  for (const [limit, maximum] of [["maxOverflowCharacters", selection.text.length - 1], ["maxTextCharacters", 60000]]) {
    const input = capture([column("name", "text")], selection.ids.map(id => record(id, { name: id })), selection.request);
    await assert.rejects(exportCanopy(input, "xlsx", { about: true,
      xlsx: { compression: "store", oversizedText: "preserve", limits: { [limit]: maximum } } }),
    { code: "RESOURCE_LIMIT", message: new RegExp(limit) });
  }
  const rawBudget = capture([column("name", "text")], [record("one", { name: "one" })], { revision: dirty });
  await assert.rejects(exportCanopy(rawBudget, "xlsx", { about: true,
    xlsx: { compression: "store", oversizedText: "preserve", limits: { maxOverflowCharacters: 0, maxTextCharacters: dirty.length - 1 } } }),
  { code: "RESOURCE_LIMIT", message: /maxTextCharacters/ });
});

test("native tone targets preserve cell precedence, first tone and declaration-order stops", async () => {
  const columns = [column("a"), column("b"), column("region", "text")], rows = [record("precedence", { a: 1, b: 2, region: "A" })];
  const active = predicate("a", "gt", 0);
  const rowWarning = { id: "row-warning", target: "row", when: active, style: { tone: "warning", icon: "none" } };
  const rowInfo = { id: "row-info", target: "row", when: active, style: { tone: "info", icon: "none" } };
  const cellWarning = highlight("cell-warning", "a", active), cellInfo = highlight("cell-info", "a", active, { style: { tone: "info" } });
  const scenarios = [
    { name: "row-before-cell", rules: [rowWarning, cellInfo], targets: ["cell", "row"], colors: ["DDEBF7", "FFF2CC"] },
    { name: "cell-before-row", rules: [cellInfo, rowWarning], targets: ["cell", "row"], colors: ["DDEBF7", "FFF2CC"] },
    { name: "first-row-tone", rules: [rowWarning, rowInfo], targets: ["row", "row"], colors: ["FFF2CC", "DDEBF7"], firstTone: true },
    { name: "first-cell-tone", rules: [cellWarning, cellInfo], targets: ["cell", "cell"], colors: ["FFF2CC", "DDEBF7"], firstTone: true },
    { name: "row-stops-later-cell", rules: [{ ...rowWarning, stopIfTrue: true }, cellInfo], targets: ["cell", "row"], colors: ["DDEBF7", "FFF2CC"], stop: true },
    { name: "ignored-tone-still-stops", rules: [rowWarning, { ...rowInfo, stopIfTrue: true }, cellInfo], targets: ["cell", "row", "row"], colors: ["DDEBF7", "FFF2CC", "DDEBF7"], ignoredStop: true }
  ];
  for (const grouped of [false, true]) for (const about of [false, true]) for (const scenario of scenarios) {
    const grouping = grouped ? { levels: [{ column: "region", direction: "asc", title: "Region" }],
      aggregates: [{ id: "metric", column: "b", operation: "sum", label: "Metric" }], totals: { metric: 2 },
      groups: [{ key: '["string","A"]', value: "A", text: "A", offset: 0, count: 1, aggregates: { metric: 2 } }] } : undefined;
    const { parts, xml } = await worksheet(capture(columns, rows, { formatRules: scenario.rules, ...(grouping === undefined ? {} : { grouping }) }), { about });
    const native = nativeRules(xml), body = grouped ? 3 : 2, cellRange = (grouped ? "B" : "A") + body + ":" + (grouped ? "B" : "A") + body;
    const rowRange = (grouped ? "B" : "A") + body + ":" + (grouped ? "D" : "C") + body;
    assert.deepEqual(native.map(rule => rule.range), scenario.targets.map(target => target === "cell" ? cellRange : rowRange), scenario.name);
    const differentials = [...parts.get("xl/styles.xml").content.matchAll(/<dxf\b[^>]*>([\s\S]*?)<\/dxf>/g)].map(match => match[1]);
    for (let index = 0; index < native.length; index++) {
      assert.ok(native[index].attributes.includes('priority="' + (index + 1) + '"'));
      const style = differentials[Number(/dxfId="(\d+)"/.exec(native[index].attributes)[1])];
      assert.ok(style.includes(scenario.colors[index]), scenario.name + " tone style at priority " + (index + 1));
      assert.ok(!native[index].attributes.includes("stopIfTrue"));
    }
    if (scenario.firstTone) assert.ok(native[1].formula.includes("NOT(OR(" + native[0].formula + "))"));
    if (scenario.stop || scenario.ignoredStop) assert.ok(native[0].formula.includes("NOT(OR(" + native[1].formula + "))"));
    if (scenario.ignoredStop) {
      assert.ok(native[2].formula.includes("NOT(OR(" + native[1].formula + "))"));
      assert.equal(native[0].formula, native[2].formula, "The stop uses the matched declaration, not its suppressed visual effect");
    }
  }
  // First-tone selection is atomic even when explicit tone mappings supply different native properties.
  const sparse = await worksheet(capture(columns, rows, { formatRules: [cellWarning, cellInfo] }), {
    tones: { warning: { color: "9C6500" }, info: { background: "DDEBF7" } }
  });
  const sparseRules = nativeRules(sparse.xml);
  assert.ok(sparseRules[1].formula.includes("NOT(OR(" + sparseRules[0].formula + "))"));
  const bar = { id: "bar-b", column: "b", style: { bar: { minimum: 0, maximum: 10, tone: "info" } } };
  const scale = { id: "scale-a", column: "a", style: { scale: { stops: [{ type: "number", value: 0, tone: "success" }, { type: "number", value: 10, tone: "danger" }] } } };
  const visual = nativeRules((await worksheet(capture(columns, rows, { formatRules: [rowWarning, bar, scale] }))).xml);
  assert.deepEqual(visual.map(rule => /type="([^"]+)"/.exec(rule.attributes)[1]), ["dataBar", "colorScale", "expression"]);
  const scaleTone = nativeRules((await worksheet(capture(columns, rows, { formatRules: [cellInfo, scale, rowWarning] }))).xml);
  assert.deepEqual(scaleTone.map(rule => /type="([^"]+)"/.exec(rule.attributes)[1]), ["colorScale", "expression", "expression", "expression"]);
  assert.deepEqual(scaleTone.map(rule => rule.range), ["A2:A2", "A2:A2", "A2:A2", "B2:C2"]);
  const mixed = capture(columns, rows, { formatRules: [highlight("cell-b", "b", active), bar, rowWarning] });
  const { parts, xml } = await worksheet(mixed), barTone = nativeRules(xml);
  assert.deepEqual(barTone.map(rule => /type="([^"]+)"/.exec(rule.attributes)[1]), ["dataBar", "expression", "expression", "expression"]);
  const looks = [...parts.get("xl/styles.xml").content.matchAll(/<dxf\b[^>]*>([\s\S]*?)<\/dxf>/g)].map(match => match[1]);
  // Over a bar the tone colours only the text; the cell without a number has no bar and keeps the fill.
  assert.deepEqual(barTone.map(rule => rule.range), ["B2:B2", "B2:B2", "B2:B2", "A2:C2"]);
  assert.ok(barTone[1].formula.endsWith("ISNUMBER(INDEX($B:$B,ROW())))")); assert.ok(barTone[2].formula.includes("NOT(OR(ISNUMBER(INDEX($B:$B,ROW()))))"));
  assert.doesNotMatch(looks[0], /<fill>/); assert.match(looks[1], /<fill>/);
});
