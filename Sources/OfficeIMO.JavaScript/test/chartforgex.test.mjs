import test from "node:test";
import assert from "node:assert/strict";
import { chartForgeXDrawing, exportChartForgeX } from "../dist/integrations/chartforgex/index.js";
import { readZip } from "./zip-reader.mjs";
import { inspectPdf } from "./pdf-reader.mjs";

const capture = (series, x = { kind: "date", title: "Week" }, extra = {}) => ({ version: 1, title: "Sign-ins", description: "Weekly sign-ins by method.", x,
  y: { title: "Sign-ins", unit: "count", format: "#,##0" }, series, ...extra });
const weekly = [
  { id: "passkey", name: "Passkey", points: [{ x: "2026-01-12", xCaption: "W2", y: 140, caption: "140" }, { x: "2026-01-05T00:00:00Z", xCaption: "W1", y: 120, caption: "120" }] },
  { id: "password", name: "Password", format: "0.0", points: [{ x: "2026-01-05", y: 300.5 }, { x: "2026-01-19", y: null }] }
];
async function sheet(blob) {
  const zip = await readZip(blob), xml = zip.get("xl/worksheets/sheet1.xml").content, styles = zip.get("xl/styles.xml").content;
  const formats = new Map([...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map(m => [m[1], m[2].replace(/&quot;/g, "\"")]));
  const xfs = [.../<cellXfs[^>]*>([\s\S]*?)<\/cellXfs>/.exec(styles)[1].matchAll(/<xf\b[^>]*numFmtId="(\d+)"/g)].map(m => m[1]);
  const cells = new Map([...xml.matchAll(/<c r="([A-Z]+\d+)"(?: s="(\d+)")?( t="inlineStr")?(?:\/>|>([\s\S]*?)<\/c>)/g)].map(([, ref, style, inline, body]) => [ref, {
    type: inline ? "string" : body ? "number" : "empty", value: inline ? /<t[^>]*>([^<]*)<\/t>/.exec(body)[1] : body ? Number(/<v>([^<]*)<\/v>/.exec(body)[1]) : null,
    format: formats.get(xfs[Number(style ?? 0)]) }]));
  return { zip, xml, cells };
}

test("a ChartForgeX capture becomes a typed wide sheet with captions beside underlying values", async () => {
  const { zip, cells } = await sheet(await exportChartForgeX(capture(weekly), "xlsx"));
  assert.deepEqual(["A1", "A2", "B2", "C2", "D2", "E2"].map(ref => cells.get(ref).value),
    ["Sign-ins", "Week", "Week (display)", "Passkey (count)", "Passkey (count) (display)", "Password (count)"]);
  // Rows follow ascending dates, whichever series supplied them first; dates are serial numbers with a date format.
  assert.deepEqual(["A3", "A4", "A5"].map(ref => [cells.get(ref).type, cells.get(ref).value, cells.get(ref).format]),
    [["number", 46027, "yyyy-mm-dd"], ["number", 46034, "yyyy-mm-dd"], ["number", 46041, "yyyy-mm-dd"]]);
  assert.deepEqual(["B3", "B4", "C3", "D3", "C4", "D4"].map(ref => cells.get(ref).value), ["W1", "W2", 120, "120", 140, "140"]);
  assert.equal(cells.get("C3").format, "#,##0");
  assert.deepEqual([cells.get("E3").value, cells.get("E3").format, cells.get("E5").type], [300.5, "0.0", "empty"]);
  assert.match(zip.get("docProps/core.xml").content, /<dc:title>Sign-ins<\/dc:title><dc:description>Weekly sign-ins by method\.<\/dc:description>/);
  assert.match(zip.get("xl/workbook.xml").content, /<sheet name="Chart data"/);
});

test("a column of serial dates is wide enough for the date it shows", async () => {
  const width = async (format, y = 46082.25) => {
    const blob = await exportChartForgeX({ version: 1, x: { kind: "number", title: "Observation" },
      series: [{ id: "x", name: "X", ...(format ? { format } : {}), points: [{ x: 1, y }] }] }, "xlsx");
    const entries = await readZip(blob);
    return Number(/<col min="2" max="2" width="([\d.]+)"/.exec(entries.get("xl/worksheets/sheet1.xml").content)[1]);
  };
  assert.equal(await width("yyyy-mm-dd hh:mm:ss"), 21);
  assert.equal(await width("yyyy-mm-dd"), 12);
  assert.equal(await width("d mmmm yyyy"), 19);
  assert.equal(await width("d/m/yyyy h:m:s"), 21);
  assert.equal(await width("h:mm AM/PM"), 10);
  assert.equal(await width('"Shift: "AM/PM', 0.5), 11);
  assert.equal(await width("[s]", 50000), 12);
  // Colours, literal text, spacing and plain numbers are not dates.
  for (const format of [undefined, "0.00", "[Red]0.00", '0.00 "days in a month"', "0_m", "0*d"]) assert.equal(await width(format), 10);
  // Another section can show the number itself, so a date format never makes a column narrower.
  assert.equal(await width("hh:mm;0", -123456789012345), 18);
});

test("repeated x values and categories choose the long or first-seen layout and keep series identities", async () => {
  const scatter = [{ id: "a", name: "Hosts", points: [{ x: 1, y: 2 }, { x: 1, y: 3, caption: "3 ms" }] }, { id: "b", name: "Hosts", points: [{ x: 0.5, y: 4 }] }];
  const long = await sheet(await exportChartForgeX(capture(scatter, { kind: "number", format: "0.00" }), "xlsx"));
  assert.deepEqual(["A2", "B2", "C2", "D2", "E2"].map(ref => long.cells.get(ref).value), ["Series", "Series ID", "X", "Sign-ins (count)", "Sign-ins (count) (display)"]);
  assert.deepEqual([3, 4, 5].map(row => ["A", "B", "C", "D", "E"].map(column => long.cells.get(column + row).value)),
    [["Hosts", "a", 1, 2, null], ["Hosts", "a", 1, 3, "3 ms"], ["Hosts", "b", 0.5, 4, null]]);
  assert.equal(long.cells.get("C5").format, "0.00");
  await assert.rejects(exportChartForgeX(capture(scatter, { kind: "number" }), "xlsx", { layout: "wide" }), /unique x values/);

  const sites = [{ id: "a", name: "Sites", points: [{ x: "Warsaw", y: 3 }, { x: "Berlin", y: 1 }] }, { id: "b", name: "Sites", points: [{ x: "Austin", y: 2 }, { x: "Berlin", y: 5 }] }];
  const wide = await sheet(await exportChartForgeX(capture(sites, { kind: "category", title: "Site" }), "xlsx"));
  assert.deepEqual(["A2", "B2", "C2"].map(ref => wide.cells.get(ref).value), ["Site", "Sites [a] (count)", "Sites [b] (count)"]);
  assert.deepEqual([3, 4, 5].map(row => ["A", "B", "C"].map(column => wide.cells.get(column + row).value)),
    [["Warsaw", 3, null], ["Berlin", 1, 5], ["Austin", null, 2]]);
  assert.equal(wide.cells.get("A3").type, "string");
});

test("capture values are validated once before writing", async () => {
  for (const [input, error] of [
    [{ ...capture(weekly), version: 2 }, /version 1/],
    [capture(weekly, { kind: "time" }), /x\.kind/],
    [capture([{ id: "a", name: "A", points: [{ x: "05/01/2026", y: 1 }] }]), /ISO 8601/],
    [capture([{ id: "a", name: "A", points: [{ x: "2026-02-29T06:30:00+01:00", y: 1 }] }]), /ISO 8601/],
    [capture([{ id: "a", name: "A", points: [{ x: 1, y: Infinity }] }], { kind: "number" }), /finite number or null/],
    [capture([{ name: "A", points: [] }]), /id is required/],
    [capture(weekly, undefined, { svg: 1 }), /svg must be markup/]
  ]) await assert.rejects(exportChartForgeX(input, "xlsx"), error);
  await assert.rejects(exportChartForgeX(capture(weekly), "pdf"), /needs the chart's SVG/);
  await assert.rejects(exportChartForgeX(capture(weekly), "csv"), /xlsx or pdf/);
  // Times without an offset are UTC wall-clock values, not the reader's local time.
  const { cells } = await sheet(await exportChartForgeX(capture([{ id: "a", name: "A", points: [{ x: "2026-01-05T06:30", y: 1 }] }]), "xlsx"));
  assert.deepEqual([cells.get("A3").value, cells.get("A3").format], [46027.270833333336, "yyyy-mm-dd hh:mm"]);
  const milliseconds = capture([{ id: "a", name: "A", points: [{ x: "2026-01-05T06:30:00.125000000Z", y: 1 }] }]);
  assert.equal((await sheet(await exportChartForgeX(milliseconds, "xlsx"))).cells.get("A3").format, "yyyy-mm-dd hh:mm:ss.000");
  const precise = capture([
    { id: "a", name: "A", points: [{ x: "2026-01-05T06:30:00.1251Z", y: 1 }] },
    { id: "b", name: "B", points: [{ x: "2026-01-05T06:30:00.1259Z", y: 2 }] }
  ], undefined, { svg: '<svg width="200" height="100"><text x="5" y="12">06:30:00.1251</text></svg>' });
  await assert.rejects(exportChartForgeX(precise, "xlsx"), /sub-millisecond precision/);
  assert.ok((await inspectPdf(await exportChartForgeX(precise, "pdf"))).pages.some(page => page.lines.includes("06:30:00.1251")));
});

test("strict SVG drawing distinguishes visible losses from ordinary text and resolved geometry", () => {
  const wrap = body => '<svg width="100" height="100">' + body + '</svg>';
  for (const [body, code] of [
    ['<text x="2" y="20" fill="none" stroke="#333">Outlined</text>', "TEXT_STROKE_IGNORED"],
    ['<text x="2" y="20" textLength="40"><tspan>Spaced</tspan></text>', "TEXT_METRICS_SIMPLIFIED"],
    ['<text x="2" y="20" style="letter-spacing:2px">Tracked</text>', "TEXT_METRICS_SIMPLIFIED"],
    ['<text x="2" y="20" style="font-family:Georgia">Serif</text>', "TEXT_FONT_FAMILY_UNMAPPED"],
    ['<text x="2" y="20" style="text-decoration-line:underline">Decorated</text>', "TEXT_DECORATION_IGNORED"],
    ['<text x="2" y="20" text-decoration="underline">Presentation attribute</text>', "TEXT_DECORATION_IGNORED"],
    ['<text x="2" y="20" fill="color(display-p3 1 0 0)">P3 colour</text>', "COLOR_UNSUPPORTED"],
    ['<rect width="20" height="20" style="width:calc(15% + 2px)"/>', "CSS_GEOMETRY_IGNORED"]
  ]) {
    const reported = [];
    chartForgeXDrawing(wrap(body), { onDiagnostic: diagnostic => reported.push(diagnostic.code) });
    assert.ok(reported.includes(code), code);
    assert.throws(() => chartForgeXDrawing(wrap(body), { unsupported: "reject" }), new RegExp(code));
  }
  const drawing = chartForgeXDrawing(wrap('<rect y="10" width="50" height="40" style="x:20px; width:30px"/>' +
    '<text x="2" y="20" stroke="#333" stroke-opacity="0" style="font-family:sans-serif;letter-spacing:normal;word-spacing:0px">Default</text>'), { unsupported: "reject" });
  assert.deepEqual(drawing.elements[0].commands.slice(0, 2), [{ op: "move", x: 15, y: 7.5 }, { op: "line", x: 37.5, y: 7.5 }]);
  assert.equal(drawing.elements[1].text, "Default");
  for (const [style, decorated] of [
    ["text-decoration-line:none; text-decoration:OVERLINE", true],
    ["text-decoration:underline; text-decoration-line:none", false],
    ["text-decoration-line:underline; text-decoration:solid red", false],
    ["text-decoration-line:underline; text-decoration:none solid red", false],
    ["text-decoration:underline !important; text-decoration-line:none", true],
    ["text-decoration-line:none !important; text-decoration:underline", false],
    ["text-decoration-line:none !important; text-decoration:underline !important", true]
  ]) {
    const markup = wrap(`<text x="2" y="20" text-decoration="underline" style="${style}">Label</text>`), reported = [];
    chartForgeXDrawing(markup, { onDiagnostic: ({ code }) => reported.push(code) });
    assert.deepEqual(reported, decorated ? ["TEXT_DECORATION_IGNORED"] : [], style);
    if (decorated) assert.throws(() => chartForgeXDrawing(markup, { unsupported: "reject" }), /TEXT_DECORATION_IGNORED/);
    else assert.equal(chartForgeXDrawing(markup, { unsupported: "reject" }).elements[0].text, "Label");
  }
  const negativeCss = chartForgeXDrawing('<svg width="100" height="100" style="width:-5%"><rect width="30" height="20" style="x:-4px; width:-5px; height:-6px"/>' +
    '<circle cx="40" cy="40" r="10" style="r:-4px"/>' +
    '<text x="2 4" y="20" fill="none" stroke="none" textLength="40" style="letter-spacing:2px">Unpainted</text></svg>', { unsupported: "reject" });
  assert.equal(negativeCss.width, 75);
  assert.ok(negativeCss.elements.every(element => element.kind === "path"), "Unpainted text has no output");
  const commands = negativeCss.elements.flatMap(element => element.commands);
  assert.deepEqual(commands.slice(0, 2), [{ op: "move", x: -3, y: 0 }, { op: "line", x: 19.5, y: 0 }]);
  assert.ok(commands.some(command => command.op === "move" && command.x === 37.5 && command.y === 30), "Circle keeps its presentation radius");
  const transparent = chartForgeXDrawing(wrap(
    '<text x="2 4" y="20" fill="#0000" stroke="rgba(255,0,0,0)" textLength="40">Transparent</text>' +
    '<text x="2 4" y="40" fill="currentColor" style="color:rgb(0 255 0 / 0); letter-spacing:2px">Also transparent</text>'
  ), { unsupported: "reject" });
  assert.deepEqual(transparent.elements, []);
});

test("long sheets preserve repeated missing categories, per-series units and conflicting x captions", async () => {
  const series = [
    { id: "a", name: "First", unit: "s", points: [{ x: null, y: 2 }, { x: null, y: 3 }, { x: "A", xCaption: "Alpha", y: 4 }] },
    { id: "b", name: "Second", points: [{ x: "A", xCaption: "Region A", y: 500 }] }
  ];
  const input = capture(series, { kind: "category" }, { y: { title: "Duration", unit: "ms" } });
  const { cells } = await sheet(await exportChartForgeX(input, "xlsx"));
  const row = index => ["B", "C", "D", "E", "F"].map(column => cells.get(column + index).value);
  assert.deepEqual([2, 3, 4, 5, 6].map(row), [
    ["Series ID", "X", "X (display)", "Duration", "Unit"],
    ["a", null, null, 2, "s"], ["a", null, null, 3, "s"], ["a", "A", "Alpha", 4, "s"], ["b", "A", "Region A", 500, "ms"]
  ]);
  await assert.rejects(exportChartForgeX(input, "xlsx", { layout: "wide" }), /unique x values/);
  const conflictOnly = { ...input, series: [{ ...series[0], points: series[0].points.slice(2) }, series[1]] };
  await assert.rejects(exportChartForgeX(conflictOnly, "xlsx", { layout: "wide" }), /consistent x captions/);
  const general = { ...conflictOnly, y: { ...conflictOnly.y, format: "0.00" },
    series: [{ ...conflictOnly.series[0], format: "" }, conflictOnly.series[1]] };
  const generalCells = (await sheet(await exportChartForgeX(general, "xlsx"))).cells;
  assert.deepEqual([generalCells.get("E3").value, generalCells.get("E3").format, generalCells.get("E4").format], [4, undefined, "0.00"]);
  const singleUnit = await sheet(await exportChartForgeX({ ...input, series: [series[0]] }, "xlsx"));
  assert.equal(singleUnit.cells.get("E2").value, "Duration (s)");
  assert.equal(singleUnit.cells.has("F2"), false);
  const unresolvedCategories = { ...input, series: series.map((s, i) => ({ ...s, points: [{ x: null, y: i + 1 }] })) };
  const unresolvedRows = (await sheet(await exportChartForgeX(unresolvedCategories, "xlsx"))).cells;
  assert.deepEqual([3, 4].map(i => ["B", "C", "D"].map(column => unresolvedRows.get(column + i).value)),
    [["a", null, 1], ["b", null, 2]]);
  await assert.rejects(exportChartForgeX(unresolvedCategories, "xlsx", { layout: "wide" }), /missing x values/);
});

test("XLSX row limits reject a sparse wide projection before writing", async () => {
  const series = Array.from({ length: 100 }, (_, index) =>
    ({ id: String(index), name: "Series " + index, points: [{ x: index, y: index }] }));
  const limits = { maxRows: 2 };
  const input = capture(series, { kind: "number" });
  await assert.rejects(exportChartForgeX(input, "xlsx", { limits }), { code: "RESOURCE_LIMIT", message: /maxRows exceeded \(3 > 2\)/ });
  await assert.rejects(exportChartForgeX(input, "xlsx", { layout: "long", limits }), { code: "RESOURCE_LIMIT", message: /maxRows exceeded \(100 > 2\)/ });
});

const chartSvg = `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200" viewBox="0 0 800 400">
  <defs><clipPath id="plot" clipPathUnits="userSpaceOnUse"><rect x="40" y="20" width="720" height="340"/></clipPath>
    <linearGradient id="fade"><stop offset="0" style="stop-color: rgb(42, 120, 214); stop-opacity: 1"/></linearGradient></defs>
  <style>.mark { fill: red }</style>
  <rect width="800" height="400" style="fill: rgb(255, 255, 255)"/>
  <g clip-path="url(#plot)" transform="translate(0 0)">
    <path d="M40 300 L200 200 C300 100 400 100 500 150 Q600 200 700 120 A20 20 0 0 1 740 120 Z" fill="url(#fade)" stroke="#16181C" stroke-width="2"/>
    <line x1="40" y1="360" x2="760" y2="360" style="stroke: oklch(0.7 0.02 250); stroke-dasharray: 4 2; opacity: 0.5"/>
    <circle class="mark" cx="200" cy="200" r="4" fill="#2A78D6"/><circle cx="500" cy="150" r="4" fill="#2A78D6"/>
  </g>
  <text x="400" y="390" text-anchor="middle" font-size="24" fill="#4D525B">Week −1 → 2</text>
  <text transform="translate(20 200) rotate(-90)" text-anchor="middle" style="font-size: 20px; font-weight: 600; fill: color(srgb 0.1 0.1 0.1)">Sign-ins</text>
  <text x="60" y="40" font-size="20"><tspan x="60">First</tspan><tspan x="60" dy="1.2em">Second</tspan></text>
  <image href="data:image/png;base64,AA==" width="10" height="10"/>
</svg>`;

test("chart SVG becomes a vector drawing in points with clips, curves, turned text and diagnostics", () => {
  const diagnostics = [];
  const drawing = chartForgeXDrawing(chartSvg, { onDiagnostic: diagnostic => diagnostics.push(diagnostic.code) });
  assert.deepEqual([drawing.version, drawing.width, drawing.height, drawing.standardFonts], [1, 300, 150, true]);
  const [background, plot, label, axis, first, second] = drawing.elements;
  assert.deepEqual([background.kind, background.fill], ["path", "FFFFFF"]);
  assert.deepEqual(plot.clip, { x: 15, y: 7.5, width: 270, height: 127.5 });
  const [area, line, marks] = plot.elements;
  assert.deepEqual([area.fill, area.stroke, area.strokeWidth], ["2A78D6", "16181C", .75]);
  assert.deepEqual(area.commands.map(c => c.op), ["move", "line", "cubic", "cubic", "cubic", "cubic", "close"]);
  assert.deepEqual([area.commands.at(-2).x, area.commands.at(-2).y], [277.5, 45], "The half-circle arc ends at its endpoint");
  assert.deepEqual([line.dash, line.strokeWidth], [[1.5, .75], .375]);
  assert.match(line.stroke, /^[0-9A-F]{6}$/);
  assert.equal(marks.commands.filter(c => c.op === "move").length, 2, "Same-paint circles share one path element");
  assert.deepEqual(label, { kind: "text", text: "Week -1 ? 2", x: 150, y: 146.25, font: "regular", fontSize: 9, color: "4D525B", anchor: "middle" });
  assert.deepEqual([axis.text, axis.font, axis.rotation, axis.anchor, axis.x, axis.y, axis.color], ["Sign-ins", "bold", -90, "middle", 7.5, 75, "1A1A1A"]);
  assert.deepEqual([first.text, first.y, second.text, second.y], ["First", 15, "Second", 24]);
  assert.deepEqual(diagnostics, ["STYLESHEET_IGNORED", "GRADIENT_FLATTENED", "OPACITY_FLATTENED", "TEXT_SUBSTITUTED", "IMAGE_SKIPPED"]);
  assert.throws(() => chartForgeXDrawing(chartSvg, { unsupported: "reject" }), /STYLESHEET_IGNORED/);
});

test("path data, transforms and markup edge cases parse like SVG renderers", () => {
  const draw = body => chartForgeXDrawing(`<svg width="100" height="100">${body}</svg>`, { onDiagnostic: () => {} }).elements;
  // Compact arc flags: "a10 10 0 011 1" is large=0, sweep=1, x=1, y=1.
  const [arc] = draw(`<path d="M0 0a10 10 0 011 1" stroke="black"/>`);
  assert.equal(arc.commands.at(-1).op, "cubic");
  assert.deepEqual([arc.commands.at(-1).x, arc.commands.at(-1).y], [.75, .75]);
  const [truncated] = draw(`<path d="M10 10 L20 20 Z l5 0 D0 0" stroke="black"/>`);
  assert.deepEqual(truncated.commands.slice(-2), [{ op: "move", x: 7.5, y: 7.5 }, { op: "line", x: 11.25, y: 7.5 }]);
  for (const d of ["M0 0 L10 10 L,20 20 ?", "M0 0 L10 10,,20 20", "M0 0 L10 10,"]) {
    const markup = `<svg width="40" height="40"><path d="${d}" stroke="black"/></svg>`;
    assert.deepEqual(chartForgeXDrawing(markup).elements[0].commands, [{ op: "move", x: 0, y: 0 }, { op: "line", x: 7.5, y: 7.5 }]);
    assert.throws(() => chartForgeXDrawing(markup, { unsupported: "reject" }), /PATH_DATA_TRUNCATED/);
  }
  const [scaled] = draw(`<g transform="matrix(2 0 0 2 10 0) scale(.5)"><rect x="0" y="0" width="10" height="10" rx="2" fill="#000"/></g>`);
  assert.deepEqual(scaled.commands[0], { op: "move", x: 9, y: 0 });
  assert.equal(scaled.commands.filter(c => c.op === "cubic").length, 4);
  assert.equal(draw(`<g style="display: none"><rect width="10" height="10"/></g><rect width="10" height="10" fill="none"/>`).length, 0);
  assert.deepEqual(draw(`<!-- note --><text x="1" y="2" fill="currentColor" style="color: rgba(0,0,0,.5)">a &amp; b&#x21;</text>`)[0].color, "808080");
  assert.throws(() => chartForgeXDrawing(`<svg width="10" height="10"><g></svg>`), /does not match/);
  assert.throws(() => chartForgeXDrawing(`<html/>`), /<svg> root/);
  assert.throws(() => chartForgeXDrawing(`<!DOCTYPE svg [<!ENTITY x "y">]><svg width="1" height="1"/>`), /internal DTD/);
});

test("SVG conversion preserves symbol viewports, resolved paint and painter order", () => {
  const diagnostics = [];
  const result = chartForgeXDrawing(`<?export x > y?><svg width="100" height="100">
    <defs><symbol id="mark" viewBox="0 0 10 10"><rect width="100%" height="100%"/></symbol></defs>
    <use href="#mark" width="20" height="20" transform="translate(10)" style="transform: translate(20px)"/>
    <rect width="25" height="25" x="5" fill="white" stroke="black"/>
    <rect width="25" height="25" x="15" fill="white" stroke="black"/>
    <rect width="10" height="10" opacity="50%" style="fill: red !important; fill: green"/>
    <rect width="10" height="10" fill="rgb(255 0 0 / none)"/>
    <switch><text y="40">A<tspan visibility="hidden">Hidden</tspan><tspan>B</tspan></text><text y="40">Extra</text></switch>
    <text x="0" y="70">A<tspan x="20" font-weight="bold">B</tspan>C</text>
  </svg>`, { onDiagnostic: d => diagnostics.push(d.code) });
  assert.equal(result.elements.length, 7);
  assert.deepEqual(result.elements[0].clip, { x: 15, y: 0, width: 15, height: 15 });
  assert.deepEqual(result.elements[0].elements[0].commands[2], { op: "line", x: 30, y: 15 });
  assert.deepEqual(result.elements.slice(1, 3).map(path => [path.commands[0].x, path.fill, path.stroke]),
    [[3.75, "FFFFFF", "000000"], [11.25, "FFFFFF", "000000"]]);
  assert.equal(result.elements[3].fill, "FF8080");
  assert.equal(result.elements[4].text, "AB");
  assert.deepEqual(diagnostics, ["OPACITY_FLATTENED", "TEXT_POSITIONS_SIMPLIFIED", "TEXT_STYLE_MERGED"]);
});

test("SVG percentages use the active viewBox for geometry, clips and labels", () => {
  const drawing = chartForgeXDrawing(`<svg width="200" height="100" viewBox="0 0 100 50">
    <defs><clipPath id="half"><rect width="50%" height="50%"/></clipPath></defs>
    <g clip-path="url(#half)"><rect width="50%" height="50%"/></g>
    <circle cx="25%" cy="50%" r="10%" fill="blue"/>
    <svg x="50%" y="50%" width="50%" height="50%" viewBox="0 0 40 20">
      <text x="50%" y="50%">Label</text>
    </svg>
  </svg>`);
  const [group, circle, nested] = drawing.elements;
  assert.deepEqual(group.clip, { x: 0, y: 0, width: 75, height: 37.5 });
  assert.deepEqual(group.elements[0].commands[2], { op: "line", x: 75, y: 37.5 });
  assert.ok(Math.abs(circle.commands[0].x - (37.5 + Math.hypot(100, 50) / Math.SQRT2 * .15)) < 1e-9);
  assert.deepEqual(nested.clip, { x: 75, y: 37.5, width: 75, height: 37.5 });
  assert.deepEqual([nested.elements[0].x, nested.elements[0].y], [112.5, 56.25]);
});

test("SVG viewports resolve em dimensions against their own font size", () => {
  const drawing = chartForgeXDrawing(`<svg width="240" font-size="18" style="font-size:125%; width:10em; height:5em">
    <rect width="100%" height="100%"/>
    <svg x="1em" y="1em" width="4em" height="2em" font-size="150%"><rect width="100%" height="100%"/></svg>
  </svg>`, { unsupported: "reject" });
  assert.deepEqual([drawing.width, drawing.height], [150, 75]);
  assert.deepEqual(drawing.elements[0].commands[2], { op: "line", x: 150, y: 75 });
  assert.deepEqual(drawing.elements[1].clip, { x: 22.5, y: 22.5, width: 90, height: 45 });
});

test("SVG diagnoses text on a path only when the path has painted text", () => {
  const drawing = (textPath, options) => chartForgeXDrawing(`<svg width="120" height="40">
    <defs><path id="axis" d="M 10 20 L 110 20"/></defs><text>${textPath}</text>
  </svg>`, options);
  const visible = '<textPath href="#axis" visibility="hidden"><tspan visibility="visible">Visible</tspan></textPath>';
  const reported = [];
  drawing(visible, { onDiagnostic: ({ code }) => reported.push(code) });
  assert.deepEqual(reported, ["TEXT_PATH_IGNORED"]);
  assert.throws(() => drawing(visible, { unsupported: "reject" }), /TEXT_PATH_IGNORED/);
  const hidden = '<textPath href="#axis"><tspan visibility="hidden">Hidden</tspan>' +
    '<tspan display="none"><tspan visibility="visible">Not displayed</tspan></tspan>' +
    '<tspan fill="rgba(0,0,0,0)" stroke="none">Transparent</tspan></textPath>';
  assert.deepEqual(drawing(hidden, { unsupported: "reject" }).elements, []);
});

test("SVG text keeps visible segments and diagnoses advances and reflections it cannot paint", () => {
  const diagnostics = [];
  const drawing = chartForgeXDrawing(`<svg width="100" height="100">
    <text y="20" visibility="hidden"><tspan visibility="visible">Total</tspan></text>
    <text y="40">A<tspan x="25" visibility="hidden">B</tspan>C</text>
    <text y="50" style="transform:rotate(.25turn)">co\u00adoperate</text>
    <text y="60" transform="scale(-1,1)">Reflected</text>
  </svg>`, { onDiagnostic: diagnostic => diagnostics.push(diagnostic.code) });
  assert.deepEqual(drawing.elements.map(element => element.text), ["Total", "A", "C", "cooperate", "Reflected"]);
  assert.equal(drawing.elements[3].rotation, 90);
  assert.deepEqual(diagnostics, ["TEXT_POSITIONS_SIMPLIFIED", "TEXT_DISTORTED"]);
  const preserved = `<svg width="40" height="40" xml:space="preserve"><text>A<tspan visibility="hidden">   </tspan>B</text></svg>`;
  assert.throws(() => chartForgeXDrawing(preserved, { unsupported: "reject" }), /TEXT_POSITIONS_SIMPLIFIED/);
  const collapsed = `<svg width="40" height="40"><text>A<tspan visibility="hidden"> </tspan>B</text></svg>`;
  assert.throws(() => chartForgeXDrawing(collapsed, { unsupported: "reject" }), /TEXT_POSITIONS_SIMPLIFIED/);
  const mixedSpace = `<svg width="40" height="40"><text>A<tspan xml:space="preserve">   </tspan>B</text></svg>`;
  assert.throws(() => chartForgeXDrawing(mixedSpace, { unsupported: "reject" }), /TEXT_WHITESPACE_SIMPLIFIED/);
  const transformed = `<svg width="40" height="40"><text>A<tspan transform="translate(10)">B</tspan></text></svg>`;
  assert.throws(() => chartForgeXDrawing(transformed, { unsupported: "reject" }), /TEXT_TRANSFORM_IGNORED/);
  const origin = `<svg width="40" height="40"><text style="transform: rotate(45deg); transform-origin: center">Label</text></svg>`;
  assert.throws(() => chartForgeXDrawing(origin, { unsupported: "reject" }), /TRANSFORM_ORIGIN_IGNORED/);
  const localOrigin = `<svg width="40" height="40"><rect x="10" width="10" height="10"
    style="transform: scale(2); transform-origin: 0% 0%; transform-box: fill-box"/></svg>`;
  assert.throws(() => chartForgeXDrawing(localOrigin, { unsupported: "reject" }), /TRANSFORM_ORIGIN_IGNORED/);
  assert.throws(() => chartForgeXDrawing(localOrigin.replace("transform-origin: 0% 0%; ", ""), { unsupported: "reject" }), /TRANSFORM_ORIGIN_IGNORED/);
  const tail = `<svg width="40" height="40"><text x="20" text-anchor="end">A<tspan visibility="hidden">B</tspan></text></svg>`;
  assert.throws(() => chartForgeXDrawing(tail, { unsupported: "reject" }), /TEXT_POSITIONS_SIMPLIFIED/);
  assert.equal(chartForgeXDrawing(tail.replace('text-anchor="end"', ''), { unsupported: "reject" }).elements[0].text, "A");
  const tabs = `<svg width="40" height="40"><text>A&#9;B</text></svg>`;
  assert.equal(chartForgeXDrawing(tabs).elements[0].text, "A B");
});

test("SVG distinguishes inherited visible overflow from empty and off-canvas clips", () => {
  const svg = `<svg width="40" height="40" overflow="visible">
    <defs><clipPath id="empty"><rect width="0" height="10"/></clipPath><clipPath id="childless"/></defs>
    <svg width="10" height="10" overflow="inherit"><rect width="20" height="20"/></svg>
    <rect width="10" height="10" clip-path="url(#empty)"/>
    <rect width="10" height="10" clip-path="url(#childless)"/>
    <svg x="-2000000" width="2000010" height="10"><rect x="2000000" width="20" height="20"/></svg>
  </svg>`;
  const drawing = chartForgeXDrawing(svg, { unsupported: "reject" });
  assert.equal(drawing.elements.length, 2);
  const [visible, clipped] = drawing.elements;
  assert.equal(visible.kind, "path");
  assert.equal(visible.commands[2].x, 15);
  assert.deepEqual(clipped.clip, { x: 0, y: 0, width: 7.5, height: 7.5 });
  assert.equal(clipped.elements.length, 1);
});

test("SVG clips use displayed rectangular geometry with inline transforms", () => {
  const svg = `<svg width="40" height="40"><defs>
    <clipPath id="hidden"><rect width="10" height="10" style="display:none"/></clipPath>
    <clipPath id="visible" transform="translate(1)" style="transform:translate(2px)">
      <rect width="10" height="10" visibility="hidden"/>
      <rect width="10" height="10" transform="translate(3)" style="transform:translate(10px)"/>
    </clipPath>
  </defs>
  <rect width="40" height="40" clip-path="url(#hidden)"/>
  <rect width="40" height="40" clip-path="url(#visible)"/>
  </svg>`;
  const drawing = chartForgeXDrawing(svg, { unsupported: "reject" });
  assert.equal(drawing.elements.length, 1);
  assert.deepEqual(drawing.elements[0].clip, { x: 9, y: 0, width: 7.5, height: 7.5 });
  assert.throws(() => chartForgeXDrawing(svg.replace('style="transform:translate(10px)"', 'rx="2"'), { unsupported: "reject" }), /CLIP_IGNORED/);
  const rotated = `<svg width="40" height="40"><defs>
    <clipPath id="turned"><rect width="10" height="10" rx="0" ry="2"
      style="transform:rotate(180deg);transform-origin:5px 5px"/></clipPath>
    </defs><rect width="40" height="40" clip-path="url(#turned)"/></svg>`;
  const clip = chartForgeXDrawing(rotated, { unsupported: "reject" }).elements[0].clip;
  for (const key of ["x", "y", "width", "height"])
    assert.ok(Math.abs(clip[key] - (key === "width" || key === "height" ? 7.5 : 0)) < 1e-8);
});

test("unrepresentable SVG paint is diagnosed and valid odd dash patterns are preserved", () => {
  const diagnostics = [];
  const drawing = chartForgeXDrawing(`<svg width="40" height="40">
    <rect fill="oklab(0.5 1e103 0)" width="10" height="10"/>
    <line x2="10" stroke="black" stroke-dasharray="1 2 3 4 5 6 7 8 9"/>
  </svg>`, { onDiagnostic: diagnostic => diagnostics.push(diagnostic.code) });
  assert.deepEqual(diagnostics, ["COLOR_UNSUPPORTED"]);
  assert.deepEqual(drawing.elements.map(element => element.dash), [[.75, 1.5, 2.25, 3, 3.75, 4.5, 5.25, 6, 6.75]]);
});

test("SVG conversion applies drawing ceilings during reference expansion", async () => {
  const marks = `<svg width="40" height="40">
    <defs><circle id="mark" r="2"/></defs><use href="#mark"/><use href="#mark" x="10"/>
  </svg>`;
  const input = capture(weekly, undefined, { svg: marks });
  await assert.rejects(exportChartForgeX(input, "pdf", { pdf: { limits: { maxVectorCommands: 6 } } }),
    { code: "RESOURCE_LIMIT", message: /maxVectorCommands/ });
  assert.equal(chartForgeXDrawing(marks, { limits: { maxDrawingElements: 1, maxVectorCommands: 12 } }).elements.length, 1);
  const emptyClip = `<svg width="40" height="40"><rect width="10" height="10"/>
    <defs><clipPath id="clip"><rect width="10" height="10"/></clipPath></defs><g clip-path="url(#clip)"/>
  </svg>`;
  assert.equal(chartForgeXDrawing(emptyClip, { limits: { maxDrawingElements: 1 } }).elements.length, 1);
  const repeatedGradient = `<svg width="40" height="40">
    <defs><linearGradient id="paint"><stop style="stop-color:red;${" ".repeat(18000)}"/></linearGradient></defs>
    ${'<rect width="1" height="1" fill="url(#paint)"/>'.repeat(6)}
  </svg>`;
  assert.throws(() => chartForgeXDrawing(repeatedGradient, { limits: { maxDrawingElements: 12, maxVectorCommands: 30 } }),
    { code: "RESOURCE_LIMIT", message: /conversion work limit/ });
  const repeatedDash = `<svg width="40" height="40"><g stroke="black" stroke-dasharray="${"1 ".repeat(9000)}">
    ${'<line x2="5"/>'.repeat(6)}</g></svg>`;
  assert.throws(() => chartForgeXDrawing(repeatedDash, { limits: { maxDrawingElements: 12, maxVectorCommands: 30 } }),
    { code: "RESOURCE_LIMIT", message: /conversion work limit/ });
  const reusedClip = `<svg width="40" height="40"><defs><clipPath id="clip" transform="${"translate(0) ".repeat(1500)}">
    <rect width="5" height="5"/></clipPath></defs>
    ${'<rect width="5" height="5" clip-path="url(#clip)"/>'.repeat(6)}</svg>`;
  assert.throws(() => chartForgeXDrawing(reusedClip, { limits: { maxDrawingElements: 12, maxVectorCommands: 30 } }),
    { code: "RESOURCE_LIMIT", message: /conversion work limit/ });

  const refs = Array.from({ length: 12 }, (_, i) => `<g id="r${i + 1}"><use href="#r${i}"/><use href="#r${i}"/></g>`).join("");
  const emptyExpansion = `<svg width="40" height="40"><defs><g id="r0"/>${refs}</defs><use href="#r12"/></svg>`;
  assert.throws(() => chartForgeXDrawing(emptyExpansion, { limits: { maxDrawingElements: 1, maxVectorCommands: 12 } }),
    { code: "RESOURCE_LIMIT", message: /conversion work limit/ });
});

test("deep SVG clips produce a drawing that fits the PDF writer's group limit", async () => {
  const svg = `<svg width="40" height="40"><defs><clipPath id="clip"><rect width="10" height="10"/></clipPath></defs>
    ${'<g clip-path="url(#clip)">'.repeat(35)}<rect width="10" height="10"/>${"</g>".repeat(35)}</svg>`;
  const diagnostics = [];
  const pdf = await inspectPdf(await exportChartForgeX(capture(weekly, undefined, { svg }), "pdf", {
    onDiagnostic: diagnostic => diagnostics.push(diagnostic.code)
  }));
  assert.match(pdf.pages[0].content, /7\.5 7\.5 re W n/);
  assert.deepEqual(diagnostics, ["CLIP_DEPTH_IGNORED"]);
});

test("a ChartForgeX PDF carries the title, description and the chart as vector paths and text", async () => {
  const diagnostics = [];
  const pdf = await inspectPdf(await exportChartForgeX(capture(weekly, undefined, { svg: chartSvg, title: "Sign-ins → Weekly", description: "Weekly sign-ins − by method." }), "pdf",
    { pdf: { compression: false, tagged: { language: "en-US" } }, onDiagnostic: diagnostic => diagnostics.push(diagnostic.code) }));
  assert.equal(pdf.pages.length, 1);
  const content = pdf.pages[0].content;
  assert.match(pdf.text, /^Sign-ins \? Weekly\nWeekly sign-ins - by method\./);
  assert.match(pdf.text, /Week -1 \? 2/);
  assert.match(content, / c\n/); assert.match(content, / re W n\n/); assert.match(content, /\[1\.5 0\.75\] 0 d\n/);
  assert.match(content, /0 -1 -1 0 [\d.]+ [\d.]+ Tm/, "The y axis title stays vertical");
  assert.ok(!/\/XObject|\/Image/.test([...pdf.objects.values()].map(o => o.body).join("\n")), "The chart is vector, not an embedded image");
  assert.match([...pdf.objects.values()].map(o => o.body).join("\n"), /\/Title <feff005300690067006e002d0069006e0073002021920020005700650065006b006c0079>/);
  assert.match([...pdf.objects.values()].map(o => o.body).join("\n"), /\/Alt <feff/);
  assert.ok(diagnostics.includes("TEXT_SUBSTITUTED") && diagnostics.includes("IMAGE_SKIPPED"));
});

test("a blank PDF description uses the chart title as the figure alternative", async () => {
  const svg = '<svg width="40" height="40"><rect width="10" height="10"/></svg>';
  const pdf = await inspectPdf(await exportChartForgeX(capture(weekly, undefined, { svg, title: "Revenue", description: "   " }), "pdf",
    { pdf: { tagged: { language: "en-US" } } }));
  assert.match([...pdf.objects.values()].map(object => object.body).join("\n"), /\/Alt <feff0052006500760065006e00750065>/);
});

test("SVG strokes retain their miter limits and report unsupported paint order", async () => {
  const svg = `<svg width="40" height="40"><g stroke="black" fill="none">
    <polyline points="0,10 5,0 6,10"/>
    <polyline points="10,10 15,0 16,10" stroke-miterlimit="2"/>
  </g></svg>`;
  const pdf = await inspectPdf(await exportChartForgeX(capture(weekly, undefined, { svg }), "pdf", { pdf: { compression: false } }));
  assert.deepEqual([...pdf.pages[0].content.matchAll(/^(\d+) M$/gm)].map(match => match[1]), ["4", "2"]);
  const bevel = chartForgeXDrawing(`<svg width="40" height="40"><polyline stroke="black" stroke-miterlimit=".5" points="0,10 5,0 6,10"/></svg>`,
    { unsupported: "reject" });
  assert.equal(bevel.elements[0].lineJoin, "bevel");
  const strokeFirst = `<svg width="40" height="40"><rect width="10" height="10" fill="white" stroke="black" paint-order="stroke"/></svg>`;
  assert.throws(() => chartForgeXDrawing(strokeFirst, { unsupported: "reject" }), /PAINT_ORDER_IGNORED/);
  const inherited = `<svg width="40" height="40"><g paint-order="stroke">
    <rect width="10" height="10" fill="white" stroke="black" paint-order="unset"/>
  </g></svg>`;
  assert.throws(() => chartForgeXDrawing(inherited, { unsupported: "reject" }), /PAINT_ORDER_IGNORED/);
  assert.equal(chartForgeXDrawing(inherited.replace('paint-order="unset"', 'paint-order="normal"'), { unsupported: "reject" }).elements.length, 1);
});
