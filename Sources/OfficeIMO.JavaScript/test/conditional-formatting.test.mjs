import test from "node:test";
import assert from "node:assert/strict";
import { Workbook } from "../dist/xlsx/index.js";
import { StyleRegistry } from "../dist/xlsx/styles.js";
import { ConditionalFormats, prepareConditionalFormats } from "../dist/xlsx/conditional-formatting.js";
import { readZip } from "./zip-reader.mjs";

const columns = [{ header: "Name", key: "name", groups: ["Report"] }, { header: "Amount", key: "amount", type: "number", format: "0.00", groups: ["Report"] }];
const highlight = { type: "cellIs", range: { column: "amount" }, operator: "lessThan", value: 0, style: { fill: { color: "FFC7CE" } } };

test("live rules resolve final data ranges without changing typed values or report layout", async () => {
  for (const streamed of [false, true]) {
    const chunks = [], book = new Workbook({ compression: "store", ...(streamed ? { sink: { write(bytes) { chunks.push(bytes.slice()); } } } : {}) });
    const rules = [structuredClone(highlight), { type: "expression", range: { column: 1, through: 2 }, formula: '=$B4<0', style: { font: { bold: false, color: "9C0006" } }, stopIfTrue: true },
      { type: "colorScale", range: { column: 2 }, stops: [{ threshold: { type: "min" }, color: "F8696B" }, { threshold: { type: "percentile", value: 50 }, color: "FFEB84" }, { threshold: { type: "max" }, color: "63BE7B" }] },
      { type: "dataBar", range: "B4:B5", color: "638EC6", showValue: false }];
    const sheet = book.addWorksheet("Live", { columns, title: { text: "Report" }, table: {}, freezeHeader: true, footer: { totals: { amount: "sum" } }, print: { repeatHeaders: true }, conditionalFormats: rules });
    rules[0].style.fill.color = "000000"; rules[0].range.column = "name"; rules[1].formula = '1=0'; rules[2].stops[1].threshold.value = 99;
    await sheet.addRows([["negative", -12.5]]); await sheet.addRows([["positive", 5]]);
    let blob; if (streamed) { await sheet.close(); await book.finish(); blob = new Blob(chunks); } else blob = await book.toBlob();
    const zip = await readZip(blob), xml = zip.get("xl/worksheets/sheet1.xml").content, styles = zip.get("xl/styles.xml").content;
    assert.match(xml, /sqref="B4:B5"><cfRule type="cellIs" priority="1" dxfId="0" operator="lessThan"><formula>0<\/formula>/);
    assert.match(xml, /sqref="A4:B5"><cfRule type="expression" priority="2" dxfId="1" stopIfTrue="1"><formula>\$B4&lt;0<\/formula>/);
    assert.match(xml, /<cfvo type="percentile" val="50"\/>/); assert.match(xml, /<dataBar showValue="0">/);
    assert.match(xml, /r="B4"[^>]*><v>-12.5<\/v>/); assert.match(xml, /r="B5"[^>]*><v>5<\/v>/);
    assert.match(zip.get("xl/tables/table1.xml").content, /ref="A3:B6"/);
    assert.match(styles, /<dxfs count="2">/); assert.match(styles, /<b val="0"\/>/); assert.match(styles, /FFFFC7CE/);
    assert.match(styles, /<fgColor rgb="FFFFC7CE"\/><bgColor rgb="FFFFC7CE"\/>/);
    assert.doesNotMatch(styles, /FF000000/); assert.ok(xml.indexOf("</mergeCells>") < xml.indexOf("<conditionalFormatting"));
  }
});

test("differential styles are minimal and cached across worksheets and input property order", async () => {
  const book = new Workbook({ limits: { maxDifferentialStyles: 1, maxConditionalFormats: 3 } });
  for (let i = 0; i < 3; i++) {
    const style = i % 2 ? { numberFormat: '"_x0041_"0.0', font: { color: "#123456", italic: false }, border: { bottom: { color: "abcdef", style: "thin" } } } :
      { border: { bottom: { style: "thin", color: "FFABCDEF" } }, font: { italic: false, color: "FF123456" }, numberFormat: '"_x0041_"0.0' };
    await book.addWorksheet("Sheet" + i, { columns: [{ header: "Value", format: "0.00" }], conditionalFormats: [{ ...highlight, range: "A2", style }] }).addRows([[12.5]]);
  }
  const zip = await readZip(await book.toBlob()), styles = zip.get("xl/styles.xml").content;
  assert.match(styles, /<dxfs count="1">/); const dxf = /<dxf>(.*?)<\/dxf>/.exec(styles)[1];
  assert.match(dxf, /<i val="0"\/>/); assert.match(dxf, /_x005F_x0041_/);
  assert.doesNotMatch(dxf, /<sz|<name|<left|<right|<top|<fill/);
  for (let i = 1; i <= 3; i++) assert.match(zip.get(`xl/worksheets/sheet${i}.xml`).content, /dxfId="0"/);
});

test("conditional metadata rejects unsupported or invalid contracts before sheet-name registration", async () => {
  const invalid = [
    { ...highlight, range: "B2:A2" }, { ...highlight, range: "C2" }, { ...highlight, range: { column: "missing" } },
    { ...highlight, range: { column: 0 } }, { ...highlight, value: NaN }, { ...highlight, operator: "between", values: [2, 1], value: undefined },
    { ...highlight, style: { font: { name: "Calibri" } } }, { ...highlight, style: { font: { bold: "yes" } } }, { ...highlight, style: {} },
    { ...highlight, style: { fill: { color: "blue" } } }, { ...highlight, stopIfTrue: 1 }, { ...highlight, type: "iconSet" },
    { type: "expression", range: "A1", formula: "=", style: highlight.style },
    { type: "expression", range: "A1", formula: 'A1="bad\u0001"', style: highlight.style },
    { type: "expression", range: "A1", formula: "1".repeat(8193), style: highlight.style },
    { type: "dataBar", range: "B2", color: "123456", stopIfTrue: true },
    { type: "dataBar", range: "B2", color: "123456", minimum: { type: "max" } },
    { type: "colorScale", range: "B2", stops: [{ threshold: { type: "percent", value: -1 }, color: "123456" }, { threshold: { type: "max" }, color: "abcdef" }] }
  ];
  for (const rule of invalid) {
    const book = new Workbook(); assert.throws(() => book.addWorksheet("Recover", { columns, conditionalFormats: [rule] }));
    assert.equal(book.addWorksheet("Recover", { columns }).name, "Recover");
  }
  const limited = new Workbook({ limits: { maxConditionalFormats: 1, maxDifferentialStyles: 1 } });
  assert.throws(() => limited.addWorksheet("Recover", { columns, conditionalFormats: [highlight, highlight] }), { code: "RESOURCE_LIMIT" });
  assert.throws(() => limited.addWorksheet("Recover", { columns, conditionalFormats: [highlight, { ...highlight, style: { font: { bold: true } } }] }), { code: "RESOURCE_LIMIT" });
  limited.addWorksheet("Recover", { columns, conditionalFormats: [highlight] });
  assert.throws(() => limited.addWorksheet("Overflow", { columns, conditionalFormats: [highlight] }), { code: "RESOURCE_LIMIT" });
  const styles = new Workbook({ limits: { maxDifferentialStyles: 1 } });
  assert.throws(() => styles.addWorksheet("Recover", { columns, conditionalFormats: [highlight, { ...highlight, style: { font: { bold: true } } }] }), { code: "RESOURCE_LIMIT" });
  assert.equal(styles.addWorksheet("Recover", { columns, conditionalFormats: [highlight] }).name, "Recover");
});

test("empty data-only rules do not color report headings or totals; literal ranges keep bounds", async () => {
  const empty = new Workbook(); await empty.addWorksheet("Empty", { columns, title: { text: "Empty" }, footer: { totals: { amount: "sum" } }, conditionalFormats: [highlight] }).addRows([]);
  const xml = (await readZip(await empty.toBlob())).get("xl/worksheets/sheet1.xml").content;
  assert.doesNotMatch(xml, /<conditionalFormatting/);
  for (const streamed of [false, true]) {
    const book = new Workbook({ ...(streamed ? { sink: { write() {} } } : {}) });
    const sheet = book.addWorksheet("Bounds", { columns, conditionalFormats: [{ ...highlight, range: "B99" }] }); await sheet.addRows([["one", 1]]);
    let original; try { await sheet.close(); } catch (error) { original = error; }
    assert.match(String(original), /exported rows/); await assert.rejects(book.finish(), error => error === original);
  }
});

test("rejected worksheets release names, conditional capacity and hyperlink reservations", async () => {
  const failures = [
    { table: { name: "bad table" } }, { table: { name: "Existing" } }, { table: { style: "unknown" } },
    { hyperlinks: [{ cell: "A2", target: "https://example.com" }, { cell: "B2", target: "https://example.com" }] },
    { columns: [{ header: "Name" }, { header: "Amount", format: "\u0001" }] }
  ];
  for (const failure of failures) {
    const book = new Workbook({ invalidCharacterPolicy: "reject", limits: { maxDifferentialStyles: 1, maxConditionalFormats: 1, maxHyperlinks: 1 } });
    book.addWorksheet("Existing", { columns, table: { name: "Existing" } });
    assert.throws(() => book.addWorksheet("Recover", { columns, conditionalFormats: [highlight], ...failure }));
    assert.throws(() => book.addWorksheet(17, { columns, conditionalFormats: [highlight] }));
    const sheet = book.addWorksheet("Recover", { columns, conditionalFormats: [{ ...highlight, style: { fill: { color: "123456" } } }], hyperlinks: [{ cell: "A2", target: "https://example.com" }] });
    assert.equal(sheet.name, "Recover"); await sheet.addRows([["ok", 1]]);
    const zip = await readZip(await book.toBlob()), styles = zip.get("xl/styles.xml").content;
    assert.match(styles, /<dxfs count="1">/); assert.doesNotMatch(styles, /FFFFC7CE/);
    assert.match(zip.get("xl/worksheets/sheet2.xml").content, /priority="1" dxfId="0"/);
  }
  const book = new Workbook({ limits: { maxDifferentialStyles: 0, maxHyperlinks: 1 } });
  assert.throws(() => book.addWorksheet("Recover", { columns, conditionalFormats: [highlight], hyperlinks: [{ cell: "A2", target: "https://example.com" }] }), { code: "RESOURCE_LIMIT" });
  assert.equal(book.addWorksheet("Recover", { columns, hyperlinks: [{ cell: "A2", target: "https://example.com" }] }).name, "Recover");
  const bounded = new Workbook({ limits: { maxDifferentialStyles: 0, maxStyles: 3 } });
  assert.throws(() => bounded.addWorksheet("Recover", { title: { text: "Rejected" }, columns: [{ header: "Value", format: "0.00" }], conditionalFormats: [{ ...highlight, range: "A2" }] }), { code: "RESOURCE_LIMIT" });
  assert.equal(bounded.addWorksheet("Recover", { columns: [{ header: "Value", format: "0.000" }] }).name, "Recover");
  const styles = new StyleRegistry();
  for (let i = 0; i < 65371; i++) styles.addNumberFormat('"' + i + '"0');
  assert.throws(() => styles.addDifferentials([{ numberFormat: '"first"0' }, { numberFormat: '"second"0' }]), /Too many number formats/);
  assert.doesNotMatch(styles.toXml(), /<dxfs/);
  assert.equal(styles.addDifferentials([{ numberFormat: '"remaining"0' }])[0], 0);
});

test("literal formulas and thresholds escape XML while preserving formula semantics", async () => {
  const book = new Workbook(), formula = 'AND(A2="_x0041_ Łódź 🧪",B2<5)';
  await book.addWorksheet("Formula", { columns, conditionalFormats: [
    { type: "expression", range: "A2:B2", formula, style: highlight.style },
    { type: "dataBar", range: "B2", color: "638EC6", minimum: { type: "number", value: 0 }, maximum: { type: "formula", value: '=IF(A2="_x0041_ Łódź 🧪\t\r\n",100,200)' } },
    { type: "colorScale", range: "B2", stops: [{ threshold: { type: "min" }, color: "FF0000" }, { threshold: { type: "formula", value: "='Rate_x0041_'!B2" }, color: "00FF00" }] },
    { type: "cellIs", range: "B2", operator: "between", values: [-1, 1], style: highlight.style }
  ] }).addRows([["_x0041_ Łódź 🧪", 0.5]]);
  const xml = (await readZip(await book.toBlob())).get("xl/worksheets/sheet1.xml").content;
  // Excel decodes _x0041_ in a rule's formula, so the underscore carries its own escape.
  assert.match(xml, /AND\(A2=&quot;_x005F_x0041_ Łódź 🧪&quot;,B2&lt;5\)/);
  assert.match(xml, /type="formula" val="IF\(A2=&quot;_x005F_x0041_ Łódź 🧪_x0009__x000D__x000A_&quot;,100,200\)"/);
  assert.match(xml, /type="formula" val="&apos;Rate_x005F_x0041_&apos;!B2"/);
  assert.match(xml, /<formula>-1<\/formula><formula>1<\/formula>/);
});

test("live text equality uses final grouped data ranges and quoted literals alongside numeric rules", async () => {
  const hostile = '=IF(A1="</formula><evil>&",1,0) _x0041_ Łódź 🧪';
  for (const streamed of [false, true]) {
    const chunks = [], book = new Workbook({ compression: "store", invalidCharacterPolicy: "strip",
      ...(streamed ? { sink: { write(bytes) { chunks.push(bytes.slice()); } } } : {}) });
    const sheet = book.addWorksheet("Status", { columns: [{ header: "Status", key: "status", groups: ["Assessment", "Health"] },
      { header: "Amount", key: "amount", type: "number", groups: ["Assessment", "Health"] }],
      title: { text: "Service review" }, footer: { values: ["End"], totals: { amount: "sum" } }, conditionalFormats: [
        { type: "cellIs", range: { column: "status" }, operator: "equal", value: "Offline", style: { fill: { color: "FF0000" } } },
        { type: "cellIs", range: { column: "status" }, operator: "notEqual", value: hostile, style: { font: { bold: true } } },
        { type: "cellIs", range: { column: "amount" }, operator: "greaterThan", value: 10, style: { font: { color: "008000" } } }
      ] });
    await sheet.addRows([["Offline", 5]]); await sheet.addRows([[hostile, 12.5]]);
    let blob; if (streamed) { await book.finish(); blob = new Blob(chunks); } else blob = await book.toBlob();
    const xml = (await readZip(blob)).get("xl/worksheets/sheet1.xml").content;
    assert.match(xml, /sqref="A5:A6"><cfRule[^>]*operator="equal"><formula>&quot;Offline&quot;<\/formula>/);
    const literal = '&quot;=IF(A1=&quot;&quot;&lt;/formula&gt;&lt;evil&gt;&amp;&quot;&quot;,1,0) _x005F_x0041_ Łódź 🧪&quot;';
    assert.ok(xml.includes('operator="notEqual"><formula>' + literal + '</formula>'));
    assert.match(xml, /sqref="B5:B6"><cfRule[^>]*operator="greaterThan"><formula>10<\/formula>/);
    assert.match(xml, /r="B6"[^>]*><v>12.5<\/v>/);
    assert.doesNotMatch(xml, /<evil>/);
  }
});

test("text comparisons reject other operators, XML changes and encoded formulas above the Excel ceiling", async () => {
  const base = { type: "cellIs", range: { column: "status" }, operator: "equal", value: "Offline", style: { font: { bold: true } } };
  const columns = [{ header: "Status", key: "status" }];
  for (const patch of [
    ...["lessThan", "greaterThan", "lessThanOrEqual", "greaterThanOrEqual"].map(operator => ({ operator })),
    { value: "\u0001" }, { value: "\ud800" }, { value: "x".repeat(8191) }, { value: '"'.repeat(4096) },
    { operator: "between", values: ["A", "Z"], value: undefined },
    { operator: "notBetween", values: ["A", "Z"], value: undefined }
  ]) {
    const book = new Workbook({ invalidCharacterPolicy: "strip", limits: { maxConditionalFormats: 1, maxDifferentialStyles: 1 } });
    const rule = { ...base, ...patch };
    if ("values" in patch) delete rule.value;
    assert.throws(() => book.addWorksheet("Recover", { columns, conditionalFormats: [rule] }));
    assert.equal(book.addWorksheet("Recover", { columns, conditionalFormats: [base] }).name, "Recover");
    await book.finish();
  }
  const edge = new Workbook();
  await edge.addWorksheet("Bound", { columns, conditionalFormats: [{ ...base, value: '"'.repeat(4095) }, { ...base, operator: "notEqual", value: "" }] }).addRows([["value"]]);
  const xml = (await readZip(await edge.toBlob())).get("xl/worksheets/sheet1.xml").content;
  assert.match(xml, /operator="notEqual"><formula>&quot;&quot;<\/formula>/);
});

test("solid data bars write matching plain and Excel 2010 forms, and a style-less rule only stops", async () => {
  const book = new Workbook(), bar = { type: "dataBar", range: { column: "amount" }, color: "9DC3E6", minimum: { type: "number", value: 0 }, maximum: { type: "formula", value: "MAX($B$2:$B$3)&\"\"" }, gradient: false, minimumLength: 0, maximumLength: 100, showValue: false };
  await book.addWorksheet("Bars", { columns, table: {}, conditionalFormats: [{ type: "expression", range: { column: "amount" }, formula: "$B3<0", stopIfTrue: true }, bar] }).addRows([["a", 1], ["b", 2]]);
  const xml = (await readZip(await book.toBlob())).get("xl/worksheets/sheet1.xml").content;
  assert.match(xml, /<cfRule type="expression" priority="1" stopIfTrue="1"><formula>\$B3&lt;0<\/formula><\/cfRule>/);
  const plain = /<cfRule type="dataBar" priority="2"><dataBar showValue="0">.*?<x14:id>(\{[^}]+\})<\/x14:id>/.exec(xml);
  const extended = /<x14:cfRule type="dataBar" id="(\{[^}]+\})"><x14:dataBar minLength="0" maxLength="100" showValue="0" gradient="0" [^>]*>(.*?)<\/x14:dataBar><\/x14:cfRule><xm:sqref>(.*?)<\/xm:sqref>/.exec(xml);
  assert.equal(extended[1], plain[1]); assert.equal(extended[3], "B3:B4");
  assert.match(extended[2], /<xm:f>0<\/xm:f>.*type="formula"><xm:f>MAX\(\$B\$2:\$B\$3\)&amp;&quot;&quot;<\/xm:f>/);
  assert.ok(xml.indexOf("<tableParts") < xml.indexOf('uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"'), "The worksheet's extension list comes last");
  for (const change of [{ minimumLength: 50, maximumLength: 50 }, { maximumLength: 101 }, { gradient: 1 }, { minimumLength: .5 }])
    assert.throws(() => new Workbook().addWorksheet("Invalid", { columns, conditionalFormats: [{ ...bar, ...change }] }), /Data bar|gradient/);
  assert.throws(() => new Workbook().addWorksheet("Invalid", { columns, conditionalFormats: [{ type: "expression", range: "A1", formula: "TRUE" }] }), /stopIfTrue: true/);
});

test("extended data bars reject relative references in threshold formulas", () => {
  const add = (value, more = { gradient: false }) => new Workbook().addWorksheet("Bars", { columns, conditionalFormats: [{ type: "dataBar", range: { column: "amount" }, color: "9DC3E6", minimum: { type: "number", value: 0 }, maximum: { type: "formula", value }, ...more }] });
  for (const value of ["$B2", "B$2", "=B2", "MAX(B:B)", "MAX($B:B)", "MAX(2:3)", "MAX($B$2:$B3)", "'Rates B$1'!$B2", "Rates!B$2"]) {
    assert.throws(() => add(value), /absolute references/, value);
    assert.throws(() => add(value, { maximumLength: 100 }), /absolute references/, value);
    assert.doesNotThrow(() => add(value, {}), value);
  }
  for (const value of ["$B$2", "MAX($B$2:$B$3)", "MAX($B:$B)", "MAX($2:$3)", "'Rates B2'!$B$2", 'LEN("B2")', "LOG10(1000)", "Target2026", "Tax_2+1"]) assert.doesNotThrow(() => add(value), value);
});

test("rules over many separate detail runs continue in further blocks unless they read the whole range", () => {
  const runs = Array.from({ length: 5000 }, (_, index) => ({ firstRow: index * 3 + 2, lastRow: index * 3 + 3 })), scale = (...types) => ({ type: "colorScale", range: { column: 2 },
    stops: types.map((type, index) => ({ threshold: type === "number" ? { type, value: index } : { type }, color: "FFFFFF" })) });
  const write = rules => [...new ConditionalFormats(prepareConditionalFormats(rules, columns, "strip"), new StyleRegistry()).xml(1, 15000, 15001, runs)];
  const blocks = write([highlight, scale("number", "number")]);
  assert.deepEqual(blocks.map(block => Number(/priority="(\d+)"/.exec(block)[1])), blocks.map((_, index) => index + 1));
  for (const type of ["cellIs", "colorScale"]) {
    const references = blocks.filter(block => block.includes('type="' + type + '"')).map(block => /sqref="([^"]+)"/.exec(block)[1]);
    assert.ok(references.length > 1 && references.every(reference => reference.length <= 32767));
    assert.deepEqual(references.join(" ").split(" "), runs.map(run => "B" + run.firstRow + ":B" + run.lastRow));
  }
  assert.throws(() => write([scale("min", "max")]), { code: "RESOURCE_LIMIT" });
  // A relative row counts from its block's first cell, so only formulas without one may continue.
  const expression = formula => ({ type: "expression", range: { column: 2 }, formula, stopIfTrue: true });
  for (const formula of ["$B3>0", "B3>0", "SUM($B$3:$B3)>9", "SUM(3:4)>1"]) assert.throws(() => write([expression(formula)]), { code: "RESOURCE_LIMIT" }, formula);
  for (const formula of ["INDEX($B:$B,ROW())>0", "$B$3>LOG10(5)", '"B3"=INDEX($B:$B,ROW())', "B$3>1.5"]) assert.ok(write([expression(formula)]).length > 1, formula);
  const threshold = { ...scale("number", "number"), stops: [{ threshold: { type: "number", value: 0 }, color: "FFFFFF" }, { threshold: { type: "formula", value: "$B3" }, color: "000000" }] };
  assert.throws(() => write([threshold]), { code: "RESOURCE_LIMIT" });
});
