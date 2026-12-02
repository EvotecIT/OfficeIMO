import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { openXlsx } from "../dist/tabular-import/index.js";
import { ZipWriter } from "../dist/zip/index.js";

const spreadsheet = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const documentRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const packageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
const worksheet = (body, prefix = "") => `${prefix}<worksheet xmlns="${spreadsheet}">${body}</worksheet>`;
const relation = (id, type, target, external = false) =>
  `<Relationship Id="${id}" Type="${documentRelationships}/${type}" Target="${target}"${external ? ' TargetMode="External"' : ""}/>`;
const relationships = (...items) => `<Relationships xmlns="${packageRelationships}">${items.join("")}</Relationships>`;

/** Use independently authored XML parts. The ZIP writer supplies only the archive envelope. */
async function xlsxPackage(sheet, { date1904 = false, sheetRelation = relation("records", "worksheet", "../sheets/RESULTS.XML"),
  contentType = workbookType, defaultContentType, stylesTarget = "/parts/ArchiveStyles.xml", styles, sheetName = "Records &amp; totals" } = {}) {
  const zip = new ZipWriter(undefined, { compression: "store" });
  const parts = {
    "[Content_Types].xml": `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
      ${defaultContentType === undefined ? "" : `<Default Extension="xMl" ContentType="${defaultContentType}"/>`}
      ${contentType === null ? "" : `<Override PartName="/data/wb/Book.xml" ContentType="${contentType}"/>`}
      <Override PartName="/data/sheets/Results.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
      <Override PartName="/data/text/Dictionary.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
      <Override PartName="/parts/ArchiveStyles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
      </Types>`,
    "_rels/.rels": relationships(relation("document", "officeDocument", "data/wb/Book.xml")),
    "data/wb/Book.xml": `<s:workbook xmlns:s="${spreadsheet}" xmlns:relationship="${documentRelationships}">
      <s:workbookPr date1904="${date1904 ? "true" : "0"}"/>
      <s:sheets><s:sheet name="${sheetName}" sheetId="9" relationship:id="records" state="hidden"/></s:sheets>
      </s:workbook>`,
    "data/wb/_rels/Book.xml.rels": relationships(sheetRelation,
      relation("styles", "styles", stylesTarget), relation("strings", "sharedStrings", "../text/Dictionary.xml")),
    "data/text/Dictionary.xml": `<sst xmlns="${spreadsheet}"><si>
      <r><t xml:space="preserve">A &amp; </t></r><r><t>B</t></r><rPh sb="0" eb="1"><t>phonetic text</t></rPh>
      </si><si><t>literal _x005F_x0041_ and _x0042_</t></si>
      <si><r><t>Ref_x0</t></r><r><t>041_</t></r></si></sst>`,
    "parts/ArchiveStyles.xml": styles ?? `<styleSheet xmlns="${spreadsheet}"><numFmts count="7">
      <numFmt numFmtId="164" formatCode="&quot;day&quot; 0"/>
      <numFmt numFmtId="165" formatCode="yyyy-mm-dd &quot;local&quot; hh:mm"/>
      <numFmt numFmtId="166" formatCode="mmm"/><numFmt numFmtId="167" formatCode="mmmm"/>
      <numFmt numFmtId="168" formatCode="[h]:mm"/><numFmt numFmtId="169" formatCode="mm:ss"/>
      <numFmt numFmtId="170" formatCode="mmm hh:mm AM/PM"/>
      </numFmts><cellXfs count="9"><xf numFmtId="0"/><xf numFmtId="14"/>
      <xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/><xf numFmtId="167"/>
      <xf numFmtId="168"/><xf numFmtId="169"/><xf numFmtId="170"/></cellXfs></styleSheet>`,
    "data/sheets/Results.xml": sheet
  };
  for (const [name, content] of Object.entries(parts)) {
    await zip.add(name, typeof content === "string" ? new TextEncoder().encode(content) : content);
  }
  return zip.toBlob();
}

test("openXlsx lists worksheets and reads values from existing Excel and Apple Numbers files", async () => {
  const source = await readFile(new URL("../../OfficeIMO.TestAssets/Documents/BasicExcel.xlsx", import.meta.url));
  const workbook = await openXlsx(new Blob([source]));
  assert.deepEqual(workbook.sheets, [
    { id: "1", name: "Sheet1", visibility: "visible" }, { id: "2", name: "Sheet2", visibility: "visible" },
    { id: "4", name: "DifferentTest", visibility: "visible" }, { id: "3", name: "Sheet3", visibility: "visible" }
  ]);
  assert.deepEqual(await Array.fromAsync(workbook.rows("1")), [
    { rowNumber: 1, cells: [{ column: 1, value: "This is test" }] },
    { rowNumber: 2, cells: [{ column: 2, value: "Another Test" }] },
    { rowNumber: 3, cells: [{ column: 3, value: "Mmmm" }] }
  ]);
  assert.deepEqual(await Array.fromAsync(workbook.rows("2")), []);
  assert.deepEqual(await Array.fromAsync(workbook.rows("3")), [
    { rowNumber: 1, cells: [{ column: 1, value: "Another one" }] },
    { rowNumber: 3, cells: [{ column: 4, value: "Test" }] }
  ]);
  assert.throws(() => workbook.rows("unknown"), RangeError);

  const numbers = await readFile(new URL("../../OfficeIMO.TestAssets/Documents/IWorkCorpus/native-exports/everyday-v16/apple-inventory.xlsx", import.meta.url));
  const inventory = await openXlsx(numbers);
  assert.deepEqual(inventory.sheets.map(sheet => sheet.name), ["Inventory - Inputs", "Inventory - Totals"]);
  const matrix = rows => rows.map(row => row.cells.map(cell => cell.value));
  assert.deepEqual(matrix(await Array.fromAsync(inventory.rows("1"))), [
    ["Inputs", null, null], ["Item", "Count", "Unit cost"], ["Pens", 3, 2], ["Pads", 5, 4], ["Shelf A", null, null]
  ]);
  assert.deepEqual(matrix(await Array.fromAsync(inventory.rows("2"))), [
    ["Totals", null], ["Metric", "Result"], ["Items", 8], ["Value", 26]
  ]);
});

test("openXlsx opens a UTF-16 worksheet in a UTF-8 workbook package", async () => {
  const xml = worksheet('<sheetData><row r="2"><c r="B2" t="inlineStr"><is><t>Łódź &amp; 東京 🧪</t></is></c>' +
    '<c r="C2"><v>42.5</v></c></row></sheetData>', '\uFEFF<?xml version="1.0" encoding="UTF-16" standalone="yes"?>');
  const workbook = await openXlsx(await xlsxPackage(Buffer.from(xml, "utf16le")));
  assert.deepEqual(await Array.fromAsync(workbook.rows("9")), [{ rowNumber: 2, cells: [
    { column: 2, value: "Łódź & 東京 🧪" }, { column: 3, value: 42.5 }
  ] }]);
});

test("openXlsx resolves renamed parts and reads rich text, typed cells and saved formula values", async () => {
  const namePrefix = "A".repeat(24);
  const book = await openXlsx(await xlsxPackage(worksheet(`<sheetData><row r="8">
    <c r="A8" t="s"><v>0</v></c><c r="C8" t="s"><v>1</v></c>
    <c r="D8" t="inlineStr"><is><r><t>Inline</t></r><r><t xml:space="preserve"> text </t></r></is></c>
    <c r="E8" t="b"><v>1</v></c><c r="F8" s="2"><v>42.5</v></c>
    <c r="G8"><f>1+2</f><v>42</v></c><c r="H8" t="str"><f>&quot;different expression&quot;</f><v>saved text</v></c>
    <c r="I8"><f>40+2</f></c><c r="J8" t="e"><f>1/0</f><v>#DIV/0!</v></c>
    <c r="K8" t="d"><v>2026-12-02T03:04:05.321Z</v></c><c r="M8"/>
    <c r="N8" t="s"><v>2</v></c><c r="O8" t="inlineStr"><is><r><t>Ref_x0</t></r><r><t>041_</t></r></is></c>
    <c r="P8" t="d"><v>2026-12-02T03:04</v></c>
    </row><row r="10"><c r="B10"><v>-2.5e-2</v></c></row></sheetData>`), { sheetName: namePrefix + "_x005F_x0041_" }));
  assert.deepEqual(book.sheets, [{ id: "9", name: namePrefix + "_x0041_", visibility: "hidden" }]);
  const [first, second] = await Array.fromAsync(book.rows("9"));
  assert.equal(first.rowNumber, 8);
  assert.deepEqual(first.cells.map(cell => [cell.column, cell.value, cell.issue?.code]), [
    [1, "A & B", undefined], [3, "literal _x0041_ and B", undefined], [4, "Inline text ", undefined], [5, true, undefined],
    [6, 42.5, undefined], [7, 42, undefined], [8, "saved text", undefined], [9, null, "MISSING_FORMULA_CACHE"],
    [10, null, "EXCEL_ERROR"], [11, new Date("2026-12-02T03:04:05.321Z"), undefined], [13, null, undefined],
    [14, "Ref_x0041_", undefined], [15, "Ref_x0041_", undefined], [16, new Date("2026-12-02T03:04:00Z"), undefined]
  ]);
  assert.match(first.cells[8].issue.message, /#DIV\/0!/);
  assert.deepEqual(second, { rowNumber: 10, cells: [{ column: 2, value: -0.025 }] });
});

test("openXlsx decodes calendar styles in both date systems and identifies the fictitious leap day", async () => {
  const numbers = worksheet(`<sheetData><row r="1">
    <c r="A1" s="1"><v>59</v></c><c r="B1" s="1"><v>60.5</v></c><c r="C1" s="1"><v>61</v></c>
    <c r="D1" s="3"><v>1.25</v></c><c r="E1" s="4"><v>32</v></c><c r="F1" s="5"><v>33</v></c>
    <c r="G1" s="6"><v>2.25</v></c><c r="H1" s="7"><v>0.0625</v></c>
    <c r="I1" s="8"><v>32.25</v></c></row></sheetData>`);
  for (const [date1904, expected, issue] of [
    [false, ["1900-02-28T00:00:00.000Z", "1900-02-28T12:00:00.000Z", "1900-03-01T00:00:00.000Z",
      "1900-01-01T06:00:00.000Z", "1900-02-01T00:00:00.000Z", "1900-02-02T00:00:00.000Z"], "FICTITIOUS_DATE"],
    [true, ["1904-02-29T00:00:00.000Z", "1904-03-01T12:00:00.000Z", "1904-03-02T00:00:00.000Z",
      "1904-01-02T06:00:00.000Z", "1904-02-02T00:00:00.000Z", "1904-02-03T00:00:00.000Z"], undefined]
  ]) {
    const book = await openXlsx(await xlsxPackage(numbers, { date1904 }));
    const [row] = await Array.fromAsync(book.rows("9"));
    const monthAndTime = new Date(date1904 ? "1904-02-02T06:00:00Z" : "1900-02-01T06:00:00Z");
    assert.deepEqual(row.cells.map(cell => cell.value), [...expected.map(value => new Date(value)), 2.25, 0.0625, monthAndTime]);
    assert.deepEqual(row.cells.map(cell => cell.issue?.code), [undefined, issue, undefined, undefined, undefined, undefined, undefined, undefined, undefined]);
  }
});

test("openXlsx classifies a serial using the applicable section of its number format", async () => {
  const date = new Date("2023-03-15T00:00:00Z"), zero = new Date("1899-12-31T00:00:00Z");
  const cases = [
    ["yyyy-mm-dd;[Red]-0", [[45000, date], [-7, -7], [0, zero]]],
    ["yyyy-mm-dd;;", [[45000, date], [-7, -7], [0, 0]]],
    [String.raw`yyyy-mm-dd";"\;;[Red]-0;@"."`, [[45000, date], [-7, -7], [0, zero]]],
    ["[>=45000]yyyy-mm-dd;[>1]0;yyyy-mm-dd", [[45000, date], [100, 100], [0, zero]]],
    ["[>45000]0;[>=45000]yyyy-mm-dd", [[45000, date], [45001, 45001], [100, 100]]],
    ["[>=45000]yyyy-mm-dd;0", [[45000, date], [100, 100], [-7, -7]]],
    ["[>=45000]yyyy-mm-dd", [[45000, date], [100, 100], [0, 0]]],
    ["[$-ja-JP]ee", [[45000, date]]],
    ["[$-ja-JP]ge;0.00E+00;General", [[45000, date], [-7000, -7000], [0, 0]]],
  ];
  const declared = cases.map(([code], index) =>
    `<numFmt numFmtId="${164 + index}" formatCode="${code.replaceAll("<", "&lt;").replaceAll('"', "&quot;")}"/>`);
  const styleIds = cases.map((_, index) => `<xf numFmtId="${164 + index}"/>`);
  const styles = `<styleSheet xmlns="${spreadsheet}"><numFmts>${declared.join("")}</numFmts>` +
    `<cellXfs><xf numFmtId="0"/>${styleIds.join("")}</cellXfs></styleSheet>`;
  const sheetRows = cases.map(([, values], index) =>
    `<row>${values.map(([value]) => `<c s="${index + 1}"><v>${value}</v></c>`).join("")}</row>`);
  const book = await openXlsx(await xlsxPackage(worksheet(`<sheetData>${sheetRows.join("")}</sheetData>`), { styles }));
  const rows = await Array.fromAsync(book.rows("9"));
  for (const [index, [code, values]] of cases.entries())
    assert.deepEqual(rows[index].cells.map(cell => [cell.value, cell.issue]), values.map(([, expected]) => [expected, undefined]), code);
});

test("worksheet text limits include decoded text in cells that import as issues", async () => {
  const source = await xlsxPackage(worksheet(
    `<sheetData><row><c t="inlineStr"><is><t>${"_x0008_".repeat(65)}</t></is></c></row></sheetData>`));
  const book = await openXlsx(source, { limits: { maxTextCharacters: 65 } });
  const [row] = await Array.fromAsync(book.rows("9"));
  assert.equal(row.cells[0].issue.code, "INVALID_CELL_VALUE");
  const limited = await openXlsx(source, { limits: { maxTextCharacters: 64 } });
  await assert.rejects(Array.fromAsync(limited.rows("9")), { code: "RESOURCE_LIMIT", message: /maxTextCharacters/ });
});

test("openXlsx rejects external, escaping and non-XLSX workbook package targets", async () => {
  const empty = worksheet("<sheetData/>");
  const external = relation("records", "worksheet", "https://example.invalid/sheet.xml", true);
  await assert.rejects(openXlsx(await xlsxPackage(empty, { sheetRelation: external })), /internal package part/);
  const escaping = relation("records", "worksheet", "../../../sheet.xml");
  await assert.rejects(openXlsx(await xlsxPackage(empty, { sheetRelation: escaping })), /escapes the package/);
  const macroType = "application/vnd.ms-excel.sheet.macroEnabled.main+xml";
  await assert.rejects(openXlsx(await xlsxPackage(empty, { contentType: macroType })), /ordinary XLSX workbook/);
});

test("openXlsx uses case-insensitive extension defaults only when the workbook has no override", async () => {
  const sheet = worksheet('<sheetData><row r="1"><c r="A1"><v>3</v></c></row></sheetData>');
  const fallback = await openXlsx(await xlsxPackage(sheet, { contentType: null, defaultContentType: workbookType }));
  assert.deepEqual(await Array.fromAsync(fallback.rows("9")), [{ rowNumber: 1, cells: [{ column: 1, value: 3 }] }]);
  const override = await openXlsx(await xlsxPackage(sheet, { defaultContentType: "application/xml" }));
  assert.equal(override.sheets[0].id, "9");
  await assert.rejects(openXlsx(await xlsxPackage(sheet, { contentType: "application/xml", defaultContentType: workbookType })), /ordinary XLSX workbook/);
  await assert.rejects(openXlsx(await xlsxPackage(sheet, { contentType: null, defaultContentType: "application/xml" })), /ordinary XLSX workbook/);
  await assert.rejects(openXlsx(await xlsxPackage(sheet, { contentType: null })), /Missing XLSX workbook content type/);
});

test("openXlsx rejects missing worksheet and declared styles parts before exposing worksheet metadata", async () => {
  const empty = worksheet("<sheetData/>");
  const missingSheet = relation("records", "worksheet", "../sheets/MISSING.XML");
  await assert.rejects(openXlsx(await xlsxPackage(empty, { sheetRelation: missingSheet })), /Missing XLSX part \/data\/sheets\/MISSING\.XML/);
  await assert.rejects(openXlsx(await xlsxPackage(empty, { stylesTarget: "/parts/Missing.xml" })), /Missing XLSX part \/parts\/Missing\.xml/);
});

test("worksheet reading bounds actual rows and coordinates without expanding declared dimensions", async () => {
  const source = await xlsxPackage(worksheet('<dimension ref="A1:XFD1048576"/><sheetData><row r="1048576" spans="1:16384">' +
    '<c r="A1048576"><v>7</v></c></row></sheetData>'));
  const book = await openXlsx(source, { limits: { maxRows: 1, maxColumns: 1, maxCells: 1 } });
  assert.deepEqual(await Array.fromAsync(book.rows("9")), [{ rowNumber: 1048576, cells: [{ column: 1, value: 7 }] }]);
  for (const limit of ["maxRows", "maxColumns", "maxCells"]) {
    const limited = await openXlsx(source, { limits: { [limit]: 0 } });
    await assert.rejects(Array.fromAsync(limited.rows("9")), { code: "RESOURCE_LIMIT", message: new RegExp(limit) });
  }

  const misplaced = await openXlsx(await xlsxPackage(worksheet('<sheetData><row r="5"><c r="A4"/></row></sheetData>')));
  await assert.rejects(Array.fromAsync(misplaced.rows("9")), /misplaced XLSX cell coordinate/);
  const declaration = await openXlsx(await xlsxPackage(worksheet("<sheetData/>", "<!DOCTYPE worksheet []>")));
  await assert.rejects(Array.fromAsync(declaration.rows("9")), { code: "INVALID_XML", message: /DTD/ });
});

test("an aborted worksheet iterator leaves the open XLSX workbook reusable", async () => {
  const book = await openXlsx(await xlsxPackage(worksheet('<sheetData><row r="1"><c r="A1"><v>1</v></c></row>' +
    '<row r="2"><c r="A2"><v>2</v></c></row></sheetData>')));
  const controller = new AbortController(), reason = new Error("cancel selected worksheet");
  const reader = book.rows("9", { signal: controller.signal })[Symbol.asyncIterator]();
  assert.equal((await reader.next()).value.rowNumber, 1);
  controller.abort(reason);
  await assert.rejects(reader.next(), error => error === reason);
  assert.deepEqual((await Array.fromAsync(book.rows("9"))).map(row => row.cells[0].value), [1, 2]);
});
