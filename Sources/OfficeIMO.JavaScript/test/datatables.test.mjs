import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { ExportCell } from "../dist/core/index.js";
import { createDataTablesExport, exportDataTable, writeDataTableTo, registerDataTablesButtons } from "../dist/integrations/datatables/index.js";
import { readZip } from "./zip-reader.mjs";
import { inspectPdf } from "./pdf-reader.mjs";
async function collect(source) { const rows = []; for await (const row of source) rows.push(row); return rows; }

test("DataTables rejects workbook-local style IDs before reading the source or destination", async () => {
  const { host, table } = fixture();
  let sourceRead = false, written = false;
  table.page.info = () => { sourceRead = true; throw new Error("source read"); };
  assert.throws(() => createDataTablesExport(host, table, { columnOptions: { 0: { style: 1 } } }), /Workbook-local/);
  await assert.rejects(writeDataTableTo(host, table, "xlsx", { write() { written = true; } }, { xlsx: { sheet: { headerStyle: 1 } } }), /Workbook-local/);
  assert.equal(sourceRead, false); assert.equal(written, false);
});

test("adapter portable presentation rejects component IDs and advanced Cells in sibling paths", async () => {
  const { host, table } = fixture();
  for (const sheet of [{ alternatingRowStyle: { font: 0 } }, { title: { text: "Title", style: { fill: 0 } } },
    { footer: { style: { border: 0 } } }, { rowStyle: () => ({ numberFormat: 0 }) }, { cellStyle: () => ({ font: 0 }) }])
    await assert.rejects(exportDataTable(host, table, "xlsx", { xlsx: { sheet } }), /Workbook-local/);
  const { Cell } = await import("../dist/xlsx/index.js");
  await assert.rejects(exportDataTable(host, table, "xlsx", { xlsx: { sheet: { footer: { values: [new Cell(1, 0)] } } } }), TypeError);
  await assert.rejects(exportDataTable(host, table, "xlsx", { columnOptions: { 1: { type: "custom" } }, xlsx: { cellValueWriters: { custom: v => new Cell(v, 0) } } }), TypeError);
});

// Contract-shaped external API: deliberately returns batch cells in a different order.
function fixture({ data = [["second", 12.5], ["first", 7.5]], header = ["Name", "Amount"], selected = [1, 0], serverSide = false, grouped = true, nodeRows, ordered = false } = {}) {
  const calls = [], apiArray = values => ({ toArray: () => values });
  const host = { Buttons: { stripData: v => v }, ext: { buttons: {} } };
  const table = {
    page: { info: () => ({ serverSide }) },
    table: () => ({}),
    rows: selector => ({ indexes: () => apiArray(Array.isArray(selector) ? selector : [...selected]), count: () => selected.length }),
    columns: () => ({ indexes: () => apiArray(header.map((_, index) => index)) }),
    cells(rows, columns) {
      assert.deepEqual(rows, []); assert.deepEqual(columns, []);
      let positions = [];
      return { iterator(type, callback) { assert.equal(type, 'table'); callback(); },
        pop() { positions = []; },
        push(requested) { calls.push([...new Set(requested.map(p => p.row))]); positions = ordered ? [...requested] : [...requested].reverse(); },
        render: () => apiArray(positions.map(p => data[p.row][p.column])),
        indexes: () => apiArray(positions), nodes: () => apiArray(nodeRows ? positions.filter(p => nodeRows.includes(p.row)) : positions.map(() => null)) };
    },
    buttons: { exportInfo: options => ({filename:(options.filename ?? "Export").replaceAll('*','Fixture title'),
      title: (options.title ?? "").replaceAll('*','Fixture title'), messageTop: options.messageTop ?? "", messageBottom: options.messageBottom ?? ""}), exportData(options) {
      const result = { header: [...header], body: options.rows?.length === 0 ? [] : selected.map(row => [...data[row]]),
        footer: ["Totals", 20], footerStructure: [[{ title: "Totals", colspan: 1, rowspan: 1 }, { title: "20", colspan: 1, rowspan: 1 }]],
        headerStructure: grouped ? [[{ title: "Metrics", colspan: 2, rowspan: 1 }, null],
          [{ title: "Name", colspan: 1, rowspan: 1 }, { title: "Amount", colspan: 1, rowspan: 1 }]] : [] };
      options.customizeData?.(result); return result;
    } }
  };
  return { host, table, calls, data };
}

test("ordered and reordered cell results preserve projected values, callback coordinates and deferred nodes", async () => {
  for (const ordered of [true, false]) {
    const { host, table } = fixture({ ordered, nodeRows: [1], grouped: false });
    const contexts = [];
    const blob = await exportDataTable(host, table, "csv", { includeFooter: false, batchRows: 2,
      exportOptions: { format: { body(v, r, c, node) { contexts.push([r, c, node]); return v; } } } });
    assert.equal(await blob.text(), "Name,Amount\r\nfirst,7.5\r\nsecond,12.5\r\n");
    assert.deepEqual(contexts.slice().sort((a, b) => a[0] - b[0] || a[1] - b[1]),
      [[0, 0, undefined], [0, 1, undefined], [1, 0, { row: 1, column: 0 }], [1, 1, { row: 1, column: 1 }]]);
  }
});

test("a reordered suffix preserves its ordered prefix and rejects a repeated prefix coordinate", async () => {
  for (const duplicate of [false, true]) {
    const { host, table } = fixture({ ordered: true, grouped: false });
    const cells = table.cells;
    table.cells = (...args) => {
      const result = cells(...args), indexes = result.indexes, render = result.render;
      const reorder = values => [values[0], values[1], values[3], values[duplicate ? 0 : 2]];
      result.indexes = () => ({ toArray: () => reorder(indexes().toArray()) });
      result.render = () => ({ toArray: () => reorder(render().toArray()) });
      return result;
    };
    const exporting = exportDataTable(host, table, "csv", { includeFooter: false });
    if (duplicate) await assert.rejects(exporting, /Invalid DataTables cell indexes/);
    else assert.equal(await (await exporting).text(), "Name,Amount\r\nfirst,7.5\r\nsecond,12.5\r\n");
  }
});

test("batched export preserves scope, reordered cell indexes, typed presentation, grouped headings and footer", async () => {
  const { host, table, calls } = fixture();
  const contexts = [], options = { batchRows: 1, maxBatchCells: 2, columnOptions: { 1: { type: "number", format: "0.00" } },
    project: (v, c) => { contexts.push(c); return c.sourceColumnIndex === 1 ? new ExportCell(v, { text: "=display", presentation: { background: "C6EFCE" } }) : v; } };
  const source = createDataTablesExport(host, table, options), rows = await collect(source.rows);
  assert.equal(source.rowCount, 2); assert.deepEqual(source.headers, [["Metrics", ""], ["Name", "Amount"]]);
  assert.equal(rows[0][0], "first"); assert.equal(rows[0][1].value, 7.5); assert.deepEqual(calls, [[1], [0]]);
  assert.deepEqual(contexts.map(c => [c.sourceRowIndex, c.sourceColumnIndex, c.rowIndex, c.columnIndex]), [[1, 1, 0, 1], [1, 0, 0, 0], [0, 1, 1, 1], [0, 0, 1, 0]]);
  assert.throws(() => source.rows[Symbol.asyncIterator](), /only once/);
  assert.throws(() => createDataTablesExport(host, table, { columnOptions: { 1: { value: () => "unexpected" } } }), /resolve values with project/);
  const zip = await readZip(await exportDataTable(host, table, "xlsx", options));
  assert.match(zip.get("xl/worksheets/sheet1.xml").content, /<mergeCell ref="A1:B1"/);
  assert.match(zip.get("xl/worksheets/sheet1.xml").content, /<c r="B3" s="\d+"><v>7.5<\/v>/);
  assert.match(zip.get("xl/styles.xml").content, /C6EFCE/);
  const csv = await exportDataTable(host, table, "csv", { ...options, csv: { valueMode: "display" } });
  assert.equal(await csv.text(), "Metrics,\r\nName,Amount\r\nfirst,'=display\r\nsecond,'=display\r\nTotals,20\r\n");
});

test("DataTables current selected order retains captured stable keys and explicit row-heading intent", async () => {
  const { host, table, calls } = fixture({ grouped: false });
  table.columns = () => ({ indexes: () => ({ toArray: () => [1, 0] }) });
  const exportData = table.buttons.exportData;
  table.buttons.exportData = options => {
    const data = exportData(options);
    return { ...data, header: [...data.header].reverse(), footer: undefined, footerStructure: undefined };
  };
  let reads = 0, role = true;
  const identifier = Object.assign(Object.create({ get rowHeader() { reads++; return role; } }), { key: "service" });
  const source = createDataTablesExport(host, table, { columnOptions: { 0: identifier, 1: { key: "amount", type: "number" } } });
  role = false; identifier.key = "Changed";
  assert.equal(reads, 1);
  assert.deepEqual(source.columns.map(column => [column.key, column.rowHeader]), [["amount", undefined], ["service", true]]);
  assert.deepEqual(await collect(source.rows), [[7.5, "first"], [12.5, "second"]]);
  assert.deepEqual(calls, [[1, 0]]);
  assert.throws(() => createDataTablesExport(host, table, { columnOptions: { 0: { rowHeader: "yes" } } }), /rowHeader must be boolean/);
});

test("compatibility delegates whole-matrix customization and rejects ambiguous source-index projection", async () => {
  const { host, table, calls } = fixture();
  const exportOptions = { customizeData: data => { data.body.reverse(); data.body.push(["extra", 3]); } };
  const source = createDataTablesExport(host, table, { mode: "compatibility", exportOptions });
  assert.deepEqual(await collect(source.rows), [["second", 12.5], ["first", 7.5], ["extra", 3]]);
  assert.equal(source.rowCount, 3); assert.equal(calls.length, 0);
  assert.throws(() => createDataTablesExport(host, table, { exportOptions }), /compatibility mode/);
  assert.throws(() => createDataTablesExport(host, table, { mode: "compatibility", exportOptions, project: v => v }), /source indexes/);
  const reversed = createDataTablesExport(host, table, { mode: "compatibility", exportOptions: { customizeData: data => data.body.reverse() } });
  assert.deepEqual(await collect(reversed.rows), [["second", 12.5], ["first", 7.5]]);
  assert.throws(() => createDataTablesExport(host, table, { mode: "compatibility", exportOptions: { customizeData: async () => { throw new Error("async customization"); } } }), /synchronous/);
  await new Promise(resolve => setTimeout(resolve, 0));
});

test("projection budgets, preflight row limits and explicit server-side scope fail before output", async () => {
  const { host, table } = fixture({ serverSide: true });
  assert.throws(() => createDataTablesExport(host, table), /separate full-data source/);
  assert.equal(createDataTablesExport(host, table, { serverSide: "loaded" }).rowCount, 2);
  assert.throws(() => createDataTablesExport(host, table, { serverSide: "loaded", maxBatchCells: 1 }), /selected row/);
  assert.throws(() => createDataTablesExport(host, table, { serverSide: "loaded", limits: { maxRows: 1 } }), /maxRows/);
  assert.throws(() => createDataTablesExport(host, table, { serverSide: "loaded", batchRows: 0 }), /batchRows/);
  const cells = table.cells;
  table.cells = (...args) => ({ ...cells(...args), iterator(_type, callback) { callback(); callback(); } });
  assert.throws(() => createDataTablesExport(host, table, { serverSide: "loaded" }), /exactly one/);
});

test("CSV row limits count data rows and progress excludes grouped headings and footer", async () => {
  const { host, table } = fixture(); const progress = [], chunks = [];
  const result = await writeDataTableTo(host, table, "csv", { write: bytes => { chunks.push(bytes.slice()); } },
    { limits: { maxRows: 2 }, onProgress: p => progress.push(p) });
  assert.equal(result.rows, 2); assert.equal(result.bytes, Buffer.concat(chunks).length);
  assert.equal(progress.at(-1).phase, "complete"); assert.equal(progress.at(-1).rows, 2);
  await assert.rejects(writeDataTableTo(host, table, "csv", { write() {} }, { limits: { maxOutputBytes: 1 } }), /maxOutputBytes/);
});

test("plain CSV headings preserve quoting, data-row limits and completion through a borrowed sink", async () => {
  const { host, table } = fixture({ grouped: false }); const events = [], chunks = [];
  const options = { headings: "leaf", includeFooter: false, csv: { quote: "strings" },
    limits: { maxRows: 2, maxCells: 6 }, onProgress: event => events.push(event) };
  const result = await writeDataTableTo(host, table, "csv", { write: bytes => chunks.push(bytes.slice()) }, options);
  assert.equal(Buffer.concat(chunks).toString(), '"Name","Amount"\r\n"first",7.5\r\n"second",12.5\r\n');
  assert.deepEqual(result, { rows: 2, columns: 2, bytes: Buffer.concat(chunks).length });
  assert.equal(events.at(-1).rows, 2); assert.equal(events.at(-1).totalRows, 2);
  await assert.rejects(writeDataTableTo(host, table, "csv", { write() {} }, { ...options, limits: { maxCells: 5 } }), /maxCells/);
});

test("cancellation stops the next projection batch and preserves the caller's reason", async () => {
  const { host, table, calls } = fixture(); const controller = new AbortController(), reason = new Error("cancel export");
  const source = createDataTablesExport(host, table, { batchRows: 1, signal: controller.signal });
  const iterator = source.rows[Symbol.asyncIterator](); assert.equal((await iterator.next()).value[0], "first");
  controller.abort(reason); await assert.rejects(iterator.next(), error => error === reason); assert.equal(calls.length, 1);
  await assert.rejects(exportDataTable(host, table, "xlsx", { signal: controller.signal }), error => error === reason);
  for (const mode of ["batched", "compatibility"]) {
    const cancelled = new AbortController(); let projected = 0;
    const source = createDataTablesExport(host, table, { mode, signal: cancelled.signal,
      project: v => { projected++; cancelled.abort(reason); return v; } });
    await assert.rejects(collect(source.rows), error => error === reason);
    assert.equal(projected, 1, mode + " must stop before the next projection");
  }
});

test("CSV cancellation during batch backpressure releases the destination and stops the next batch", async () => {
  const { host, table, calls } = fixture({ data: [["🧪".repeat(30000), 1], ["later", 2]], selected: [0, 1], grouped: false });
  const controller = new AbortController(), reason = new Error("cancel slow CSV");
  let accepted; const started = new Promise(resolve => { accepted = resolve; });
  const destination = new WritableStream({ write() { accepted(); return new Promise(() => {}); } });
  const writing = writeDataTableTo(host, table, "csv", destination, { headings: "leaf", includeFooter: false,
    batchRows: 1, signal: controller.signal });
  await started; controller.abort(reason);
  await assert.rejects(writing, error => error === reason);
  assert.equal(destination.locked, false);
  assert.deepEqual(calls, [[0]]);
});

test("body formatting maps sparse DOM nodes and rejects async callback results", async () => {
  const deferred = fixture({nodeRows:[0]}), observed=[];
  const source = createDataTablesExport(deferred.host,deferred.table,{exportOptions:{format:{body:(v,row,column,node)=>{
    assert.deepEqual(node,row===0?{row,column}:undefined);observed.push({row,column,node});return v;
  }}}});
  assert.deepEqual(await collect(source.rows),[['first',7.5],['second',12.5]]);
  assert.equal(observed.length,4);
  const { host, table } = fixture();
  for (const options of [{ project: async () => { throw new Error("async project"); } },
    { exportOptions: { format: { body: async () => { throw new Error("async format"); } } } }])
    await assert.rejects(exportDataTable(host, table, "xlsx", options), /synchronous/);
  await new Promise(resolve => setTimeout(resolve, 0));
});

test("unsupported heading/footer shapes are rejected and explicit leaf/omission choices work", () => {
  const { host, table } = fixture(); const native = table.buttons.exportData;
  table.buttons.exportData = options => { const data = native(options); data.headerStructure[0][0].rowspan = 2; return data; };
  assert.throws(() => createDataTablesExport(host, table), /vertical spans/);
  assert.equal(createDataTablesExport(host, table, { headings: "leaf" }).headers.length, 1);
  table.buttons.exportData = options => { const data = native(options); data.footerStructure.push([{}, {}]); return data; };
  assert.throws(() => createDataTablesExport(host, table), /single footer row/);
  assert.equal(createDataTablesExport(host, table, { includeFooter: false }).footer, undefined);
  table.buttons.exportData = options => { const data = native(options); data.headerStructure[0] = [
    { title: "Same", colspan: 1, rowspan: 1 }, { title: "Same", colspan: 1, rowspan: 1 }]; return data; };
  assert.throws(() => createDataTablesExport(host, table), /equal group paths/);
  table.buttons.exportData = options => { const data = native(options); data.headerStructure = [[{ title: "Both", colspan: 2, rowspan: 1 }, null]]; return data; };
  assert.throws(() => createDataTablesExport(host, table), /one leaf header/);
  table.buttons.exportData = options => { const data = native(options); data.footerStructure = [[{ title: "Total", colspan: 2, rowspan: 1 }, null]]; return data; };
  assert.throws(() => createDataTablesExport(host, table), /one leaf header/);
});

test("buttons complete once after saving and before asynchronous error reporting", async () => {
  const { host, table } = fixture(); const events = [];
  registerDataTablesButtons(host, { filename: "Report", save: async (_blob, name) => { events.push(name); }, onError: async error => { events.push(error.message); } });
  async function action(config) {
    await new Promise(resolve => { host.ext.buttons.officeimoCsv.action(null, table, null, config, () => { events.push("done"); resolve(); }); });
    await new Promise(resolve => setTimeout(resolve, 0));
  }
  await action({}); assert.deepEqual(events, ["Report.csv", "done"]); events.length = 0;
  await action({filename:'*'}); assert.deepEqual(events,['Fixture title.csv','done']); events.length=0;
  await action({filename:'Report.csv'}); assert.deepEqual(events,['Report.csv','done']); events.length=0;
  await action({filename:(config,api)=> { assert.equal(api,table);assert.equal(typeof config.filename,'function');return 'Report-*'; }});
  assert.deepEqual(events,['Report-Fixture title.csv','done']); events.length=0;
  await action({ customize() {} }); assert.equal(events[0], "done"); assert.match(events[1], /customize/);
  events.length = 0;
  await action({ get officeimo() { throw new Error('configuration getter'); } });
  assert.deepEqual(events, ['done','configuration getter']);
  events.length = 0;
  await action({officeimo:{filename:async () => { throw new Error('async filename'); }}});
  assert.equal(events[0],'done'); assert.match(events[1],/synchronous/);
  assert.throws(() => registerDataTablesButtons(host), /already registered/);
});

test("DataTables PDF uses the shared projection, grouped headings, footer and button delivery", async () => {
  const { host, table } = fixture();
  const blob = await exportDataTable(host, table, "pdf", { pdf: { title: "Report", compression: false } });
  const pdf = await inspectPdf(blob);
  for (const value of ["Report", "Metrics", "Name", "Amount", "first", "second", "7.5", "12.5", "Totals", "20"]) assert.ok(pdf.text.includes(value), value);
  const events = []; let delivered;
  registerDataTablesButtons(host, { filename: "Report", save: async (file, name) => { delivered = file; events.push(name); }, onError: e => { throw e; } });
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null,
    { title: "*", messageTop: "Above", messageBottom: "Below", orientation: "landscape", pageSize: "LETTER", header: false, footer: false }, () => { events.push("done"); resolve(); }));
  assert.deepEqual(events, ["Report.pdf", "done"]);
  const buttonPdf = await inspectPdf(delivered);
  for (const value of ["Fixture title", "Above", "Below", "first", "second"]) assert.ok(buttonPdf.text.includes(value), value);
  assert.ok(!buttonPdf.text.includes("Metrics")); assert.ok(!buttonPdf.text.includes("Totals"));
  assert.match(buttonPdf.pages[0].body, /MediaBox \[0 0 792 612\]/);
});

test("PDF button metadata inherits omitted values and clears explicit native null overrides", async () => {
  const { host, table } = fixture(); let delivered, failure;
  const defaults = { title: "Default title", messageTop: "Default above", messageBottom: "Default below", compression: false };
  registerDataTablesButtons(host, { pdf: defaults, save: file => { delivered = file; }, onError: error => { failure = error; } });
  async function action(configuration) {
    delivered = undefined; failure = undefined;
    await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, configuration, resolve));
    assert.equal(failure, undefined); assert.ok(delivered);
    return (await inspectPdf(delivered)).text;
  }
  const keys = ["title", "messageTop", "messageBottom"];
  const inherited = await action({});
  for (const key of keys) assert.ok(inherited.includes(defaults[key]), key);
  for (const cleared of keys) {
    const text = await action({ [cleared]: null });
    for (const key of keys) assert.equal(text.includes(defaults[key]), key !== cleared, cleared + " / " + key);
    assert.ok(text.includes("first")); assert.ok(text.includes("second"));
  }
  const omitted = await action({ title: null, messageTop: null, messageBottom: null });
  for (const key of keys) assert.ok(!omitted.includes(defaults[key]), key);
  const replaced = await action({ title: "*", messageTop: "", messageBottom: "New below" });
  assert.ok(replaced.includes("Fixture title")); assert.ok(replaced.includes("New below"));
  for (const key of keys) assert.ok(!replaced.includes(defaults[key]), key);
  assert.deepEqual(defaults, { title: "Default title", messageTop: "Default above", messageBottom: "Default below", compression: false });
});

test("partial button PDF options retain registration metadata, fonts and footer defaults", async () => {
  const { PdfFont } = await import("../dist/pdf/index.js");
  const bytes = new Uint8Array(await readFile(new URL("../../../Website/Apps/OfficeIMO.Web.Converter/Assets/Fonts/Carlito-Regular.ttf", import.meta.url)));
  const regular = new PdfFont(bytes), { host, table } = fixture({ data: [["Łódź", 1], ["Zażółć", 2]] });
  const defaults = Object.freeze({ title: "Default title", messageTop: "Default above", messageBottom: "Default below",
    fonts: Object.freeze({ regular }), pageFooter: "Confidential", compression: false,
    footer: Object.freeze({ values: Object.freeze(["Default footer", 3]) }) });
  let delivered, failure;
  registerDataTablesButtons(host, { pdf: defaults, save: blob => { delivered = blob; }, onError: error => { failure = error; } });
  const overrides = Object.freeze({ pageNumbers: false });
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { officeimo: { pdf: overrides } }, resolve));
  assert.equal(failure, undefined); assert.ok(delivered);
  const text = (await inspectPdf(delivered)).text;
  for (const required of ["Łódź", "Zażółć", "Default title", "Default above", "Default below", "Default footer", "Confidential"]) assert.ok(text.includes(required), required);
  assert.ok(!text.includes("Page 1 of"));
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { officeimo: { pdf: overrides },
    title: null, messageTop: "", messageBottom: null, header: false, footer: false }, resolve));
  assert.equal(failure, undefined);
  const cleared = (await inspectPdf(delivered)).text;
  assert.ok(cleared.includes("Łódź")); assert.ok(cleared.includes("Confidential"));
  for (const absent of ["Default title", "Default above", "Default below", "Default footer", "Metrics"]) assert.ok(!cleared.includes(absent), absent);
  assert.equal(defaults.fonts.regular, regular); assert.deepEqual(overrides, { pageNumbers: false });
});

test("PDF button clears native metadata resolved to null and retains other defaults", async () => {
  const { host, table } = fixture(); let delivered, failure;
  const defaults = { title: "Default title", messageTop: "Default above", messageBottom: "Default below", compression: false };
  table.buttons.exportInfo = options => ({ filename: "Export", title: typeof options.title === "function" ? options.title() : options.title,
    messageTop: options.messageTop === "*" ? null : options.messageTop, messageBottom: options.messageBottom === "*" ? null : options.messageBottom });
  registerDataTablesButtons(host, { pdf: defaults, save: file => { delivered = file; }, onError: error => { failure = error; } });
  for (const key of ["title", "messageTop", "messageBottom"]) {
    delivered = undefined; failure = undefined;
    const configured = key === "title" ? () => null : "*";
    await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { [key]: configured }, resolve));
    assert.equal(failure, undefined); assert.ok(delivered);
    const text = (await inspectPdf(delivered)).text;
    for (const name of Object.keys(defaults).filter(name => name !== "compression")) assert.equal(text.includes(defaults[name]), name !== key);
    assert.ok(text.includes("first")); assert.ok(text.includes("second"));
  }
  table.buttons.exportInfo = () => ({ filename: "Export", title: 42, messageTop: 42, messageBottom: 42 });
  for (const key of ["title", "messageTop", "messageBottom"]) {
    delivered = undefined; failure = undefined;
    await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { [key]: () => 42 }, resolve));
    assert.ok(failure instanceof TypeError); assert.match(failure.message, /must resolve to text/); assert.equal(delivered, undefined);
  }
});

test("PDF button empty metadata consumes neither paragraph space nor cell budget", async () => {
  const { host, table } = fixture({ grouped: false }); let delivered, failure;
  registerDataTablesButtons(host, { pdf: { title: "Default title", messageTop: "Default above", messageBottom: "Default below", pageNumbers: false, compression: false },
    limits: { maxCells: 4 }, save: file => { delivered = file; }, onError: error => { failure = error; } });
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null,
    { title: "", messageTop: "", messageBottom: "", header: false, footer: false }, resolve));
  assert.equal(failure, undefined); assert.ok(delivered);
  const empty = await inspectPdf(delivered);
  const absent = await inspectPdf(await exportDataTable(host, table, "pdf", { includeFooter: false,
    pdf: { includeHeader: false, pageNumbers: false, compression: false }, limits: { maxCells: 4 } }));
  assert.equal(empty.text, absent.text); assert.equal(empty.pages[0].body, absent.pages[0].body);
});

test("PDF suppressed and replacement headers do not validate unused source spans", async () => {
  const { host, table } = fixture(); const native = table.buttons.exportData;
  table.buttons.exportData = options => {
    const data = native(options);
    data.headerStructure = Array.from({ length: 17 }, () => [{ title: "Unused", colspan: 1, rowspan: 1 }, { title: "Unused", colspan: 1, rowspan: 1 }]);
    data.footerStructure = [[{ title: "Totals", colspan: 1, rowspan: 2 }, { title: "20", colspan: 1, rowspan: 1 }], [null, { title: "Approved", colspan: 1, rowspan: 1 }]];
    return data;
  };
  await assert.rejects(exportDataTable(host, table, "pdf"), /through 16/);
  for (const pdf of [{ includeHeader: false }, { headerRows: [[{ value: "Replacement" }, { value: "Value" }]] }]) {
    const text = (await inspectPdf(await exportDataTable(host, table, "pdf", { pdf: { ...pdf, compression: false } }))).text;
    for (const expected of ["first", "second", "Totals", "20", "Approved"]) assert.ok(text.includes(expected), expected);
    assert.ok(!text.includes("Unused"));
    assert.equal(text.includes("Replacement"), pdf.headerRows !== undefined);
  }
  let delivered, failure;
  registerDataTablesButtons(host, { save: blob => { delivered = blob; }, onError: error => { failure = error; } });
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { header: false }, resolve));
  assert.equal(failure, undefined); assert.ok(delivered);
  assert.ok((await inspectPdf(delivered)).text.includes("Approved"));
});

test("native PDF heading and footer suppression overrides replacement matrices without changing defaults", async () => {
  for (const configuredAt of ["registration", "button"]) {
    const { host, table } = fixture(); let delivered, failure;
    const pdf = { headerRows: [[{ value: "Replacement heading" }, { value: "Amount" }]],
      footer: { rows: [[{ value: "Replacement footer" }, { value: "99" }]] }, compression: false };
    const original = structuredClone(pdf);
    registerDataTablesButtons(host, { ...(configuredAt === "registration" ? { pdf } : {}), save: blob => { delivered = blob; }, onError: error => { failure = error; } });
    const config = configuredAt === "button" ? { officeimo: { pdf } } : {};
    await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { ...config, header: false, footer: false }, resolve));
    assert.equal(failure, undefined); assert.ok(delivered);
    const text = (await inspectPdf(delivered)).text;
    assert.ok(text.includes("first")); assert.ok(text.includes("second"));
    for (const absent of ["Replacement heading", "Replacement footer", "Metrics", "Totals"]) assert.ok(!text.includes(absent), absent);
    assert.deepEqual(pdf, original);
    delivered = undefined;
    await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, config, resolve));
    assert.equal(failure, undefined);
    const restored = (await inspectPdf(delivered)).text;
    assert.ok(restored.includes("Replacement heading")); assert.ok(restored.includes("Replacement footer"));
  }
});

test("native PDF footer suppression also omits a custom footer", async () => {
  const { host, table } = fixture(); let delivered, failure;
  registerDataTablesButtons(host, { pdf: { footer: { values: ["Custom footer", 99] } }, save: blob => { delivered = blob; }, onError: error => { failure = error; } });
  await new Promise(resolve => host.ext.buttons.officeimoPdf.action(null, table, null, { footer: false }, resolve));
  assert.equal(failure, undefined);
  const text = (await inspectPdf(delivered)).text;
  assert.ok(text.includes("Metrics")); assert.ok(text.includes("first")); assert.ok(!text.includes("Custom footer"));
});

test("PDF replacement footer does not validate unused source footer spans", async () => {
  const { host, table } = fixture(); const native = table.buttons.exportData;
  table.buttons.exportData = options => {
    const data = native(options);
    data.footerStructure = Array.from({ length: 17 }, () => [{ title: "Unused footer", colspan: 1, rowspan: 1 }, { title: "Unused footer", colspan: 1, rowspan: 1 }]);
    return data;
  };
  await assert.rejects(exportDataTable(host, table, "pdf"), /through 16/);
  const text = (await inspectPdf(await exportDataTable(host, table, "pdf", { pdf: { compression: false, footer: { values: ["Replacement footer", 42] } } }))).text;
  for (const expected of ["Metrics", "first", "second", "Replacement footer", "42"]) assert.ok(text.includes(expected), expected);
  assert.ok(!text.includes("Unused footer"));
  const omitted = (await inspectPdf(await exportDataTable(host, table, "pdf", { includeFooter: false, pdf: { compression: false } }))).text;
  assert.ok(omitted.includes("Metrics")); assert.ok(!omitted.includes("Unused footer"));
});

test("structured DataTables exports preserve vertical headers, blank spans, typed rows and multiple footer rows", async () => {
  const { host, table } = fixture(); const native = table.buttons.exportData;
  table.buttons.exportData = options => {
    const data = native(options);
    data.headerStructure = [[{ title: "Name", colspan: 1, rowspan: 2 }, { title: "", colspan: 1, rowspan: 1 }], [null, { title: "Amount", colspan: 1, rowspan: 1 }]];
    data.footerStructure = [[{ title: "Totals", colspan: 1, rowspan: 2 }, { title: "20", colspan: 1, rowspan: 1 }], [null, { title: "Approved", colspan: 1, rowspan: 1 }]];
    return data;
  };
  const pdf = await inspectPdf(await exportDataTable(host, table, "pdf", { columnOptions: { 0: { header: "Customer" } }, pdf: { compression: false } }));
  for (const text of ["Customer", "Amount", "first", "second", "Totals", "20", "Approved"]) assert.ok(pdf.text.includes(text), text);
  const common = { headings: "structured", columnOptions: { 0: { header: "Customer" }, 1: { type: "number" } } };
  const book = await readZip(await exportDataTable(host, table, "xlsx", { ...common, xlsx: { sheet: { autoFilter: false } } }));
  const sheet = book.get("xl/worksheets/sheet1.xml").content;
  for (const range of ["A1:A2", "A5:A6"]) assert.ok(sheet.includes('ref="' + range + '"'), range);
  assert.match(sheet, /<c r="B3"[^>]*><v>7.5<\/v>/);
  for (const text of ["Customer", "Amount", "first", "second", "Totals", "20", "Approved"]) assert.ok(sheet.includes(text), text);
  await assert.rejects(exportDataTable(host, table, "csv", common), /spanMode/);
  for (const spanMode of ["anchors", "repeat"]) {
    const progress = [], chunks = [];
    const result = await writeDataTableTo(host, table, "csv", { write: bytes => chunks.push(bytes.slice()) }, { ...common, limits: { maxRows: 2 }, csv: { spanMode }, onProgress: event => progress.push(event) });
    const repeated = spanMode === "repeat";
    assert.equal(Buffer.concat(chunks).toString(), "Customer,\r\n" + (repeated ? "Customer" : "") + ",Amount\r\nfirst,7.5\r\nsecond,12.5\r\nTotals,20\r\n" + (repeated ? "Totals" : "") + ",Approved\r\n");
    assert.equal(result.rows, 2); assert.equal(progress.at(-1).rows, 2); assert.equal(progress.at(-1).totalRows, 2);
  }
  table.buttons.exportData = options => { const data = native(options); data.headerStructure = [[{ title: "Both", colspan: 2, rowspan: 1 }, null]]; return data; };
  await assert.rejects(exportDataTable(host, table, "pdf", { columnOptions: { 1: { header: "Override" } } }), /spanning leaf/);
});

test("structured DataTables exports use the headings customizeData leaves", async () => {
  const { host, table } = fixture();
  const exportOptions = { customizeData: data => { data.header[1] = "Total amount"; data.footer[0] = "Sum"; } };
  const options = { mode: "compatibility", headings: "structured", exportOptions, pdf: { compression: false } };
  const pdf = await inspectPdf(await exportDataTable(host, table, "pdf", options));
  for (const text of ["Metrics", "Name", "Total amount", "Sum", "20"]) assert.ok(pdf.text.includes(text), text);
  for (const text of ["Amount", "Totals"]) assert.ok(!pdf.pages.flatMap(page => page.lines).includes(text), text);
  const spanning = { customizeData: data => { data.header[0] = "Renamed"; } };
  table.buttons.exportData = (native => options => { const data = native(options); data.headerStructure = [[{ title: "Both", colspan: 2, rowspan: 1 }, null]]; return data; })(table.buttons.exportData);
  await assert.rejects(exportDataTable(host, table, "pdf", { ...options, exportOptions: spanning }), /spanning header cell/);
});

test("leaf DataTables headings ignore source structures that customizeData renames beneath", async () => {
  const { host, table } = fixture(); const native = table.buttons.exportData;
  table.buttons.exportData = options => { const data = native(options); data.headerStructure = [[{ title: "Both", colspan: 2, rowspan: 1 }, null]]; return data; };
  const csv = await exportDataTable(host, table, "csv", { mode: "compatibility", headings: "leaf", exportOptions: { customizeData: data => { data.header[0] = "Renamed"; } } });
  assert.equal((await csv.text()).split("\r\n")[0], "Renamed,Amount");
});

test("DataTables column options follow columns that customizeData reorders", async () => {
  const swap = { customizeData: data => { data.header.reverse(); for (const row of data.body) row.reverse(); } };
  const { host, table } = fixture({ grouped: false });
  const options = { mode: "compatibility", exportOptions: swap, columnOptions: { 1: { type: "number" } }, xlsx: { compression: "store", sheet: { autoFilter: false } } };
  const source = createDataTablesExport(host, table, options);
  assert.deepEqual(source.columns.map(column => [column.header, column.key, column.type]), [["Amount", "dt:1", "number"], ["Name", "dt:0", undefined]]);
  const sheet = (await readZip(await exportDataTable(host, table, "xlsx", options))).get("xl/worksheets/sheet1.xml").content;
  assert.match(sheet, /<c r="A2"[^>]*><v>7.5<\/v>/);
  const grouped = fixture();
  assert.throws(() => createDataTablesExport(grouped.host, grouped.table, options), /reorder columns under grouped headings/);
  const renamed = { customizeData: data => { swap.customizeData(data); data.header[0] = "Amount USD"; } };
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: renamed }), /cannot be matched to columns/);
  const duplicated = { customizeData: data => { swap.customizeData(data); data.header[1] = "Amount"; } };
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: duplicated }), /cannot be matched to columns/);
  assert.equal(createDataTablesExport(host, table, { mode: "compatibility", exportOptions: renamed }).columns[0].header, "Amount USD");
  const duplicate = fixture({ grouped: false, header: ["Rate", "Rate"], data: [[1.25, 99], [2.5, 96]] });
  assert.throws(() => createDataTablesExport(duplicate.host, duplicate.table, options), /cannot verify the order of duplicate headings/);
  assert.throws(() => createDataTablesExport(duplicate.host, duplicate.table, { mode: "compatibility", exportOptions: swap }),
    /cannot verify the order of duplicate headings/);
  const rowOnly = createDataTablesExport(duplicate.host, duplicate.table, {
    ...options, exportOptions: { customizeData: data => { data.body[0][0] = 42; data.body.reverse(); data.body.push([8, 24]); } }
  });
  assert.deepEqual(rowOnly.columns.map(column => [column.key, column.type]), [["dt:0", undefined], ["dt:1", "number"]]);
  assert.deepEqual(await collect(rowOnly.rows), [[1.25, 99], [42, 96], [8, 24]]);
  for (const edit of [false, true]) {
    const cloned = createDataTablesExport(duplicate.host, duplicate.table, { ...options, exportOptions: { customizeData: data => {
      data.body = data.body.map(row => [...row]);
      if (edit) data.body[0][1] = 100;
    } } });
    assert.deepEqual(cloned.columns.map(column => column.key), ["dt:0", "dt:1"]);
    assert.deepEqual(await collect(cloned.rows), [[2.5, edit ? 100 : 96], [1.25, 99]]);
  }
  assert.throws(() => createDataTablesExport(duplicate.host, duplicate.table, { ...options, exportOptions: { customizeData: data => {
    data.body = data.body.map(row => [...row].reverse());
  } } }), /cannot verify the order of duplicate headings/);
  const mixed = fixture({ grouped: false, header: ["Rate", "Name", "Quota", "Rate"], data: [[1.25, "First", 5, 99]], selected: [0] });
  const orderColumns = sourcePositions => data => {
    data.header = sourcePositions.map(index => data.header[index]);
    for (const row of data.body) row.splice(0, row.length, ...sourcePositions.map(index => row[index]));
  };
  const mixedOptions = { ...options, includeFooter: false, columnOptions: { 2: { type: "number", format: "0.00" } } };
  const mixedSource = createDataTablesExport(mixed.host, mixed.table, { ...mixedOptions, exportOptions: { customizeData: orderColumns([0, 2, 1, 3]) } });
  assert.deepEqual(mixedSource.columns.map(column => [column.header, column.key, column.format]),
    [["Rate", "dt:0", undefined], ["Quota", "dt:2", "0.00"], ["Name", "dt:1", undefined], ["Rate", "dt:3", undefined]]);
  assert.deepEqual(await collect(mixedSource.rows), [[1.25, 5, "First", 99]]);
  assert.throws(() => createDataTablesExport(mixed.host, mixed.table, {
    ...mixedOptions, columnOptions: undefined, exportOptions: { customizeData: orderColumns([1, 0, 2, 3]) }
  }), /cannot verify the order of duplicate headings/);
  const paired = fixture({ grouped: false, header: ["Rate", "Rate", "Quota", "Quota"], data: [[3, 5, 7, 9]], selected: [0] });
  assert.throws(() => createDataTablesExport(paired.host, paired.table, { ...mixedOptions, exportOptions: { customizeData: data => {
    data.body[0].splice(0, 2, 5, 3); data.body[0][2] = 10;
  } } }), /cannot verify the order of duplicate headings/);
  const empty = fixture({ grouped: false, header: ["Rate", "Rate"], selected: [] });
  const metadata = empty.table.buttons.exportData;
  empty.table.buttons.exportData = config => {
    const data = metadata({ ...config, customizeData: undefined });
    const labels = (...titles) => titles.map(title => ({ title, rowspan: 1, colspan: 1 }));
    data.headerStructure = [labels("Inbound", "Outbound"), labels("Rate", "Rate")];
    config.customizeData?.(data);
    return data;
  };
  for (const customizeData of [data => data.footer.reverse(), data => data.headerStructure[0].reverse()])
    assert.throws(() => createDataTablesExport(empty.host, empty.table, { mode: "compatibility", exportOptions: { customizeData } }),
      /cannot verify the order of duplicate headings/);
  const newFooter = createDataTablesExport(empty.host, empty.table, { mode: "compatibility",
    exportOptions: { customizeData: data => { data.footer[1] = 100; } } });
  assert.deepEqual(newFooter.footer, ["Totals", 100]);
});

test("copied DataTables rows retain source column correspondence through independent row and heading permutations", async t => {
  const { host, table } = fixture({ grouped: false, header: ["D", "D", "A", "B"],
    data: [[1, 2, "a1", "b1"], [3, 4, "a2", "b2"]], selected: [0, 1] });
  const options = { mode: "compatibility", headings: "leaf", includeFooter: false,
    columnOptions: { 0: { format: "0.00" }, 3: { key: "code-b" } } };
  const customizeData = order => data => {
    data.header = order.map(index => data.header[index]);
    data.body = data.body.map(row => order.map(index => row[index])).reverse();
  };
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: customizeData([1, 0, 3, 2]) } }),
    /cannot verify the order of duplicate headings/);
  const safe = createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: customizeData([0, 1, 3, 2]) } });
  assert.deepEqual(safe.columns.map(column => [column.key, column.format]),
    [["dt:0", "0.00"], ["dt:1", undefined], ["code-b", undefined], ["dt:2", undefined]]);
  assert.deepEqual(await collect(safe.rows), [[3, 4, "b2", "a2"], [1, 2, "b1", "a1"]]);
  const withAppendedCopy = order => data => {
    customizeData(order)(data);
    data.body.push([...data.body[0]]);
  };
  const repeated = createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: withAppendedCopy([0, 1, 3, 2]) } });
  assert.deepEqual(repeated.columns.map(column => [column.key, column.format]),
    [["dt:0", "0.00"], ["dt:1", undefined], ["code-b", undefined], ["dt:2", undefined]]);
  assert.deepEqual(await collect(repeated.rows), [[3, 4, "b2", "a2"], [1, 2, "b1", "a1"], [3, 4, "b2", "a2"]]);
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: withAppendedCopy([1, 0, 3, 2]) } }),
    /cannot verify the order of duplicate headings/);
  const unanchored = fixture({ grouped: false, header: ["D", "D"], data: [[1, 2], [3, 4]], selected: [0, 1] });
  const sorted = createDataTablesExport(unanchored.host, unanchored.table,
    { ...options, exportOptions: { customizeData: customizeData([0, 1]) } });
  assert.deepEqual(await collect(sorted.rows), [[3, 4], [1, 2]]);
  assert.throws(() => createDataTablesExport(unanchored.host, unanchored.table,
    { ...options, exportOptions: { customizeData: customizeData([1, 0]) } }), /cannot verify the order of duplicate headings/);
  const ambiguous = fixture({ grouped: false, header: ["D", "D", "A", "B"],
    data: [[1, 2, "a", "b"], [2, 1, "a", "b"]], selected: [0, 1] });
  assert.throws(() => createDataTablesExport(ambiguous.host, ambiguous.table,
    { ...options, exportOptions: { customizeData: customizeData([0, 1, 3, 2]) } }), /cannot verify the order of duplicate headings/);

  await t.test("symmetric values cannot identify the original duplicate-column order of a copy", async () => {
    const symmetric = fixture({ grouped: false, header: ["D", "D"], data: [[1, 2], [2, 1]], selected: [0, 1] });
    for (const edit of [data => { data.body = data.body.map(row => [...row]); },
      customizeData([0, 1]), customizeData([1, 0])])
      assert.throws(() => createDataTablesExport(symmetric.host, symmetric.table,
        { ...options, exportOptions: { customizeData: edit } }), /cannot verify the order of duplicate headings/);
    const retained = createDataTablesExport(symmetric.host, symmetric.table,
      { ...options, exportOptions: { customizeData: data => { data.body.reverse(); } } });
    assert.deepEqual(await collect(retained.rows), [[2, 1], [1, 2]]);
    const identical = fixture({ grouped: false, header: ["D", "D"], data: [[1, 2], [1, 2]], selected: [0, 1] });
    const copies = createDataTablesExport(identical.host, identical.table, { ...options, exportOptions: { customizeData: data => {
      customizeData([0, 1])(data);
      data.body.push([...data.body[0]]);
    } } });
    assert.deepEqual(await collect(copies.rows), [[1, 2], [1, 2], [1, 2]]);
  });

  await t.test("editing a copied note does not steal correspondence from another source row", async () => {
    const edited = fixture({ grouped: false, header: ["D", "D", "Note"], data: [[1, 2, "a"], [2, 1, "b"]], selected: [0, 1] });
    for (const copySecond of [false, true]) {
      const source = createDataTablesExport(edited.host, edited.table, { ...options, exportOptions: { customizeData: data => {
        data.body[0] = [...data.body[0]];
        data.body[0][2] = "b";
        if (copySecond) data.body[1] = [...data.body[1]];
      } } });
      assert.deepEqual(source.columns.map(column => [column.key, column.format]),
        [["dt:0", "0.00"], ["dt:1", undefined], ["dt:2", undefined]]);
      assert.deepEqual(await collect(source.rows), [[1, 2, "b"], [2, 1, "b"]]);
    }
    assert.throws(() => createDataTablesExport(edited.host, edited.table, { ...options, exportOptions: { customizeData: data => {
      data.body[0] = [data.body[0][1], data.body[0][0], "b"];
    } } }), /cannot verify the order of duplicate headings/);
  });

  await t.test("filtering needs verifiable copies or retained references, and new positional rows must be appended", async () => {
    const filtered = fixture({ grouped: false, header: ["ID", "Value", "Value"], data: [["A", 10, 20], ["B", 30, 40]], selected: [0, 1] });
    const transform = customizeData => createDataTablesExport(filtered.host, filtered.table,
      { ...options, columnOptions: { 1: { format: "0.00" }, 2: { format: "0%" } }, exportOptions: { customizeData } });
    assert.throws(() => transform(data => { data.body = data.body.slice(0, 1).map(([, first, second]) => ["Z", second, first]); }),
      /cannot verify the order of duplicate headings/);
    const retained = transform(data => { data.body = data.body.slice(0, 1); data.body[0][0] = "Z"; });
    assert.deepEqual(await collect(retained.rows), [["Z", 10, 20]]);
    const copied = transform(data => { data.body = data.body.slice(1).map(row => [...row]); });
    assert.deepEqual(await collect(copied.rows), [["B", 30, 40]]);
    const appended = transform(data => { data.body.push(["Z", 50, 60]); });
    assert.deepEqual(await collect(appended.rows), [["A", 10, 20], ["B", 30, 40], ["Z", 50, 60]]);
    assert.throws(() => transform(data => { data.body.unshift(["Z", 50, 60]); }), /cannot verify the order of duplicate headings/);
  });
});

test("leaf DataTables footers ignore unused structural reorderings while preserving validation and flat values", async () => {
  const { host, table } = fixture({ grouped: false, header: ["Rate", "Rate"], selected: [] });
  const options = { mode: "compatibility", headings: "leaf", exportOptions: { customizeData: data => data.footerStructure[0].reverse() } };
  assert.equal(await (await exportDataTable(host, table, "csv", options)).text(), "Rate,Rate\r\nTotals,20\r\n");
  assert.throws(() => createDataTablesExport(host, table, { ...options, headings: "structured" }), /cannot verify the order of duplicate headings/);
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: data => data.footer.reverse() } }),
    /cannot verify the order of duplicate headings/);
  assert.throws(() => createDataTablesExport(host, table, { ...options, exportOptions: { customizeData: data => {
    data.footerStructure[0][0].rowspan = 2;
  } } }), /requires horizontal header spans/);
});

test("structured XLSX and CSV replacements omit unused source matrices before validating spans", async () => {
  for (const format of ["xlsx", "csv"]) {
    const { host, table } = fixture(), original = table.buttons.exportData;
    table.buttons.exportData = options => { const data = original(options); data.headerStructure = Array.from({ length: 17 }, () => [null, null]); data.footerStructure = data.headerStructure; return data; };
    const rows = [[{ value: "Replacement" }, { value: "Amount" }]], footer = { rows: [[{ value: "Finished" }, { value: 20 }]] };
    const options = { headings: "structured", ...(format === "xlsx" ? { xlsx: { sheet: { headerRows: rows, footer, autoFilter: false } } } : { csv: { headerRows: rows, footer } }) };
    const blob = await exportDataTable(host, table, format, options);
    const text = format === "csv" ? await blob.text() : (await readZip(blob)).get("xl/worksheets/sheet1.xml").content;
    assert.ok(text.includes("Replacement")); assert.ok(text.includes("Finished")); assert.ok(text.includes("first"));
    const suppressed = await exportDataTable(host, table, format, { headings: "structured", includeFooter: false,
      ...(format === "xlsx" ? { xlsx: { sheet: { includeHeader: false } } } : { csv: { includeHeader: false } }) });
    const suppressedText = format === "csv" ? await suppressed.text() : (await readZip(suppressed)).get("xl/worksheets/sheet1.xml").content;
    assert.ok(suppressedText.includes("first")); assert.ok(!suppressedText.includes("Replacement"));
  }
});

test("DataTables captures structural settings and column overrides before host callbacks", async () => {
  const { host, table } = fixture({ grouped: false });
  let headers = 0, bodies = 0;
  class Override { get header() { headers++; return "Customer"; } }
  class Format { get body() { bodies++; return v => v; } }
  class Settings {
    get exportOptions() { return { format: new Format() }; }
    get columnOptions() { return { 0: new Override() }; }
    get includeFooter() { return false; }
  }
  const blob = await exportDataTable(host, table, "csv", new Settings());
  assert.equal(await blob.text(), "Customer,Amount\r\nfirst,7.5\r\nsecond,12.5\r\n");
  assert.equal(headers, 1); assert.equal(bodies, 1);
});

test("DataTables captures nested PDF band policy before reading native heading metadata", async () => {
  const { host, table } = fixture({ grouped: false });
  const repeats = [], reads = { mode: 0, width: 0, repeats: 0 };
  let mode = "bands", width = 180, headings = 0;
  const policy = { get mode() { reads.mode++; return mode; }, get minimumColumnWidth() { reads.width++; return width; },
    get repeatColumns() { reads.repeats++; return repeats; } };
  const exportData = table.buttons.exportData;
  table.buttons.exportData = options => {
    const data = exportData(options), original = data.header;
    return { ...data, get header() {
      headings++; mode = "reject"; width = 1; repeats.push(999);
      return original;
    } };
  };
  const pdf = await inspectPdf(await exportDataTable(host, table, "pdf", { includeFooter: false,
    pdf: { wideTable: policy, pageSize: { width: 300, height: 360 }, margins: 20, pageNumbers: false, compression: false } }));
  assert.equal(headings, 1); assert.deepEqual(reads, { mode: 1, width: 1, repeats: 1 });
  assert.equal(pdf.pages.length, 2, "The captured 180 point policy produces two bands despite the source callback mutation");
  assert.deepEqual(pdf.pages[0].lines, ["Name", "first", "second"]);
  assert.deepEqual(pdf.pages[1].lines, ["Amount", "7.5", "12.5"]);
});

test("format row limits survive undefined common overrides and explicit shared limits win", async () => {
  for (const format of ["xlsx", "csv", "pdf"]) {
    const { host, table } = fixture({ grouped: false });
    class Limits { get maxRows() { return 1; } }
    await assert.rejects(exportDataTable(host, table, format, { [format]: { limits: new Limits() }, limits: { maxRows: undefined } }), /maxRows/);
    await exportDataTable(host, table, format, { [format]: { limits: { maxRows: 1 } }, limits: { maxRows: 2 } });
  }
  const { host, table } = fixture();
  await assert.rejects(exportDataTable(host, table, "xlsx", { sheetName: "Old" }), /xlsx.sheet.name/);
});

test("partial XLSX button settings inherit registration workbook and sheet policy", async () => {
  const { host, table } = fixture({ grouped: false });
  let delivered, failure;
  registerDataTablesButtons(host, { xlsx: { dateMode: "utc", sheet: { freezeHeader: true, autoFilter: false } },
    save: blob => { delivered = blob; }, onError: error => { failure = error; } });
  await new Promise(resolve => host.ext.buttons.officeimoExcel.action(null, table, null, { officeimo: { xlsx: { sheet: { name: "Analysis" } } } }, resolve));
  assert.equal(failure, undefined);
  const book = await readZip(delivered), worksheet = book.get("xl/worksheets/sheet1.xml").content;
  assert.match(book.get("xl/workbook.xml").content, /name="Analysis"/);
  assert.match(worksheet, /state="frozen"/); assert.doesNotMatch(worksheet, /<autoFilter/);
});

test("common DataTables limits are captured once and shared by source and destination owners", async () => {
  for (const format of ["xlsx", "csv", "pdf"]) {
    const { host, table } = fixture({ grouped: false });
    let reads = 0;
    const limits = { get maxRows() { return ++reads === 1 ? 2 : 0; } };
    await exportDataTable(host, table, format, { limits });
    assert.equal(reads, 1, format);
  }
});
