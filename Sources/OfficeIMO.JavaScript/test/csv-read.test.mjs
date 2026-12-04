import test from "node:test";
import assert from "node:assert/strict";
import { CsvParseError, readCsv } from "../dist/tabular-import/index.js";

const encode = text => new TextEncoder().encode(text);

async function collect(source) {
  const records = [];
  for await (const row of source) records.push(row);
  return records;
}

test("CSV reads lossless string fields across UTF-8, quote and record boundaries", async () => {
  const input = '\uFEFFName;Code;Note\r\n"Łódź 🧪";001;"One\r\n""Two"""\r;=text;\n\n"";\uFEFFkeep';
  const expected = [
    ["Name", "Code", "Note"], ["Łódź 🧪", "001", 'One\r\n"Two"'], ["", "=text", ""], [""], ["", "\uFEFFkeep"]
  ];
  const options = { delimiter: ";" };
  const bytes = encode(input);
  async function* split() { for (const byte of bytes) yield Uint8Array.of(byte); }
  assert.deepEqual(await collect(readCsv(split(), options)), expected);
  assert.deepEqual(await collect(readCsv(input, options)), expected);
  assert.deepEqual(await collect(readCsv(new Blob([bytes]), options)), expected);
  assert.deepEqual(await collect(readCsv("a\tb\tc\t", { delimiter: "\t" })), [["a", "b", "c", ""]]);
  assert.deepEqual(await collect(readCsv("\uFEFF")), []);

  const spanningPair = "a".repeat(65_535) + "🧪";
  assert.deepEqual(await collect(readCsv(spanningPair + ",last")), [[spanningPair, "last"]]);
  for (const malformed of ["A\uD800", "\uDC00B"])
    await assert.rejects(collect(readCsv(malformed)), {
      name: "SyntaxError", message: "CSV text contains an unpaired UTF-16 surrogate."
    });
});

test("CSV reports malformed quotes in logical record coordinates and rejects malformed UTF-8", async () => {
  for (const [input, code] of [
    ['value\r\n"multiline\nvalue",in"side', "UNEXPECTED_QUOTE"],
    ['value\r\n"multiline\nvalue","side"x', "UNEXPECTED_CHARACTER_AFTER_QUOTE"],
    ['value\r\n"multiline\nvalue","side', "UNTERMINATED_QUOTED_FIELD"]
  ]) {
    const records = readCsv(input)[Symbol.asyncIterator]();
    assert.deepEqual((await records.next()).value, ["value"]);
    await assert.rejects(records.next(), error => {
      assert.ok(error instanceof CsvParseError);
      assert.deepEqual({ code: error.code, record: error.record, field: error.field }, { code, record: 2, field: 2 });
      return true;
    });
  }
  await assert.rejects(collect(readCsv([Uint8Array.of(0x61, 0x2c), Uint8Array.of(0xc3)])), {
    name: "SyntaxError", message: "CSV input is not valid UTF-8."
  });
});

test("CSV reads one record without requesting more input and releases a stopped stream", { timeout: 1000 }, async () => {
  let pulls = 0, cancels = 0;
  const stream = new ReadableStream({
    pull(controller) {
      pulls++;
      if (pulls === 1) controller.enqueue(encode("first\r\n"));
      else return new Promise(() => {});
    },
    cancel() { cancels++; return new Promise(() => {}); }
  }, { highWaterMark: 0 });
  const iterator = readCsv(stream)[Symbol.asyncIterator]();
  assert.deepEqual(await iterator.next(), { done: false, value: ["first"] });
  assert.equal(pulls, 1);
  await iterator.return();
  assert.equal(cancels, 1);
  assert.equal(stream.locked, false);
});

test("CSV abort interrupts a pending read and does not wait on input cleanup", { timeout: 1000 }, async () => {
  const controller = new AbortController();
  const reason = new Error("cancel reading");
  let start, cancellation;
  const started = new Promise(resolve => { start = resolve; });
  const stream = new ReadableStream({
    pull() { start(); return new Promise(() => {}); },
    cancel(error) { cancellation = error; return new Promise(() => {}); }
  }, { highWaterMark: 0 });
  const reading = collect(readCsv(stream, { signal: controller.signal }));
  await started;
  controller.abort(reason);
  await assert.rejects(reading, error => error === reason);
  assert.equal(cancellation, reason);
  assert.equal(stream.locked, false);
});

test("CSV limits reject the next field, record or byte before yielding over-budget data", { timeout: 1000 }, async () => {
  for (const [text, limits, key] of [
    ["a,b", { maxColumns: 1 }, "maxColumns"], ["a,b", { maxCells: 1 }, "maxCells"],
    ["a\nb", { maxRows: 1 }, "maxRows"], ["a🧪", { maxInputBytes: 4 }, "maxInputBytes"]
  ]) {
    await assert.rejects(collect(readCsv(text, { limits })), { code: "RESOURCE_LIMIT", message: new RegExp(key) });
  }
  assert.deepEqual(await collect(readCsv("a,b\n", { limits: { maxRows: 1, maxCells: 2, maxColumns: 2 } })), [["a", "b"]]);

  let pulls = 0, returned = false;
  const held = { [Symbol.asyncIterator]() {
    return {
      next() {
        pulls++;
        if (pulls === 1) return Promise.resolve({ value: encode('"1234'), done: false });
        return new Promise(() => {});
      },
      return() { returned = true; return new Promise(() => {}); }
    };
  } };
  await assert.rejects(collect(readCsv(held, { limits: { maxFieldCharacters: 3 } })), {
    code: "RESOURCE_LIMIT", message: /maxFieldCharacters/
  });
  assert.equal(pulls, 1);
  assert.equal(returned, true);
});
