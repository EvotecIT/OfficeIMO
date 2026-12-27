import test from "node:test";
import assert from "node:assert/strict";
import { deflateSync } from "node:zlib";
import { readCsv } from "../dist/csv/read.js";
import { writePdfDocument } from "../dist/pdf/index.js";
import { Crc32, ZipWriter } from "../dist/zip/index.js";
import { openZip } from "../dist/zip/read.js";

function chunk(type, data = Buffer.alloc(0)) {
  const name = Buffer.from(type), crc = new Crc32(); crc.update(name); crc.update(data);
  const size = Buffer.alloc(4), checksum = Buffer.alloc(4); size.writeUInt32BE(data.length); checksum.writeUInt32BE(crc.value);
  return Buffer.concat([size, name, data, checksum]);
}

test("exports and imports never release a stream reader, which can freeze Safari", async t => {
  let readers = 0;
  const getReader = ReadableStream.prototype.getReader;
  t.mock.method(ReadableStream.prototype, "getReader", function (...args) { readers++; return getReader.apply(this, args); });
  const release = t.mock.method(ReadableStreamDefaultReader.prototype, "releaseLock");
  async function uses(count, action) { const before = readers; await action(); assert.ok(readers - before >= count); }

  let archive;
  await uses(1, async () => {
    const zip = new ZipWriter(); await zip.add("a.txt", new TextEncoder().encode("text ".repeat(100))); archive = await zip.toBlob();
  });
  await uses(1, async () => {
    assert.equal((await (await openZip(archive)).read("a.txt")).length, 500);
  });
  await uses(1, async () => { for await (const row of readCsv(new Blob(["a,b"]).stream())) assert.deepEqual(row, ["a", "b"]); });
  // The alpha channel makes the writer decode the picture, which takes one pass for the pixels and one for the checksum.
  const header = Buffer.from([0, 0, 0, 1, 0, 0, 0, 1, 8, 6, 0, 0, 0]);
  const data = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", header), chunk("IDAT", deflateSync(Buffer.from([0, 1, 2, 3, 4]))), chunk("IEND")]);
  await uses(3, async () => { assert.ok((await writePdfDocument([{ kind: "image", image: { format: "png", data } }])).size); });
  assert.equal(release.mock.callCount(), 0);
});
