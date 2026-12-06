import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import { runInNewContext } from "node:vm";
import { deflateRawSync } from "node:zlib";
import { openZip } from "../dist/zip/read.js";

function crc32(bytes) {
  let value = 0xffffffff;
  for (const byte of bytes) {
    value ^= byte;
    for (let bit = 0; bit < 8; bit++) value = (value >>> 1) ^ (value & 1 ? 0xedb88320 : 0);
  }
  return (value ^ 0xffffffff) >>> 0;
}

function endRecord(start, length, count = 1, comment = 0) {
  const bytes = Buffer.alloc(22);
  bytes.writeUInt32LE(0x06054b50, 0);
  bytes.writeUInt16LE(count, 8); bytes.writeUInt16LE(count, 10);
  bytes.writeUInt32LE(length, 12); bytes.writeUInt32LE(start, 16); bytes.writeUInt16LE(comment, 20);
  return bytes;
}

/** Use Node's raw compressor and independent fixture headers, not the OfficeIMO ZIP writer. */
function fixture(entries, comment = "") {
  const locals = [], directory = [];
  let offset = 0;
  for (const entry of entries) {
    const name = Buffer.from(entry.name), localName = Buffer.from(entry.localName ?? entry.name);
    const localExtra = entry.localExtra ?? new Uint8Array();
    const content = Buffer.from(entry.content ?? ""), method = entry.method ?? 0, descriptor = entry.descriptor;
    const packed = method === 8 ? deflateRawSync(content) : content, crc = entry.crc ?? crc32(content), size = entry.size ?? content.length;
    const flags = 0x800 | (descriptor ? 8 : 0) | (entry.flags ?? 0), version = descriptor === "zip64" ? 45 : 20;

    const local = Buffer.alloc(30);
    local.writeUInt32LE(0x04034b50, 0); local.writeUInt16LE(version, 4);
    local.writeUInt16LE(flags, 6); local.writeUInt16LE(method, 8);
    if (!descriptor) { local.writeUInt32LE(crc, 14); local.writeUInt32LE(packed.length, 18); local.writeUInt32LE(size, 22); }
    local.writeUInt16LE(localName.length, 26); local.writeUInt16LE(localExtra.length, 28);
    locals.push(local, localName, localExtra, packed);
    let descriptorLength = 0;
    if (descriptor) {
      const signed = descriptor !== "unsigned", start = signed ? 4 : 0;
      const record = Buffer.alloc(start + (descriptor === "zip64" ? 20 : 12));
      if (signed) record.writeUInt32LE(0x08074b50, 0);
      record.writeUInt32LE(crc, start); record.writeUInt32LE(packed.length, start + 4);
      record.writeUInt32LE(size, start + (descriptor === "zip64" ? 12 : 8));
      locals.push(record); descriptorLength = record.length;
    }

    const central = Buffer.alloc(46);
    central.writeUInt32LE(0x02014b50, 0); central.writeUInt16LE(version, 6);
    central.writeUInt16LE(flags, 8); central.writeUInt16LE(method, 10); central.writeUInt32LE(crc, 16);
    central.writeUInt32LE(packed.length, 20); central.writeUInt32LE(size, 24);
    central.writeUInt16LE(name.length, 28); central.writeUInt32LE(offset, 42);
    directory.push(Buffer.concat([central, name]));
    offset += local.length + localName.length + localExtra.length + packed.length + descriptorLength;
  }
  const records = Buffer.concat(directory.reverse()), note = Buffer.from(comment);
  const end = endRecord(offset, records.length, entries.length, note.length);
  return Buffer.concat([...locals, records, end, note]);
}

test("ZIP entry reads accept an existing XLSX Blob and independently written stored and deflated members", async () => {
  const workbook = await readFile(new URL("../../OfficeIMO.TestAssets/Documents/BasicExcel.xlsx", import.meta.url));
  const archive = await openZip(new Blob([workbook]));
  assert.equal(archive.entrySize("XL/WORKBOOK.XML"), 2332);
  assert.equal(archive.entrySize("xl/workbook.xml/"), undefined);
  assert.match(new TextDecoder().decode(await archive.read("xl/sharedStrings.xml")), /<si><t>This is test<\/t><\/si>/);

  const bytes = fixture([{ name: "folder/" }, { name: "folder/żółć.txt", content: "żółć" },
    { name: "signed", content: "ZIP descriptor", method: 8, descriptor: "signed" },
    { name: "unsigned", content: "unsignatured descriptor", method: 8, descriptor: "unsigned" }], "Archive comment");
  const snapshot = runInNewContext("new Uint8Array(bytes)", { bytes });
  const standard = await openZip(snapshot);
  snapshot.fill(0);
  assert.equal(standard.entrySize("folder"), undefined);
  assert.equal(standard.entrySize("folder/"), undefined);
  const decoder = new TextDecoder(), stored = await standard.read("folder/żółć.txt");
  assert.equal(decoder.decode(stored), "żółć");
  stored.fill(0);
  assert.equal(decoder.decode(await standard.read("folder/żółć.txt")), "żółć");
  assert.equal(decoder.decode(await standard.read("signed")), "ZIP descriptor");
  assert.equal(decoder.decode(await standard.read("unsigned")), "unsignatured descriptor");
});

test("ZIP entry reads reject inconsistent headers, decoded size and CRC before completing", async () => {
  for (const [member, error] of [
    [{ name: "one", localName: "two", content: "text" }, /local entry name differs/],
    [{ name: "one", content: "text", crc: 0 }, /entry size or CRC differs/],
    [{ name: "one", content: "text", method: 8, size: 2 }, /expanded bytes exceed the declared size/],
    [{ name: "one", content: "text", method: 8, size: 5 }, /entry size or CRC differs/]
  ]) {
    const archive = await openZip(fixture([member]));
    await assert.rejects(archive.read("one"), error);
  }
});

test("ZIP selects the framed directory before trusting terminal-looking comment or member bytes", async () => {
  const entries = [{ name: "part", content: "from the actual member" }];
  const plain = fixture(entries), start = plain.readUInt32LE(plain.length - 6), maximum = plain.length - 22 - start;
  for (const comment of [endRecord(0, 1), endRecord(0, plain.length), endRecord(start, plain.length - start)]) {
    for (const options of [{}, { limits: { maxDirectoryBytes: maximum } }]) {
      const archive = await openZip(fixture(entries, comment), options);
      assert.equal(new TextDecoder().decode(await archive.read("part")), "from the actual member");
    }
  }

  const prefix = Buffer.from("A stored part contains a terminal-looking marker. ");
  const falseLengths = [maximum + 1, maximum, maximum, maximum];
  const memberOffset = 30 + Buffer.byteLength("part");
  const emptyMarkerOffset = memberOffset + prefix.length;
  const payloadLength = prefix.length + 22 + falseLengths.reduce((total, length) => total + length + 22, 0);
  const withMarkers = fixture([{ name: "part", content: Buffer.alloc(payloadLength) }]);
  const emptyMarker = endRecord(emptyMarkerOffset, 0, 0, withMarkers.length - emptyMarkerOffset - 22);
  const fragments = [prefix, emptyMarker];
  let directoryOffset = emptyMarkerOffset + 22;
  for (const [index, length] of falseLengths.entries()) {
    const last = index === falseLengths.length - 1;
    const lookalike = last ? Buffer.from(plain.subarray(start, start + maximum)) : Buffer.alloc(length);
    lookalike.writeUInt32LE(0x02014b50, 0);
    // The last candidate has complete framing but cannot point to a local header before the directory.
    if (last) lookalike.writeUInt32LE(directoryOffset, 42);
    const markerOffset = directoryOffset + length;
    fragments.push(lookalike, endRecord(directoryOffset, length, 1, withMarkers.length - markerOffset - 22));
    directoryOffset = markerOffset + 22;
  }
  const payload = Buffer.concat(fragments);
  const stored = new Blob([fixture([{ name: "part", content: payload }])]);
  for (const options of [{}, { limits: { maxDirectoryBytes: maximum } }]) {
    const archive = await openZip(stored, options);
    assert.deepEqual(Buffer.from(await archive.read("part")), payload);
  }

  const empty = await openZip(fixture([], endRecord(0, 22)));
  assert.equal(empty.entrySize("part"), undefined);

  const split = fixture(entries, endRecord(0, plain.length));
  split.writeUInt16LE(1, plain.length - 18);
  await assert.rejects(openZip(split), /Split ZIP archives/);
  const zip64 = fixture(entries, endRecord(0, plain.length));
  zip64.writeUInt16LE(65535, plain.length - 12);
  await assert.rejects(openZip(zip64), { code: "ZIP64_REQUIRED" });
});

test("ZIP verifies a distant directory signature before enforcing its claimed length", async () => {
  const name = "part", localHeaderBytes = 30 + Buffer.byteLength(name);
  const marker = 80_000;
  const payload = Buffer.alloc(marker + 22);
  payload.writeUInt32LE(0x02014b50, 0);
  const plain = fixture([{ name, content: payload }]);
  const commentLength = plain.length - localHeaderBytes - marker - 22;
  endRecord(localHeaderBytes, marker, 1, commentLength).copy(payload, marker);

  const source = fixture([{ name, content: payload }]);
  const archive = await openZip(new Blob([source]), { limits: { maxDirectoryBytes: 50 } });
  assert.deepEqual(Buffer.from(await archive.read(name)), payload);
});

test("ZIP applies limits to the complete directory even when the comment contains a valid subset", async () => {
  const entries = [{ name: "part", content: "first" }, { name: "another", content: "same archive" }];
  const plain = fixture(entries);
  const start = plain.readUInt32LE(plain.length - 6);
  const firstLength = 46 + plain.readUInt16LE(start + 28) + plain.readUInt16LE(start + 30) + plain.readUInt16LE(start + 32);
  const firstRecord = plain.subarray(start, start + firstLength);
  // The maximum legal comment puts the real directory before the bounded tail window.
  const padding = Buffer.alloc(65_535 - firstLength - 22);
  const note = Buffer.concat([padding, firstRecord, endRecord(plain.length + padding.length, firstLength)]);
  const bytes = new Blob([fixture(entries, note)]);
  const archive = await openZip(bytes);
  assert.equal(archive.entrySize("part"), 5);
  assert.equal(archive.entrySize("another"), 12);
  await assert.rejects(openZip(bytes, { limits: { maxEntries: 1 } }), {
    code: "RESOURCE_LIMIT", message: /maxEntries/
  });
  await assert.rejects(openZip(bytes, { limits: { maxDirectoryBytes: firstLength } }), {
    code: "RESOURCE_LIMIT", message: /maxDirectoryBytes/
  });
});

test("ZIP directory rejects colliding paths, unsupported flags, split archives and ZIP64 descriptors", async () => {
  await assert.rejects(openZip(fixture([{ name: "xl/Book.xml" }, { name: "XL/book.XML" }])), /duplicate entry name/);
  await assert.rejects(openZip(fixture([{ name: "../part" }])), /unsafe entry name/);
  await assert.rejects(openZip(fixture([{ name: "encrypted", flags: 1 }])), { code: "NOT_SUPPORTED" });
  await assert.rejects(openZip(fixture([{ name: "unsupported", method: 9 }])), /compression method 9/);
  const split = fixture([{ name: "one" }]);
  split.writeUInt16LE(1, split.length - 18);
  await assert.rejects(openZip(split), /Split ZIP archives/);
  const largeDirectory = fixture([{ name: "one" }]);
  largeDirectory.writeUInt16LE(65535, largeDirectory.length - 12);
  await assert.rejects(openZip(largeDirectory), { code: "ZIP64_REQUIRED" });
  const large = await openZip(fixture([{ name: "large", content: "zip64", method: 8, descriptor: "zip64" }]));
  await assert.rejects(large.read("large"), { code: "ZIP64_REQUIRED" });
  const localExtra = Buffer.alloc(20);
  localExtra.writeUInt16LE(1, 0); localExtra.writeUInt16LE(16, 2); localExtra.writeBigUInt64LE(1n, 4);
  const zip64Extra = await openZip(fixture([{ name: "large", content: "zip64", method: 8, localExtra }]));
  await assert.rejects(zip64Extra.read("large"), { code: "ZIP64_REQUIRED" });
});

test("ZIP bounds apply to the archive, directory and distinct entries before materialization", async () => {
  const bytes = fixture([{ name: "one", content: "12345" }, { name: "two", content: "abcdef" }]);
  for (const [limit, value] of [["maxInputBytes", bytes.length - 1], ["maxEntries", 1], ["maxDirectoryBytes", 8]]) {
    await assert.rejects(openZip(bytes, { limits: { [limit]: value } }), { code: "RESOURCE_LIMIT", message: new RegExp(limit) });
  }
  const archive = await openZip(bytes, { limits: { maxEntryBytes: 6, maxInflatedBytes: 10 } });
  await assert.rejects(archive.read("one", { maxBytes: 4 }), { code: "RESOURCE_LIMIT", message: /maxBytes/ });
  assert.equal((await archive.read("one")).length, 5);
  assert.equal((await archive.read("ONE")).length, 5);
  await assert.rejects(archive.read("two"), { code: "RESOURCE_LIMIT", message: /maxInflatedBytes/ });
  const capped = await openZip(bytes, { limits: { maxEntryBytes: 4 } });
  await assert.rejects(capped.read("one"), { code: "RESOURCE_LIMIT", message: /maxEntryBytes/ });
});

test("an entry can be cancelled during inflation without poisoning its reusable ZIP reader", async () => {
  const payload = "an import row to read\n".repeat(8000);
  const archiveController = new AbortController(), entryController = new AbortController();
  const archive = await openZip(fixture([{ name: "large", content: payload, method: 8 }]), { signal: archiveController.signal });
  const reader = archive.chunks("large", { signal: entryController.signal })[Symbol.asyncIterator]();
  const first = await reader.next();
  assert.equal(first.done, false);
  assert.ok(first.value.length > 0);
  const cancellation = new Error("import cancelled");
  entryController.abort(cancellation);
  await assert.rejects(reader.next(), error => error === cancellation);
  assert.equal(new TextDecoder().decode(await archive.read("large")), payload);
  archiveController.abort(cancellation);
  await assert.rejects(archive.read("large"), error => error === cancellation);
});
