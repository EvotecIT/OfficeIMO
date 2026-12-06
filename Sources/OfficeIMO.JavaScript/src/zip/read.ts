import { NotSupportedError, OfficeIMOError } from "../core/errors.js";
import { checkAbort, pause, taskYieldDue, withAbort } from "../core/iteration.js";
import { captureFields } from "../internal/capture.js";
import { Crc32 } from "../internal/crc32.js";
import { validateEntryName, zipLimit } from "./format.js";

export interface ZipReadLimits {
  readonly maxInputBytes?: number;
  readonly maxEntries?: number;
  readonly maxDirectoryBytes?: number;
  readonly maxEntryBytes?: number;
  /** Declared expanded bytes of distinct entries accepted for reading. */
  readonly maxInflatedBytes?: number;
}

interface ZipReadOptions {
  readonly signal?: AbortSignal;
  readonly limits?: ZipReadLimits;
}

interface EntryReadOptions {
  readonly signal?: AbortSignal;
  readonly maxBytes?: number;
}

export interface ZipArchive {
  /** Declared expanded bytes of a regular entry. Directories and missing entries return undefined. */
  entrySize(name: string): number | undefined;
  read(name: string, options?: EntryReadOptions): Promise<Uint8Array<ArrayBuffer>>;
  /** Entry integrity is checked before the iterator completes. */
  chunks(name: string, options?: EntryReadOptions): AsyncIterable<Uint8Array<ArrayBuffer>>;
}

interface ZipSource {
  readonly length: number;
  read(offset: number, length: number, signal?: AbortSignal): Promise<Uint8Array<ArrayBuffer>>;
}

interface DirectoryRecord {
  readonly count: number;
  readonly length: number;
  readonly start: number;
  readonly fits: boolean;
  readonly zip64: boolean;
  readonly split: boolean;
}

interface DirectoryFrame {
  readonly count: number;
  readonly end: number;
  readonly latestLocalEnd: number;
}

interface DirectoryWindow {
  readonly offset: number;
  readonly bytes: Uint8Array<ArrayBuffer>;
  readonly data: DataView;
  readonly frames: Map<number, DirectoryFrame>;
}

interface DirectoryPrefixProbe {
  offset: number;
  data?: DataView;
  bytesRead: number;
  headersRead: number;
}

interface DirectoryEntry {
  readonly name: string;
  readonly directory: boolean;
  readonly offset: number;
  readonly flags: number;
  readonly method: number;
  readonly compressed: number;
  readonly size: number;
  readonly crc: number;
  end: number;
}

const mib = 1024 * 1024;
const defaults = { maxInputBytes: 64 * mib, maxEntries: 4096, maxDirectoryBytes: 4 * mib, maxEntryBytes: 64 * mib, maxInflatedBytes: 128 * mib };
const limitNames = ["maxInputBytes", "maxEntries", "maxDirectoryBytes", "maxEntryBytes", "maxInflatedBytes"] as const;
const directoryHeaderBytes = 46, probeBlockBytes = 4096, maxProbeBytes = 8 * mib, maxProbeHeaders = 65535;
let decoder: TextDecoder | undefined;
const directoryHeader = 0x02014b50, localHeader = 0x04034b50, directoryEnd = 0x06054b50, descriptorMarker = 0x08074b50, zip64Locator = 0x07064b50;
const descriptorFlag = 8, utf8Flag = 0x800;

function invalid(reason: string): TypeError { return new TypeError("Invalid ZIP: " + reason + "."); }
function zip64(): never { throw new OfficeIMOError("ZIP64_REQUIRED", "ZIP64 input is not supported."); }
function checkLimit(name: string, value: number, maximum: number): void {
  if (value > maximum) throw new OfficeIMOError("RESOURCE_LIMIT", name + " exceeded (" + value + " > " + maximum + ").");
}
function validateLimit(name: string, value: number): void {
  if (!Number.isSafeInteger(value) || value < 0) throw new RangeError(name + " must be a nonnegative safe integer.");
}
function view(bytes: Uint8Array): DataView { return new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength); }
function u16(data: DataView, offset: number): number { return data.getUint16(offset, true); }
function u32(data: DataView, offset: number): number { return data.getUint32(offset, true); }
// Package part names compare ASCII case-insensitively. A directory cannot alias a part.
function nameKey(name: string): string { return name.replace(/[A-Z]/g, letter => letter.toLowerCase()); }

function ranges(input: Blob | Uint8Array, maximum: number): ZipSource {
  if (ArrayBuffer.isView(input) && Object.prototype.toString.call(input) === "[object Uint8Array]") {
    checkLimit("maxInputBytes", input.byteLength, maximum);
    if (input.byteLength >= zipLimit) zip64();
    const bytes = new Uint8Array(input);
    return { length: bytes.length, async read(offset, length, signal) { checkAbort(signal); return bytes.slice(offset, offset + length); } };
  }
  let blob: Blob;
  try { blob = Blob.prototype.slice.call(input); }
  catch { throw new TypeError("ZIP input must be a Blob or Uint8Array."); }
  checkLimit("maxInputBytes", blob.size, maximum);
  if (blob.size >= zipLimit) zip64();
  return { length: blob.size, async read(offset, length, signal) {
    checkAbort(signal);
    const bytes = await withAbort(blob.slice(offset, offset + length).arrayBuffer(), signal);
    checkAbort(signal);
    if (bytes.byteLength !== length) throw invalid("truncated byte range");
    return new Uint8Array(bytes);
  } };
}

function entryName(bytes: Uint8Array, flags: number): string {
  if (!(flags & utf8Flag) && bytes.some(byte => byte >= 128)) throw new NotSupportedError("Non-UTF-8 ZIP entry names");
  let name: string;
  try { name = (decoder ??= new TextDecoder("utf-8", { fatal: true, ignoreBOM: true })).decode(bytes); }
  catch { throw invalid("malformed UTF-8 entry name"); }
  try { validateEntryName(name.endsWith("/") ? name.slice(0, -1) : name); }
  catch { throw invalid("unsafe entry name"); }
  return name;
}

function validateExtras(data: DataView, start: number, end: number, allowEmptyLocalReservation = false): void {
  let offset = start;
  while (offset < end) {
    if (end - offset < 4) throw invalid("truncated extra field");
    const type = u16(data, offset), length = u16(data, offset + 2);
    offset += 4 + length;
    if (offset > end) throw invalid("extra field overflows its header");
    if (type === 1) {
      // Some producers reserve two zero sizes in a classic local header and retain the actual 32-bit sizes.
      if (!allowEmptyLocalReservation || length !== 16 || data.getBigUint64(offset - 16, true) !== 0n ||
          data.getBigUint64(offset - 8, true) !== 0n) zip64();
      allowEmptyLocalReservation = false;
    }
    if (type === 0x7075) throw new NotSupportedError("Alternate Unicode ZIP entry names");
  }
}

function directoryRecord(tail: DataView, offset: number, absoluteOffset: number): DirectoryRecord {
  const count = u16(tail, offset + 10), length = u32(tail, offset + 12), start = u32(tail, offset + 16);
  const aligned = start + length === absoluteOffset;
  return {
    count, length, start, fits: aligned && length >= count * directoryHeaderBytes,
    zip64: count === 65535 || length === zipLimit || start === zipLimit ||
      (!aligned && offset >= 20 && u32(tail, offset - 20) === zip64Locator),
    split: u16(tail, offset + 4) !== 0 || u16(tail, offset + 6) !== 0 || u16(tail, offset + 8) !== count,
  };
}

function checkDirectoryRecord(record: DirectoryRecord, limits: Readonly<Required<ZipReadLimits>>): void {
  if (record.zip64) zip64();
  if (record.split) throw new NotSupportedError("Split ZIP archives");
  checkLimit("maxEntries", record.count, limits.maxEntries);
  checkLimit("maxDirectoryBytes", record.length, limits.maxDirectoryBytes);
  if (!record.fits) throw invalid("central directory bounds");
}

function nextDirectoryHeader(data: DataView, offset: number): number {
  return offset + directoryHeaderBytes + u16(data, offset + 28) + u16(data, offset + 30) + u16(data, offset + 32);
}

function localEntryMinimumEnd(data: DataView, offset: number): number {
  const local = u32(data, offset + 42), compressed = u32(data, offset + 20);
  // ZIP64 markers remain available to the format checks after a candidate is selected.
  return local === zipLimit || compressed === zipLimit ? 0 : local + 30 + compressed;
}

/** Reuse the fixed-header chain across candidates in the bounded directory window. */
async function directoryFrame(data: DataView, offset: number, cache: Map<number, DirectoryFrame>,
  signal?: AbortSignal): Promise<DirectoryFrame> {
  const starts: number[] = [];
  let frame = cache.get(offset);
  while (frame === undefined) {
    if (offset + directoryHeaderBytes > data.byteLength || u32(data, offset) !== directoryHeader) {
      frame = { count: 0, end: offset, latestLocalEnd: 0 };
      break;
    }
    starts.push(offset);
    offset = nextDirectoryHeader(data, offset);
    frame = cache.get(offset);
    if ((starts.length & 255) === 0) { if (taskYieldDue()) await pause(); checkAbort(signal); }
  }
  for (let index = starts.length - 1; index >= 0; index--) {
    const header = starts[index]!;
    const localEnd = localEntryMinimumEnd(data, header);
    frame = { count: frame.count + 1, end: frame.end, latestLocalEnd: Math.max(localEnd, frame.latestLocalEnd) };
    cache.set(header, frame);
    if ((index & 255) === 0) { if (taskYieldDue()) await pause(); checkAbort(signal); }
  }
  return frame;
}

/** Prove directory framing beyond the window with small, cumulatively bounded reads. */
async function probeDirectoryPrefix(source: ZipSource, record: DirectoryRecord, window: DirectoryWindow,
  probe: DirectoryPrefixProbe, signal?: AbortSignal): Promise<"verified" | "malformed" | "exhausted"> {
  const end = record.start + record.length;
  let offset = record.start, count = 0;
  while (offset < window.offset && count < record.count) {
    if (offset + directoryHeaderBytes > end) return "malformed";
    if (probe.headersRead === maxProbeHeaders) return "exhausted";
    probe.headersRead++;

    let data = probe.data;
    if (!data || offset < probe.offset || offset + directoryHeaderBytes > probe.offset + data.byteLength) {
      const length = Math.min(probeBlockBytes, end - offset, maxProbeBytes - probe.bytesRead);
      if (length < directoryHeaderBytes) return "exhausted";
      probe.data = data = view(await source.read(offset, length, signal));
      probe.offset = offset;
      probe.bytesRead += length;
    }
    const header = offset - probe.offset;
    if (u32(data, header) !== directoryHeader || localEntryMinimumEnd(data, header) > record.start) return "malformed";
    offset = probe.offset + nextDirectoryHeader(data, header);
    count++;
    if ((probe.headersRead & 255) === 0) { if (taskYieldDue()) await pause(); checkAbort(signal); }
  }
  if (count === record.count) return offset === end ? "verified" : "malformed";
  if (offset + directoryHeaderBytes > end) return "malformed";

  const suffix = await directoryFrame(window.data, offset - window.offset, window.frames, signal);
  return window.offset + suffix.end === end && count + suffix.count === record.count && suffix.latestLocalEnd <= record.start
    ? "verified" : "malformed";
}

async function findDirectory(source: ZipSource, limits: Readonly<Required<ZipReadLimits>>, signal?: AbortSignal):
    Promise<{ record: DirectoryRecord; bytes: Uint8Array<ArrayBuffer> }> {
  // The end record is 22 bytes followed by a comment of at most 65,535 bytes.
  const tailOffset = Math.max(0, source.length - 65557);
  const tailBytes = await source.read(tailOffset, source.length - tailOffset, signal), tail = view(tailBytes);
  const earliest = Math.max(0, tailOffset - limits.maxDirectoryBytes);
  const frames = new Map<number, DirectoryFrame>();
  let window: DirectoryWindow = { offset: tailOffset, bytes: tailBytes, data: tail, frames };
  const prefix: DirectoryPrefixProbe = { offset: 0, bytesRead: 0, headersRead: 0 };
  let fallback: DirectoryRecord | undefined;
  let framingError: string | undefined;
  // The actual end record comes before every marker in its comment.
  for (let candidate = 0; candidate <= tail.byteLength - 22; candidate++) {
    if ((candidate & 255) === 255) { if (taskYieldDue()) await pause(); checkAbort(signal); }
    if (u32(tail, candidate) !== directoryEnd || candidate + 22 + u16(tail, candidate + 20) !== tail.byteLength) continue;
    const record = directoryRecord(tail, candidate, tailOffset + candidate);
    fallback ??= record;
    if (!record.fits) continue;
    const { count, length, start } = record;
    if (length === 0) {
      // Bytes before an empty directory can contain a false marker. Defer that case to the fallback.
      if (start !== 0) continue;
      checkDirectoryRecord(record, limits);
      return { record, bytes: tailBytes.subarray(0, 0) };
    }
    if (count === 0) {
      if (record === fallback) framingError = "central directory length does not match the entry count";
      continue;
    }
    if (start < earliest) {
      const result = await probeDirectoryPrefix(source, record, window, prefix, signal);
      // The claimed length exceeds the limit, so an exhausted probe also fails conservatively.
      if (result !== "malformed") checkDirectoryRecord(record, limits);
      if (record === fallback) framingError = "central directory framing";
      continue;
    }
    if (start < window.offset) {
      // One extension covers every in-budget directory ending in the observed tail.
      const bytes = await source.read(earliest, source.length - earliest, signal);
      frames.clear();
      window = { offset: earliest, bytes, data: view(bytes), frames };
    }
    const offset = start - window.offset, end = tailOffset + candidate - window.offset;
    const frame = await directoryFrame(window.data, offset, frames, signal);
    if (frame.end === end && frame.count === count && frame.latestLocalEnd <= start) {
      checkDirectoryRecord(record, limits);
      return { record, bytes: window.bytes.subarray(offset, end) };
    }
    if (record === fallback) {
      if (frame.count === 0) framingError = "central directory entry header";
      else if (frame.latestLocalEnd > start) framingError = "entry bounds";
      else framingError = "central directory framing";
    }
  }
  if (!fallback) throw invalid("missing end of central directory");
  checkDirectoryRecord(fallback, limits);
  if (fallback.length === 0) return { record: fallback, bytes: tailBytes.subarray(0, 0) };
  throw invalid(framingError ?? "central directory bounds");
}

async function readDirectory(source: ZipSource, limits: Readonly<Required<ZipReadLimits>>, signal?: AbortSignal): Promise<Map<string, DirectoryEntry>> {
  const { record: { count, start }, bytes } = await findDirectory(source, limits, signal);
  const data = view(bytes);
  const entries = new Map<string, DirectoryEntry>(), ordered: DirectoryEntry[] = [];
  let offset = 0;
  for (let index = 0; index < count; index++) {
    const flags = u16(data, offset + 8), method = u16(data, offset + 10), crc = u32(data, offset + 16);
    const compressed = u32(data, offset + 20), size = u32(data, offset + 24), local = u32(data, offset + 42);
    if (compressed === zipLimit || size === zipLimit || local === zipLimit || u16(data, offset + 34) === 65535) zip64();
    if (u16(data, offset + 34)) throw new NotSupportedError("Split ZIP entries");
    if (flags & 0x2041) throw new NotSupportedError("Encrypted ZIP entries");
    if (method !== 0 && method !== 8) throw new NotSupportedError("ZIP compression method " + method);
    if (flags & ~(method === 8 ? 0x80e : 0x808)) throw new NotSupportedError("ZIP entry flags " + flags);
    const nameStart = offset + 46, nameEnd = nameStart + u16(data, offset + 28), extraEnd = nameEnd + u16(data, offset + 30);
    const next = extraEnd + u16(data, offset + 32);
    if (local + 30 > start || compressed > start - local - 30) throw invalid("entry bounds");
    validateExtras(data, nameEnd, extraEnd);
    const name = entryName(bytes.subarray(nameStart, nameEnd), flags);
    const directory = name.endsWith("/"), key = nameKey(directory ? name.slice(0, -1) : name);
    if (entries.has(key)) throw invalid("duplicate entry name " + name);
    if ((method === 0 && compressed !== size) || (directory && size !== 0)) throw invalid("inconsistent entry size");
    const entry = { name, directory, offset: local, flags, method, compressed, size, crc, end: start };
    entries.set(key, entry); ordered.push(entry); offset = next;
    if ((index & 255) === 255) { if (taskYieldDue()) await pause(); checkAbort(signal); }
  }
  ordered.sort((first, second) => first.offset - second.offset);
  for (let index = 0; index + 1 < ordered.length; index++) {
    const current = ordered[index]!, next = ordered[index + 1]!;
    if (current.offset + 30 + current.compressed > next.offset) throw invalid("overlapping entries");
    current.end = next.offset;
  }
  checkAbort(signal);
  return entries;
}

async function locate(source: ZipSource, entry: DirectoryEntry, signal?: AbortSignal): Promise<number> {
  const header = view(await source.read(entry.offset, 30, signal));
  if (u32(header, 0) !== localHeader || u16(header, 6) !== entry.flags || u16(header, 8) !== entry.method) throw invalid("inconsistent local header for " + entry.name);
  const descriptor = (entry.flags & descriptorFlag) !== 0, version = u16(header, 4);
  const crc = u32(header, 14), compressed = u32(header, 18), size = u32(header, 22);
  if (compressed === zipLimit || size === zipLimit) zip64();
  if ((crc !== entry.crc && !(descriptor && crc === 0)) || (size !== entry.size && !(descriptor && size === 0)) ||
      (compressed !== entry.compressed && !(descriptor && compressed === 0))) throw invalid("inconsistent local entry sizes or CRC");
  const nameLength = u16(header, 26), extraLength = u16(header, 28), start = entry.offset + 30 + nameLength + extraLength;
  const dataEnd = start + entry.compressed;
  if (dataEnd > entry.end) throw invalid("local entry overflows its range");
  const names = await source.read(entry.offset + 30, nameLength + extraLength, signal);
  if (entryName(names.subarray(0, nameLength), entry.flags) !== entry.name) throw invalid("local entry name differs from the directory");
  validateExtras(view(names), nameLength, names.length, version === 20 && !descriptor);
  if (descriptor) await validateDescriptor(source, entry, dataEnd, version, signal);
  return start;
}

async function validateDescriptor(source: ZipSource, entry: DirectoryEntry, offset: number, version: number, signal?: AbortSignal): Promise<void> {
  const data = view(await source.read(offset, Math.min(24, entry.end - offset), signal));
  const classic = (at: number) => data.byteLength >= at + 12 && u32(data, at) === entry.crc &&
    u32(data, at + 4) === entry.compressed && u32(data, at + 8) === entry.size;
  const large = (at: number) => data.byteLength >= at + 20 && u32(data, at) === entry.crc && u32(data, at + 4) === entry.compressed &&
    u32(data, at + 8) === 0 && u32(data, at + 12) === entry.size && u32(data, at + 16) === 0;
  const signed = data.byteLength >= 4 && u32(data, 0) === descriptorMarker;
  const valid = classic(0) || (signed && classic(4));
  if ((!valid || version >= 45) && (large(0) || (signed && large(4)))) zip64();
  if (!valid) throw invalid("missing or inconsistent data descriptor");
}

async function* byteRanges(source: ZipSource, start: number, length: number, chunkSize: number, signal?: AbortSignal): AsyncGenerator<Uint8Array<ArrayBuffer>> {
  const end = start + length;
  for (let offset = start; offset < end; offset += chunkSize) yield await source.read(offset, Math.min(chunkSize, end - offset), signal);
}

async function* inflate(source: ZipSource, start: number, length: number, signal?: AbortSignal): AsyncGenerator<Uint8Array<ArrayBuffer>> {
  let decompression: DecompressionStream;
  try { decompression = new DecompressionStream("deflate-raw"); }
  catch (cause) { throw new OfficeIMOError("PLATFORM_UNAVAILABLE", 'ZIP DEFLATE requires native DecompressionStream("deflate-raw").', { cause }); }
  // Small compressed pulls limit buffering ahead of decoded-byte checks.
  const chunks = byteRanges(source, start, length, 4096, signal);
  const input = new ReadableStream<Uint8Array<ArrayBuffer>>({ async pull(controller) {
    const item = await chunks.next();
    if (item.done) controller.close(); else controller.enqueue(item.value);
  }, async cancel() { await chunks.return(undefined); } }, { highWaterMark: 0 });
  const reader = input.pipeThrough(decompression).getReader();
  let drained = false;
  try {
    while (true) {
      const { value, done } = await withAbort(reader.read(), signal).catch(error => {
        checkAbort(signal);
        throw new TypeError("Invalid ZIP DEFLATE data.", { cause: error });
      });
      if (done) { drained = true; break; }
      yield value;
    }
  } finally {
    if (!drained) void reader.cancel(signal?.reason).catch(() => {});
    reader.releaseLock();
  }
}

/** Index a classic ZIP package and read requested entries without walking unused payloads. */
export async function openZip(input: Blob | Uint8Array, options: ZipReadOptions = {}): Promise<ZipArchive> {
  const { signal, limits: inputLimits } = captureFields(options, ["signal", "limits"]);
  checkAbort(signal);
  if (inputLimits !== undefined && (!inputLimits || typeof inputLimits !== "object" || Array.isArray(inputLimits))) throw new TypeError("ZIP read limits must be an object.");
  const requested = captureFields(inputLimits ?? {}, limitNames), limits = { ...defaults };
  for (const name of limitNames) {
    const value = requested[name];
    if (value !== undefined) { validateLimit(name, value); limits[name] = value; }
  }
  const source = ranges(input, limits.maxInputBytes), entries = await readDirectory(source, limits, signal);
  const accepted = new Set<DirectoryEntry>();
  let inflated = 0;

  function prepare(name: string, settings: EntryReadOptions) {
    const { signal: entrySignal, maxBytes } = captureFields(settings, ["signal", "maxBytes"]);
    const active = signal && entrySignal && signal !== entrySignal ? AbortSignal.any([signal, entrySignal]) : entrySignal ?? signal;
    checkAbort(active);
    const entry = entries.get(nameKey(name));
    if (!entry || entry.directory) throw invalid("missing entry " + name);
    if (maxBytes !== undefined) validateLimit("maxBytes", maxBytes);
    checkLimit("maxEntryBytes", entry.size, limits.maxEntryBytes);
    if (maxBytes !== undefined) checkLimit("maxBytes", entry.size, maxBytes);
    if (!accepted.has(entry)) {
      checkLimit("maxInflatedBytes", inflated + entry.size, limits.maxInflatedBytes);
      inflated += entry.size; accepted.add(entry);
    }
    return { entry, active };
  }

  async function* verified(entry: DirectoryEntry, start: number, active?: AbortSignal): AsyncGenerator<Uint8Array<ArrayBuffer>> {
    const chunks = entry.method === 0 ? byteRanges(source, start, entry.compressed, 65536, active) : inflate(source, start, entry.compressed, active);
    const crc = new Crc32();
    let bytes = 0;
    for await (const chunk of chunks) {
      checkAbort(active);
      bytes += chunk.length;
      if (bytes > entry.size) throw invalid("expanded bytes exceed the declared size for " + entry.name);
      crc.update(chunk);
      yield chunk;
      if (taskYieldDue()) await pause();
    }
    checkAbort(active);
    if (bytes !== entry.size || crc.value !== entry.crc) throw invalid("entry size or CRC differs for " + entry.name);
  }

  return Object.freeze({
    entrySize(name: string) {
      const entry = entries.get(nameKey(name));
      return entry && !entry.directory ? entry.size : undefined;
    },
    async read(name: string, settings: EntryReadOptions = {}) {
      const { entry, active } = prepare(name, settings), start = await locate(source, entry, active);
      const bytes = new Uint8Array(entry.size);
      let offset = 0;
      for await (const chunk of verified(entry, start, active)) { bytes.set(chunk, offset); offset += chunk.length; }
      return bytes;
    },
    async *chunks(name: string, settings: EntryReadOptions = {}) {
      const { entry, active } = prepare(name, settings), start = await locate(source, entry, active);
      yield* verified(entry, start, active);
    }
  });
}
