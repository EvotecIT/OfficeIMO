import { beginTask, checkAbort, inputRows, pause, taskYieldDue, withAbort } from "../core/iteration.js";
import { OfficeIMOError } from "../core/errors.js";
import { captureFields } from "../internal/capture.js";
import type { ByteSource } from "../core/sinks.js";

/** UTF-8 bytes or JavaScript text encoded as UTF-8. A Blob or stream is consumed incrementally. */
export type CsvInputSource = string | Blob | ReadableStream<Uint8Array> | ByteSource;

/** Hard ceilings include the first record and all empty fields. */
export interface CsvReadLimits {
  /** Total UTF-8 bytes, including any initial BOM. Defaults to 128 MiB. */
  readonly maxInputBytes?: number;
  /** Logical records. Defaults to 1,000,000. */
  readonly maxRows?: number;
  /** Fields in any record. Defaults to 16,384. */
  readonly maxColumns?: number;
  /** Fields across all records. Defaults to 10,000,000. */
  readonly maxCells?: number;
  /** Decoded UTF-16 code units in a single field. Defaults to 1,048,576. */
  readonly maxFieldCharacters?: number;
}

export interface CsvReadOptions {
  /** Defaults to comma. */
  readonly delimiter?: "," | ";" | "\t";
  readonly signal?: AbortSignal;
  readonly limits?: CsvReadLimits;
}

/** A malformed quote with its one-based logical record and field positions. */
export class CsvParseError extends SyntaxError {
  constructor(
    readonly code: "UNEXPECTED_QUOTE" | "UNEXPECTED_CHARACTER_AFTER_QUOTE" | "UNTERMINATED_QUOTED_FIELD",
    readonly record: number,
    readonly field: number,
    message: string
  ) {
    super("CSV record " + record + ", field " + field + ": " + message);
    this.name = "CsvParseError";
  }
}

const defaultLimits: Required<CsvReadLimits> = {
  maxInputBytes: 128 * 1024 * 1024,
  maxRows: 1000000,
  maxColumns: 16384,
  maxCells: 10000000,
  maxFieldCharacters: 1048576
};
const limitNames = ["maxInputBytes", "maxRows", "maxColumns", "maxCells", "maxFieldCharacters"] as const;
const chunkSize = 65536;

/**
 * Read records as positional strings, retaining ragged rows and empty fields.
 * The first record is data. Consumers decide whether it contains column labels.
 * An initial UTF-8 BOM is ignored. Byte inputs must be valid UTF-8 and JavaScript strings must contain paired surrogates.
 * Early termination cancels an input stream. The stream stays locked after reading, whether it ended early or not.
 */
export function readCsv(source: CsvInputSource, options: CsvReadOptions = {}): AsyncIterable<readonly string[]> {
  if (!options || typeof options !== "object" || Array.isArray(options)) throw new TypeError("CSV read options must be an object.");
  const { delimiter = ",", signal, limits = {} } = captureFields(options, ["delimiter", "signal", "limits"]);
  if (delimiter !== "," && delimiter !== ";" && delimiter !== "\t") throw new RangeError("Delimiter must be comma, semicolon or tab.");
  if (!limits || typeof limits !== "object" || Array.isArray(limits)) throw new TypeError("CSV read limits must be an object.");
  const values = captureFields(limits, limitNames), bounded = { ...defaultLimits };
  for (const name of limitNames) {
    const value = values[name];
    if (value === undefined) continue;
    if (!Number.isSafeInteger(value) || value < 0) throw new RangeError(name + " must be a nonnegative safe integer.");
    bounded[name] = value;
  }
  return readRecords(source, delimiter, bounded, signal);
}

function requireBudget(name: keyof CsvReadLimits, count: number, maximum: number): void {
  if (count > maximum) throw new OfficeIMOError("RESOURCE_LIMIT", name + " exceeded (" + count + " > " + maximum + ").");
}

async function* streamBytes(stream: ReadableStream<Uint8Array>, signal?: AbortSignal): AsyncGenerator<Uint8Array> {
  const reader = stream.getReader();
  let done = false;
  try {
    while (true) {
      checkAbort(signal);
      const read = await withAbort(reader.read(), signal);
      checkAbort(signal);
      if (read.done) { done = true; return; }
      yield read.value;
    }
  } finally {
    if (!done) void reader.cancel(signal?.reason).catch(() => {});
  }
}

function* textBytes(source: string): Iterable<Uint8Array> {
  const encoder = new TextEncoder();
  for (let first = 0; first < source.length;) {
    let end = Math.min(first + chunkSize, source.length);
    if (end < source.length && /[\ud800-\udbff]/.test(source[end - 1]!)) end--;
    const text = source.slice(first, end);
    if (/[\ud800-\udfff]/u.test(text)) throw new SyntaxError("CSV text contains an unpaired UTF-16 surrogate.");
    yield encoder.encode(text);
    first = end;
  }
}

function isBytes(value: unknown): value is Uint8Array {
  return value instanceof Uint8Array || ArrayBuffer.isView(value) && Object.prototype.toString.call(value) === "[object Uint8Array]";
}

function csvBytes(source: CsvInputSource, signal?: AbortSignal): AsyncGenerator<Uint8Array> {
  if (typeof source === "string") return inputRows(textBytes(source), signal);
  if (isBytes(source)) return inputRows([source], signal);
  // Blob and stream methods also work on input supplied by another browser realm.
  if (source && typeof source === "object") {
    if ("getReader" in source && typeof source.getReader === "function") return streamBytes(source, signal);
    if ("stream" in source && "size" in source && typeof source.stream === "function") return streamBytes(source.stream(), signal);
    if (Symbol.iterator in source || Symbol.asyncIterator in source)
      return inputRows(source as Iterable<Uint8Array> | AsyncIterable<Uint8Array>, signal);
  }
  throw new TypeError("CSV input must be text, a Blob, a readable stream, or iterable Uint8Array chunks.");
}

function decode(decoder: TextDecoder, bytes?: Uint8Array): string {
  try { return decoder.decode(bytes, { stream: bytes !== undefined }); }
  catch (error) { throw new SyntaxError("CSV input is not valid UTF-8.", { cause: error }); }
}

async function* readRecords(source: CsvInputSource, delimiter: string, limits: Required<CsvReadLimits>, signal?: AbortSignal): AsyncGenerator<readonly string[]> {
  beginTask();
  checkAbort(signal);
  const decoder = new TextDecoder("utf-8", { fatal: true });
  const parser = new CsvRecords(delimiter, limits);
  const chunks = csvBytes(source, signal);
  let inputBytes = 0;
  let done = false;
  try {
    while (true) {
      const next = await chunks.next();
      if (next.done) { done = true; break; }
      checkAbort(signal);
      const chunk = next.value;
      if (!isBytes(chunk)) throw new TypeError("CSV byte chunks must be Uint8Array.");
      inputBytes += chunk.byteLength;
      requireBudget("maxInputBytes", inputBytes, limits.maxInputBytes);
      if (!chunk.byteLength && taskYieldDue()) await pause();
      for (let first = 0; first < chunk.byteLength; first += chunkSize) {
        const text = decode(decoder, chunk.subarray(first, first + chunkSize));
        for (const row of parser.read(text)) {
          yield row;
          if (taskYieldDue()) await pause();
          checkAbort(signal);
        }
        if (taskYieldDue()) await pause();
        checkAbort(signal);
      }
    }
  } finally {
    // A caller-supplied iterator's cleanup must not delay a parsing failure or early return.
    if (!done) void chunks.return(undefined).catch(() => {});
  }
  checkAbort(signal);
  const tail = decode(decoder);
  for (const row of parser.read(tail)) { yield row; checkAbort(signal); }
  const last = parser.finish();
  if (last !== undefined) yield last;
}

class CsvRecords {
  private state: "start" | "unquoted" | "quoted" | "closed" = "start";
  private skipLf = false;
  private row: string[] = [];
  private readonly field: string[] = [];
  private characters = 0;
  private records = 0;
  private cells = 0;

  constructor(private readonly delimiter: string, private readonly limits: Required<CsvReadLimits>) {}

  private append(text: string): void {
    this.characters += text.length;
    requireBudget("maxFieldCharacters", this.characters, this.limits.maxFieldCharacters);
    if (text) this.field.push(text);
  }

  private checkFieldBudget(): void {
    requireBudget("maxColumns", this.row.length + 1, this.limits.maxColumns);
    requireBudget("maxCells", this.cells + 1, this.limits.maxCells);
  }

  private endField(): void {
    this.cells++;
    this.row.push(this.field.join(""));
    this.field.length = 0;
    this.characters = 0;
    this.state = "start";
  }

  private endRecord(): readonly string[] {
    this.endField();
    this.records++;
    const row = this.row;
    this.row = [];
    return row;
  }

  private malformed(code: CsvParseError["code"], message: string): never {
    throw new CsvParseError(code, this.records + 1, this.row.length + 1, message);
  }

  *read(text: string): Iterable<readonly string[]> {
    if (!text.length) return;
    let index = this.skipLf && text[0] === "\n" ? 1 : 0;
    this.skipLf = false;
    while (index < text.length) {
      if (!this.row.length && this.state === "start") {
        requireBudget("maxRows", this.records + 1, this.limits.maxRows);
        this.checkFieldBudget();
      }
      if (this.state === "quoted") {
        const quote = text.indexOf('"', index);
        this.append(text.slice(index, quote < 0 ? text.length : quote));
        if (quote < 0) return;
        index = quote + 1;
        this.state = "closed";
        continue;
      }
      const value = text[index]!;
      if (value === '"') {
        if (this.state === "unquoted") this.malformed("UNEXPECTED_QUOTE", "A quote may only open a field at its start.");
        if (this.state === "closed") this.append('"');
        this.state = "quoted";
        index++;
      } else if (value === this.delimiter) {
        this.endField();
        this.checkFieldBudget();
        index++;
      } else if (value === "\r" || value === "\n") {
        index++;
        if (value === "\r") {
          if (text[index] === "\n") index++;
          else this.skipLf = index === text.length;
        }
        yield this.endRecord();
      } else {
        if (this.state === "closed") this.malformed("UNEXPECTED_CHARACTER_AFTER_QUOTE", "Expected a delimiter, line ending, or end of input after the closing quote.");
        const start = index++;
        while (index < text.length) {
          const next = text[index];
          if (next === this.delimiter || next === '"' || next === "\r" || next === "\n") break;
          index++;
        }
        this.append(text.slice(start, index));
        this.state = "unquoted";
      }
    }
  }

  finish(): readonly string[] | undefined {
    if (this.state === "quoted") this.malformed("UNTERMINATED_QUOTED_FIELD", "The quoted field does not have a closing quote.");
    if (this.row.length || this.state !== "start") return this.endRecord();
    return undefined;
  }
}
