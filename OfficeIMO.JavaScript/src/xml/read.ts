import { OfficeIMOError } from "../core/errors.js";
import { beginTask, checkAbort, inputRows, pause, taskYieldDue } from "../core/iteration.js";
import type { ByteSource } from "../core/sinks.js";
import { cleanXml } from "./characters.js";

export interface XmlExpandedName { readonly namespaceUri: string; readonly localName: string; }
export interface XmlReadAttribute { readonly name: XmlExpandedName; readonly value: string; }
export interface XmlStartToken {
  readonly kind: "start";
  readonly name: XmlExpandedName;
  readonly attributes: readonly XmlReadAttribute[];
}
export type XmlReadToken = XmlStartToken | { readonly kind: "end"; readonly name: XmlExpandedName } |
  { readonly kind: "text"; readonly value: string };

export interface XmlReadLimits {
  readonly maxInputBytes?: number;
  readonly maxDepth?: number;
  readonly maxAttributes?: number;
  readonly maxTokenCharacters?: number;
  readonly maxTokens?: number;
}
export interface XmlReadOptions { readonly signal?: AbortSignal; readonly limits?: XmlReadLimits; }

const defaultLimits: Required<XmlReadLimits> = {
  maxInputBytes: 128 * 1024 * 1024,
  maxDepth: 128,
  maxAttributes: 256,
  maxTokenCharacters: 1024 * 1024,
  maxTokens: 10_000_000
};
const limitNames = ["maxInputBytes", "maxDepth", "maxAttributes", "maxTokenCharacters", "maxTokens"] as const;
const parseChunkBytes = 65536;

/** Look up a non-declaration attribute by expanded name. */
export function xmlAttribute(token: XmlStartToken, localName: string, namespaceUri = ""): string | undefined {
  return token.attributes.find(attribute => attribute.name.localName === localName && attribute.name.namespaceUri === namespaceUri)?.value;
}

/** Read the XML 1.0 subset used by OOXML packages in UTF-8 or BOM-marked UTF-16. DTDs and external entities are forbidden. */
export function readXml(source: ByteSource, options: XmlReadOptions = {}): AsyncIterable<XmlReadToken> {
  const { limits = {}, signal } = options;
  const bounded = { ...defaultLimits };
  for (const name of limitNames) {
    const value = limits[name];
    if (value === undefined) continue;
    if (!Number.isSafeInteger(value) || value < 0) throw new RangeError(name + " must be a nonnegative safe integer.");
    bounded[name] = value;
  }
  return readDocument(source, bounded, signal);
}

function invalid(message: string, cause?: unknown): never {
  throw new OfficeIMOError("INVALID_XML", message, cause === undefined ? undefined : { cause });
}

function budget(name: keyof XmlReadLimits, count: number, limit: number): void {
  if (count > limit) throw new OfficeIMOError("RESOURCE_LIMIT", name + " exceeded (" + count + " > " + limit + ").");
}

function isBytes(value: unknown): value is Uint8Array {
  return value instanceof Uint8Array || ArrayBuffer.isView(value) && Object.prototype.toString.call(value) === "[object Uint8Array]";
}

type XmlEncoding = "utf-8" | "utf-16";

class XmlDecoder {
  private readonly prefix = new Uint8Array(2);
  private prefixBytes = 0;
  private decoder?: TextDecoder;
  private skipLf = false;

  get encoding(): XmlEncoding {
    return this.decoder?.encoding.startsWith("utf-16") ? "utf-16" : "utf-8";
  }

  private decodeBytes(bytes?: Uint8Array): string {
    if (this.decoder) return this.decoder.decode(bytes, { stream: bytes !== undefined });

    // UTF-16 requires a byte order mark. The UTF-8 decoder consumes its optional mark itself.
    const take = bytes ? Math.min(bytes.length, this.prefix.length - this.prefixBytes) : 0;
    if (bytes) {
      this.prefix.set(bytes.subarray(0, take), this.prefixBytes);
      this.prefixBytes += take;
      if (this.prefixBytes < this.prefix.length) return "";
    }
    const [first, second] = this.prefix;
    const label = first === 0xff && second === 0xfe ? "utf-16le" :
      first === 0xfe && second === 0xff ? "utf-16be" : "utf-8";
    this.decoder = new TextDecoder(label, { fatal: true });
    const prefix = this.decoder.decode(this.prefix.subarray(0, this.prefixBytes), { stream: true });
    return prefix + this.decoder.decode(bytes?.subarray(take), { stream: bytes !== undefined });
  }

  decode(bytes?: Uint8Array): string {
    let text: string;
    try { text = this.decodeBytes(bytes); }
    catch (error) { invalid("XML input is not valid " + this.encoding.toUpperCase() + ".", error); }
    if (!text.length) return text;
    if (this.skipLf && text[0] === "\n") text = text.slice(1);
    this.skipLf = text.endsWith("\r");
    return cleanXml(text, "reject").replace(/\r\n?/g, "\n");
  }
}

async function* readDocument(source: ByteSource, limits: Required<XmlReadLimits>, signal?: AbortSignal): AsyncGenerator<XmlReadToken> {
  beginTask();
  checkAbort(signal);
  const decoder = new XmlDecoder();
  const lexer = new XmlLexer(limits.maxTokenCharacters);
  const parser = new XmlReaderState(limits);
  const chunks = inputRows(isBytes(source) ? [source] : source, signal);
  let bytes = 0;
  let done = false;
  function* parse(text: string): Iterable<XmlReadToken> {
    const encoding = decoder.encoding;
    for (const lexeme of lexer.push(text)) yield* parser.accept(lexeme, encoding);
  }
  try {
    while (true) {
      const read = await chunks.next();
      if (read.done) { done = true; break; }
      checkAbort(signal);
      const chunk = read.value;
      if (!isBytes(chunk)) throw new TypeError("XML byte chunks must be Uint8Array.");
      bytes += chunk.byteLength;
      budget("maxInputBytes", bytes, limits.maxInputBytes);
      for (let first = 0; first < chunk.byteLength; first += parseChunkBytes) {
        const segment = decoder.decode(chunk.subarray(first, first + parseChunkBytes));
        for (const token of parse(segment)) {
          yield token;
          if (taskYieldDue()) await pause();
          checkAbort(signal);
        }
        if (taskYieldDue()) await pause();
        checkAbort(signal);
      }
      if (!chunk.byteLength && taskYieldDue()) await pause();
    }
    checkAbort(signal);
    for (const token of parse(decoder.decode())) { yield token; checkAbort(signal); }
    const tail = lexer.finish();
    if (tail) for (const token of parser.accept(tail, decoder.encoding)) { yield token; checkAbort(signal); }
    parser.finish();
  } finally {
    if (!done) void chunks.return(undefined).catch(() => {});
  }
}

type LexemeKind = "text" | "tag" | "comment" | "cdata" | "instruction";
interface Lexeme { readonly kind: LexemeKind; readonly value: string; }
const commentStart = "!--";
const cdataStart = "![CDATA[";

/** Buffer one bounded lexical item. Scan each input character once across chunk boundaries. */
class XmlLexer {
  private mode: LexemeKind | "opening" = "text";
  private readonly parts: string[] = [];
  private count = 0;
  private prefix = "";
  private quote = "";
  private matched = 0;

  constructor(private readonly maxCharacters: number) {}

  private append(text: string): void {
    if (!text) return;
    this.count += text.length;
    budget("maxTokenCharacters", this.count, this.maxCharacters);
    this.parts.push(text);
  }

  private emit(kind: LexemeKind, terminator = 0): Lexeme {
    let value = this.parts.join("");
    if (terminator) value = value.slice(0, -terminator);
    this.parts.length = 0;
    this.count = 0;
    this.mode = "text";
    this.matched = 0;
    return { kind, value };
  }

  *push(text: string): Iterable<Lexeme> {
    let index = 0;
    while (index < text.length) {
      if (this.mode === "text") {
        const opening = text.indexOf("<", index);
        this.append(text.slice(index, opening < 0 ? text.length : opening));
        if (opening < 0) return;
        if (this.count) yield this.emit("text");
        this.mode = "opening";
        index = opening + 1;
        continue;
      }
      if (this.mode === "opening") {
        const character = text[index]!;
        if (!this.prefix && character !== "!" && character !== "?") {
          this.mode = "tag";
          continue;
        }
        index++;
        if (!this.prefix && character === "?") {
          this.mode = "instruction";
          continue;
        }
        this.prefix += character;
        if (this.prefix === commentStart || this.prefix === cdataStart) {
          this.mode = this.prefix === commentStart ? "comment" : "cdata";
          this.prefix = "";
        } else if (!commentStart.startsWith(this.prefix) && !cdataStart.startsWith(this.prefix)) {
          invalid("XML declarations such as DTD and ENTITY are not supported.");
        }
        continue;
      }
      const start = index;
      if (this.mode === "tag") {
        while (index < text.length) {
          const character = text[index++]!;
          if (character === "<") invalid("A tag contains an unescaped less-than sign.");
          if (this.quote) {
            if (character === this.quote) this.quote = "";
          } else if (character === "'" || character === '"') this.quote = character;
          else if (character === ">") break;
        }
        this.append(text.slice(start, index));
        if (!this.quote && text[index - 1] === ">") yield this.emit("tag", 1);
        continue;
      }
      const mode = this.mode;
      const marker = mode === "comment" ? "-->" : mode === "cdata" ? "]]>" : "?>";
      while (index < text.length) {
        const character = text[index++]!;
        if (character === marker[this.matched]) {
          this.matched++;
          if (this.matched === marker.length) break;
        } else this.matched = character === marker[0] ? Math.min(this.matched + 1, marker.length - 1) : 0;
      }
      this.append(text.slice(start, index));
      if (this.matched === marker.length) yield this.emit(mode, marker.length);
    }
  }

  finish(): Lexeme | undefined {
    if (this.mode !== "text") invalid("XML ends inside markup.");
    return this.count ? this.emit("text") : undefined;
  }
}

const nameStart = "A-Z_a-z\\u00c0-\\u00d6\\u00d8-\\u00f6\\u00f8-\\u02ff\\u0370-\\u037d\\u037f-\\u1fff" +
  "\\u200c-\\u200d\\u2070-\\u218f\\u2c00-\\u2fef\\u3001-\\ud7ff\\uf900-\\ufdcf\\ufdf0-\\ufffd\\u{10000}-\\u{effff}";
const ncName = "[" + nameStart + "][" + nameStart + ".0-9\\u00b7\\u0300-\\u036f\\u203f-\\u2040-]*";
const qualifiedName = new RegExp(ncName + "(?::" + ncName + ")?", "uy");
const space = /[ \t\n]/;
const xmlNamespace = "http://www.w3.org/XML/1998/namespace";
const xmlnsNamespace = "http://www.w3.org/2000/xmlns/";
const xmlDeclaration = /^xml[ \t\n]+version[ \t\n]*=[ \t\n]*(["'])1\.0\1(?:[ \t\n]+encoding[ \t\n]*=[ \t\n]*(["'])([A-Za-z][A-Za-z0-9._-]*)\2)?(?:[ \t\n]+standalone[ \t\n]*=[ \t\n]*(["'])(?:yes|no)\4)?[ \t\n]*$/;
const predefined = new Map([["amp", "&"], ["lt", "<"], ["gt", ">"], ["apos", "'"], ["quot", '"']]);

function skipSpace(value: string, index: number, end = value.length): number {
  while (index < end && space.test(value[index]!)) index++;
  return index;
}

function readName(value: string, index: number): string {
  qualifiedName.lastIndex = index;
  const match = qualifiedName.exec(value);
  if (!match) invalid("Expected an XML qualified name.");
  return match[0];
}

function referencedCharacter(body: string): string {
  const literal = predefined.get(body);
  if (literal !== undefined) return literal;
  const code = /^#x[0-9a-fA-F]+$/.test(body) ? Number.parseInt(body.slice(2), 16) :
    /^#[0-9]+$/.test(body) ? Number.parseInt(body.slice(1), 10) : undefined;
  if (code === undefined) invalid("Unknown XML entity or invalid character reference.");
  if (code > 0x10ffff) invalid("XML character reference is out of range.");
  return cleanXml(String.fromCodePoint(code), "reject");
}

function decodeReferences(value: string): string {
  return value.replace(/&([^&;]*);|&/g, (_match, body: string | undefined) => {
    if (body === undefined) invalid("Unterminated XML character reference.");
    return referencedCharacter(body);
  });
}

function attributes(value: string, index: number, end: number, limit: number): Map<string, string> {
  const output = new Map<string, string>();
  while (index < end) {
    const first = skipSpace(value, index, end);
    if (first === end) break;
    if (first === index) invalid("XML attributes must be separated by whitespace.");
    const name = readName(value, first);
    if (output.has(name)) invalid("Duplicate XML attribute.");
    budget("maxAttributes", output.size + 1, limit);
    const equals = skipSpace(value, first + name.length, end);
    if (value[equals] !== "=") invalid("Expected an equals sign after an XML attribute name.");
    const opening = skipSpace(value, equals + 1, end);
    const quote = value[opening];
    if (quote !== '"' && quote !== "'") invalid("XML attributes must be quoted.");
    const closing = value.indexOf(quote, opening + 1);
    if (closing < 0 || closing >= end) invalid("XML attribute is missing its closing quote.");
    const normalized = value.slice(opening + 1, closing).replace(/[\t\n]/g, " ");
    output.set(name, decodeReferences(normalized));
    index = closing + 1;
  }
  return output;
}

interface ElementFrame {
  readonly qualified: string;
  readonly name: XmlExpandedName;
  readonly previousBindings: ReadonlyMap<string, string | undefined>;
}

/** Namespace expansion, document structure and token accounting are independent of byte chunking. */
class XmlReaderState {
  private readonly bindings = new Map<string, string>([["xml", xmlNamespace]]);
  private readonly frames: ElementFrame[] = [];
  private first = true;
  private rootSeen = false;
  private tokens = 0;

  constructor(private readonly limits: Required<XmlReadLimits>) {}

  private token<T extends XmlReadToken>(token: T): T {
    budget("maxTokens", ++this.tokens, this.limits.maxTokens);
    return token;
  }

  private expandedName(qualified: string, element: boolean): XmlExpandedName {
    const separator = qualified.indexOf(":");
    if (separator < 0) return { namespaceUri: element ? this.bindings.get("") ?? "" : "", localName: qualified };
    const prefix = qualified.slice(0, separator), namespaceUri = this.bindings.get(prefix);
    if (namespaceUri === undefined || prefix === "xmlns") invalid("XML name uses an undeclared or reserved prefix.");
    return { namespaceUri, localName: qualified.slice(separator + 1) };
  }

  private open(qualified: string, raw: Map<string, string>): XmlStartToken {
    if (!this.frames.length) {
      if (this.rootSeen) invalid("XML must contain exactly one root element.");
      this.rootSeen = true;
    }
    budget("maxDepth", this.frames.length + 1, this.limits.maxDepth);
    const previousBindings = new Map<string, string | undefined>();
    for (const [name, uri] of raw) {
      if (name !== "xmlns" && !name.startsWith("xmlns:")) continue;
      const prefix = name === "xmlns" ? "" : name.slice(6);
      if (prefix === "xmlns" || uri === xmlnsNamespace || (prefix === "xml") !== (uri === xmlNamespace) || prefix && !uri)
        invalid("Invalid XML namespace declaration.");
      previousBindings.set(prefix, this.bindings.get(prefix));
      this.bindings.set(prefix, uri);
      raw.delete(name);
    }
    const name = this.expandedName(qualified, true);
    const expanded: XmlReadAttribute[] = [];
    const seen = new Set<string>();
    for (const [attribute, value] of raw) {
      const name = this.expandedName(attribute, false);
      const key = name.namespaceUri + "\u0000" + name.localName;
      if (seen.has(key)) invalid("Duplicate expanded XML attribute.");
      seen.add(key);
      expanded.push({ name, value });
    }
    this.frames.push({ qualified, name, previousBindings });
    return this.token({ kind: "start", name, attributes: expanded });
  }

  private close(qualified: string): XmlReadToken {
    const frame = this.frames.pop();
    if (frame === undefined || frame.qualified !== qualified) invalid("XML closing tag does not match the open element.");
    for (const [prefix, oldUri] of frame.previousBindings) {
      if (oldUri === undefined) this.bindings.delete(prefix);
      else this.bindings.set(prefix, oldUri);
    }
    return this.token({ kind: "end", name: frame.name });
  }

  *accept(lexeme: Lexeme, encoding: XmlEncoding): Iterable<XmlReadToken> {
    const first = this.first;
    this.first = false;
    const { kind, value } = lexeme;
    switch (kind) {
      case "text":
        if (!this.frames.length) {
          if (skipSpace(value, 0) !== value.length) invalid("XML content is outside the root element.");
        } else {
          if (value.includes("]]>")) invalid("XML character data contains a CDATA terminator.");
          yield this.token({ kind: "text", value: decodeReferences(value) });
        }
        break;
      case "cdata":
        if (!this.frames.length) invalid("XML CDATA is outside the root element.");
        if (value) yield this.token({ kind: "text", value });
        break;
      case "comment":
        if (value.includes("--") || value.endsWith("-")) invalid("XML comment contains an invalid dash sequence.");
        break;
      case "instruction": {
        const target = readName(value, 0);
        if (target.includes(":")) invalid("XML processing instruction has a qualified target.");
        if (target.length < value.length && !space.test(value[target.length]!)) invalid("Invalid XML processing instruction.");
        if (target.toLowerCase() === "xml") {
          const declaration = xmlDeclaration.exec(value);
          if (!first || !declaration) invalid("XML declaration must come first and specify XML 1.0.");
          const declaredEncoding = declaration[3]?.toLowerCase();
          if (declaredEncoding !== undefined && declaredEncoding !== encoding)
            invalid("XML encoding declaration does not match the detected " + encoding.toUpperCase() + " encoding.");
        }
        break;
      }
      case "tag": {
        const closing = value[0] === "/", index = closing ? 1 : 0;
        const name = readName(value, index), afterName = index + name.length;
        if (closing) {
          if (skipSpace(value, afterName) !== value.length) invalid("Invalid XML closing tag.");
          yield this.close(name);
        } else {
          const empty = value.endsWith("/");
          yield this.open(name, attributes(value, afterName, value.length - (empty ? 1 : 0), this.limits.maxAttributes));
          if (empty) yield this.close(name);
        }
        break;
      }
    }
  }

  finish(): void {
    if (!this.rootSeen || this.frames.length) invalid("XML document is incomplete.");
  }
}
