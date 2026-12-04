export { partUri, relationshipPartUri, relativePartTarget } from "./uri.js";
export { corePropertiesXml, appPropertiesXml } from "./properties.js";
export type { CoreProperties, AppProperties } from "./properties.js";
import { partUri, relationshipPartUri, relativePartTarget } from "./uri.js";
import { corePropertiesXml, appPropertiesXml } from "./properties.js";
import type { CoreProperties, AppProperties } from "./properties.js";
import { ZipWriter } from "../zip/index.js";
import type { ZipWriterOptions, ZipEntrySource, ZipEntry } from "../zip/index.js";
import type { PreparedEntry } from "../zip/entry.js";
import { ChunkedTextSink } from "../core/sinks.js";
import type { ByteSink } from "../core/sinks.js";
import { OfficeIMOError } from "../core/errors.js";
import { escapeXml, xmlDeclaration } from "../xml/index.js";
import type { InvalidCharacterPolicy } from "../xml/index.js";
import { checkAbort, pause, taskYieldDue } from "../core/iteration.js";
import { captureFields } from "../internal/capture.js";

export const relationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
export const officeRelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const contentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
export const relationshipTypes = {
  officeDocument: officeRelationshipsNamespace + "/officeDocument",
  worksheet: officeRelationshipsNamespace + "/worksheet",
  styles: officeRelationshipsNamespace + "/styles",
  theme: officeRelationshipsNamespace + "/theme",
  customXml: officeRelationshipsNamespace + "/customXml",
  coreProperties: relationshipsNamespace + "/metadata/core-properties",
  appProperties: officeRelationshipsNamespace + "/extended-properties"
} as const;

export type PartSource = string | Blob | ZipEntrySource;
export interface PackagePart { readonly uri: string; readonly contentType: string; readonly data: PartSource; }
export interface Relationship {
  readonly id: string;
  readonly type: string;
  /** Internal targets are absolute part URIs; serialized relative to the source part. */
  readonly target: string;
  readonly external?: boolean;
}
export interface OpcPackageOptions extends ZipWriterOptions { readonly invalidCharacterPolicy?: InvalidCharacterPolicy; readonly sink?: ByteSink; }

function contentType(value: string): string {
  if (typeof value !== "string" || !/^[\w!#$&^.+-]+\/[\w!#$&^.+-]+$/.test(value)) throw new TypeError("Invalid content type.");
  return value;
}

/** Content-type catalog usable by every OPC format. Duplicate overrides are rejected. */
export class ContentTypes {
  private readonly defaults = new Map<string, string>([["rels", "application/vnd.openxmlformats-package.relationships+xml"], ["xml", "application/xml"]]);
  private readonly overrides = new Map<string, { uri: string; type: string }>();
  addDefault(extension: string, type: string): void {
    if (!/^[A-Za-z0-9]+$/.test(extension)) throw new TypeError("Invalid part extension.");
    const key = extension.toLowerCase(), previous = this.defaults.get(key);
    if (previous !== undefined && previous !== type) throw new TypeError("Conflicting default content type.");
    this.defaults.set(key, contentType(type));
  }
  addOverride(uri: string, type: string): void {
    uri = partUri(uri);
    if (this.overrides.has(uri.toLowerCase())) throw new TypeError("Duplicate content-type override.");
    this.overrides.set(uri.toLowerCase(), { uri, type: contentType(type) });
  }
  toXml(): string {
    return xmlDeclaration + '<Types xmlns="' + contentTypesNamespace + '">' + [...this.defaults].map(([ext, type]) =>
      '<Default Extension="' + escapeXml(ext) + '" ContentType="' + escapeXml(type) + '"/>').join("") + [...this.overrides.values()].map(({ uri, type }) =>
      '<Override PartName="' + escapeXml(uri) + '" ContentType="' + escapeXml(type) + '"/>').join("") + '</Types>';
  }
}

/** Format-neutral part and relationship owner. A source iterable is consumed once at finalization. */
export class OpcPackage {
  private readonly types = new ContentTypes();
  private readonly parts = new Map<string, PackagePart | { uri: string; prepared: PreparedEntry } | { uri: string; written: true }>();
  private readonly directories = new Set<string>();
  private readonly relationships = new Map<string, Map<string, Relationship>>();
  private state = "open";
  private result: Promise<number> | undefined;
  private readonly zip: ZipWriter;
  private readonly options: Readonly<OpcPackageOptions>;
  constructor(options: OpcPackageOptions = {}) {
    this.options = Object.freeze(captureFields(options, ["compression", "signal", "maxOutputBytes", "invalidCharacterPolicy", "sink"]));
    this.zip = new ZipWriter(this.options.sink, this.options);
  }
  private open(): void { if (this.state !== "open") throw new OfficeIMOError("INVALID_STATE", "OPC package is finalized."); }
  private reserve(uri: string, type: string): string {
    this.open();
    // OPC part names become ZIP entry names. Reject oversized and deeply nested
    // names before collecting every ancestor prefix.
    if (typeof uri === "string" && uri.length > 65536)
      throw new OfficeIMOError("RESOURCE_LIMIT", "OPC part name exceeds the ZIP entry-name limit.");
    uri = partUri(uri);
    let depth = 0;
    for (let index = 0; index < uri.length; index++) {
      if (uri[index] === "/" && ++depth > 64)
        throw new OfficeIMOError("RESOURCE_LIMIT", "OPC part name exceeds the directory-depth limit.");
    }
    if (/\/_rels(?:\/|$)/i.test(uri) || uri.toLowerCase() === "/[content_types].xml") throw new TypeError("Package metadata part names are reserved.");
    const key = uri.toLowerCase();
    if (this.parts.has(key)) throw new TypeError("Duplicate OPC part: " + uri);
    if (this.directories.has(key)) throw new TypeError("OPC part-name prefix collision: " + uri + " is an ancestor of an existing part.");
    const ancestors: string[] = [];
    for (let slash = key.lastIndexOf("/"); slash > 0; slash = key.lastIndexOf("/", slash - 1)) {
      const ancestor = key.slice(0, slash);
      if (this.parts.has(ancestor)) throw new TypeError("OPC part-name prefix collision: " + uri + " descends from " + this.parts.get(ancestor)!.uri);
      ancestors.push(ancestor);
    }
    this.types.addOverride(uri, type);
    for (const ancestor of ancestors) this.directories.add(ancestor);
    return uri;
  }
  addPart(part: PackagePart): void {
    const { uri: requestedUri, contentType, data } = part;
    // Structural accessors and byte ownership are captured before reserving metadata.
    const capturedData = data instanceof Uint8Array ? new Uint8Array(data) : data;
    const uri = this.reserve(requestedUri, contentType);
    this.parts.set(uri.toLowerCase(), { uri, contentType, data: capturedData });
  }
  /** @internal */
  addPrepared(uri: string, type: string, prepared: PreparedEntry): void {
    uri = this.reserve(uri, type); this.parts.set(uri.toLowerCase(), { uri, prepared });
  }
  /** Write a part directly to the configured sink. Close it before opening the next part. */
  async openPart(uri: string, type: string): Promise<ZipEntry> {
    if (!this.options.sink) throw new OfficeIMOError("INVALID_STATE", "openPart requires a caller-owned package sink.");
    uri = this.reserve(uri, type); this.parts.set(uri.toLowerCase(), { uri, written: true });
    try { return await this.zip.openEntry(uri.slice(1)); }
    catch (error) { await this.discard(error); throw error; }
  }
  addRelationship(source: string, relationship: Relationship): void {
    this.prepareRelationship(source, relationship)();
  }
  /** @internal Register a related part without retaining it if the relationship is rejected. */
  addRelatedPart(part: PackagePart, source: string, relationship: Omit<Relationship, "target" | "external">): void {
    const { uri, contentType, data } = part;
    const commit = this.prepareRelationship(source, { ...relationship, target: uri });
    this.addPart({ uri, contentType, data });
    commit();
  }
  private prepareRelationship(source: string, relationship: Relationship): () => void {
    checkAbort(this.options.signal);
    this.open(); source = source === "/" ? source : partUri(source);
    const { id, type, target: requestedTarget, external } = relationship;
    this.open();
    if (!/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(id)) throw new TypeError("Relationship id must be an XML ID.");
    if (!/^[A-Za-z][A-Za-z0-9+.-]*:[^\s<>"']+$/.test(type)) throw new TypeError("Relationship type must be an absolute URI.");
    const target = external ? requestedTarget : partUri(requestedTarget);
    if (external && (!target || /[\u0000-\u0020]/.test(target))) throw new TypeError("Invalid external relationship target.");
    const key = source.toLowerCase(), list = this.relationships.get(key) ?? new Map<string, Relationship>();
    if (list.has(id)) throw new TypeError("Duplicate relationship id: " + id);
    return () => {
      list.set(id, { id, type, target, ...(external === undefined ? {} : { external }) });
      this.relationships.set(key, list);
    };
  }
  setProperties(core: CoreProperties = {}, app: AppProperties = {}): void {
    // Build and validate both documents before reserving any parts.
    const coreXml = corePropertiesXml(core, this.options.invalidCharacterPolicy), appXml = appPropertiesXml(app, this.options.invalidCharacterPolicy);
    this.addPart({ uri: "/docProps/core.xml", contentType: "application/vnd.openxmlformats-package.core-properties+xml", data: coreXml });
    this.addPart({ uri: "/docProps/app.xml", contentType: "application/vnd.openxmlformats-officedocument.extended-properties+xml", data: appXml });
    this.addRelationship("/", { id: "core", type: relationshipTypes.coreProperties, target: "/docProps/core.xml" });
    this.addRelationship("/", { id: "app", type: relationshipTypes.appProperties, target: "/docProps/app.xml" });
  }
  private source(data: PartSource): ZipEntrySource {
    if (typeof data === "string") return async (sink: ByteSink) => { const text = new ChunkedTextSink(sink, this.options.signal); await text.write(data); await text.close(); };
    if (data instanceof Blob) return (async function* () {
      for (let i = 0; i < data.size; i += 65536) {
        let buffer: ArrayBuffer;
        try { buffer = await data.slice(i, i + 65536).arrayBuffer(); }
        catch (error) {
          if ((error as { name?: unknown } | null)?.name !== "NotReadableError") throw error;
          throw new OfficeIMOError("PLATFORM_UNAVAILABLE", "This environment cannot read Blob part data. Supply text or byte chunks; read Blobs before sending data to a worker.", { cause: error });
        }
        yield new Uint8Array(buffer);
      }
    })();
    return data;
  }
  /** Complete pending parts and metadata without closing a caller-owned sink. */
  finish(): Promise<number> {
    if (this.result) return this.result;
    this.open(); this.state = "finalizing";
    this.result = (async () => {
      const zip = this.zip;
      try {
        for (const [source, list] of this.relationships) {
          if (source !== "/" && !this.parts.has(source)) throw new TypeError("Missing relationship source part: " + source);
          let checked = 0;
          for (const rel of list.values()) {
            checkAbort(this.options.signal);
            if (!rel.external && !this.parts.has(rel.target.toLowerCase())) throw new TypeError("Missing relationship target: " + rel.target);
            if ((++checked & 255) === 0 && taskYieldDue()) { await pause(); checkAbort(this.options.signal); }
          }
        }
        for (const part of this.parts.values()) {
          if ("written" in part) continue;
          if ("prepared" in part) await zip.addPrepared(part.uri.slice(1), part.prepared);
          else await zip.add(part.uri.slice(1), this.source(part.data));
        }
        for (const [key, list] of this.relationships) {
          const source = key === "/" ? "/" : this.parts.get(key)!.uri;
          await zip.add(relationshipPartUri(source).slice(1), async sink => {
            const text = new ChunkedTextSink(sink, this.options.signal);
            await text.write(xmlDeclaration + '<Relationships xmlns="' + relationshipsNamespace + '">');
            for (const r of list.values()) {
              const xml = '<Relationship Id="' + escapeXml(r.id) + '" Type="' + escapeXml(r.type) + '" Target="' +
                escapeXml(r.external ? r.target : relativePartTarget(source, r.target)) + '"' + (r.external ? ' TargetMode="External"' : "") + '/>';
              if (text.append(xml)) await text.flush();
            }
            await text.write('</Relationships>'); await text.close();
          });
        }
        await zip.add("[Content_Types].xml", this.source(this.types.toXml()));
        await zip.finish(); this.state = "complete"; return zip.bytesWritten;
      } catch (error) { await this.discard(error); throw error; }
      finally { this.parts.clear(); this.directories.clear(); this.relationships.clear(); }
    })();
    return this.result;
  }
  async toBlob(type = "application/zip"): Promise<Blob> {
    if (this.options.sink) throw new OfficeIMOError("INVALID_STATE", "This package uses a caller-owned sink; use finish().");
    await this.finish(); return this.zip.toBlob(type);
  }
  /** @internal Drop metadata and owned output after an export fails. */
  async discard(error: unknown): Promise<void> {
    this.state = "failed"; this.parts.clear(); this.directories.clear(); this.relationships.clear(); await this.zip.discard(error);
  }
}
