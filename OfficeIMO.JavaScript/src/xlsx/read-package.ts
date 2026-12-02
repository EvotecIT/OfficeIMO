import { OfficeIMOError } from "../core/errors.js";
import { partUri, relationshipPartUri } from "../opc/uri.js";
import { cleanXml } from "../xml/characters.js";
import { readXml, xmlAttribute } from "../xml/read.js";
import type { XmlReadToken } from "../xml/read.js";
import type { ZipArchive } from "../zip/read.js";
import type { XlsxSheetInfo } from "./read-types.js";
import { decodeSpreadsheetText } from "./string-escapes.js";

const transitional = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
const relationshipNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
const documentRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const strictDocumentRelationship = "http://purl.oclc.org/ooxml/officeDocument/relationships";
const contentTypeNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
const workbookType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";

interface PackageRelationship {
  readonly type: string;
  readonly target: string;
  readonly external: boolean;
}

export interface SheetPart extends XlsxSheetInfo { readonly part: string; }
export interface ReadWorkbookParts {
  readonly sheets: readonly SheetPart[];
  readonly date1904: boolean;
  readonly stringsPart?: string;
  readonly stylesPart?: string;
}

export function spreadsheetNamespace(value: string): boolean {
  return value === transitional || value === strict;
}

export function xlsxTokens(zip: ZipArchive, part: string, signal?: AbortSignal): AsyncIterable<XmlReadToken> {
  if (!zip.has(part.slice(1))) throw new SyntaxError("Missing XLSX part " + part + ".");
  const options = signal === undefined ? {} : { signal };
  return readXml(zip.chunks(part.slice(1), options), options);
}

function isRelationship(rel: PackageRelationship, localName: string): boolean {
  return rel.type === documentRelationship + "/" + localName || rel.type === strictDocumentRelationship + "/" + localName;
}

/** Resolve only package-relative paths. External and fragment targets never enter the ZIP reader. */
function resolveTarget(source: string, rel: PackageRelationship): string {
  const target = rel.target;
  if (rel.external || !target || target.startsWith("//") || /[?#\\]/.test(target) ||
      /^[A-Za-z][A-Za-z0-9+.-]*:/.test(target))
    throw new SyntaxError("XLSX relationship does not target an internal package part.");
  const base = target.startsWith("/") || source === "/" ? [] : source.slice(1).split("/").slice(0, -1);
  for (const segment of (target.startsWith("/") ? target.slice(1) : target).split("/")) {
    if (segment === "..") {
      if (!base.length) throw new SyntaxError("XLSX relationship escapes the package.");
      base.pop();
    } else if (segment !== ".") base.push(segment);
  }
  return partUri("/" + base.join("/"));
}

async function relationships(zip: ZipArchive, source: string, maximum: number, signal?: AbortSignal): Promise<Map<string, PackageRelationship>> {
  const part = relationshipPartUri(source), found = new Map<string, PackageRelationship>();
  let depth = 0, root = false;
  for await (const token of xlsxTokens(zip, part, signal)) {
    if (token.kind === "end") { depth--; continue; }
    if (token.kind !== "start") continue;
    depth++;
    const { namespaceUri, localName } = token.name;
    if (depth === 1) {
      root = namespaceUri === relationshipNamespace && localName === "Relationships";
      if (!root) throw new SyntaxError("Invalid XLSX relationships document " + part + ".");
    }
    if (depth !== 2 || namespaceUri !== relationshipNamespace || localName !== "Relationship") continue;
    const id = xmlAttribute(token, "Id"), type = xmlAttribute(token, "Type"), target = xmlAttribute(token, "Target");
    const mode = xmlAttribute(token, "TargetMode");
    if (!id || !type || !target || found.has(id) || (mode !== undefined && mode !== "Internal" && mode !== "External"))
      throw new SyntaxError("Malformed or duplicate XLSX relationship in " + part + ".");
    if (found.size >= maximum) throw new OfficeIMOError("RESOURCE_LIMIT", "XLSX relationship count exceeds maxEntries.");
    found.set(id, { type, target, external: mode === "External" });
  }
  if (!root) throw new SyntaxError("Empty XLSX relationships document " + part + ".");
  return found;
}

async function validateWorkbookType(zip: ZipArchive, workbook: string, signal?: AbortSignal): Promise<void> {
  let depth = 0, found = false, root = false;
  for await (const token of xlsxTokens(zip, "/[Content_Types].xml", signal)) {
    if (token.kind === "end") { depth--; continue; }
    if (token.kind !== "start") continue;
    depth++;
    const { namespaceUri, localName } = token.name;
    if (depth === 1) {
      root = namespaceUri === contentTypeNamespace && localName === "Types";
      if (!root) throw new SyntaxError("Invalid XLSX content types.");
    }
    if (depth === 2 && namespaceUri === contentTypeNamespace && localName === "Override" &&
        xmlAttribute(token, "PartName")?.toLowerCase() === workbook.toLowerCase()) {
      if (found || xmlAttribute(token, "ContentType") !== workbookType)
        throw new SyntaxError("The package does not declare one ordinary XLSX workbook.");
      found = true;
    }
  }
  if (!found) throw new SyntaxError("Missing XLSX workbook content type.");
}

function optionalPart(rels: Map<string, PackageRelationship>, workbook: string, name: string): string | undefined {
  const found = [...rels.values()].filter(rel => isRelationship(rel, name));
  if (found.length > 1) throw new SyntaxError("Duplicate XLSX " + name + " relationship.");
  return found[0] === undefined ? undefined : resolveTarget(workbook, found[0]);
}

export async function readWorkbookParts(zip: ZipArchive, maxEntries: number, maxSheets: number, signal?: AbortSignal): Promise<ReadWorkbookParts> {
  const packageRels = await relationships(zip, "/", maxEntries, signal);
  const documents = [...packageRels.values()].filter(rel => isRelationship(rel, "officeDocument"));
  if (documents.length !== 1) throw new SyntaxError("Expected one XLSX workbook relationship.");
  const workbook = resolveTarget("/", documents[0]!);
  await validateWorkbookType(zip, workbook, signal);
  const rels = await relationships(zip, workbook, maxEntries, signal);
  const ids = new Set<string>(), names = new Set<string>(), targets = new Set<string>(), sheets: SheetPart[] = [];
  let root = "", depth = 0, inSheets = false, date1904 = false, foundProperties = false;
  for await (const token of xlsxTokens(zip, workbook, signal)) {
    if (token.kind === "end") {
      if (depth === 2 && token.name.namespaceUri === root && token.name.localName === "sheets") inSheets = false;
      depth--;
      continue;
    }
    if (token.kind !== "start") continue;
    depth++;
    const { namespaceUri, localName } = token.name;
    if (depth === 1) {
      if (!spreadsheetNamespace(namespaceUri) || localName !== "workbook") throw new SyntaxError("Invalid XLSX workbook document.");
      root = namespaceUri;
    }
    if (namespaceUri !== root) continue;
    if (depth === 2 && localName === "workbookPr") {
      if (foundProperties) throw new SyntaxError("Duplicate XLSX workbook properties.");
      foundProperties = true;
      const value = xmlAttribute(token, "date1904");
      if (value !== undefined && !["0", "1", "false", "true"].includes(value)) throw new SyntaxError("Invalid XLSX date system.");
      date1904 = value === "1" || value === "true";
    }
    if (depth === 2 && localName === "sheets") inSheets = true;
    if (depth !== 3 || !inSheets || localName !== "sheet") continue;
    const id = xmlAttribute(token, "sheetId"), name = decodeSpreadsheetText(xmlAttribute(token, "name") ?? "");
    const relationship = xmlAttribute(token, "id", documentRelationship) ?? xmlAttribute(token, "id", strictDocumentRelationship);
    const visibility = xmlAttribute(token, "state") ?? "visible";
    const rel = relationship === undefined ? undefined : rels.get(relationship);
    if (!id || !/^[1-9][0-9]{0,9}$/.test(id) || Number(id) > 0xffffffff || !name || name.length > 31 || cleanXml(name) !== name ||
        ids.has(id) || names.has(name.toUpperCase()) || !rel ||
        (visibility !== "visible" && visibility !== "hidden" && visibility !== "veryHidden"))
      throw new SyntaxError("Malformed or duplicate XLSX sheet metadata.");
    if (ids.size >= maxSheets) throw new OfficeIMOError("RESOURCE_LIMIT", "maxSheets exceeded.");
    ids.add(id); names.add(name.toUpperCase());
    if (!isRelationship(rel, "worksheet")) continue;
    const part = resolveTarget(workbook, rel);
    if (targets.has(part.toLowerCase())) throw new SyntaxError("Duplicate XLSX worksheet part.");
    targets.add(part.toLowerCase());
    sheets.push(Object.freeze({ id, name, visibility, part }));
  }
  if (!sheets.length) throw new SyntaxError("The XLSX contains no readable worksheets.");
  const stringsPart = optionalPart(rels, workbook, "sharedStrings"), stylesPart = optionalPart(rels, workbook, "styles");
  return { sheets, date1904, ...(stringsPart === undefined ? {} : { stringsPart }), ...(stylesPart === undefined ? {} : { stylesPart }) };
}
