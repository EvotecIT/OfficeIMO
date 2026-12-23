// Reads what conditional formatting shows for each data cell: a small evaluator for the formulas the CanopyX adapter writes.
import { readZip } from "./zip-reader.mjs";

const unescape = text => text.replace(/&(?:amp|lt|gt|quot|apos|#(\d+));/g, (entity, code) => code ? String.fromCharCode(code) : ({ "&amp;": "&", "&lt;": "<", "&gt;": ">", "&quot;": '"', "&apos;": "'" })[entity]);
/** Excel reads _x0041_ as a character in cell text and in the formulas of conditional formatting. */
const decode = text => unescape(text).replace(/_x([0-9a-f]{4})_/gi, (_, code) => String.fromCharCode(Number.parseInt(code, 16)));
const failure = Symbol("error");
const functions = {
  AND: args => args.every(value => value === true), OR: args => args.some(value => value === true), NOT: ([value]) => !value,
  ISBLANK: ([value]) => value === null, ISNUMBER: ([value]) => typeof value === "number", ISTEXT: ([value]) => typeof value === "string",
  ISLOGICAL: ([value]) => typeof value === "boolean", ISERROR: ([value]) => value === failure, EXACT: ([a, b]) => String(a ?? "") === String(b ?? ""),
  N: ([value]) => typeof value === "number" ? value : value === true ? 1 : 0, ROUND: ([value]) => Math.round(value), SUBSTITUTE: ([value, from, to]) => String(value ?? "").replaceAll(from, to),
  LOWER: ([value]) => String(value ?? "").toLowerCase(), LEN: ([value]) => String(value ?? "").length, LENB: ([value]) => String(value ?? "").length, LEFT: ([value, count]) => String(value ?? "").slice(0, count),
  RIGHT: ([value, count]) => count ? String(value ?? "").slice(-count) : "", FIND: ([part, value]) => { const at = String(value ?? "").indexOf(part); return at < 0 ? failure : at + 1; }
};
export function evaluate(formula, row, cells) {
  const tokens = formula.match(/"(?:[^"]|"")*"|INDEX\(\$[A-Z]+:\$[A-Z]+,ROW\(\)\)|[A-Z]+\(|-?\d+(?:\.\d+)?(?:e[+-]?\d+)?|TRUE|FALSE|<=|>=|<>|[=<>(),*]/gi);
  if (tokens.join("") !== formula) throw new Error("Unsupported formula: " + formula);
  let at = 0;
  const term = () => {
    const token = tokens[at++];
    if (token.startsWith('"')) return token.slice(1, -1).replace(/""/g, '"');
    if (token.startsWith("INDEX(")) return cells.get(/\$([A-Z]+)/.exec(token)[1] + row) ?? null;
    if (token === "TRUE" || token === "FALSE") return token === "TRUE";
    if (!token.endsWith("(")) return Number(token);
    const args = [];
    while (tokens[at] !== ")") { args.push(expression()); if (tokens[at] === ",") at++; }
    at++;
    if (!functions[token.slice(0, -1)]) throw new Error("Unsupported function: " + token);
    // Excel evaluates every argument, so one error spoils the whole formula unless a test for errors takes it.
    return args.includes(failure) && !/^IS/.test(token) ? failure : functions[token.slice(0, -1)](args);
  };
  const product = () => { let value = term(); while (tokens[at] === "*") { at++; const right = term(); value = [value, right].some(part => typeof part === "string" || part === failure) ? failure : value * right; } return value; };
  const expression = () => {
    const left = product(), operator = tokens[at];
    if (!["=", "<>", "<", ">", "<=", ">="].includes(operator)) return left;
    at++; const right = product();
    if (left === failure || right === failure) return failure;
    return operator === "=" ? left === right : operator === "<>" ? left !== right : operator === "<" ? left < right : operator === ">" ? left > right : operator === "<=" ? left <= right : left >= right;
  };
  return expression();
}
const columnNumber = name => [...name].reduce((sum, letter) => sum * 26 + letter.charCodeAt(0) - 64, 0);
function covers(ranges, reference) {
  const [, letters, row] = /^([A-Z]+)(\d+)$/.exec(reference);
  return ranges.split(" ").some(range => { const [first, last = first] = range.split(":").map(cell => /^([A-Z]+)(\d+)$/.exec(cell));
    return columnNumber(letters) >= columnNumber(first[1]) && columnNumber(letters) <= columnNumber(last[1]) && +row >= +first[2] && +row <= +last[2]; });
}
/** Cell reference -> { value, fill, color, bold, format, bar, scale } with native rules applied over the cell's own style. */
export async function conditionalView(blob) {
  const parts = await readZip(blob), xml = parts.get("xl/worksheets/sheet1.xml").content, styles = parts.get("xl/styles.xml").content;
  const list = (name, item) => [...(new RegExp("<" + name + "\\b[^>]*>([\\s\\S]*?)</" + name + ">").exec(styles)?.[1] ?? "").matchAll(new RegExp("<" + item + "\\b[^>]*?(?:/>|>[\\s\\S]*?</" + item + ">)", "g"))].map(match => match[0]);
  const fonts = list("fonts", "font"), fills = list("fills", "fill"), formats = new Map([...styles.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map(match => [match[1], unescape(match[2])]));
  const look = (fill, font, format) => ({ ...(/<fgColor rgb="FF(\w{6})"/.test(fill) ? { fill: /<fgColor rgb="FF(\w{6})"/.exec(fill)[1] } : {}),
    ...(/<color rgb="FF(\w{6})"/.test(font) ? { color: /<color rgb="FF(\w{6})"/.exec(font)[1] } : {}), ...(/<b\/>|<b val="1"\/>/.test(font) ? { bold: true } : {}), ...(format === undefined ? {} : { format }) });
  const own = list("cellXfs", "xf").map(xf => look(fills[+/fillId="(\d+)"/.exec(xf)?.[1]] ?? "", fonts[+/fontId="(\d+)"/.exec(xf)?.[1]] ?? "", formats.get(/numFmtId="(\d+)"/.exec(xf)?.[1])));
  const dxfs = list("dxfs", "dxf").map(dxf => look(dxf, dxf.replace(/<fill>[\s\S]*?<\/fill>/, ""), /<numFmt [^>]*formatCode="([^"]*)"/.test(dxf) ? unescape(/<numFmt [^>]*formatCode="([^"]*)"/.exec(dxf)[1]) : undefined));
  const cells = new Map(), view = new Map();
  for (const [, attributes, body] of xml.matchAll(/<c ([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
    const reference = /r="([A-Z]+\d+)"/.exec(attributes)[1], type = /\bt="(\w+)"/.exec(attributes)?.[1], raw = /<v>([^<]*)<\/v>/.exec(body ?? "")?.[1];
    cells.set(reference, type === "inlineStr" ? [...body.matchAll(/<t[^>]*>([^<]*)<\/t>/g)].map(match => decode(match[1])).join("") : raw === undefined ? null : type === "b" ? raw === "1" : Number(raw));
    view.set(reference, { value: cells.get(reference), ...own[+(/\bs="(\d+)"/.exec(attributes)?.[1] ?? 0)] });
  }
  const rules = [...xml.matchAll(/<conditionalFormatting sqref="([^"]+)">([\s\S]*?)<\/conditionalFormatting>/g)].map(([, range, body]) => ({ range, body,
    type: /type="(\w+)"/.exec(body)[1], priority: +/priority="(\d+)"/.exec(body)[1], stop: /stopIfTrue="1"/.test(body), style: dxfs[+/dxfId="(\d+)"/.exec(body)?.[1]], formula: decode(/<formula>([\s\S]*?)<\/formula>/.exec(body)?.[1] ?? "") }))
    .sort((a, b) => a.priority - b.priority);
  for (const [reference, cell] of view) {
    const native = {};
    for (const rule of rules) {
      if (!covers(rule.range, reference)) continue;
      if (rule.type === "dataBar") { if (typeof cell.value === "number" && !native.bar) native.bar = /<color rgb="FF(\w{6})"/.exec(rule.body)[1]; continue; }
      if (rule.type === "colorScale") { if (typeof cell.value === "number" && !native.fill) { native.fill = "scale"; native.scale = [...rule.body.matchAll(/<color rgb="FF(\w{6})"/g)].map(match => match[1]); } continue; }
      if (evaluate(rule.formula, /\d+/.exec(reference)[0], cells) !== true) continue;
      for (const [name, value] of Object.entries(rule.style ?? {})) native[name] ??= value;
      if (rule.stop) break;
    }
    view.set(reference, { ...cell, ...native });
  }
  return { view, rules, xml, styles, parts };
}
