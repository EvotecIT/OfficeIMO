import test from "node:test";
import assert from "node:assert/strict";
import { readXml, xmlAttribute } from "../dist/xml/read.js";

const encode = value => new TextEncoder().encode(value);
async function collect(source, options) {
  const tokens = [];
  for await (const token of readXml(source, options)) tokens.push(token);
  return tokens;
}

test("XML preserves namespaces, attribute values and text when every byte arrives separately", async () => {
  const source = '\uFEFF<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<!--before--><root xmlns="urn:base" xmlns:p="urn:prefix" p:id="7" id="root" xml:space="preserve">' +
    '<p:item xmlns:p="urn:inner" code="x\r\n\t&#9;&amp;">Łódź 🧪\r\n&#13;&lt;<![CDATA[\rraw &]]><?scan ignored?></p:item>' +
    "<plain xmlns=''/><p:next /></root>";
  async function* split() { for (const byte of encode(source)) yield Uint8Array.of(byte); }
  const tokens = await collect(split());
  const shape = tokens.map(token => token.kind === "text"
    ? [token.kind, token.value]
    : [token.kind, token.name.namespaceUri, token.name.localName]);
  assert.deepEqual(shape, [
    ["start", "urn:base", "root"], ["start", "urn:inner", "item"],
    ["text", "Łódź 🧪\n\r<"], ["text", "\nraw &"], ["end", "urn:inner", "item"],
    ["start", "", "plain"], ["end", "", "plain"],
    ["start", "urn:prefix", "next"], ["end", "urn:prefix", "next"], ["end", "urn:base", "root"]
  ]);
  assert.equal(xmlAttribute(tokens[0], "id"), "root");
  assert.equal(xmlAttribute(tokens[0], "id", "urn:prefix"), "7");
  assert.equal(xmlAttribute(tokens[0], "space", "http://www.w3.org/XML/1998/namespace"), "preserve");
  assert.equal(xmlAttribute(tokens[0], "xmlns"), undefined);
  assert.equal(xmlAttribute(tokens[1], "code"), "x  \t&");
});

test("XML decodes either UTF-16 BOM and split code units within the original byte limit", async () => {
  const source = '\uFEFF<?xml version="1.0" encoding="Utf-16"?><root>Łódź 🧪\r\nnext</root>';
  const littleEndian = Buffer.from(source, "utf16le");
  for (const bytes of [littleEndian, Buffer.from(littleEndian).swap16()]) {
    const chunks = Array.from(bytes, byte => Uint8Array.of(byte));
    const tokens = await collect(chunks, { limits: { maxInputBytes: bytes.length } });
    assert.deepEqual(tokens.filter(token => token.kind === "text").map(token => token.value), ["Łódź 🧪\nnext"]);
    await assert.rejects(collect(chunks, { limits: { maxInputBytes: bytes.length - 1 } }), {
      code: "RESOURCE_LIMIT", message: /maxInputBytes/
    });
  }
});

test("XML rejects invalid document structure, names, character data and declarations", async () => {
  for (const [source, message] of [
    ['<!DOCTYPE x SYSTEM "external.dtd"><x/>', /declarations/],
    ["<x>&external;</x>", /Unknown XML entity/],
    ["<x>&amp</x>", /Unterminated XML character reference/],
    ["<x>&#xD800;</x>", /invalid characters/],
    ["<x>&#x110000;</x>", /out of range/],
    ["<x>\u0000</x>", /invalid characters/],
    ["<x>]]></x>", /CDATA terminator/],
    ["<x><!--invalid---></x>", /dash sequence/],
    ['\n<?xml version="1.0"?><x/>', /must come first/],
    ['<?xml version="1.0" encoding="UTF-16"?><x/>', /declaration does not match/],
    ["<p:x/>", /undeclared/],
    ['<x xmlns:p=""/>' , /namespace declaration/],
    ['<x xmlns:p="urn:same" xmlns:q="urn:same" p:a="1" q:a="2"/>', /Duplicate expanded/],
    ['<x xmlns:p="urn:same" xmlns:q="urn:same"><p:y></q:y></x>', /closing tag/],
    ['<x a="1"a="2"/>', /separated by whitespace/],
    ['<x a="1" a="2"/>', /Duplicate XML attribute/],
    ["<x a=1/>", /quoted/],
    ['<x a="<"/>', /less-than/],
    ["<x/><y/>", /exactly one root/],
    ["<x/>tail", /outside the root/],
    ["<x><![CDATA[unfinished", /inside markup/]
  ]) {
    await assert.rejects(collect(encode(source)), { code: "INVALID_XML", message }, source);
  }
  await assert.rejects(collect([encode("<x>"), Uint8Array.of(0xe2, 0x82)]), {
    code: "INVALID_XML", message: /valid UTF-8/
  });
  for (const encoding of ["UTF-8", "UTF-16LE"]) {
    const source = Buffer.from(`\uFEFF<?xml version="1.0" encoding="${encoding}"?><x/>`, "utf16le");
    await assert.rejects(collect(source), { code: "INVALID_XML", message: /declaration does not match/ });
  }
  await assert.rejects(collect([Buffer.from("\uFEFF<x>", "utf16le"), Uint8Array.of(0x20)]), {
    code: "INVALID_XML", message: /valid UTF-16/
  });
});

test("XML bounds byte intake, nested elements, attributes, lexical items and emitted tokens", async () => {
  for (const [source, limits, field] of [
    ["<a/>", { maxInputBytes: 3 }, "maxInputBytes"],
    ["<a><b/></a>", { maxDepth: 1 }, "maxDepth"],
    ['<a x="1" y="2"/>', { maxAttributes: 1 }, "maxAttributes"],
    ["<a>abcd</a>", { maxTokenCharacters: 3 }, "maxTokenCharacters"],
    ["<a/>", { maxTokens: 1 }, "maxTokens"]
  ]) await assert.rejects(collect(encode(source), { limits }), { code: "RESOURCE_LIMIT", message: new RegExp(field) });
  assert.equal((await collect(encode("<a/>"), { limits: {
    maxInputBytes: 4, maxDepth: 1, maxAttributes: 0, maxTokenCharacters: 3, maxTokens: 2
  } })).length, 2);
});

test("XML yields an opening element before EOF and releases a held byte producer on abort", { timeout: 1000 }, async () => {
  const controller = new AbortController();
  const reason = new Error("cancel reading XML");
  let start, returned = false, calls = 0;
  const started = new Promise(resolve => { start = resolve; });
  const source = { [Symbol.asyncIterator]() {
    return {
      next() {
        if (++calls === 1) return Promise.resolve({ value: encode("<root>"), done: false });
        start();
        return new Promise(() => {});
      },
      return() { returned = true; return new Promise(() => {}); }
    };
  } };
  const tokens = readXml(source, { signal: controller.signal })[Symbol.asyncIterator]();
  assert.deepEqual(await tokens.next(), {
    done: false, value: { kind: "start", name: { namespaceUri: "", localName: "root" }, attributes: [] }
  });
  assert.equal(calls, 1);
  const next = tokens.next();
  await started;
  controller.abort(reason);
  await assert.rejects(next, error => error === reason);
  assert.equal(returned, true);
});
