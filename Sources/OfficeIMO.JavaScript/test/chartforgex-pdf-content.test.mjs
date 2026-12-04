import test from "node:test";
import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import { deflateSync } from "node:zlib";
import { chartForgeXDrawing, exportChartForgeX, PdfFont } from "../dist/integrations/chartforgex/index.js";
import { exportCanopy } from "../dist/integrations/canopyx/index.js";
import { writePdfDocument } from "../dist/pdf/index.js";
import { NotSupportedError } from "../dist/core/index.js";
import { Crc32 } from "../dist/zip/index.js";
import { inspectPdf } from "./pdf-reader.mjs";

const font = new PdfFont(new Uint8Array(await readFile(new URL("../../../Website/Apps/OfficeIMO.Web.Converter/Assets/Fonts/Carlito-Regular.ttf", import.meta.url))));
const labels = ["Łódź – Zażółć gęślą jaźń", "Größe über Straße", "Façade, cœur, où"];
const chart = (texts, extra = "") => ({ version: 1, title: texts[0], x: { kind: "category" }, series: [],
  svg: `<svg xmlns="http://www.w3.org/2000/svg" width="400" height="200">${texts.map((text, i) => `<text x="10" y="${40 + i * 40}">${text}</text>`).join("")}${extra}</svg>` });
const bodies = pdf => [...pdf.objects.values()].map(object => object.body).join("\n");

function chunk(type, data) {
  const name = Buffer.from(type), crc = new Crc32(); crc.update(name); crc.update(data);
  const size = Buffer.alloc(4), checksum = Buffer.alloc(4); size.writeUInt32BE(data.length); checksum.writeUInt32BE(crc.value);
  return Buffer.concat([size, name, data, checksum]);
}
/** A 2 × 1 RGBA PNG like the ChartForgeX pictorial writer produces. */
function pngDataUrl(additionalChunks = []) {
  const header = Buffer.alloc(13); header.writeUInt32BE(2); header.writeUInt32BE(1, 4); header[8] = 8; header[9] = 6;
  const png = Buffer.concat([Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]), chunk("IHDR", header),
    ...additionalChunks, chunk("IDAT", deflateSync(Buffer.from([0, 52, 123, 89, 255, 255, 255, 255, 0]))), chunk("IEND", Buffer.alloc(0))]);
  return "data:image/png;base64," + png.toString("base64");
}

test("Decomposed Polish, German and French chart text round-trips through an embedded subset font", async () => {
  const diagnostics = [], description = "Café déjà vu";
  const capture = { ...chart(labels.map(label => label.normalize("NFD"))), description: description.normalize("NFD") };
  const pdf = await inspectPdf(await exportChartForgeX(capture, "pdf", {
    pdf: { fonts: { regular: font } }, onDiagnostic: d => diagnostics.push(d.code)
  }));
  assert.deepEqual(pdf.pages[0].lines, [labels[0], description, ...labels], "ToUnicode maps every painted code to canonically equivalent text");
  const all = bodies(pdf);
  assert.match(all, /\/Subtype \/Type0 \/BaseFont \/OIMOAA\+OfficeIMOFont1 \/Encoding \/Identity-H \/DescendantFonts \[\d+ 0 R\] \/ToUnicode \d+ 0 R/);
  assert.match(all, /\/Subtype \/CIDFontType2 .*\/CIDToGIDMap \d+ 0 R \/W \[1 \[/);
  assert.match(all, /\/FontFile2 \d+ 0 R/);
  assert.ok(!/\/Subtype \/Type1/.test(all), "No text falls back to a standard font");
  const subset = [...pdf.objects.values()].find(object => /\/Length1 \d+/.test(object.body));
  assert.ok(subset.stream.length < (await readFile(new URL("../../../Website/Apps/OfficeIMO.Web.Converter/Assets/Fonts/Carlito-Regular.ttf", import.meta.url))).length / 4,
    "Only the used glyphs are embedded");
  assert.deepEqual(diagnostics, []);
});

test("CanopyX grid PDFs embed the supplied font for the same languages and fail clearly without one", async () => {
  const column = { id: "Name", title: "Miasto", kind: "text", width: { unit: "css-px", preferred: 240, minimum: 80, maximum: 320 }, wrap: true, alignment: "left" };
  const capture = () => ({ request: { columns: [column], recordCount: labels.length, values: "raw", presentation: "semantic", timeZone: "utc", revision: "s" },
    async *rows() { for (const [i, text] of labels.entries()) yield { id: "r" + i, cells: { Name: { value: text, text } } }; } });
  const pdf = await inspectPdf(await exportCanopy(capture(), "pdf", { pdf: { fonts: { regular: font }, pageNumbers: false } }));
  assert.deepEqual(pdf.pages[0].lines, ["Miasto", ...labels]);
  await assert.rejects(exportCanopy(capture(), "pdf"), error => error instanceof NotSupportedError && /U\+141 .*fonts\.regular/.test(error.message));
});

test("WinAnsi-only chart text keeps the standard fonts and exact text bytes", async () => {
  const text = ["Revenue – Q1", "Größe", "Café crème"];
  const sourceText = [text[0], text[1], text[2].normalize("NFD")];
  const pdf = await inspectPdf(await exportChartForgeX(chart(sourceText), "pdf", { unsupported: "reject", pdf: { compression: false } }));
  const all = bodies(pdf);
  assert.ok(!/\/Type0|\/FontFile2|\/ToUnicode/.test(all), "No font is embedded for WinAnsi text");
  assert.match(all, /\/BaseFont \/Helvetica \/Encoding \/WinAnsiEncoding/);
  assert.deepEqual(pdf.pages[0].lines, [text[0], ...text]);
  assert.match(pdf.pages[0].content, /<526576656e75652096205131> Tj/i, "The en dash is WinAnsi byte 96");
});

test("without a font, other Latin letters lose their diacritics and are reported", async () => {
  const diagnostics = [];
  const pdf = await inspectPdf(await exportChartForgeX(chart(["Łódź chart".normalize("NFD"), "Zażółć gęślą jaźń".normalize("NFD"), "Čeština → ı, q\u0301"]), "pdf", { onDiagnostic: d => diagnostics.push(d) }));
  assert.deepEqual(pdf.pages[0].lines, ["Lódz chart", "Lódz chart", "Zazólc gesla jazn", "Ceština ? i, q"]);
  assert.deepEqual(diagnostics, [{ code: "TEXT_SUBSTITUTED", element: "text" }]);
  await assert.rejects(exportChartForgeX(chart(["Łódź"]), "pdf", { unsupported: "reject" }), NotSupportedError);
});

test("pictorial chart artwork becomes one shared PDF image with symbols, clips and opacity", async () => {
  const href = pngDataUrl(), diagnostics = [];
  const art = (x, opacity = 1) => `<g clip-path="url(#c${x})"><image x="${x}" y="10" width="40" height="20" preserveAspectRatio="none" href="${href}"${opacity < 1 ? ` opacity="${opacity}"` : ""}/></g>`;
  const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="200" height="100"><defs>
    <clipPath id="c10"><rect x="10" y="10" width="40" height="20"/></clipPath><clipPath id="c60"><rect x="60" y="10" width="20" height="20"/></clipPath>
    <clipPath id="c110"><rect x="110" y="10" width="40" height="20"/></clipPath>
    <symbol id="mark" viewBox="0 0 10 10"><path d="M0 0H10V10H0Z" fill="#347B59"/></symbol></defs>
    ${art(10)}${art(60)}${art(110, .16)}<use href="#mark" x="10" y="50" width="20" height="20"/>
    <image x="10" y="80" width="10" height="10" href="https://example.invalid/a.png"/></svg>`;
  const drawing = chartForgeXDrawing(svg, 2, { onDiagnostic: d => diagnostics.push(d.code) });
  const images = [];
  const walk = elements => { for (const element of elements) if (element.kind === "image") images.push(element); else if (element.kind === "group") walk(element.elements); };
  walk(drawing.elements);
  assert.equal(images.length, 3);
  assert.ok(images.every(image => image.image === images[0].image), "Repeated artwork shares one decoded source");
  assert.deepEqual([images[0].x, images[0].y, images[0].width, images[0].height, images[2].opacity], [7.5, 7.5, 30, 15, .16]);
  assert.deepEqual(diagnostics, ["IMAGE_SKIPPED"], "Only the external image is skipped");

  const pdf = await inspectPdf(await exportChartForgeX({ version: 1, x: { kind: "category" }, series: [], svg }, "pdf", { pdf: { compression: false } }));
  const content = pdf.pages[0].content;
  const imageObjects = [...pdf.objects.values()].filter(object => /\/Subtype \/Image/.test(object.body));
  assert.equal(imageObjects.length, 2, "One color image and one shared alpha mask");
  const color = imageObjects.find(object => object.body.includes("/DeviceRGB"));
  const mask = pdf.objects.get(Number(/\/SMask (\d+) 0 R/.exec(color.body)[1]));
  assert.deepEqual([...mask.stream], [255, 0]);
  assert.equal(content.match(/ cm \/Image1 Do\n/g)?.length, 3);
  assert.match(content, /\/GA1 gs\n30 0 0 -15 82\.5 22\.5 cm \/Image1 Do/);
  assert.match(bodies(pdf), /\/ExtGState << \/GA1 << \/ca 0\.16 \/CA 0\.16 >> >>/);
  assert.match(content, /0\.2039 0\.4824 0\.349 rg\n/, "The symbol's path is painted");
  assert.match(content, /45 7\.5 15 15 re W n\n/, "The partial symbol keeps its clip");
});

test("chart artwork preserves RGB JPEG colors and honors the Adobe transform marker", async () => {
  // An 8 × 8 RGB JPEG with constant samples R=192, G=64, B=128 and no application markers.
  const rgb = Buffer.from("/9j/2wBDAAEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQEBAQH/" +
    "wAARCAAIAAgDUhEARxEAQhEA/8QAJwABAQAAAAAAAAAAAAAAAAAAAAoQAQAAAAAAAAAAAAAAAAAAAAD/2gAMA1IARwBCAAA/AKAE/wCP/9k=", "base64");
  const adobe = Buffer.from("ffee000e41646f626500640000000000", "hex");
  for (const [data, marker] of [[rgb, false], [Buffer.concat([rgb.subarray(0, 2), adobe, rgb.subarray(2)]), true]]) {
    const capture = chart(["Chart"], `<image width="16" height="16" href="data:image/jpeg;base64,${data.toString("base64")}"/>`);
    const pdf = await inspectPdf(await exportChartForgeX(capture, "pdf", { unsupported: "reject" }));
    const image = [...pdf.objects.values()].find(object => object.body.includes("/Subtype /Image"));
    assert.match(image.body, /\/DeviceRGB .*\/Filter \/DCTDecode/);
    assert.equal(image.body.includes("/DecodeParms << /ColorTransform 0 >>"), !marker);
    assert.deepEqual(image.stream, data);
  }
});

test("a PNG with an unsupported color profile leaves the rest of the chart printable", async () => {
  const href = pngDataUrl([chunk("sRGB", Buffer.of(0))]), diagnostics = [];
  const capture = chart(["Revenue"], `<image width="20" height="20" href="${href}"/>`);
  const pdf = await inspectPdf(await exportChartForgeX(capture, "pdf", { onDiagnostic: d => diagnostics.push(d.code) }));
  assert.deepEqual(pdf.pages[0].lines, ["Revenue", "Revenue"]);
  assert.doesNotMatch(bodies(pdf), /\/Subtype \/Image/);
  assert.deepEqual(diagnostics, ["IMAGE_SKIPPED"]);
  await assert.rejects(exportChartForgeX(capture, "pdf", { unsupported: "reject" }), /IMAGE_SKIPPED/);
});

test("SVG image aspect ratios fit, align and crop within the resolved geometry", () => {
  const href = pngDataUrl();
  const at = (aspect, extra = "") => chartForgeXDrawing(`<svg width="100" height="100"><image width="40" height="40" preserveAspectRatio="${aspect}" href="${href}" ${extra}/></svg>`, 2).elements[0];
  assert.deepEqual(at("xMidYMid meet"), { kind: "image", image: at("none").image, x: 0, y: 7.5, width: 30, height: 15 });
  assert.deepEqual(at("xMinYMax meet").y, 15);
  const sliced = at("defer xMidYMid slice");
  assert.deepEqual(sliced.clip, { x: 0, y: 0, width: 30, height: 30 });
  assert.deepEqual([sliced.elements[0].x, sliced.elements[0].width, sliced.elements[0].height], [-15, 60, 30]);
  assert.deepEqual(at("xMidYMid slice", 'overflow="visible"'), sliced.elements[0]);
  const styled = at("none", 'x="5" y="3" style="x:20px;y:10px;width:60px;height:20px"');
  assert.deepEqual([styled.x, styled.y, styled.width, styled.height], [15, 7.5, 45, 15]);
});

test("an image whose transform was dropped is omitted from the chart PDF", async () => {
  const notes = [];
  const svg = `<svg viewBox="10 10 100 100"><g transform="rotate(45)">
    <image x="20" y="20" width="40" height="20" href="${pngDataUrl()}"/>
  </g><text x="20" y="75">Chart</text></svg>`;
  const pdf = await inspectPdf(await exportChartForgeX({ version: 1, x: { kind: "category" }, series: [], svg },
    "pdf", { onDiagnostic: d => notes.push(d.code) }));
  assert.deepEqual(pdf.pages[0].lines, ["Chart"]);
  assert.doesNotMatch(bodies(pdf), /\/Subtype \/Image/);
  assert.deepEqual(notes, ["TRANSFORM_ORIGIN_IGNORED", "IMAGE_SKIPPED"]);
});

test("strict chart export preserves group opacity for one image and rejects multiple painted children", async () => {
  const image = `<image x="10" y="20" width="40" height="20" href="${pngDataUrl()}"/>`;
  const inheriting = image.replace("<image", '<image style="opacity: inherit"');
  const grouped = content => chart(["Chart"], `<g opacity=".5">${content}</g>`);
  for (const [content, opacity] of [[image, .5], [inheriting, .25], [`<g>${inheriting}</g>`, .5]]) {
    const pdf = await inspectPdf(await exportChartForgeX(grouped(content), "pdf", { unsupported: "reject" }));
    assert.match(pdf.pages[0].content, /\/GA1 gs\n30 0 0 -15 7\.5 30 cm \/Image1 Do/);
    assert.ok(bodies(pdf).includes(`/ExtGState << /GA1 << /ca ${opacity} /CA ${opacity} >> >>`), `Image opacity is ${opacity}`);
  }
  await assert.rejects(exportChartForgeX(grouped(image + image), "pdf", { unsupported: "reject" }), /OPACITY_FLATTENED/);
});

test("drawing images validate their schema and share the image of an image block", async () => {
  const image = { format: "rgba", width: 1, height: 1, data: Uint8Array.of(10, 20, 30, 255) };
  const drawing = { version: 2, width: 20, height: 20, elements: [{ kind: "image", image, x: 0, y: 0, width: 10, height: 10 }] };
  const blocks = [{ kind: "image", image, width: 10 }, { kind: "drawing", drawing }];
  for (const ordered of [blocks, [...blocks].reverse()]) {
    const pdf = await inspectPdf(await writePdfDocument(ordered, {
      compression: false, pageNumbers: false, limits: { maxImageBytes: 4, maxImageWorkingBytes: 5 }
    }));
    assert.equal([...pdf.objects.values()].filter(object => /\/ColorSpace \/DeviceRGB/.test(object.body)).length, 1);
    assert.match(pdf.pages[0].content, /10 0 0 -10 0 10 cm \/Image1 Do/);
  }
  await assert.rejects(writePdfDocument([blocks[1]], { limits: { maxImageWorkingBytes: 4 } }), /maxImageWorkingBytes/);
  const other = { ...blocks[0], image: { ...image } };
  await assert.rejects(writePdfDocument([other, blocks[1]], { limits: { maxImageBytes: 7 } }), /maxImageBytes/);
  const invalid = element => writePdfDocument([{ kind: "drawing", drawing: { ...drawing, elements: [{ kind: "image", image, x: 0, y: 0, width: 10, height: 10, ...element }] } }]);
  await assert.rejects(invalid({ opacity: 2 }), RangeError);
  await assert.rejects(invalid({ opacity: null }), RangeError);
  const buffer = new ArrayBuffer(3, { maxByteLength: 6 });
  const growingImage = { format: "rgb", height: 1, data: new Uint8Array(buffer), get width() {
    buffer.resize(6);
    return 1;
  } };
  const resized = { ...drawing, elements: [{ ...drawing.elements[0], image: growingImage }] };
  await assert.rejects(writePdfDocument([{ kind: "drawing", drawing: resized }], {
    limits: { maxImageBytes: 3, maxImageWorkingBytes: 3 }
  }), /maxImageBytes/);
  await assert.rejects(invalid({ width: 0 }), RangeError);
  await assert.rejects(invalid({ href: "x" }), TypeError);
  await assert.rejects(invalid({ image: { format: "gif", data: new Uint8Array(1) } }), NotSupportedError);
});
