import { jpegSize } from "../../pdf/document-images.js";
import type { PdfJpegImage, PdfPngImage } from "../../pdf/document-types.js";

/** A decoded `data:` image the PDF writer can embed, with its pixel size for aspect-ratio fitting. */
export interface SvgDataImage { readonly image: PdfPngImage | PdfJpegImage; readonly width: number; readonly height: number; }

const alphabet = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
const values = new Int16Array(128).fill(-1);
for (let i = 0; i < alphabet.length; i++) values[alphabet.charCodeAt(i)] = i;

/** Strict base64 with optional padding and ignorable whitespace; undefined for anything else. */
function base64(text: string): Uint8Array | undefined {
  const compact = text.replace(/[\t\n\f\r ]+/g, "").replace(/={1,2}$/, "");
  if (compact.length % 4 === 1) return undefined;
  const output = new Uint8Array(Math.floor(compact.length * 3 / 4));
  let bits = 0, buffer = 0, offset = 0;
  for (let i = 0; i < compact.length; i++) {
    const code = compact.charCodeAt(i), value = code < 128 ? values[code]! : -1;
    if (value < 0) return undefined;
    buffer = (buffer << 6 | value) & 0xffffff; bits += 6;
    if (bits >= 8) { bits -= 8; output[offset++] = buffer >> bits & 255; }
  }
  return output;
}

/** The writer accepts 8-bit RGB/RGBA, noninterlaced PNGs; other headers are skipped before any write starts. */
function pngSize(bytes: Uint8Array): { width: number; height: number } | undefined {
  const signature = [137, 80, 78, 71, 13, 10, 26, 10];
  if (bytes.length < 33 || signature.some((value, index) => bytes[index] !== value)) return undefined;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  if (view.getUint32(8) !== 13 || String.fromCharCode(...bytes.subarray(12, 16)) !== "IHDR") return undefined;
  if (bytes[24] !== 8 || ![2, 6].includes(bytes[25]!) || bytes[26] !== 0 || bytes[27] !== 0 || bytes[28] !== 0) return undefined;
  const width = view.getUint32(16), height = view.getUint32(20);
  return width && height ? { width, height } : undefined;
}

/** Decode a base64 PNG or JPEG `data:` URL. External references and other image types return undefined. */
export function svgDataImage(href: string): SvgDataImage | undefined {
  const match = /^\s*data:image\/(png|jpeg|jpg)(?:;[^,;]*=[^,;]*)*;base64,([\s\S]*)$/i.exec(href);
  if (!match) return undefined;
  const data = base64(match[2]!);
  if (!data) return undefined;
  if (match[1]!.toLowerCase() === "png") {
    const size = pngSize(data);
    return size && { image: { format: "png", data }, ...size };
  }
  try {
    const { width, height } = jpegSize(data);
    return width && height ? { image: { format: "jpeg", data }, width, height } : undefined;
  } catch { return undefined; }
}
