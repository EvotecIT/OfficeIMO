import { OfficeIMOError } from "../../core/errors.js";
import { jpegSize } from "../../pdf/document-images.js";
import { pngEmbeddableSize } from "../../pdf/png.js";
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

/** Decode a base64 PNG or JPEG `data:` URL. External references and other image types return undefined. */
export function svgDataImage(href: string): SvgDataImage | undefined {
  const match = /^\s*data:image\/(png|jpeg|jpg)(?:;[^,;]*=[^,;]*)*;base64,([\s\S]*)$/i.exec(href);
  if (!match) return undefined;
  const data = base64(match[2]!);
  if (!data) return undefined;
  try {
    const format = match[1]!.toLowerCase() === "png" ? "png" : "jpeg";
    const { width, height } = format === "png" ? pngEmbeddableSize(data) : jpegSize(data);
    return width && height ? { image: { format, data }, width, height } : undefined;
  } catch (error) {
    if (error instanceof OfficeIMOError && error.code === "RESOURCE_LIMIT") throw error;
    return undefined;
  }
}
