import { NotSupportedError, OfficeIMOError } from "../core/errors.js";
import { checkAbort, pause, taskYieldDue } from "../core/iteration.js";
import type { PdfImageBlock, PdfRawImage } from "./document-types.js";
import type { PdfObjects } from "./objects.js";
import type { PdfSettings } from "./settings.js";
import { pngPixels, pngShape } from "./png.js";
import type { PngShape } from "./png.js";

interface ImageResource { readonly name: string; readonly id: number; readonly width: number; readonly height: number; }
type ImageSource = PdfImageBlock["image"];
interface ImageShape { readonly width: number; readonly height: number; readonly components: number; readonly colorTransform?: 0; }
type CapturedImage = { readonly data: Uint8Array<ArrayBuffer> } & (
  { readonly format: "png"; readonly shape: PngShape } |
  { readonly format: "jpeg" | "rgb" | "rgba"; readonly shape: ImageShape });

/** Shared document image resources; source objects are captured on first consumption. */
export class PdfDocumentImages {
  private readonly images = new Map<ImageSource, ImageResource>();
  private readonly snapshots = new WeakMap<ImageSource, CapturedImage>();
  private bytes = 0;
  private pendingBytes = 0;
  constructor(private readonly objects: PdfObjects, private readonly settings: PdfSettings) {}

  /** Own a drawing image before preparing earlier elements can yield to the caller. */
  snapshot(image: ImageSource): void {
    if (this.images.has(image) || this.snapshots.has(image)) return;
    const captured = this.capture(image);
    this.snapshots.set(image, captured);
    this.pendingBytes += captured.data.length;
  }

  private capture(image: ImageSource): CapturedImage {
    const { limits, options } = this.settings;
    checkAbort(options.signal);
    if (!image || typeof image !== "object") throw new TypeError("PDF images require a byte array.");
    const format = image.format;
    // Dimension getters may change a resizable backing buffer. Read them before measuring the byte view.
    const raw = format === "rgb" || format === "rgba" ? image as PdfRawImage : undefined;
    const widthValue = raw?.width, heightValue = raw?.height;
    const data = image.data;
    if (!(data instanceof Uint8Array)) throw new TypeError("PDF images require a byte array.");
    const byteLength = data.length;
    if (this.bytes + this.pendingBytes + byteLength > limits.maxImageBytes)
      throw new OfficeIMOError("RESOURCE_LIMIT", "maxImageBytes exceeded.");
    const maximumWorkingBytes = limits.maxImageWorkingBytes;
    if (format === "png") {
      const shape = pngShape(data, limits.maxImagePixels, maximumWorkingBytes);
      return { format, shape, data: new Uint8Array(data) };
    }
    let shape: ImageShape;
    if (format === "jpeg") shape = jpegSize(data);
    else if (format === "rgb" || format === "rgba") {
      shape = { width: widthValue!, height: heightValue!, components: format === "rgba" ? 4 : 3 };
    } else throw new NotSupportedError("PDF images support unprofiled PNG/JPEG or decoded RGB/RGBA pixels.");
    const { width, height, components } = shape;
    if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width < 1 || height < 1 ||
        !Number.isSafeInteger(width * height) || width * height > limits.maxImagePixels)
      throw new OfficeIMOError("RESOURCE_LIMIT", "Image dimensions must be positive integers within maxImagePixels.");
    if (format !== "jpeg" && byteLength !== width * height * components) throw new RangeError("Raw image bytes must match width × height × channels exactly.");
    if (maximumWorkingBytes !== undefined && byteLength + (components === 4 ? width * height : 0) > maximumWorkingBytes)
      throw new OfficeIMOError("RESOURCE_LIMIT", "maxImageWorkingBytes exceeded by image snapshot and alpha plane.");
    return { format, shape, data: new Uint8Array(data) };
  }

  async prepare(image: ImageSource): Promise<ImageResource> {
    const existing = this.images.get(image); if (existing) return existing;
    const { options } = this.settings, snapshot = this.snapshots.get(image);
    const source = snapshot ?? this.capture(image);
    if (snapshot) {
      this.snapshots.delete(image);
      this.pendingBytes -= source.data.length;
    }
    this.bytes += source.data.length;
    const { format } = source;
    const decoded = format === "png" ? await pngPixels(source.data, source.shape, options.signal) : undefined;
    const { width, height, components } = decoded ?? source.shape;
    checkAbort(options.signal);
    const id = this.objects.reserve(), name = "Image" + (this.images.size + 1);
    const captured = decoded?.data ?? source.data, decodedAlpha = decoded?.alpha;
    let pixels = captured, alpha = decodedAlpha, mask: number | undefined;
    if (components === 4) {
      // Compact the owned RGBA snapshot in place. Forward writes never overwrite unread channels.
      pixels = captured.subarray(0, width * height * 3); alpha = new Uint8Array(width * height);
      for (let p = 0; p < alpha.length; p++) {
        pixels[p * 3] = captured[p * 4]!; pixels[p * 3 + 1] = captured[p * 4 + 1]!; pixels[p * 3 + 2] = captured[p * 4 + 2]!; alpha[p] = captured[p * 4 + 3]!;
        if ((p & 16383) === 16383) { if (taskYieldDue()) await pause(); checkAbort(options.signal); }
      }
    }
    if (alpha) {
      mask = this.objects.reserve();
      await this.objects.stream(mask, alpha, "/Type /XObject /Subtype /Image /Width " + width + " /Height " + height + " /ColorSpace /DeviceGray /BitsPerComponent 8", options.compression !== false, true);
    }
    const jpegFilter = format === "jpeg" ? " /Filter /DCTDecode" +
      (source.shape.colorTransform === 0 ? " /DecodeParms << /ColorTransform 0 >>" : "") : "";
    const dictionary = "/Type /XObject /Subtype /Image /Width " + width + " /Height " + height + " /ColorSpace /" +
      (components === 1 ? "DeviceGray" : "DeviceRGB") + " /BitsPerComponent 8" + (mask ? " /SMask " + mask + " 0 R" : "") +
      jpegFilter;
    await this.objects.stream(id, pixels, dictionary, format === "jpeg" ? false : options.compression !== false, true);
    const resource = { name, id, width, height }; this.images.set(image, resource); return resource;
  }
}

/** @internal Inspect bounded JPEG headers; JPEG entropy decoding remains the independent reader's job. */
export function jpegSize(bytes: Uint8Array): ImageShape {
  if (bytes.length < 4 || bytes[0] !== 255 || bytes[1] !== 216 || bytes[bytes.length - 2] !== 255 || bytes[bytes.length - 1] !== 217)
    throw new TypeError("JPEG images need complete SOI/EOI markers.");
  let result: ImageShape | undefined, rgb = false, adobe = false;
  for (let p = 2; p < bytes.length;) {
    if (bytes[p++] !== 255) throw new TypeError("Invalid JPEG marker.");
    while (bytes[p] === 255) p++;
    const marker = bytes[p++]!;
    if (marker === 218) {
      if (!result) throw new TypeError("JPEG scan precedes its frame header.");
      // PDF decoders otherwise assume a color transform for three-component JPEGs.
      return rgb && !adobe ? { ...result, colorTransform: 0 } : result;
    }
    if (marker === 217) break;
    if (p + 2 > bytes.length) throw new TypeError("Truncated JPEG segment.");
    const length = bytes[p]! * 256 + bytes[p + 1]!, end = p + length;
    if (length < 2 || end > bytes.length) throw new TypeError("Truncated JPEG segment.");
    if (marker === 238 && length >= 14 && String.fromCharCode(...bytes.subarray(p + 2, p + 7)) === "Adobe") adobe = true;
    if (marker === 226 && length >= 14 && String.fromCharCode(...bytes.subarray(p + 2, p + 14)) === "ICC_PROFILE\0")
      throw new NotSupportedError("Normalize ICC-profiled JPEG colors before PDF embedding.");
    if (marker === 225 && length >= 8 && String.fromCharCode(...bytes.subarray(p + 2, p + 8)) === "Exif\0\0")
      throw new NotSupportedError("Normalize JPEG EXIF orientation before PDF embedding.");
    if (marker >= 192 && marker <= 207 && ![196, 200, 204].includes(marker)) {
      if (![192, 193, 194].includes(marker) || length < 8 || bytes[p + 2] !== 8) throw new NotSupportedError("PDF JPEG images require 8-bit baseline, sequential or progressive frames.");
      const components = bytes[p + 7]!;
      if (![1, 3].includes(components) || length !== 8 + components * 3) throw new NotSupportedError("PDF JPEG images require grayscale or RGB components; CMYK is unsupported.");
      if (components === 3) {
        const ids = [bytes[p + 8], bytes[p + 11], bytes[p + 14]].join(",");
        rgb = ids === "82,71,66";
        if (ids !== "1,2,3" && !rgb) throw new NotSupportedError("Unsupported JPEG component color layout.");
      }
      if (result) throw new NotSupportedError("Multiple JPEG frame headers are unsupported.");
      result = { width: bytes[p + 5]! * 256 + bytes[p + 6]!, height: bytes[p + 3]! * 256 + bytes[p + 4]!, components };
    }
    p = end;
  }
  throw new TypeError("JPEG image has no complete frame and scan.");
}
