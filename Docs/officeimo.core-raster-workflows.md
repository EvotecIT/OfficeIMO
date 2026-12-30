# Managed raster workflows

`OfficeIMO.Core` supplies image buffers, codecs, editing, metadata, comparison, and perceptual fingerprints through the `OfficeIMO.Drawing` namespace. These APIs use managed code and add no external runtime dependency. Browser capture and animation export belong to their respective rendering owners; a consumer can pass decoded Core frames to another renderer without exposing third-party image types in its own API.

## Read complete image sequences

`OfficeRasterFrames.Load` and `OfficeRasterImage.Load` accept a file path, a stream, or encoded bytes. The stream overloads read from the current position, leave the stream open, and return a seekable stream to its starting position. Keep the encoded bytes when a workflow also needs the original metadata through `OfficeImageMetadata.Read`; a single loaded image also exposes its EXIF, XMP and ICC profiles through `Metadata` (for AVIF and HEIC only the ICC profile), and each frame its ICC profile.

```csharp
using System;
using System.IO;
using System.Threading;
using OfficeIMO.Drawing;

CancellationToken cancellationToken = default;
var options = new OfficeRasterDecodeOptions {
    MaxEncodedBytes = 16 * 1024 * 1024,
    MaxDecodedPixels = 20_000_000
};
OfficeRasterFrames frames = OfficeRasterFrames.Load("input.gif", options, cancellationToken);

OfficeRasterFrames grayscale = frames.Transform(
    image => image.Apply(OfficeRasterFilter.Grayscale(), cancellationToken),
    cancellationToken: cancellationToken);
grayscale[0].Image.Save("first-frame.png", cancellationToken: cancellationToken);
```

`OfficeRasterFrames.Load` returns every supported page or rendered animation frame in independent buffers. It fails without publishing a partial sequence if a frame is unsupported, incomplete, or over budget. GIF, APNG, and WebP frames contain the composed canvas after blending and before disposal. Durations retain their source values, including zero. `PlayCount` expresses total plays: one means once, and zero means infinite. TIFF pages use one play and zero duration.

`OfficeRasterDecodeOptions.MaxFrames` defaults to 256 and accepts up to 4096. `MaxDecodedPixels` applies to the entire decoded sequence. Encoded input and retained decoder working memory also remain bounded. Use `OfficeRasterImage.Load` when only one page or frame is needed; `FrameIndex` selects it. `Load` throws `OfficeLimitExceededException` when the input is over `MaxEncodedBytes`, `MaxDecodedPixels` or `MaxFrames`, `InvalidDataException` when decoding fails for another reason, or `OfficeRasterDecodeException` when the format needs a codec that is not available; `TryLoad` returns `false` for best-effort workflows. `DecodeInfo` on the loaded image or sequence describes the detected container, decoded selection, and normalization independently of filenames. `OfficeRasterImage.Inspect` and `TryInspect` read the format, canvas, and frame list without decoding pixels.

JPEG and TIFF decoding normally apply EXIF display orientation. Set `ApplyExifOrientation = false` when an editing pipeline retains the original metadata and orients the pixels itself with `AutoOrient` (which uses the orientation recorded at load) or `Orient`. After that explicit operation, replace the orientation tag with one before saving. PNG and WebP's direct managed decoders return stored sample order; this option preserves that existing behavior. The PNG conversion helper also honors the option for its WebP orientation step.

`OfficeRasterImageFormats.GetCapabilities(format)` describes the built-in inspection, pixel, multiple-frame, encoding, and metadata routes for an `OfficeImageFormat`. `BuiltInFormats` includes identification-only formats too. A route means the documented subset is supported; it does not promise every variant of that container. Caller-supplied codecs do not change these built-in descriptors. Use `OfficeImageExportFormat.GetContainerFormat()` to map an output choice to its container family.

## Edit images and frames

`OfficeRasterImage.FromRgba32` copies tightly packed top-to-bottom RGBA samples. `Clone` returns a separately owned buffer. The processing methods (`Resize`, `Crop`, `Rotate`, `Flip`, `Skew`, `Transform`, `Orient`, `AutoOrient`, the masks, and `Apply`) return new images, leave the source unchanged, and copy its `Metadata` to the result. Filters are `OfficeRasterFilter` values passed to `Apply`. `DrawText` deliberately draws into the image it is called on.

```csharp
OfficeRasterImage original = grayscale[0].Image;
OfficeRasterImage blurred = original.Apply(OfficeRasterFilter.GaussianBlur(sigma: 2));
OfficeRasterImage thumbnail = blurred.Resize(320, 200, new OfficeRasterResizeOptions {
    ResamplingMode = OfficeRasterResamplingMode.Bicubic,
    ColorSpace = OfficeRasterResamplingColorSpace.EncodedSrgb
});
thumbnail.DrawText("Preview", 12, 12, 296, 48, OfficeColor.White,
    new OfficeRasterTextOptions {
        FontSize = 24,
        ShadowColor = OfficeColor.Black,
        ShadowOffsetX = 1,
        ShadowOffsetY = 1
    }, cancellationToken);
```

Color amounts have explicit units: brightness, contrast, saturation, and lightness use one as identity; opacity and threshold use zero through one; hue uses degrees; blur radii and sigma use pixels. Grayscale supports BT.709 and BT.601. `OfficeRasterColorMatrix` copies twenty row-major coefficients and transforms normalized RGBA plus a constant bias. Neighborhood filters use premultiplied alpha to prevent hidden RGB from bleeding into visible pixels. Named photographic presets are Core's own visual effects; they do not promise byte equality with another library's implementation.

Resampling modes include nearest, bilinear, area, bicubic, box, triangle, Hermite, Lanczos kernels, Mitchell-Netravali, Robidoux variants, spline, and Welch. Choose the kernel and encoded-sRGB or linear-sRGB color space explicitly when they affect the result. Bicubic uses the Catmull-Rom kernel. The original four enum values retain their numeric identities.

## Resize to bounds or fill a target

`Resize(width, height, options)` takes the target size; pass zero for one dimension to keep the aspect ratio. `OfficeRasterResizeOptions.Fit` uses the same `OfficeImageFit` vocabulary as document image placement. `Stretch`, the default, returns exactly the requested size. `Contain` produces fitted pixels without padding inside the requested bounds. `Cover` requires both dimensions and produces a centered crop. Resizing defaults to bicubic sampling in encoded sRGB.

```csharp
var resize = new OfficeRasterResizeOptions {
    Fit = OfficeImageFit.Cover,
    ResamplingMode = OfficeRasterResamplingMode.Bicubic
};
OfficeRasterImage cover = original.Resize(320, 200, resize, cancellationToken);
OfficeRasterFrames covers = grayscale.Resize(320, 200, resize, cancellationToken);
```

`Resize` plans the output dimensions, intermediate dimensions, crop, sampling settings, and peak managed storage before pixel work begins, and rejects an over-budget request before allocating. The options are read when the resize starts; changing them later does not affect it. Contain rounds to the nearest pixel, with midpoint ties away from zero, and remains inside the requested bounds. Cover rounds its intermediate dimensions upward; an odd extra pixel is cropped from the right or bottom. A 400 by 200 source fits a 100 by 100 contain target as 100 by 50 pixels. Cover samples it to 200 by 100 and crops the central 100 by 100.

`OfficeRasterFrames.Resize` plans the complete result and retained temporary storage before transforming any frame. It preserves timing and play count and publishes a complete new sequence. Oversized intermediates are rejected even when the final crop would be small. `OfficeRasterFrames.Scale(percentage)` resizes every frame by the same percentage, keeping frames of different sizes in proportion.

## Pixel ownership and drawing

The constructor, `FromRgba32`, `Clone`, and `GetPixels` apply Core's pixel and managed-storage limits before allocating their buffers. `GetPixels` returns a separately owned RGBA snapshot; it has the same source-plus-copy budget as `Clone`. A valid large raster can therefore be readable while an additional full copy is rejected. `CopyPixels` copies the `PixelFormat` (RGBA32) samples into a caller buffer of `RowLength` times `Height` bytes, and `GetPixelRow` returns one row of the image's own storage without copying; writing to that span changes the image. Keep separately retained images in the caller's aggregate memory policy.

`GetPixel` requires valid coordinates. `SetPixel` and `BlendPixel` clip writes outside the image, supporting drawing at its edges. Canvas image drawing snapshots an aliased source before changing destination pixels, so drawing an image onto itself observes the original source samples. Its source copy is included in the drawing budget.

## Measure and draw with the same text settings

Pass the same `OfficeRasterTextOptions` to `OfficeRasterImage.MeasureText` and `DrawText` when text uses explicit fonts, shaping, wrapping, alignment, shadow, or outline effects. The operations use the existing canvas layout and shaping engine. Font size and line height must be positive and finite; a supplied measurement wrap width must also be positive and finite.

```csharp
var registeredFonts = new OfficeFontFaceCollection()
    .Add("Inter", File.ReadAllBytes("Inter-Regular.ttf"));
var caption = new OfficeRasterTextOptions {
    FontSize = 24,
    FontFamily = "Inter",
    Fonts = registeredFonts,
    Wrap = true,
    Clip = true
};
var measured = OfficeRasterImage.MeasureText("Quarterly results", caption,
    wrapWidth: 280, cancellationToken: cancellationToken);
cover.DrawText("Quarterly results", 20, 20, 280, 120,
    OfficeColor.White, caption, cancellationToken);
```

`registeredFonts` is the caller's `OfficeFontFaceCollection`, populated with the faces the workflow requires. Supplying the same collection to measurement and drawing avoids relying on each machine's installed fonts. Each operation snapshots the scalar options and font collection; font objects, shaping providers, and a diagnostic sink are retained references. Drawing changes the destination pixels as it runs. Cancellation stops further painting and does not undo pixels already drawn.

`DrawText` checks the mask and enabled outline storage it needs beyond the destination raster, with row and fixed allowances, before allocating. `OfficeRasterTextOptions.Clone()` captures settings and its font collection for a complete caller workflow; providers and the diagnostic sink remain retained references.

`OfficeRasterFrames.Transform` accounts for the complete source and result sequences. Its `additionalRetainedBytes` argument reserves auxiliary images that the callback retains alongside them. Filters with image-sized intermediates (Gaussian and box blur, Gaussian sharpen, adaptive threshold) and text drawing check their own temporary storage when they run, with conservative kernel and fixed allowances; these checks describe managed operation storage, not total process memory.

## Encode with metadata and inspect omissions

`OfficeImageMetadata.Resolution` holds one immutable native-resolution value. The scalar resolution properties and generic EXIF density edits update that same state. Native units include physical density and a unitless aspect ratio. Profile imports and clones retain this authority; explicitly removing an EXIF density tag does not silently add that tag back during a rewrite.

```csharp
OfficeImageMetadata metadata = OfficeImageMetadata.Read(bytes, cancellationToken);
metadata.Resolution = new OfficeImageResolution(300, 300);
metadata.SetExifValue(OfficeExifTag.Software, "Photo workflow");

cover.Save("cover.jpg", new OfficeRasterEncodingOptions {
    Jpeg = new OfficeJpegEncodeOptions { Quality = 90 },
    Metadata = metadata,
    RequireMetadataPreservation = true
}, cancellationToken);
```

`Save(path)` selects the format from the file extension; `ToBytes(format)` and `Save(stream, format)` take it explicitly. `OfficeRasterEncodingOptions.Metadata` is written when set. Otherwise a loaded image keeps its colors, through its RGB profile or by conversion to sRGB, and the rest of its own `Metadata` is not saved. `RequireMetadataPreservation` rejects output whose container has no carrier for a supplied metadata profile family; without it those families are omitted. It does not promise lossless JPEG or WebP pixels. The metadata is snapshotted when encoding starts; read the encoded output to inspect exact density after native quantization.

`OfficeRasterFrames.Save` and `ToBytes` write GIF and WebP animations, TIFF pages and icon resolutions, or a single still image in any raster format. They throw `NotSupportedException` for several frames in other formats. Metadata describes the primary TIFF image, with a shared page-density setting, or the whole animation; it does not promise per-page EXIF or profile preservation.

### Write GIF and WebP animations

Durations and the play count come from the frame sequence. All frames must have the same size.

```csharp
var frames = new OfficeRasterFrames(new[] {
    new OfficeRasterFrame(first, TimeSpan.FromMilliseconds(400)),
    new OfficeRasterFrame(second, TimeSpan.FromMilliseconds(400))
}, playCount: 0); // zero repeats forever

frames.Save("progress.gif", new OfficeRasterEncodingOptions {
    Gif = new OfficeGifEncodeOptions { MaxColors = 64, Dither = false }
});
frames.Save("progress.webp");
```

| | GIF | WebP |
| --- | --- | --- |
| Colors | Up to 256 per frame. Kept exactly when they fit, otherwise reduced per frame with optional dithering | Exact by default; `Webp.Mode = Lossy` for photos and video-like content |
| Transparency | On or off; alpha below 128 becomes transparent | Full 8-bit alpha |
| Frame time | Hundredths of a second, up to 655.35 seconds | Milliseconds, up to 16,777.215 seconds |
| Play count | Up to 65,536, or endless | Up to 65,535, or endless |
| Size | Up to 65,535 pixels per side | Up to 16,384 pixels per side (16,383 for lossy) |

Rounding errors carry over to the next frame, so the total time of the animation stays right. Very short frames are the exception: nonzero durations are stored as at least 1 ms in WebP and 10 ms in GIF, and GIF durations above 10 ms as at least 20 ms, because browsers slow down shorter ones. Values a format cannot store throw `ArgumentException`. Each frame stores only the area that changed. Saving a single frame writes a still image without its duration or play count.

`OfficeRasterEncodingOptions.Resolution` is an explicit nullable override. Without `Metadata`, null leaves the selected format options' own density settings in control. With `Metadata`, null takes density from the supplied metadata, while a nonnull value overrides it. `WriteResolutionMetadata` controls density emission. This separates an intentional override from reading and reassigning a default scalar value.

`OfficeRasterFrames.Transform` preserves duration and playback count while returning a complete new sequence. Supply an output-size planner for operations that change dimensions. Planning finishes before the first mapping call:

```csharp
OfficeRasterFrames rotated = grayscale.Transform(
    image => image.Rotate(90, cancellationToken: cancellationToken),
    image => (image.Height, image.Width),
    cancellationToken: cancellationToken);
```

The source and planned result buffers together must fit the collection's retained-memory budget. Arbitrary mapping callbacks own their temporary-memory policy and should leave source pixels unchanged. This is a per-operation and retained-buffer policy, rather than a hard cap on total process memory. Keep independently retained copies and downstream renderer buffers in the caller's aggregate budget.

## Compare pixels and compute visual fingerprints

`OfficeRasterComparison.Compare` requires equal dimensions. It compares premultiplied RGB and alpha, so completely transparent pixels with different hidden RGB values compare equal. The result includes changed-pixel count, the largest channel difference, a normalized mean absolute difference, and an opaque difference image. `Similarity` is one minus that normalized mean; it is a pixel metric rather than a perceptual confidence score.

```csharp
OfficeRasterComparisonResult comparison = OfficeRasterComparison.Compare(original, blurred);
comparison.DifferenceImage.Save("difference.png");
ulong hash = OfficeRasterFingerprinting.DifferenceHash(original);
string fingerprint = hash.ToString("x16", System.Globalization.CultureInfo.InvariantCulture);
```

The 64-bit difference hash resizes to 9 by 8 with bicubic filtering in encoded sRGB, converts to rounded BT.709 luminance, and sets a bit when a pixel is brighter than its right neighbor. Bits run left to right and top to bottom, beginning at the least significant bit. This is a visual similarity signal. Persisted fingerprints must be rebuilt when decoding or resampling implementations change; compare hashes generated by the same policy.

## Decode HEIC with a registered codec

HEIC decoding is an opt-in .NET feature. Reference `OfficeIMO.Drawing.ImageIO` on macOS/iOS and register it explicitly in the application:

```csharp
using OfficeIMO;
using OfficeIMO.Drawing;
using OfficeIMO.Drawing.ImageIO;

OfficeImageIOCodec.Register();
byte[] source = File.ReadAllBytes("photo.heic");
// Throws OfficeRasterDecodeException with the codec-unavailable reason when no codec can decode the file.
OfficeRasterImage image = OfficeRasterImage.Load(source, cancellationToken: cancellationToken);
byte[] png = OfficeImageReader.NormalizeForEmbedding(source, null, out OfficeImageInfo embeddedInfo);
```

`OfficeRasterImageCodecs.Platform` is null by default; no application or command host registers a codec automatically. Each request's explicit `ImageCodec` takes precedence. Other hosts, Windows included, require a caller-supplied codec as a workaround. Without one, decoding reports `image-codec-unavailable` and `NoPlatformCodec`. See [the workaround and licensing caveat](officeimo.image-export-capability-matrix.md#using-your-own-heic-codec); no HEVC implementation is bundled.

Core owns still-item selection, grid assembly, pixel-aligned crop, rotation, mirroring, alpha and supported ICC and nclx color conversion, including tone mapping of PQ and HLG pictures to sRGB. It sends each coded tile to the system as a minimal HEIC without transform or color properties. EXIF orientation is used only when container rotation/mirroring is absent. Ten-bit inputs are reduced to eight-bit RGBA; HDR gain maps, depth and thumbnails are not applied. Input, pixel, retained-byte and cancellation limits still apply. The [support matrix](officeimo.image-export-capability-matrix.md#heicheif-still-images-with-an-opt-in-codec) describes the precise boundary.

## Inspect and replace HEIF metadata

Use `OfficeHeifMetadataReader` for HEIF/HEIC container information and independent EXIF or
XMP edits. This API works with encoded container bytes and preserves image payloads; it does
not decode or encode HEIF pixels.

```csharp
byte[] heif = File.ReadAllBytes("photo.heic");
if (OfficeHeifMetadataReader.TryReadExifProfile(heif, out OfficeImageMetadata? exif,
        cancellationToken) && exif != null) {
    exif.SetExifValue(OfficeExifTag.Software, "Photo workflow");
    if (!OfficeHeifMetadataReader.TryWriteExifProfile("photo.heic", "annotated.heic", exif,
            cancellationToken)) {
        throw new NotSupportedException("The EXIF profile cannot be replaced in place.");
    }
}
```

`TryReadInfo` returns brands, primary image properties, item associations, references, and
locations through the `OfficeHeif*` models. `HasExifItem` and `HasXmpItem` distinguish a
declared but unlocated item from a missing family. Reads and writes select the unique metadata
item whose `cdsc` reference describes the `pitm` primary image, independently of declaration
order. A sole unassociated item remains supported for older containers. Ambiguous items or
items explicitly associated only with another image are not selected. Information retains
all declared items, with `ExifItem` and `XmpItem` identifying the selection or returning null.
Incomplete item, reference, location, and property-association collections return `false`
without partial information. Protected items and XMP items declaring
a MIME content encoding are visible as opaque declarations; payload reads and writes,
including clearing, return `false`. An independent edit to another family preserves those
opaque bytes. Readers support absolute file extents,
item-data-box extents, and multiple extents within the bounded parser contract. Stream readers
leave the stream open and restore its original position when seeking is available.

Writing requires an existing single absolute extent inside an `mdat` payload. It rejects
shared extents before erasing old bytes, leaves unrequested metadata families unchanged, and
places replacement data in a framed `mdat` box. Pass null to clear an existing profile;
missing items are not created. Byte-array writers return owned bytes and never mutate the
source. File writers prepare the complete output first, so rejection and cancellation during
preparation leave an existing output file untouched. File writers stage complete output beside
the destination and atomically commit it, preserving the existing file if a staging write fails.

The policy bounds encoded input/output to 128 MiB, individual metadata and property payloads
to 16 MiB, declared item collections to 4,096 entries, and parser work to 65,536 records.
Parser collections, copied payloads, retained EXIF input, known caller stream backing, and prepared output are accounted
against Core's 256 MiB managed working-set limit. Cancellation is observed during structure
scanning, payload copies, and rewrite preparation.

XMP reads reject malformed UTF-8, and writes reject unpaired UTF-16 surrogates instead of
replacing invalid text. Independent EXIF edits preserve malformed XMP bytes. A valid new
packet can replace malformed XMP through the direct writer.
The writer includes the caller's UTF-16 packet storage in its managed working-set budget.

Use `TryWriteMetadata` when EXIF and XMP changes must complete together before saving.
Its explicit mask accepts only `Exif` and `Xmp`; every selected family must have an existing
writable item. Null metadata clears the selected profiles. A nonnull `OfficeImageMetadata`
supplies replacement EXIF and strict UTF-8 `XmpProfile` bytes; a missing selected profile
also clears its item. Unselected families remain unchanged. Any rejected edit returns
`false` with null output, leaving the input untouched:

```csharp
OfficeImageMetadataProfileKinds profiles =
    OfficeImageMetadataProfileKinds.Exif | OfficeImageMetadataProfileKinds.Xmp;
if (!OfficeHeifMetadataReader.TryWriteMetadata(heif, null, profiles,
        out byte[]? completed, cancellationToken)) {
    throw new NotSupportedException("The selected HEIF profiles cannot be cleared.");
}
File.WriteAllBytes("clean-photo.heic", completed!);
```

This example requires both existing profiles. Select only the declared families when the
workflow treats absent profiles as a no-op. `None` performs an independent bounded copy
without inspecting profile items; the encoded, cancellation, and managed memory ceilings
still apply. Combined edits share parser work limits and charge supplied profiles and the
first rewritten buffer while preparing the second. Write the file only once the combined
edit has returned its completed result.

## Save images to files

`OfficeRasterImage.Save(path)` and `SaveAsync(path)` select the format from the file
extension (.png, .jpg/.jpeg, .tif/.tiff, .webp, .avif, .gif, .bmp, .pbm, .tga or .ico) and write through
Core's shared atomic file commit. They create missing parent directories, stage in the
destination directory, and atomically create or replace the output. A missing or unknown
extension, or `.svg`, throws `NotSupportedException`. `OfficeRasterFrames.Save` and
`SaveAsync` follow the same rules:

```csharp
grayscale[0].Image.Save("preview.png", cancellationToken: cancellationToken);
await comparison.DifferenceImage.SaveAsync("difference.png", cancellationToken: cancellationToken);
```

`SaveAsync` encodes on the calling thread and writes the file asynchronously. Failed
staging and cancellation observed before commit preserve an existing destination, and
failed staging files are cleaned up when the filesystem permits it. Unsupported atomic replacement fails
explicitly. The final replacement can complete if cancellation arrives after commit begins.
Atomic publication protects readers from partial output; it does not promise power-loss durability.

## Failure and cancellation

`OfficeRasterImage.TryLoad` and `OfficeRasterFrames.TryLoad` return `false` for unsupported, malformed, or over-budget input. `Load` throws `OfficeLimitExceededException` when the input is over `MaxEncodedBytes`, `MaxDecodedPixels` or `MaxFrames`, `InvalidDataException` when decoding fails for another reason, or `OfficeRasterDecodeException` when the format needs a codec that is not available. Both forms propagate cancellation. Editing and encoding APIs reject unsupported dimensions, parameters, or resource requirements with an exception. Expensive pixel operations observe their cancellation token during work. A failed collection transformation returns no partial result, although a caller-supplied callback can still mutate the pixels it was given. Encoding to a caller-owned stream leaves it open and can leave partial output after cancellation or an I/O failure.

Core does not provide a native-code fallback for unsupported formats or modes. Metadata editing, format conversion, and frame-loss policy are explicit contracts; consult the Core README and each codec's options before changing an image's container.
