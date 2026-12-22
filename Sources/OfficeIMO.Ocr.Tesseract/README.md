# OfficeIMO.Ocr.Tesseract - Tesseract OCR provider

[![nuget version](https://img.shields.io/nuget/v/OfficeIMO.Ocr.Tesseract)](https://www.nuget.org/packages/OfficeIMO.Ocr.Tesseract)

`OfficeIMO.Ocr.Tesseract` is an optional `IOcrEngine` backed by an installed Tesseract command-line executable. It does not bundle native binaries or trained language data.

## Install

```powershell
dotnet add package OfficeIMO.Ocr.Tesseract
```

Install Tesseract separately for the host operating system, or ship it with your application. `TesseractOcrEngine.CreateDefault()` discovers an explicit path, `OFFICEIMO_TESSERACT_PATH`, `TESSERACT_PATH`, a copy your application ships as `tesseract/tesseract.exe` (`tesseract/tesseract` on Linux and macOS, with a `tessdata` folder beside it), the process `PATH`, and common platform locations:

```csharp
TesseractOcrEngine engine = TesseractOcrEngine.CreateDefault();
```

You can verify the executable and required languages directly:

```text
tesseract --version
tesseract --list-langs
```

Tesseract 5 is the current stable major line. Its command contract supports image input, language expressions, and TSV output; see the [official Tesseract manual](https://github.com/tesseract-ocr/tesseract/blob/main/doc/tesseract.1.asc).

## Optional provider catalog

Hosts can register the installed engine without adding Tesseract to the neutral
OCR core or document packages:

```csharp
using OfficeIMO.Ocr;
using OfficeIMO.Ocr.Tesseract;

var catalog = new OcrEngineCatalog().Register(new TesseractOcrEngineProvider());
IOcrEngine engine = catalog.Create("tesseract-cli", new Dictionary<string, string> {
    ["language"] = "eng",
    ["pageSegmentationMode"] = "3",
    ["timeoutSeconds"] = "120"
});
```

Supported scalar keys are `executable`, `tessdata`, `language`,
`temporaryDirectory`, `engineMode` (0–3), `pageSegmentationMode` (0–13),
`dpi` (36–1200), and `timeoutSeconds` (1–600). Unknown keys are rejected.
Executable, model, and temporary paths are trusted host configuration.
This adapter uses the existing runtime discovery and does not download an
executable or language model.

Framework-dependent `OfficeIMO.Tool` deployments can load the provider from
an explicit `--ocr-provider-assembly` path. Deploy the matching managed
dependencies beside it. MCP accepts that path and provider options only when
the server starts; document/tool content cannot register an executable.

## Recognize an image

```csharp
using OfficeIMO.Ocr.Tesseract;
using OfficeIMO.Ocr;

TesseractOcrSession session = await TesseractOcr.CreateSessionAsync(new TesseractOcrSessionOptions {
    Languages = TesseractOcrLanguages.English | TesseractOcrLanguages.Polish,
    Engine = new TesseractOcrEngineOptions {
        PageSegmentationMode = 3,
        Timeout = TimeSpan.FromMinutes(1)
    }
});

OcrResult result = await session.RecognizeAsync(
    File.ReadAllBytes("scan.png"),
    "image/png",
    "scan.png");

foreach (OcrTextSpan span in result.Spans) {
    Console.WriteLine($"{span.Level}: {span.Text} ({span.Confidence:P0})");
}
```

`session.Engine` is the same neutral `IOcrEngine` accepted by `OfficeIMO.Reader.Ocr`, `OfficeIMO.Pdf.Ocr`, and future format integrations. The Tesseract package itself does not reference those packages.

The provider parses Tesseract TSV into line and word spans with pixel bounding boxes and normalized confidence. Tesseract TSV does not expose character boxes, so `SupportsCharacterSpans` is false. A process or delegate engine can still return character spans through the shared core contract.

`GetVersionAsync()` and `GetLanguagesAsync()` provide explicit installation evidence. `TesseractLanguageData.EnsureAsync("eng+pol")` can provision any model in the 28-language catalog, plus orientation data, into a versioned user cache. Downloads come from one immutable official `tessdata_fast` commit and must match package-pinned lengths and SHA-256 digests. Missing executables, unavailable trained data, unsupported input formats, and nonzero process exits surface as engine failures. A consuming format integration decides whether to stop or convert those failures into document diagnostics.

Per-request payload and output files use owner-only Unix directories and permissions. Temporary files are deleted by default; enable `KeepTemporaryFiles` only for controlled diagnostics.

## Bounded segmentation retries

Use two segmentation configurations over the same image when the baseline word evidence is weak. This example provisions checksum-pinned English data through the existing language catalog and resolves the installed native executable:

```csharp
using OfficeIMO.Ocr;
using OfficeIMO.Ocr.Tesseract;

TesseractOcrEngine installed = TesseractOcrEngine.CreateDefault();
TesseractLanguageDataResult data = await TesseractLanguageData.EnsureAsync("eng");
TesseractOcrEngine Variant(int mode) => new(new TesseractOcrEngineOptions {
    ExecutablePath = installed.ExecutablePath,
    TessdataDirectory = data.Directory,
    Language = "eng",
    PageSegmentationMode = mode,
    Timeout = TimeSpan.FromSeconds(30)
});

var adaptive = new AdaptiveOcrEngine("tesseract-document", new[] {
    new OcrRecognitionAttempt("automatic", Variant(3)),
    new OcrRecognitionAttempt("text-block", Variant(6))
}, timeout: TimeSpan.FromSeconds(45));

AdaptiveOcrResult recognition = await adaptive.RecognizeWithReviewAsync(new OcrRequest {
    Payload = await File.ReadAllBytesAsync("scan.png"),
    MediaType = "image/png",
    Language = "eng"
});
Console.WriteLine(recognition.Result.Text);
Console.WriteLine($"Review recommended: {recognition.ReviewRecommended}");
```

`adaptive` can also serve as the engine in Reader and PDF OCR. Retries do not deskew, crop, resize, or silently approve text. Provider confidence and a retained word count do not establish recognition accuracy. Use the [shared review policy](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Ocr/README.md#retry-weak-recognition-evidence) and the [hash-bound native scorecard](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.TestAssets/OcrQuality/README.md) to choose and evaluate a policy for your documents.

Tesseract's complete `Estimating resolution as <dpi>` message is retained as informational diagnostic evidence and does not itself trigger a review-policy retry. Unknown stderr messages, real warnings and truncated logs remain warnings for both recognition and orientation detection.

## Detect page orientation

The engine advertises `SupportsOrientationDetection`. Set `OcrRequest.Operation` to `OcrOperation.DetectOrientation` and run it through `OcrEngineRunner` to share the same timeout and concurrency rules as text recognition. The provider uses Tesseract's page segmentation mode 0 with `osd` trained data and returns `OcrResult.Orientation`.

`ClockwiseRotationDegrees` is the corrective rotation, restricted to 0, 90, 180, or 270 degrees. `Confidence` is Tesseract's orientation score divided by 15 and capped at 1; it is a provider-specific scale, not a probability. Missing data, insufficient text, or invalid/conflicting output produces a diagnostic and no accepted orientation. Callers choose their confidence threshold and retain the original image when evidence is insufficient. `OfficeIMO.Pdf.Ocr` exposes this through `PdfOcrMergeOptions.DetectOrientation`.

## Targets and licenses

- Targets: `netstandard2.0`, `net10.0` (`net472` is also included on Windows builds).
- OfficeIMO provider license: MIT.
- Tesseract is an external dependency distributed under its own Apache 2.0 license.

## Dependency footprint

- **External:** An installed Tesseract CLI. Language data is not bundled; callers may use their system data or explicitly invoke the checksum-pinned provisioner.
- **OfficeIMO:** `OfficeIMO.Ocr` owns the neutral contracts. `OfficeIMO.Ocr.Process` supplies the bounded cross-platform process runner used by this provider.

See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats and conversion paths.
