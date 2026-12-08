# Office binary and modern-format compatibility

OfficeIMO treats compatibility as a feature-level contract, not as a claim that every file with a supported extension is interchangeable. A conversion either writes a native or equivalent representation, records an editable or visual fallback, retains the original source, or blocks. It does not silently discard a known feature.

The generated contracts in [`generated`](generated/README.md) are the source of truth for current coverage. They include the concrete format inventory and separate import, authoring, round-trip, modern-to-legacy, and legacy-to-modern states for every tracked capability.

## Current compatibility system

- Shared format descriptors, feature states, impacts, reports, and generated JSON/Markdown catalogs.
- Content-aware routing across Word, Excel, PowerPoint, and OfficeIMO.Reader.
- Checked corpus manifests and hashes, bidirectional conversion cases, LibreOffice checks, and optional Microsoft Office desktop checks.
- Word DOC/DOT native conversion plus omission-free page-image and retained-source fallbacks.
- Excel XLS/XLSB native conversion plus palette-quantized worksheet visual and retained-source fallbacks.
- PowerPoint PPT/POT/PPS native conversion plus shape-level static visual and retained-source fallbacks.

## Format coverage

| Family | Legacy binary | Modern |
| --- | --- | --- |
| Word | `.doc`, `.dot` | `.docx`, `.docm`, `.dotx`, `.dotm` |
| Excel | `.xls`, `.xlt`, `.xla`, `.xlm`, `.xlw` | `.xlsx`, `.xlsm`, `.xltx`, `.xltm`, `.xlam`, `.xlsb` |
| PowerPoint | `.ppt`, `.pot`, `.pps`, `.ppa` | `.pptx`, `.pptm`, `.potx`, `.potm`, `.ppsx`, `.ppsm`, `.ppam` |

Classification and import do not imply that every extension is a writable destination. The structured preflight report currently blocks legacy Excel `.xlt`, `.xla`, `.xlm`, and `.xlw` authoring and PowerPoint `.ppa` authoring. This distinction is represented in the catalogs and returned diagnostics.

## Conversion policy

`OfficeCompatibilityMode` makes the caller's preference explicit:

| Mode | Accepted representation |
| --- | --- |
| `StrictNative` | Native or semantically equivalent content only |
| `PreferEditable` | Native, equivalent, or a documented editable approximation; static-only substitutions block |
| `PreferVisual` | Preserves appearance with a static visual when editable representation is unavailable |
| `BestEffort` | Uses the safest available native, editable, visual, or deliberate-drop path and reports every loss |
| `PreservationOnly` | Permits fallbacks and embeds the complete original source for byte-level recovery |

The older family-specific `LossPolicy = Allow` setting maps to `BestEffort` when no compatibility mode was selected. New callers should prefer `CompatibilityMode` because it distinguishes editability from visual fidelity and preservation.

Use `AnalyzeConversion` before writing when an application needs approval or workflow routing. `Convert` returns the same immutable assessment together with the committed path. `ThrowIfLoss()` rejects reports containing loss or blocked features.

```csharp
PowerPointDocumentConversionReport assessment =
    PowerPointDocument.AnalyzeConversion(
        "source.pptx",
        "destination.ppt",
        new PowerPointDocumentConversionOptions {
            CompatibilityMode = OfficeCompatibilityMode.PreferVisual
        });

PowerPointDocumentConversionResult result =
    PowerPointDocument.Convert(
        "source.pptx",
        "destination.ppt",
        new PowerPointDocumentConversionOptions {
            CompatibilityMode = OfficeCompatibilityMode.PreferVisual
        });
```

Analysis does not create or replace an artifact. Conversion writes to a staging file and commits atomically after the selected policy succeeds.

## Real fallback artifacts

Fallback states describe content that is actually written:

- Word renders every page with omission and failure checks, then writes the rendered pages as full-page DOC/DOT pictures.
- Excel renders each worksheet and writes an XLS-compatible, palette-quantized cell raster. This keeps the fallback readable in binary XLS and XLSB without claiming formula or object editability.
- PowerPoint converts charts, SmartArt, and unsupported tables to deterministic PNG picture shapes while retaining slide bounds. `PreferEditable` blocks these substitutions because the result is static.

Every fallback reports its state, affected fidelity dimensions, source location when available, and generated artifact identity.

## Recovering an embedded source

Set the family conversion option `EmbedSourceWhenLossy` when byte-level recovery is required. `PreservationOnly` enables source retention automatically.

After loading the converted file, call the family document's `TryGetCompatibilitySourcePayload` method:

```csharp
using PowerPointDocument presentation =
    PowerPointDocument.Load("converted.ppt");

if (presentation.TryGetCompatibilitySourcePayload(
        out OfficeCompatibilitySourcePayload? source,
        out string? error)) {
    byte[] originalBytes = source!.ToArray();
    string verifiedSha256 = source.Sha256;
}
```

The carrier records the concrete source format, original file name, compatibility mode, and SHA-256 digest; the extraction API also exposes the verified payload length. Extraction verifies the digest before returning bytes and enforces a 512 MiB payload limit. The payload is inert to OfficeIMO, but it may contain macros, embedded objects, external links, hidden content, or other active material from the original file. Treat extracted bytes as untrusted input and apply the same security policy used for the source.

## Validation gates

The repository gate verifies generated contracts, corpus identity, import reports, conversion and reopen behavior, package security, preservation, and checked visual baselines:

```powershell
pwsh -NoProfile -File Build/Test-OfficeInteroperabilityGate.ps1 -Suite Full
```

LibreOffice provides an independent open-and-convert oracle for every checked DOC, XLS, XLSB, and PPT corpus artifact:

```powershell
pwsh -NoProfile -File Build/Test-OfficeCorpusLibreOffice.ps1 `
  -OutputDirectory /path/to/empty/output
```

By default, that lane additionally creates fresh OfficeIMO DOC, XLS, XLSB, and
PPT files from modern source documents, verifies their hashes, and asks
LibreOffice to open and convert each file; the generated PPT is also rendered
to PDF. This keeps the external oracle attached to current writer output rather
than only to historical corpus inputs.

On Windows with desktop Office installed, add `-MicrosoftOffice` to the interoperability gate to exercise Word, Excel, and PowerPoint COM oracles. These external applications are validation oracles; they are not runtime conversion dependencies.

That lane also runs the open-and-save check, which you can run on its own with `OFFICEIMO_RUN_OFFICE_SAVE_COM_VALIDATION=1`. It writes representative Word, Excel and PowerPoint documents with OfficeIMO, opens each in the desktop application with repair turned off, saves it back and reloads the saved copy in OfficeIMO. A document Office refuses or repairs counts as a failure, as does one whose content counts change: Excel and PowerPoint compare the worksheet or slide count in Office and in the reloaded copy, and Word compares the paragraph, table, comment, revision, field and similar counts each fixture expects. Cell values and text are not compared. A deliberately damaged control file checks that refusals are still detected. The check waits until the application is not already running, quits only the instances it started, and writes a Markdown and JSON summary to `OFFICEIMO_OFFICE_SAVE_COM_OUTPUT` (default: a folder under the temp directory).

The [real-world corpus evidence lane](../officeimo.real-world-corpus-evidence.md) complements these checked fixtures with a bounded, content-detected discovery sample. Its results are not a compatibility percentage or a release gate; actionable observations are minimized and promoted into the owning curated corpus before they become durable regression evidence.

When coverage changes, update the owning family catalog and tests, regenerate `generated`, and keep the report honest about any approximation, rasterization, retained carrier, omission, or block.
