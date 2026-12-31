# OfficeIMO.Drawing.HarfBuzz

`OfficeIMO.Drawing.HarfBuzz` is the optional full OpenType shaping adapter for
OfficeIMO renderers. It implements the shared
`IOfficeTextShapingProvider` contract with HarfBuzz GSUB/GPOS processing while
keeping `OfficeIMO.Core` and `OfficeIMO.Pdf` dependency-light. Drawing APIs remain
in the `OfficeIMO.Drawing` namespace.

## Install

```sh
dotnet add package OfficeIMO.Drawing.HarfBuzz
```

```csharp
using OfficeIMO.Drawing.HarfBuzz;
using OfficeIMO.Pdf;

PdfCreateOptions options = new PdfCreateOptions()
    .TextShapingProvider(OfficeHarfBuzzTextShapingProvider.Instance);
```

Use this package when documents contain scripts, combining marks, contextual
forms, kerning, or font substitutions that need a complete OpenType shaping
engine. The core packages retain their bounded managed fallback when this
adapter is not installed.

It returns positioned glyph advances with the text cluster each glyph belongs to, for TrueType and OpenType/CFF fonts.

The adapter also carries HarfBuzz top-to-bottom advances through the shared
glyph contract. `OfficeDrawing.AddVerticalText(...)` uses those advances for
raster outlines when this package is registered. SVG keeps the searchable
logical string and declares browser-native vertical shaping. PDF paints
positioned embedded glyphs when the provider supplies complete vertical
advances and logical coverage and the writer can align their ink. Otherwise
it paints searchable stacked text, reports an approximation, and strict
conversion profiles reject it. Without the adapter, PDF does the same, and
raster output turns Latin letters on their side as browsers do and reports an
approximation only for punctuation that needs a vertical form.

The package depends on `OfficeIMO.Core` and uses HarfBuzzSharp `14.2.1.2` and matching Windows, Linux, macOS,
and WebAssembly native assets. It references none for iOS or Android. The
managed provider in `OfficeIMO.Core` needs no native library and covers its
[supported scripts](https://github.com/EvotecIT/OfficeIMO/blob/master/Docs/officeimo.core-guide.md#managed-multilingual-shaping)
on those hosts. HarfBuzzSharp is MIT licensed; applications
should include the upstream notices required by their own distribution policy.

