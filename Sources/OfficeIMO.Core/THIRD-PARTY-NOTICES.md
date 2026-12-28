# Third-party notices

OfficeIMO.Core is licensed under the MIT license. It also contains the third-party
material listed below. Each section names the files it covers, where the material came
from and the license that applies to it. The license texts are in the package's
`Licenses/` folder.

## Unicode Character Database

The generated tables in `OfficeUnicodeTextData.Generated.cs`,
`OfficeUnicodeTextData.Combining.Generated.cs`,
`OfficeUnicodeTextData.Indic.Generated.cs` and
`TextAnalysis/UnicodeSegmentationData.Generated.cs`, and the script and mirroring data in
`OfficeBidiMirroring.cs` and `OfficeOpenTypeSubstitution.LatinScript.cs`, are derived from
the [Unicode Character Database](https://www.unicode.org/Public/17.0.0/ucd/).
Each generated file records its source files. The Wingdings and Webdings tables in
`OfficeSymbolFontEncoding.cs` were chosen with its character names and versions.

Copyright © 1991-2026 Unicode, Inc. Distributed under the Unicode License V3, retained in
`Licenses/Unicode-LICENSE.txt`.

## Thai, Lao, Khmer and Burmese line-break dictionaries

`Typography/LineBreaking/thai.trie.gz` uses the
[PyThaiNLP word list](https://github.com/PyThaiNLP/pythainlp/blob/8edda70fa17b87559bfed80f487d4087fdc7e69f/pythainlp/corpus/words_th.txt),
dedicated to the public domain under CC0 1.0. The legal text is retained in
`Licenses/sa-thai-LICENSE.txt`.

`Typography/LineBreaking/lao.trie.gz` uses the
[Lao Word List](https://github.com/veer66/lao-dictionary/blob/906682ac591334d06eb417947dfbc5c4cfdeee31/Lao-Dictionary.txt).
Copyright © 2013 Brian Eugene Wilson and Robert Martin Campbell. The two-clause
BSD license and copyright notice are retained in `Licenses/sa-lao-LICENSE.txt`.

`Typography/LineBreaking/khmer.trie.gz` uses the
[ICU Khmer dictionary](https://github.com/unicode-org/icu/blob/457157a92aa053e632cc7fcfd0e12f8a943b2d11/icu4c/source/data/brkitr/dictionaries/khmerdict.txt).
Copyright © 2016 and later Unicode, Inc. and others; © 2011-2015 International Business Machines
Corporation and others. Distributed under the Unicode License V3, retained in `Licenses/Unicode-LICENSE.txt`.

`Typography/LineBreaking/burmese.trie.gz` uses the
[ICU Burmese dictionary](https://github.com/unicode-org/icu/blob/457157a92aa053e632cc7fcfd0e12f8a943b2d11/icu4c/source/data/brkitr/dictionaries/burmesedict.txt),
derived from the Myanmar Karen Word Lists. Copyright © 2013 LeRoy Benjamin Sharon; © 2015 International
Business Machines Corporation and others; © 2016 and later Unicode, Inc. and others. The three-clause BSD
license is retained in `Licenses/sa-burmese-LICENSE.txt`, the Unicode License V3 in `Licenses/Unicode-LICENSE.txt`.

`Build/Generate-SaLineDictionaries.py` records the source digests and keeps entries
consisting of UAX #14 class SA characters within each script's Unicode 17 block.

## Windows-1257 mapping data

The Windows-1257 table in `Internal/OfficeLegacySingleByteEncoding.cs` uses the
`MBTABLE 256` decoding data from [Microsoft's Windows-1257 mapping hosted by Unicode](https://www.unicode.org/Public/MAPPINGS/VENDORS/MICSFT/WindowsBestFit/bestfit1257.txt).
The source SHA-256 is `B8C5D7F3B8C25C3D5625D44DD3D6EE7A06E652DDF77373D050282C1CB7517366`.
Encoding uses exact reverse matches; the source's `WCTABLE` best-fit aliases are not used.
The Unicode License V3 copyright and permission notice is retained in
`Licenses/Unicode-LICENSE.txt`. This data introduces no runtime encoding provider dependency.

## Lotus character mapping data

The tables in `Internal/OfficeLmbcsCharacterData.cs` are taken from two mapping files of
[ICU at `37111b824325da8a7d0500c7073372d2d65c0334`](https://github.com/unicode-org/icu/tree/37111b824325da8a7d0500c7073372d2d65c0334/icu4c/source/data/mappings):
`ibm-851_P100-1995.ucm` (code page 851, SHA-256 `0615CDE485E324EA9B2C4A2D3C1D7E5D1C1E6A073F79FBDCACF58814F7474679`) and
`lmb-excp.ucm` (LMBCS exceptions, SHA-256 `00D997212A95F5C3869C9B292FD5425F91C45F07E312E3D4CC964E907DE881A4`).
Mappings to private-use characters are left out. ICU is licensed under the Unicode License V3, which is
retained in `Licenses/Unicode-LICENSE.txt`.

Both files carry the notice "Copyright (C) 2016 and later: Unicode, Inc. and others. License & terms of use:
http://www.unicode.org/copyright.html", and these notices:

- `ibm-851_P100-1995.ucm`: "Copyright (C) 1995-2003, International Business Machines Corporation and others. All Rights Reserved."
- `lmb-excp.ucm`: "Copyright (C) 1995-2010, International Business Machines Corporation and others. All Rights Reserved."

## Hyphenation patterns

The embedded US English and reformed German resources are derived from
[`hyphenation/tex-hyphen` at `5684c0f51c0b81133db2efbe60a408b4155a3ff5`](https://github.com/hyphenation/tex-hyphen/tree/5684c0f51c0b81133db2efbe60a408b4155a3ff5/hyph-utf8/tex/generic/hyph-utf8/patterns/tex).
Pattern tokens and explicit exceptions are unchanged. The resource manifest records source and
derived-file hashes. Original notices are retained in the embedded data and in
`Licenses/hyphenation-en-us-LICENSE.txt` and `Licenses/hyphenation-de-1996-LICENSE.txt`.

US English patterns are copyright Gerard D.C. Kuiken and permit copying and distribution with
the copyright and permission notice retained (SPDX `FSFAP-no-warranty-disclaimer`). Reformed
German patterns are copyright the named Deutschsprachige Trennmustermannschaft authors and use
the MIT license. The resources introduce no TeX or third-party hyphenation runtime dependency.

## Adobe Core 14 font metrics

`Fonts/OfficeStandardFontMetrics.Data.cs` holds advance widths generated by
`Build/Generate-PdfStandardFontWidths.py` from Adobe's Core 14 AFM files (AFM 4.1).
The Adobe copyright notices are retained in the generated file, and the permission notice
that accompanies the AFM files is in `Licenses/Adobe-Core14-AFM-LICENSE.txt` (SPDX `APAFML`).
The metrics were reduced to advance widths keyed by Unicode; no AFM file is redistributed.

## AV1 reference data

The managed AVIF decoder implements a bounded AV1 still-image subset. The generated default
probability tables (`Raster/Avif/*.Cdfs*.cs`) are checked against hash-pinned AOM v3.13.1 numeric
data; the quantizer, intra-prediction and film grain tables (`Raster/Avif/*.Generated.cs` and
`Raster/Avif/OfficeAv1QuantizerMatrices.bin`) are generated from the AV1 1.0.0 Errata 1
specification. The AOM BSD-2-Clause license and the AOMedia patent license are retained in
`Licenses/aom-LICENSE.txt` and `Licenses/aom-PATENTS.txt`.

Fixture generators under `Sources/OfficeIMO.Drawing.Tests/TestAssets/Avif` use isolated native AOM,
libavif and dav1d reference tools. They are opt-in test tooling and are not part of this package.

## WebM VP8 reference data

The managed VP8 decoder follows RFC 6386. Its probability and quantizer tables in
`Raster/Webp/OfficeVp8Tables.cs` are the values specified there and were checked against the
WebM libwebp reference. The WebM BSD-3-Clause license and patent grant are retained in
`Licenses/libvpx-LICENSE.txt` and `Licenses/libvpx-PATENTS.txt`. No libwebp or libvpx runtime
dependency is introduced.

## ImagePlayground HEIF container metadata

`Raster/Heif/OfficeHeifMetadataReader*.cs` and `Raster/Heif/OfficeHeifImageInfo.cs` are adapted
from Evotec's ImagePlayground HEIF metadata implementation, copyright (c) 2022 Evotec, under
the MIT license. The original permission and copyright notice are retained in
`Licenses/ImagePlayground-LICENSE.txt`. The adaptation adds bounded byte and stream APIs,
cancellation, collection and output limits, shared-extent protection, and framed metadata
replacement. Core has no ImagePlayground runtime dependency.

## Brotli RFC 7932 format data

The Brotli decoder uses the literal context lookup tables, static dictionary and
word transformations specified by [RFC 7932](https://www.rfc-editor.org/rfc/rfc7932.txt)
section 7.1 and Appendices A and B. `Build/Archives/Import-BrotliRfcData.py`
extracts the data from the RFC text and verifies the published CRC-32 values.
The embedded dictionary expands to 122,784 bytes with CRC-32 `5136cb04` and
SHA-256 `20e42eb1b511c21806d4d227d07e5dd06877d8ce7b3a817f378f313653f35c70`.

Copyright © 2016 IETF Trust and the persons identified as the document authors.
The IETF Trust's Revised BSD License is in `Licenses/RFC7932-LICENSE.txt`.
