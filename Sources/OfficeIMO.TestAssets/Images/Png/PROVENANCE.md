# PNG metadata fixtures

`exiftool-metadata.png` was written by ExifTool 13.68, an independent producer, so OfficeIMO's PNG metadata reader is checked
against another implementation rather than against OfficeIMO's own writer. It is a 1x1 PNG carrying an `iCCP` ICC profile, an `iTXt` XMP packet and an `eXIf` chunk.

```
exiftool -o exiftool-metadata.png -XMP-dc:Creator="Zażółć gęślą jaźń 文字" -XMP-dc:Description="$(printf 'Independent producer %.0s' {1..20})" "-ICC_Profile<=icc-dci-p3-matrix.icc" -EXIF:Artist="OfficeIMO interop" -EXIF:Software="ExifTool" base.png
```

The description repeats "Independent producer " 20 times. `icc-dci-p3-matrix.icc` is the unmodified ICC DCI-P3 profile from
`Sources/OfficeIMO.Drawing.Tests/TestAssets/IccColorCorpus` (see its `SOURCE.md`).

`base.png` is a 1x1 RGB PNG written with Python's standard library (`zlib` and `struct`): `IHDR`, one `IDAT` holding a white pixel, and `IEND`.

SHA-256: `8c520d59e385083c30eec174195bf00ce87b9259314f93abc3e1bfb10bfff03b`
