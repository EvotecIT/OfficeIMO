# WebP metadata fixtures

`exiftool-metadata.webp` was written by ExifTool 13.68, an independent producer, so OfficeIMO's WebP metadata reader is checked
against another implementation rather than against OfficeIMO's own writer. It is a 1x1 WebP carrying a `VP8X` header with its ICC, Exif and XMP flags and `ICCP`, `EXIF` and `XMP ` chunks.

```
exiftool -o exiftool-metadata.webp -XMP-dc:Creator="Zażółć gęślą jaźń 文字" -XMP-dc:Description="$(printf 'Independent producer %.0s' {1..20})" "-ICC_Profile<=icc-dci-p3-matrix.icc" -EXIF:Artist="OfficeIMO interop" -EXIF:Software="ExifTool" base.webp
```

The description repeats "Independent producer " 20 times. `icc-dci-p3-matrix.icc` is the unmodified ICC DCI-P3 profile from
`Sources/OfficeIMO.Drawing.Tests/TestAssets/IccColorCorpus` (see its `SOURCE.md`).

`base.webp` is the simple lossless 1x1 image `UklGRhoAAABXRUJQVlA4TA0AAAAvAAAAEAcQERGIiP4HAA==` (Base64); ExifTool adds the `VP8X` header.

SHA-256: `55842dd13294d899a0619dab5b3b93fcae5ec7c1b2df7ceb9df315ffa959dd04`
