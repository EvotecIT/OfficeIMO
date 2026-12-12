# JPEG metadata fixtures

`exiftool-metadata.jpg` was written by ExifTool 13.68, an independent producer, so OfficeIMO's JPEG metadata reader is checked
against another implementation rather than against OfficeIMO's own writer. It is a 1x1 JPEG carrying APP1 Exif and XMP segments, an APP2 ICC profile and APP13 Photoshop IPTC (UTF-8 coded character set).

```
exiftool -o exiftool-metadata.jpg -XMP-dc:Creator="Zażółć gęślą jaźń 文字" -XMP-dc:Description="$(printf 'Independent producer %.0s' {1..20})" "-ICC_Profile<=icc-dci-p3-matrix.icc" -EXIF:Artist="OfficeIMO interop" -EXIF:Software="ExifTool" -IPTC:CodedCharacterSet=UTF8 -IPTC:ObjectName="Zażółć gęślą jaźń 文字" -IPTC:Keywords=alpha -IPTC:Keywords=beta base.jpg
```

The description repeats "Independent producer " 20 times. `icc-dci-p3-matrix.icc` is the unmodified ICC DCI-P3 profile from
`Sources/OfficeIMO.Drawing.Tests/TestAssets/IccColorCorpus` (see its `SOURCE.md`).

`base.jpg` is `base.png` (described in `../Png/PROVENANCE.md`) converted with `sips -s format jpeg base.png --out base.jpg` and stripped with `exiftool -overwrite_original -all= base.jpg`.

SHA-256: `13dbad8b658c93c5bbceb127b8841d57a3a0201b665b700f0622d934e4f4ae6b`
