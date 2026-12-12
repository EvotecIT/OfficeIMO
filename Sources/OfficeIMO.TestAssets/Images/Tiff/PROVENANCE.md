# TIFF metadata fixtures

`exiftool-metadata.tif` was written by ExifTool 13.68, an independent producer, so OfficeIMO's TIFF metadata reader is checked
against another implementation rather than against OfficeIMO's own writer. It is a 1x1 TIFF carrying XMP (tag 700), ICC (tag 34675), IPTC (tag 33723, UTF-8 coded character set) and Exif `Artist`/`Software` in IFD0.

```
exiftool -o exiftool-metadata.tif -XMP-dc:Creator="Zażółć gęślą jaźń 文字" -XMP-dc:Description="$(printf 'Independent producer %.0s' {1..20})" "-ICC_Profile<=icc-dci-p3-matrix.icc" -EXIF:Artist="OfficeIMO interop" -EXIF:Software="ExifTool" -IPTC:CodedCharacterSet=UTF8 -IPTC:ObjectName="Zażółć gęślą jaźń 文字" -IPTC:Keywords=alpha -IPTC:Keywords=beta base.tif
```

The description repeats "Independent producer " 20 times. `icc-dci-p3-matrix.icc` is the unmodified ICC DCI-P3 profile from
`Sources/OfficeIMO.Drawing.Tests/TestAssets/IccColorCorpus` (see its `SOURCE.md`).

`base.tif` is a baseline little-endian 1x1 uncompressed RGB TIFF written with Python's standard library (`struct`): one IFD with the required image-layout tags and a white pixel.

SHA-256: `52513547ac7305f3d9cfee4aaa87b94d98546b447c3b6474e389700c4856c0f4`
