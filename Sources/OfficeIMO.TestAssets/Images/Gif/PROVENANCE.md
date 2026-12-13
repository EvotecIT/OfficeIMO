# GIF metadata fixtures

`exiftool-xmp.gif` was written by ExifTool 13.68, an independent producer, so the GIF XMP reader is checked
against another implementation rather than against OfficeIMO's own writer. It is a 1x1 GIF89a with an
`XMP DataXMP` application extension: a raw UTF-8 packet followed by the 258-byte magic trailer.

```
exiftool -o exiftool-xmp.gif -XMP-dc:Creator="Zażółć gęślą jaźń 文字" -XMP-dc:Description="Independent producer ..." base.gif
```

`base.gif` is the 1x1 image `R0lGODlhAQABAJAAAAAAAP///ywAAAAAAQABAAACAkwBADs=` (Base64). The description repeats
"Independent producer " 20 times so the packet is longer than one 255-byte GIF data sub-block.

SHA-256: `765b36ce5766bfada4f4111818541471703b7c7f0771c22e35914995df6eb772`
