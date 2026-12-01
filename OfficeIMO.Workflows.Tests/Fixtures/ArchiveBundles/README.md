# RAR PDF assembly fixtures

`verified-documents.rar` contains two copies of an original one-page PDF. RARLAB
RAR 7.23 for Linux writes the first as a compressed member and the second as a
zero-packed-byte file reference. Both papers print “A verified RAR5 document”.
The original PDF inputs and the fixture are dedicated to the public domain under
CC0-1.0.

Copy `create_pdfs.py` into a fresh scratch directory and run these commands
there. The recorded run used WSL with the scratch directory on a mounted
Windows volume, which presented file mode 0777 to the producer.

```sh
python3 create_pdfs.py
TZ=UTC rar a -ma5 -m3 -oi1:1 verified-documents.rar original.pdf duplicate.pdf
rar lt verified-documents.rar
rar t verified-documents.rar
```

The archive SHA-256 is `91ab849ad76ed5f9ccf06250ce7d7637927815c59fa38456ef193b7f20393d0b`.
Both members were read independently with `rar p -idq` and have SHA-256
`7fd339ee2d8964c1468d2939996f5ddb157c376eaad20eaa533b4ebcd545621a`.

The legacy archives use that same original PDF. RARLAB RAR 6.24 for Linux
produced them in RAR4 format. Stored members use unpack version 20.
Compressed members use unpack version 29. RARLAB and 7-Zip 26.06 both
extracted the original PDF bytes.

```sh
cp original.pdf report.pdf
TZ=UTC touch -t 202401010000 report.pdf
TZ=UTC rar a -ma4 -m0 -ep legacy-stored.pdf.rar report.pdf
TZ=UTC rar a -ma4 -m5 -ep legacy-compressed.pdf.rar report.pdf
cp -p report.pdf hidden.pdf
TZ=UTC rar a -ma4 -m0 -ep legacy-mixed.pdf.rar report.pdf
TZ=UTC rar a -ma4 -m5 -ep legacy-mixed.pdf.rar hidden.pdf
```

| Fixture | Packed member bytes | Archive SHA-256 |
| --- | ---: | --- |
| `legacy-stored.pdf.rar` | 599 | `e62831ad0003e34e6233a8ba96b334a2d9c90728610a17e7699a5e223ca398e9` |
| `legacy-compressed.pdf.rar` | 338 | `692e72511f50af83fb08b474a0e312843868f18e91e163ba466ee361eecbc8e1` |
| `legacy-mixed.pdf.rar` | 599 + 338 | `8900b847ca13f2bd07465ed65d76a1fca84f25e08100046cca0ca39bf0cc8676` |
