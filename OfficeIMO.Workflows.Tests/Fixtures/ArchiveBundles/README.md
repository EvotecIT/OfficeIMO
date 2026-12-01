# RAR5 PDF assembly fixture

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
