# Padded legacy RAR volume boundary

RARLAB 6.24 produced this six-volume set from four synthetic files using method `0x33`, a 64 KiB dictionary, and legacy volume names. Supply `witness.rar` first, then `witness.r00` through `witness.r04` in order.

The fifth volume, `witness.r03`, finishes `next.bin` with file flags `0x8001`. A 20-byte footer at offset 4,950 declares another volume (`0x400f`) and volume ordinal 4. Its header and whole-volume CRCs verify. The footer is followed by 41 zero bytes. The next volume contains `tail.txt`.

RARLAB UnRAR 7.23 and 7-Zip 26.06 both returned all four selected files byte for byte. The [observations](observations.json) record SHA-256 for each volume and expected member. This layout combines two boundaries outside the [supported compressed-volume profile](../V29-COMPRESSED-SPLIT-WIRE.md).

The producer used `rar a -cfg- -inul -ma4 -ep -ds -s- -mc- -ts- -m3 -md64k -v5011b -vn witness.rar anchor.txt span.bin next.bin tail.txt` on Linux x86-64. The inputs had mode `0644` and Unix timestamp `1700000000`.
