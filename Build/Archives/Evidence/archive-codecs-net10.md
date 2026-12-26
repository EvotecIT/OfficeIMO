# Archive codec measurements

[Initial paired samples](archive-codecs-net10.csv) compare 8ea3a060 and 5a8ea5ae.
The [final Zstandard measurements](#zstandard-writes) supersede the Zstandard write rows.
Each row gives the minimum elapsed milliseconds and managed allocation per call
for the same operation on each revision. Size is in bytes. Read rows use the
reference writer's output. Write rows use each writer's own output.

The run used an Apple M4, macOS 27.2.1 arm64, SDK 10.0.404, runtime 10.0.15,
Release net10.0, four logical processors available to .NET and tiering disabled.
The benchmark dependencies were SharpCompress 1.0.0, SharpZipLib 1.4.2,
OneArchive and OneCompress 1.2.0, ZstdSharp.Port 0.9.1 and K4os LZ4 1.3.8.

The paired driver used CodecCorpus, CodecLanes, ContainerLanes and LaneTimer
from OfficeIMO.Archives.Benchmarks. It alternated revisions by operation,
base first for reads and branch first for writes. Each lane had a warmup.
64 KiB samples used five rounds of 64 reads or three writes. Larger streams
used three rounds of one call. The documents sample used 19 reads or one
write per round. Each round rotated library order. Inputs were in memory.
Single-stream writes used sheet XML at 64 KiB and 4 MiB, without multipart
presets. Containers held twelve documents totaling 211,358 bytes.

## Gzip reads

These samples predate clearing the pooled compressed input on return.
The cost of that cleanup has not been measured.

Throughput in MiB/s is total plain bytes divided by summed minimum times
over the five kinds at each size, or the one mixed stream at 100 MiB.

| Size | OfficeIMO base | OfficeIMO branch | Runtime base | Runtime branch |
| --- | ---: | ---: | ---: | ---: |
| 64 KiB | 636 | 1,114 | 1,437 | 1,431 |
| 4 MiB | 544 | 977 | 972 | 951 |
| 100 MiB | 506 | 898 | 889 | 889 |

These reads used an empty MemoryStream with capacity for the output and
a single member. The results do not describe file streams, unknown output
lengths or concatenated members. Default gzip encoding of the 64 KiB sheet
allocated 1,085,805 bytes on the base and 593,997 bytes on the branch.

## Validation and limitations

The reference inputs decoded to the original bytes. All 42 OfficeIMO writer
outputs matched between revisions. 7-Zip tested the gzip, Zstandard, xz, ZIP
and 7z outputs. The standalone LZ4 checker accepted all ten LZ4 streams
per revision. 7-Zip could not open those streams. OneArchive read the 7z
documents. SharpCompress threw NullReferenceException on the OfficeIMO 7z
header on both revisions. Its timed 7z reads use OneArchive output.

Both measured revisions predate version 4.0.1. For archives without solid
folders, their writer stored the file checksums with the folders and left out
the SubStreamsInfo block, which 7zFormat.txt marks as optional. 7-Zip reads
such a header. SharpCompress 1.0.0 and 0.50.12 use that block without checking
that it is there, and libarchive 3.8.9 refuses the archive. OfficeIMO writes
the block since 4.0.1, as 7-Zip does. In a repeat on 2026-12-26, SharpCompress
1.0.0 and 0.50.12 and 7-Zip 26.01 read 144 archives of the current writer: four
sets of files, Copy, LZMA and LZMA2, solid and not, plain and compressed
headers, without encryption, with AES and with encrypted headers.

SharpCompress 1.0.0 was published by mistake from older code and is unlisted on
NuGet. The benchmark project now references 0.50.12, the latest listed release
on that date. The tables above keep the numbers of the original run.

Before tuning, on the 4 MiB sheet, Zstandard default produced 874,271 bytes in 15.786 ms
and ZstdSharp default produced 850,887 in 8.205 ms. The xz Best setting
produced 487,184 bytes in 1,393 ms, while Default produced 485,492 in
1,206 ms. The xz Best comparison with OneCompress (486,604 bytes in
1,378 ms) is too close to call. These are individual workloads. Small timing differences may
reflect run variation.

## Recovery

Twelve Python ZIP files contained three known members each. Store and
Deflate each used both ordinary headers and signed descriptors. Each
variant lost its directory, with a second copy also taking a bit flip
in the middle member and a third losing the final 23 local-record bytes.
The payload included embedded descriptor signatures. Only full byte matches
counted. Of 28 intact members, the base recovered 21, the branch recovered
28 and 7-Zip recovered 26. The two extra members were final stored records
with descriptors. Python zipfile checked member contents and 7-Zip tested
each repaired archive. This sample does not cover other recovery formats.


## Zstandard writes

[Final paired samples](zstandard-net10.csv) compare 8ea3a060 and d01f17d5 on
the same system with the same settings. Only Zstandard was timed again.
The 64 KiB inputs ran base first, then the 4 MiB inputs ran branch first,
then the compressed input ran base first. The additional binary input is a
sequence of consecutive 32-bit little-endian integers starting at zero.
The compressed input is the runtime's optimal gzip encoding of the 4 MiB
sheet. Preparation and verification were outside the timed interval.

All three decoders read the 52 writer outputs per revision and returned
the original bytes. The standalone Zstandard decoder also reproduced the
input hashes for all 20 OfficeIMO outputs per revision. 7-Zip tested each
of these files. All five OfficeIMO levels were exercised on both sheet
sizes. Other inputs used the default level.

| Default input | Base bytes | Branch bytes | ZstdSharp bytes | Base ms | Branch ms | ZstdSharp ms |
| --- | ---: | ---: | ---: | ---: | ---: | ---: |
| text/64KiB | 21,351 | 22,412 | 21,244 | 0.2077 | 0.1957 | 0.1646 |
| json/64KiB | 12,506 | 12,406 | 12,167 | 0.1189 | 0.1083 | 0.0737 |
| csv/64KiB | 21,563 | 21,664 | 21,429 | 0.1923 | 0.1668 | 0.1478 |
| sheet-xml/64KiB | 13,816 | 13,699 | 13,718 | 0.1573 | 0.1818 | 0.1074 |
| media/64KiB | 65,549 | 65,549 | 65,546 | 0.0297 | 0.0239 | 0.0136 |
| text/4MiB | 1,283,874 | 1,277,471 | 1,278,913 | 19.7062 | 17.7702 | 12.2880 |
| json/4MiB | 753,941 | 727,708 | 730,976 | 11.5817 | 10.5961 | 6.7015 |
| csv/4MiB | 1,332,636 | 1,296,353 | 1,323,665 | 21.3335 | 18.2135 | 12.9462 |
| sheet-xml/4MiB | 874,271 | 825,186 | 850,887 | 16.0380 | 12.8704 | 8.4376 |
| media/4MiB | 4,194,413 | 4,194,413 | 4,194,410 | 2.4739 | 1.5290 | 0.7713 |
| binary/4MiB | 2,820,370 | 2,820,226 | 2,820,385 | 6.9557 | 5.3140 | 4.5360 |
| compressed/gzip | 830,983 | 830,983 | 830,982 | 0.3945 | 0.3339 | 0.4686 |

On the 4 MiB sheet, managed allocation fell from 18,693,224 to 5,736,168
bytes per call. The branch took 1.53 times ZstdSharp's time on that input.
The smaller table saved memory but produced 1,061 more bytes than the
base on 64 KiB prose. Small CSV also grew by 101 bytes. The 64 KiB sheet
took longer than on the base despite the smaller output. The random
media and already compressed samples used three and one extra bytes
respectively compared with ZstdSharp.
