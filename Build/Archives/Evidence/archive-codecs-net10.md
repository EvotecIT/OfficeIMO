# Archive codec measurements

[Paired samples](archive-codecs-net10.csv) compare 8ea3a060 and 5a8ea5ae.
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
used three rounds of one call. The documents sample used 21 reads or one
write per round. Each round rotated library order. Inputs were in memory.
Single-stream writes used sheet XML at 64 KiB and 4 MiB, without multipart
presets. Containers held twelve 16 KiB documents.

## Gzip reads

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

On the 4 MiB sheet, Zstandard default produced 874,271 bytes in 15.786 ms
and ZstdSharp default produced 850,887 in 8.205 ms. The xz Best setting
produced 487,184 bytes in 1,393 ms, while Default produced 485,492 in
1,206 ms. These are individual workloads. Small timing differences may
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
