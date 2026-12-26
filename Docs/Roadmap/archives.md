# Archives

`OfficeIMO.Archives` reads, verifies, extracts, writes and repairs archives in managed code. The [archive support matrix](../../Sources/OfficeIMO.Archives/SUPPORT.md) lists formats and limits, and the [codecs and containers design](../officeimo.archives-codecs-design.md) sets the sources, safety rules and checks for new formats.

## Reading more archives

- **PPMd in RAR 4 archives**: List, verify and extract RAR 4 archives with PPMd-compressed members within the default limits, checked with files from the original RAR program.
- **Older RAR codec versions**: Read RAR members compressed with codec versions other than the one RAR 4 writes, when a written description and independent test files support each version.
- **More encrypted RAR5 archives**: Open encrypted RAR5 archives with more kinds of service records and layouts, and check them with the format's own integrity data.
- **RAR5 algorithm version 1**: Read RAR5 members compressed with the newer algorithm version within the caller's memory limits.
- **CAB Quantum**: Read CAB files compressed with Quantum. Microsoft published no specification, so an independently verified description has to be chosen first, as the [codecs and containers design](../officeimo.archives-codecs-design.md) explains.

## Compatibility checks

- **Polish file names from Windows Explorer**: Check names and contents of ZIP files with Polish names made by the Windows shell, using the [archive checks](../../Build/Archives/README.md#verified-cabmsi-copy-evidence). Record the Windows version and name encoding, and check Explorer itself separately.
- **CAB and MSI from more tools**: Check CAB and MSI files from tools beyond makecab and the 7-Zip installer against exact expected contents.
- **.NET Framework 4.7.2**: Check archive reading on an installed .NET Framework 4.7.2 runtime. Current checks run the `net472` build on 4.8.

## Performance

- **Streaming Deflate**: Decompress Deflate data of unknown size faster in the existing [Deflate comparison](../../Build/Archives/DeflateZlib/README.md), with the same checks and limits.
