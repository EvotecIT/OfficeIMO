# 7z split volumes and prefixed archive envelopes

This study qualifies native byte-split 7z and bounded prepended archives through 7-Zip 26.06. The synthetic sources, prefixes and trailers are inert. The harness writes, reads, and tests them as data. The [fixture manifest](sha256.txt) covers 217 files, and [the command log](commands.txt) captures 430 black-box calls.

## Native `.7z.001` volumes

Native `-v` volumes are consecutive pieces of one 7z byte stream. Numeric concatenation produced exactly the same bytes as separately generated unsplit archives under the same settings. The 7-Zip Split handler also emitted that same byte stream when invoked directly with `7zz x -so -tsplit archive.7z.001`. Its standard nested test is `7zz t -t7z.split archive.7z.001`. Forcing only the inner `-t7z` on a first part that does not contain the whole archive fails. The vendor allows byte sizes, multiple sizes, and repeat of the last specified size. Complete writing precedes taking snapshots of the volumes, as the producer can rewrite the first volume when it finishes. [7-Zip volumes switch](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/volume.htm), [7-Zip type switch](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/type.htm)

| Separately generated archive and native volume case | Bytes | Parts | Metadata |
| --- | ---: | ---: | --- |
| Copy, non-solid | 9,492 | 20 | Plain Next Header at 8,446 |
| LZMA2, non-solid | 7,446 | 20 | Plain Next Header at 6,384 |
| LZMA2, solid | 6,447 | 24 | 253 encoded metadata bytes at 6,159, Next Header at 6,412 |
| LZMA, solid | 6,443 | 24 | 256 encoded metadata bytes at 6,152, Next Header at 6,408 |

The tested seams divide the six-byte signature, version, both CRC fields, both 64-bit Next Header fields, packed payload and encoded metadata. Other seams separate the final Next Header byte from the rest of the archive and divide fields inside both forms of Next Header. The 7z format ends at the declared Next Header extent in these witnesses. Each split archive passed `7zz t`, and all 13 original files, including the empty member and both files in the solid payload, were extracted and byte-compared. [7z format description](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt)

### Ordering and extent

7-Zip discovers consecutive numeric siblings starting at `.001` and stops at the first missing suffix. This rule held beyond `.009`. File creation order had no effect. Assigning the bytes of two parts to the wrong numbers yielded the original total length but failed the inner header checks. Starting from a known `.002` or passing the parts as reversed command operands did not reconstruct the archive. A first part containing the entire archive opened successfully, and `.000` was ignored in the tested case.

| Volume-set variation | Observed 7-Zip behavior |
| --- | --- |
| Missing part inside the declared extent | Stops discovering parts at the gap. Inner test fails with unexpected end. An intact later sibling cannot fill the gap. |
| Last part missing | Inner test fails with unexpected end. |
| Missing higher suffix after the declared extent | Test passes when the earlier chain already contains the full valid archive. Higher parts beyond the gap are ignored. |
| Empty first, intermediate, or final part | Included as a zero-byte volume. Test passes when the other parts preserve all archive bytes. |
| Empty part replacing nonempty bytes inside the extent | The inner archive is truncated and test fails. |
| Extra contiguous part containing bytes | Split output includes those bytes. The inner 7z reports the trailing byte count, extracts the original member, and returns test exit 0 with a warning. |

There is no observed volume-count field in the ordinary 7z envelope. The inner parser obtains its expected extent from the Start Header. The discovery result and the expected extent are separate measurements, and neither a missing suffix nor the aggregate size alone establishes success. A zero-byte part contributes no offset increment. Each volume needs the same logical byte coordinate used for a single-file archive, so reading a field across seams has the same interpretation as reading it within one part.

## Bounded prepended envelopes

A 7z signature can start at nonzero byte position `S`. For normal opening, use `S + 32` as the archive data base. Next Header Offset, Next Header Size and Next Header CRC are unsigned little-endian fields following the Start Header CRC. The absolute Next Header starts at `S + 32 + NextHeaderOffset`, and the declared archive ends at that position plus Next Header Size. Start Header CRC covers bytes `[S + 12, S + 32)`. Next Header CRC covers its declared bytes. For an encoded Next Header, the packed metadata stream recovers at its own relative PackPos from the same data base. All extents must fit the supplied data without arithmetic overflow. [7z format description](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt), [7-Zip header recovery documentation](https://www.7-zip.org/recover.html)

The same encoded solid archive extracted byte-for-byte at offsets 0, 1, 101, 4096 and 70 (the inert `MZ`-shaped stub). Start and Next Header bytes, CRCs, packed bytes and archive length were identical at each offset. Adding the size of the prepended bytes to the stored Next Header Offset and recomputing Start Header CRC made the archive fail. The published SFX manual describes joining the module, optional configuration and then the original 7z archive. The inert fixtures exercise those byte-offset semantics. [7-Zip SFX switch](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/sfx.htm)

A combined fixture also succeeds with `-t7z.split` when the logical concatenation begins with the 70-byte inert stub. Its volume seams include the stub, 7z signature, Start Header and Next Header. The Split-only extraction reconstructed every byte, and the explicit nested 7z opening selected offset 70. Default auto-detection rejected this particular combined fixture.

### Candidate choice and scan bounds

- For forced `-t7z`, a raw magic decoy and a magic-plus-invalid-StartHeaderCRC decoy were skipped in favor of a later valid archive. A corrupt Start Header at physical offset zero also allowed the later valid archive to open, with different extracted bytes proving which one was selected.
- A leading signature with valid Start Header CRC and a bad Next Header CRC took precedence over a later valid archive and caused a header error. An earlier Start Header with valid CRC whose absolute Next Header position would overflow a 64-bit offset likewise caused failure. Ordinary selection did not backtrack through these failed metadata checks.
- If there are two complete 7z archives, the first is selected in the tested forced mode, and the second is reported as trailing input. Appending a duplicate 32-byte prefix of the first archive also produces a tail warning, not recovery. The format does not define a trailing backup signature.
- Forced `-t7z` with its implicit bound and explicit `-t7z:s8m` scans accepted candidate start exactly **8,388,608** and rejected **8,388,609**. The signature and rest of its header can extend beyond the start limit. `-t7z:s9m` accepted the tested offsets beyond 8 MiB. `-t7z:s16b` accepted offset 16 and rejected 17, and `-t7z:s0` limited the tested start to zero. This is the upper bound on the candidate start coordinate. The archive extent is checked separately. [7-Zip type switch and scan size](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/type.htm)
- Forced type behavior is distinct from auto-detection. Default and generic type modes did not open the tested arbitrary text or zero-filled prefixes with a `.7z` suffix, while default detection accepted the retained inert `MZ`-shaped `.sfx.bin`. Those observations do not establish an automatic signature-search rule for every filename extension or executable format.

### Trailing input and recovery

Appending unrelated bytes to a valid normal bare or forced prefixed archive left the declared archive extent unchanged. 7-Zip showed `Tail Size` and a data-after-end warning, returned test exit 0, and extracted the original bytes. An ordinary 7z reader can therefore represent the archive extent independently from its envelope's physical length. The same result held when the extra bytes arrived in a separate contiguous part.

An all-zero 24-byte remainder of the Start Header, after magic and version, is a distinct recovery case described by the vendor. Tests recovered the original members for the two encoded-metadata witnesses with the placeholder at physical offset zero and an intact Next Header at physical end. This worked for the encoded LZMA2 witness presented as four split volumes. 7-Zip returned success with `Headers Error` as a warning. The two plain Next Header witnesses did not recover. A nonzero invalid Start Header CRC, a prefixed zero placeholder, an appended suffix, or a missing Next Header also failed in these controls. A valid 32-byte empty archive instead uses a correct CRC `0fd59b8d` over its zero descriptor fields, with zero Next Header length. It passes without warning and has zero blocks. [7-Zip header recovery documentation](https://www.7-zip.org/recover.html)

## Independent check and scope

Windows bsdtar/libarchive 3.8.9 extracted the bare LZMA2 solid archive exactly. Its automatic reader refused the tested prefixed files and standalone `.001` slice, and it reported a header CRC error on the all-zero recovery witness. Its successful bare read corroborates the 7z body but does not independently qualify volume discovery, signature selection or recovery.

These observations qualify 7-Zip 26.06 with synthetic prefixes and explicitly recorded bounds. Unqualified areas include actual executable SFX modules and installer configuration, other volume filename conventions, extension rules beyond tested names, volume numbers beyond the exercised range, platform-specific case and filesystem semantics, and very large archive or prefix offsets. Other 7-Zip parser and salvage modes and exhaustive recovery heuristics are outside this study. No production files were changed.

## Portable replay

Copy `study.py` and `sha256.txt` to a fresh scratch directory. The harness
uses Python's standard library and runs 7-Zip through `--seven`. The optional
`--tar` path adds the libarchive check. For the frozen replay, set `seven_zip`
and `tar_oracle` to the paths of the two executables. Run from scratch.

```sh
cp sha256.txt expected.sha256
python3 -B study.py --seven "$seven_zip" --tar "$tar_oracle"
sha256sum --check --quiet expected.sha256
sha256sum --check --quiet sha256.txt
```

The `7zz` executable SHA-256 was `f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5`. The Windows `tar.exe` SHA-256 was `a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e`. Original synthetic inputs and small envelope witnesses are retained under `fixtures/`. The large-prefix examples are regenerated, with full-file hashes and exact candidate offsets in `observations.json`. File metadata from the platform can affect complete generated archive hashes. Each native split is compared to the corresponding unsplit output produced on the same host. [7-Zip download](https://www.7-zip.org/download.html), [libarchive project](https://www.libarchive.org/)
