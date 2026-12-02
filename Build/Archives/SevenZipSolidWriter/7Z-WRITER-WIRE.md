# Writing unencrypted solid 7z folders

The packet qualifies an unencrypted 7z archive with a plain Next Header, one packed stream and one 1→1 Copy, LZMA1 or LZMA2 coder. The compressed methods share a folder across adjacent nonempty files. The archive may contain empty files and directories, including between nonempty files. The evidence covers native 7-Zip 26.06, Python 3.12.3 and liblzma 5.4.5. The fixture scripts only use public library APIs. They contain no compressor implementation.

## Sources

- [7-Zip format](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt) defines the signature, encoded integers, stream records, substream digests and file table.
- [7-Zip method IDs](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt) lists the coder identifiers.
- [Igor Pavlov's LZMA specification](https://android.googlesource.com/platform/external/lzma/+/4c8384f1206ada5ba38c8dc880dd309bdbf04558/DOC/lzma-specification.txt) defines LZMA1 model properties, dictionary interpretation and optional end marker for size-delimited data.
- [XZ Utils filter properties](https://tukaani.org/xz/xz-file-format.txt#x5.3.1) define the LZMA2 dictionary byte. [liblzma public API](https://tukaani.org/xz/liblzma-api/lzma12_8h.html) distinguishes the raw LZMA1 encoder with a marker from the size-aware LZMA1EXT API.

## Plain header and one packed folder

The signature is `37 7a bc af 27 1c`, followed by version bytes `00 04`, a little-endian 32-bit StartHeaderCRC, and the 20-byte Start Header. Its fields are a little-endian 64-bit NextHeaderOffset measured from byte 32, a little-endian 64-bit NextHeaderSize, and a little-endian 32-bit NextHeaderCRC. Compute the StartHeaderCRC over the 20-byte Start Header and the NextHeaderCRC over exactly the plain Next Header.

For the minimal layout, start the packed stream at byte 32 and serialize the Next Header immediately after the final packed byte. PackInfo's PackPos is zero, NumPackStreams is one, and Size is the complete packed length. The plain header starts with `01`. Emit MainStreamsInfo `04` when there is at least one nonempty file. Under MainStreamsInfo, the order is PackInfo `06`, UnPackInfo `07`, SubStreamsInfo `08`, and End `00`. PackInfo contains the packed size and optional CRC, followed by End. UnPackInfo contains Folder `0b`, one inline folder descriptor, CodersUnPackSize `0c`, and any folder CRC, followed by End. The one coder uses implicit 1→1 arity, so it has no bind pair or explicit packed-input index. Next comes FilesInfo `05` and the outer End. An all-empty archive omits MainStreamsInfo and has no packed bytes. The hand-built and native all-empty examples both reopened with two empty files and one directory.

| Coder | 7z method ID | Descriptor including attributes |
| --- | --- | --- |
| Copy | `00` | `01 00`. Empty properties. The complete packed extent equals the output length. |
| LZMA1 | `03 01 01` | `23 03 01 01 05` followed by five model/dictionary bytes. |
| LZMA2 | `21` | `21 21 01` followed by one dictionary byte. |

The packed data is raw codec data. For LZMA1, the bytes of a .lzma/FORMAT_ALONE file's 13-byte wrapper belong in neither the packed extent nor the coder properties. 7z stores the corresponding five property bytes in the coder descriptor and the final output length in the folder.

## Files, sizes and checksums

- File table order governs how the nonempty files take slices from the decoded folder. Emit each nonempty file's complete content consecutively in that same order through one encoder. An empty file or directory consumes a file-table slot but no folder substream or packed bytes.
- For a folder with multiple nonempty files, emit NumUnPackStream `0d` and the count. Emit Size `09` with the first count minus one substream sizes in order. The final length is the declared folder output size minus their sum. Validate the full decoded length as the sum of those nonempty file lengths. For a single nonempty file, the default count is one and no substream size list is necessary.
- Use CRC-32/ISO-HDLC as returned by `zlib.crc32`. The PackInfo CRC covers packed bytes, the folder CRC covers the full decoded concatenation, and each substream CRC covers its own file slice. Encoding all digests as present starts the digest payload with byte `01`, then one little-endian uint32 per digest. For a one-substream folder, a folder CRC is inherited and consumes no substream digest slot. Distinct CRCs for all substreams remain independently expressible when one folder contains several files.
- Native solid LZMA1 and LZMA2 in this experiment supplied substream CRCs and omitted the optional pack and folder CRCs. The hand-built variants with all three checksum levels extracted successfully, as did a substream-only variant. On the deliberately incorrect variants, native `t` rejected a bad member CRC but accepted a bad pack CRC and a bad folder CRC with valid member CRCs. The independent verifier checks every digest actually present.
- FilesInfo's count includes files and directories. EmptyStream `0e` is an MSB-first Boolean vector over all file-table positions. EmptyFile `0f` is an MSB-first vector over only the flagged positions, in file-table order. Its one bits identify empty files and zero bits identify directories. A nonempty archive with no such entries can omit both. Name `11` begins with external flag zero, then one NUL-terminated UTF-16LE name per entry in table order.

The hand-built table is `a-first.bin`, `b-empty.bin`, `tree`, `tree/c-next.bin`, `d-empty.bin`, `z-final.bin`. It supplies EmptyStream and EmptyFile bytes `68` and `a0`, respectively. Its three decoded substreams are 3,072, 3,083 and 19 bytes, for 6,174 bytes total. The first 3,072 bytes of the middle file repeat the first file. LZMA1 encodes the concatenation in 3,164 bytes without an end marker. Independently encoding those three files with the same model and dictionary needs 6,264 packed bytes total. 7-Zip also extracted the middle file alone from the solid layout, producing the exact expected bytes.

The hand-built writer uses EmptyStream, EmptyFile, then Name when needed. It omits alignment dummies, times, and attributes. Native 7-Zip serialized directories and empty files before nonempty files in this fixture and sometimes placed repeated dummy records `19` around Name and attributes. These native choices do not constrain the hand-built order. Preserve a deterministic input order, use a stable property order, and avoid incidental timestamps and filesystem attributes when producing a deterministic archive. The two independent generation runs verify byte identity for the same fixed producer tools and inputs.

## LZMA1 properties and termination

The five properties are one model byte `((pb * 5 + lp) * 9 + lc)` and the dictionary declaration as a uint32 little-endian. The model byte is 0–224 with `lc` 0–8 and `lp,pb` 0–4 in the published format. The liblzma witness uses `lc + lp <= 4`. Default `lc=3, lp=0, pb=2` and 4 KiB yield `5d 00 10 00 00`. The independent nondefault `lc=2, lp=1, pb=1` with 6 KiB yields `38 00 18 00 00`. Both are accepted by 7-Zip with exact decode.

The dictionary field can carry any uint32 in the documented format and readers normalize values below 4 KiB to 4 KiB. Field values 0, 4,095, 4,096, 6,000 and 65,536 on the small witness all decoded in both oracles. Unlike the LZMA2 dictionary byte, the LZMA1 field can encode an arbitrary size such as 6,000. For a writer, select an admitted dictionary of at least 4 KiB and bound actual match history by that declaration. Maximum encoder dictionary sizes differ by provider and working-memory budget.

Native LZMA1 emitted no EOPM for the known output size. The hand-built markerless form (3,164 bytes) and end-marker form (3,170 bytes) both decoded exactly through 7-Zip and liblzma with the declared 6,174-byte output length. Adding an EOPM changes the packed extent. Both forms must finish their range coder and respect the exact declared extent. Appending a whole zero byte or a second raw stream left bytes unused even when all expected output was returned. Removing the last packed byte failed decode. 7-Zip rejected all six size-of-packed-extent controls. Overstating or understating the declared decoded size similarly fails the markerless stream checks.

The LZMA1EXT verifier sets the known output size and checks both input and output consumption. Setting `LZMA_LZMA1EXT_ALLOW_EOPM` permits either spelling. Unset, it admits the markerless form and refuses the marked form. Python's friendly `FORMAT_RAW` LZMA1 interface assumes unknown output size. On a markerless witness it produced an extra byte and stayed short of EOF. Python `FORMAT_ALONE` with a synthetic known-size wrapper returned the exact bytes. The wrapper only corroborates the expected output. It does not define the 7z representation.

## LZMA2 and remaining limits

The LZMA2 dictionary byte is 0–40. Values 0–39 declare `(2 | (p & 1)) << ((p >> 1) + 11)` bytes and 40 declares `0xffffffff`. The hand-built witnesses at p=0 and p=1 (4 and 6 KiB) both decoded exactly. p=41 failed native testing and was rejected by the independent property check. Declared dictionaries above the tested range were not allocated. The writer emits one complete raw LZMA2 stream through its final control byte 0. No new non-solid LZMA2 writer is implied by these solid cases.

The native LZMA2 solid packed length was 3,171 bytes for the same three files. It accepted a deliberately missing final 0 in a control whose payload and CRC otherwise matched. Python's raw LZMA2 decoder returned the expected bytes and reported `eof=False` on that control. A writer must emit the terminal byte. Both oracles reported the additional data in the tail-byte and concatenated-stream controls. Native Copy used three folders for the same input even with `-ms=on`. The independently authored single solid Copy folder extracted correctly in that same 7-Zip build.

The packet does not qualify encrypted data, AES writing, encoded headers, external metadata, filter combinations, multiple coder inputs, files beyond the small witness range, or high-memory encoder dictionaries. Dictionary selection, compression levels, deterministic input scheduling, and publication/staging remain product implementation decisions. This packet establishes a bounded wire contract and cross-tool acceptance for the named writer profile.

## Reproduction

Run with Python 3.12.3, the public liblzma 5.4.5 development headers and 7-Zip 26.06. The byte-for-byte comparison includes the Python patch version. From the repository root, copy the packet to a fresh scratch directory and provide an absolute path to the native 7-Zip executable in `SEVEN_ZIP`.

```sh
(
    set -eu
    : "${SEVEN_ZIP:?Set SEVEN_ZIP to the absolute path of 7zz}"
    packet=Build/Archives/SevenZipSolidWriter
    replay=$(mktemp -d)
    cp "$packet/lzma1ext.c" "$packet/verify_writer.py" "$packet/SHA256SUMS" "$packet/observations.json" "$replay/"
    cd "$replay"
    cp SHA256SUMS expected.SHA256SUMS
    cp observations.json expected.observations.json
    mkdir tools
    cc -std=c17 -O2 -Wall -Wextra -Werror lzma1ext.c -llzma -o tools/lzma1ext
    python3 -E -B verify_writer.py "$SEVEN_ZIP"
    sha256sum --check --quiet expected.SHA256SUMS
    cmp expected.SHA256SUMS SHA256SUMS
    cmp expected.observations.json observations.json
)
```

The original run used extracted Ubuntu development headers and linked the version-matched `liblzma.so.5`. The generator fixes the synthetic input modes to the values used in the original native archives, because 7-Zip records those modes. It emits exact fixture bytes, native observations, and a SHA-256 manifest. The negative files deliberately contain inconsistent headers, checksums, or extents for exactness verification. All payloads are synthetic. [Observations](observations.json) · [Fixture hashes](SHA256SUMS) · [Generator](verify_writer.py) · [liblzma helper](lzma1ext.c)
