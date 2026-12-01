# Raw Deflate in 7z

This handoff qualifies an unencrypted 7z main-stream folder with one input, one output, and a single raw Deflate packed stream. It records the Deflate64 wire differences under the separate method ID. The packet uses published documentation and black-box observations. The Python generator authors synthetic packets and checks independent decoder outputs.

## Primary references

- [RFC 1951, §§3.1.1 and 3.2](https://www.rfc-editor.org/rfc/rfc1951.html) covers bit order, canonical Huffman codes, block types, end-of-block, and match limits.
- [7-Zip, 7z format](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt) describes the signature, packed extents, folder descriptors, substreams, and CRC fields.
- [7-Zip, method IDs](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt) lists the method IDs.
- [PKWARE APPNOTE §§4.4.5, 5.5 and 5.6](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT) identifies ZIP methods 8 and 9 and the Deflate64 64 KiB window. The additional Deflate64 fields below come from synthetic samples and two independent decoders.

## Folder and packed extent

| Item | Rule or observation |
| --- | --- |
| Deflate method ID | Ordered bytes `04 01 08` (`0x040108` in an integer method map). Native simple coder descriptor is `03 04 01 08`. |
| Deflate64 method ID | Ordered bytes `04 01 09` (`0x040109`). Native simple coder descriptor is `03 04 01 09`. |
| Coder descriptor | Low four bits are the ID length. Bit 4 adds explicit input and output stream counts, both one here. Bit 5 adds a length-prefixed properties field. Both native encoders omit it. The Deflate oracle accepts an explicit zero-length property field and explicit 1→1 descriptor. A nonempty one-byte property returns Unsupported Method. |
| Packed bytes | The normal PackInfo extent holds one RFC 1951 raw Deflate stream. It has no zlib or gzip framing. The native solid fixture has PackPos 0, placing its 443 raw bytes after the 32-byte signature header. Other archives can give different positions and lengths. Use the validated 7z extent. |
| Folder size | Use the coder's declared output size both as an upper bound and an exact result. EOB and CRC verification must still run after the declared count is reached, including for a packed folder declaring zero bytes. |

The main-stream folder in `native-solid-deflate.7z` has 22,574 output bytes split into file slices of 8,936 and 13,638 bytes. An independent raw zlib call consumed exactly the 443 packed bytes and returned the concatenation. 7zz extracted both member slices independently and listed CRCs matching the Python CRC-32 of each slice. Native details are in [native-evidence.txt](native-evidence.txt).

## Raw Deflate grammar and completion

- Read header and extra numeric bits least-significant bit first within the stream. Huffman symbols send the most-significant code bit first into the same low-to-high physical bit positions.
- Read BFINAL followed by the two BTYPE bits at the current bit position. Stored type 0 skips to a byte boundary, reads little-endian 16-bit LEN and its 16-bit complement NLEN, then copies exactly LEN bytes. Stored alignment bits may be nonzero. Compressed type 1 uses the RFC fixed trees. Compressed type 2 builds the RFC dynamic trees. Reserved type 3 is corrupt.
- Type 2 uses one code-length Huffman alphabet for both target tables. Length repeats can cross that boundary. Reject an oversubscribed tree, repeat 16 before a predecessor, repeats past the declared total, and a missing literal/length symbol 256. The fixtures include an all-literal block with a zero-width distance entry and a block with one width-1 distance code. Section 3.2.7 gives a wire-field range of up to 32 distance lengths. Both ordinary Deflate oracles tested here reject a value of 32 even when the extra distance lengths are zero. The same field supports 32 entries in the proved Deflate64 dynamic sample.
- The raw Deflate window is 32,768 bytes and match lengths are 3–258 bytes. Reject a distance greater than the available history, reserved fixed literal/length symbols 286 and 287, and a decoded ordinary Deflate distance code 30 or 31. Distance 32,768 is independently proven. History survives block and 7z substream boundaries within the same folder. A match can extend into bytes it is creating.
- A compressed block ends at Huffman symbol 256. A stored block ends after LEN literal bytes. Start the next block at that precise bit position if BFINAL was zero. In the BFINAL block, successful completion consumes the byte that contains the last bit. The remaining zero to seven bits of that **same** byte are ignored. `73 04 00` and `73 04 FC` each encode one `A` using exactly 18 meaningful bits. Both oracles accept both streams.
- End of the final byte must equal end of the declared packed extent. A whole appended zero byte, junk bytes, or another independent raw stream must fail the folder. zlib reports these as `unused_data`, and 7zz reports the extra payload on the nonempty 7z samples. Report a truncated final EOB or missing BFINAL as corruption even when all expected raw bytes have already been produced. Compare the decoder's **logical** byte consumption, since prefetch can put a buffered source at its end before the compressed logical end.
- For folders with zero declared size and no digests, 7zz tests accepted a valid zero-output stream, one with an extra zero byte, and a raw stream containing a literal despite no output being declared. Decode or validate every invoked packed folder, including those declaring zero output. A matching prefix CRC on a nonzero declared size is also insufficient. `fixed-size-small-matching-prefix-crc` declares one byte with its correct CRC, encodes two, and fails 7zz.

## Solid seams and integrity

The hand-authored `fixed-cross-block-solid.7z` contains raw bytes `72 04 0C 0E 00`. Its first fixed block emits one `A` and ends at bit 18. The final fixed block emits an overlapping length-nine, distance-one match seeded by the previous block. The archive slices the output after byte four, inside that match. Both files and their CRCs were verified. A substream start does not reset a decoder or identify a packed seek point. A selected member can require the complete folder, decode budget for the complete folder, and verification of other substream extents.

7z uses reflected CRC-32/ISO-HDLC as computed by `zlib.crc32`. The start-header CRC covers the 20 bytes from offset 12, and the next-header CRC covers the recorded next-header bytes. Optional PackInfo, folder, and substream CRCs cover, respectively, the packed span, whole decoded folder, and the individual decoded slices. A single substream can inherit the folder digest, demonstrated with an explicit empty SubStreamsInfo record. A missing digest is allowed and leaves the exact packed/decoded-size checks in force.

A deliberately wrong folder CRC fails 7zz with that SubStreamsInfo form. A wrong second substream CRC fails a full 7zz test. Selecting only the first entry in that same fixture succeeds in 7zz, and 7zz also accepted a deliberately wrong packed digest in the packet. These observations describe the oracle. Preserve OfficeIMO's complete-folder verification of each digest supplied and private staging before archive output is returned or published.

## Deflate64 differences

The wire changes here were confirmed with 7zz 26.06 in 7z and Info-ZIP UnZip 6.00 in a hand-built ZIP method-9 entry around the exact same raw bytes. Python zlib 1.3 acted as the ordinary Deflate oracle. A few streams fit both profiles, so trying ordinary Deflate and falling back on failure would interpret some Deflate64 streams incorrectly.

| Field | RFC 1951 Deflate | Deflate64 proof |
| --- | --- | --- |
| History | 32,768 bytes | 65,536 bytes |
| Distance code 30 | Reserved when used | Base 32,769 plus a 14-bit low-first extra field, proved at 32,769 and 49,152 |
| Distance code 31 | Reserved when used | Base 49,153 plus a 14-bit low-first extra field, proved at 49,153 and 65,536 |
| Literal/length code 285 | Length 258, no extra bits | Base 3 plus a 16-bit low-first extra field, proved at lengths 3 and 65,538 |
| Dynamic distance table | Both oracles rejected `HDIST` encoding 32 entries | A hand-built 32-entry table where only code 31 exists with width one reaches distance 65,536, accepted by both Deflate64 oracles |

The ordinary fixture `deflate-length-258` and the Deflate64 fixtures `deflate64-length-3` and `deflate64-length-65538` separate how the same code consumes bits. Marking the ordinary fixture as method `04 01 09` fails both Deflate64 oracles. Marking the extension fixture for length 3 as ordinary Deflate produces a 259-byte prefix with two unused bytes in zlib, and 7zz rejects the ordinary-coded 7z archive. `native-far-deflate64.7z` supplies producer evidence beyond the common subset, as it succeeds with both Deflate64 decoders and zlib rejects its dynamic decoder table.

Native Deflate64 omitted coder properties. Explicit properties validation for that method and unusual incomplete-tree shapes remain unqualified. Coder graphs, filters, encoded headers, alternative methods, and encryption are outside this packet.

## Reproduction and fixture selection

Copy `generate.py`, `SHA256SUMS`, `oracles.tsv`, and `native-evidence.txt` to a
fresh scratch directory on a native Linux filesystem such as WSL ext4.
Preserve the expected files' LF line endings for byte comparisons. The replay
uses Python 3.12.3 with zlib 1.3, the Linux x64 build of 7-Zip 26.06, and
Info-ZIP `unzip` 6.00 with `USE_DEFLATE64` in `PATH`.

```sh
export LC_ALL=C
cp SHA256SUMS expected.sha256
cp oracles.tsv expected-oracles.tsv
cp native-evidence.txt expected-native-evidence.txt
python3 -B generate.py /absolute/path/to/7zz
cmp expected.sha256 SHA256SUMS
sha256sum --check --quiet expected.sha256
cmp expected-oracles.tsv oracles.tsv
cmp expected-native-evidence.txt native-evidence.txt
```

The run writes `fixtures/`, `oracles.tsv`, `native-evidence.txt`, and `SHA256SUMS`.
Synthetic payloads use fixed bytes or SHA-256 digests of the little-endian
integer counter 0..2047. The same script produces the native input files.
Producer commands disable header compression and file time recording and use
one worker. The generator assigns mode `0777` to the input files inside a
private directory because the recorded Linux 7z headers carry those permission
bits. Replays under `umask 022` and `umask 077` match the recorded headers.

- Positive integration: `native-solid-deflate.7z` with `native-a.bin` and `native-b.bin`; `fixed-cross-block-solid.7z`; `stored-nonzero-alignment.7z`; `dynamic-one-literal-no-distances.7z`; `dynamic-single-distance-code.7z`; `fixed-nonzero-final-pad.7z`.
- Exactness: `fixed-trailing-zero.7z`; `fixed-concatenated.7z`; `fixed-truncated-final.7z`; `fixed-empty-with-trailing-zero.7z`; `fixed-empty-declaration-nonempty-payload.7z`; `fixed-size-small-matching-prefix-crc.7z`; `fixed-size-large.7z`.
- Integrity and scope: `fixed-bad-pack-crc.7z`; `fixed-bad-folder-crc.7z`; `fixed-cross-block-bad-substream.7z`; `fixed-explicit-empty-properties.7z`; `fixed-nonempty-properties.7z`; `native-far-deflate64.7z`.
- Invalid raw forms: `stored-bad-nlen.7z`; `stored-missing-final-block.7z`; `dynamic-repeat-before-first.7z`; `dynamic-repeat-overrun.7z`; `dynamic-oversubscribed-code-lengths.7z`; `fixed-distance-before-history.7z`; `deflate-reject-distance-code-30.7z`.

[Oracle matrix](oracles.tsv) · [Native producer evidence](native-evidence.txt) · [Fixture hashes](SHA256SUMS) · [Generator](generate.py)
