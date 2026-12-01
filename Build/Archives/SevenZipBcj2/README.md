# 7z BCJ2 read specification

BCJ2 reconstructs one byte stream from four folder inputs. The 7-Zip manual documents those inputs. The published LZMA specification supplied hypotheses for binary range arithmetic. 7-Zip 26.06 produced the measured streams and verified the controlled archives. Libarchive 3.8.9 extracted the verified multi-coder graphs and independently accepted the synthetic control stream. The research uses inert bytes and public container and algorithm documentation. The scripts build fixtures and predict their wire bytes. [7-Zip BCJ2 manual](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/method.htm#BCJ2), [published LZMA specification, Range Decoder and Bit Decoding with Probability Model](https://android.googlesource.com/platform/external/lzma/+/4c8384f1206ada5ba38c8dc880dd309bdbf04558/DOC/lzma-specification.txt)

## Folder structure

The coder ID is `03 03 01 1b`, with exactly four logical inputs and one output. A native one-coder descriptor begins `14 03 03 01 1b 04 01`. The inputs are main bytes (0), CALL targets (1), JUMP and Jcc targets (2), and the service stream (3). 7-Zip accepts absent or explicit zero-length coder properties. One-byte and four-byte properties gave `Unsupported Method` even with all-zero content. There is no demonstrated serialized section-size or start-position property. [7z format, Folder and Coders Info](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt), [7-Zip Methods](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt)

Respect the actual global bind pairs and packed input indices. A vendor standalone BCJ2 folder from `-m0=BCJ2` has no binds and used packed indices `[0,1,2,3]`. A controlled permutation `[3,0,2,1]` also extracted exactly through 7-Zip. A duplicate packed input index makes the folder invalid.

The standard four-coder example serializes three upstream coders followed by BCJ2. The BCJ2 input indices are `[3,4,5,6]`. The binds `[(5,0),(4,1),(3,2)]` refer to global input and output indices. The packed input indices are `[2,6,1,0]`, so the physical order is compressed main, direct service, compressed CALL and compressed JUMP/Jcc. The output sizes for a retained example are `[8,4,19,31]` in global output-index order. This same topology was observed with Copy on all three lanes, LZMA on all three, and LZMA2 on main with LZMA on the two target lanes. A vendor two-coder folder compresses only main with LZMA2, binds `(1,0)`, and packs to `[0,2,3,4]`. Both 7-Zip and libarchive reproduced bytes for these multi-coder examples. Libarchive rejected the valid standalone graph as an unsupported stream form, including its nontrivial packed permutation.

7-Zip can also encode only the service stream with LZMA2 using `-m0=BCJ2 -m1=LZMA2:d=4k -mb0s3:1`. Its bind is `(4,0)` and the packed inputs are `[1,2,3,0]`. The service model reads the decoded LZMA2 output in this graph. 7-Zip extracted this fixture and libarchive rejected it. [7-Zip binding switch documentation](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/method.htm)

## Reconstruction

1. Initialize the previous output byte to zero and the folder output byte position to zero. Read a byte from the main stream and emit it. Before replacing the saved previous byte, identify any candidate from the following table. Every matching marker consumes a service decision. Any other main byte needs no decision.
2. Decision zero leaves the main stream to supply subsequent bytes, scanned one at a time. This allows unconverted branch bytes and their following bytes to form more candidates. Decision one reads one complete four-byte target from the stated side stream and appends the restored four operand bytes. The bytes inside that restored operand consume no decision. The next candidate uses the last restored byte as its previous byte, including when a restored high byte `0f` combines with a following main `8x` to form a Jcc.
3. If the marker was emitted at zero-based folder output offset `p`, decode the target from its lane as an unsigned big-endian uint32 and subtract `p + 5` modulo `2^32`. Emit the result little-endian. For Jcc, `p` is the second opcode byte. The same next-PC arithmetic applies to all three classes. The target need not fall within any file or the folder for decoding. A controlled fixture matches both readers with zero, negative and wrapping relative results and a populated high byte `0f`.
4. The branch state, range state, and output position continue across solid substreams. Member CRCs cover the final reconstructed member bytes. Controlled archives split between `0f` and `8x`, after a CALL marker, and inside the restored operand. 7-Zip reproduced both member slices and the complete folder. Upstream read partitions are implementation inputs. They do not form new BCJ2 streams.

| Candidate | Service probability context | Target lane for decision one |
| --- | --- | --- |
| Current byte `e8` | CALL context indexed by the entire previous output byte, with all 256 values distinct in the evidenced model | 1 |
| Current byte `e9` | One JUMP context | 2 |
| Previous byte `0f`, current byte `80` through `8f` | One Jcc context shared across all sixteen opcodes and separate from E9 | 2 |

A matching terminal marker consumes a service bit even if the remaining output has fewer than four operand bytes. When valid, such a marker uses bit zero. The retained seven-decision sequences followed by terminal E8, E9, and `0f 8a` each require a sixth service byte for renormalization. Removing it produced the complete expected member and still failed vendor testing. Conversely, operation may end with the main lane's final byte being a selected opcode and its operand supplied wholly from the side lane. A trailing `0f` without a subsequent `8x` is an ordinary main byte.

## Service range stream

Initialize an independent integer probability for each of the 258 contexts to 1024. The model describes probability of bit zero out of 2048. Read five service bytes even when no candidates occur. The first is zero. The next four form a big-endian uint32 `Code`. Set `Range = 0xffffffff`. A four-byte service payload, a nonzero first byte and all-one initial `Code` were rejected before output. Five zero bytes qualify a nonempty main stream containing no candidates.

For a decision, calculate `Bound = (Range >> 11) × P` using the selected context's current probability. Compare unsigned values. If `Code < Bound`, emit decision zero, set `Range = Bound`, and update `P += (2048 - P) >> 5`. Otherwise emit decision one, subtract `Bound` from both `Code` and `Range`, and update `P -= P >> 5`. After the decision, if `Range < 0x01000000`, shift `Range` left by eight and advance `Code` by one service byte, discarding bits above bit 31. The threshold must also be honored at the final decision. [Published LZMA specification, Range Decoder and Bit Decoding with Probability Model](https://android.googlesource.com/platform/external/lzma/+/4c8384f1206ada5ba38c8dc880dd309bdbf04558/DOC/lzma-specification.txt)

The setup and recurrence predict distinct vendor service bytes. The first selected CALL produces `00 7f ff fc 00`. A 120-decision corpus rules out 15 competing probability, grouping and rounding hypotheses. A disjoint 1,024-decision vendor corpus matches all four predicted streams, including a 129-byte service stream using 64 of the contexts. A separately authored 1,032-decision cross-reader fixture reaches all 256 CALL prior values. Alternatives that collapse to one context, a low nibble, seven bits, or share CALL(00) with JUMP produce different bytes and fail vendor extraction. The restored-byte and initial-context probes give additional overlap and start-state distinctions.

## Strict size and terminal handling

- Require exactly the folder's declared output length. Every restored target contributes four bytes. Side targets must be read as complete words. A short side word, a target supplied on the wrong side lane, declared output sizes shorter or longer than the observed bytes, and a declaration ending inside a target all fail vendor testing.
- At completion, require no unconsumed logical bytes in any of the four upstream streams and `Code == 0` after the last required normalization. Service bytes appended to a good stream, main bytes appended to a good stream, extra targets, and a nonzero final code all failed 7-Zip even when extraction had already emitted the complete expected member. Appending one extra target byte also failed. For a finite folder, `main length + CALL lane length + JUMP/Jcc lane length` must equal the declared output length and the two side lengths must be divisible by four. Use lengths of the logical streams after upstream decoding.
- Folder/member size and CRC verification complements the range and stream-exhaustion checks. In a valid all-LZMA layout, libarchive returned the original member for two intentionally invalid service controls that 7-Zip rejected. They had a nonzero final code and an unused extra service byte, respectively. Vendor strictness is the evidenced reader contract for these cases.
- The scanner advances at least one main byte for each decision and any selected target increases the emitted byte count by four. The service model uses 258 fixed counters. This establishes finite processing relative to logical input and declared output when reads are bounded. Host limits for packed/decoded sizes, folder graph state and decompression work still apply. The experiment does not establish a product resource limit or prove product cancellation.

## 7-Zip producer selection

The recorded 24-byte, single-file probes vary E8, E9 and Jcc at two positions and set targets on either side of the file edges. Under the default setting, 7-Zip converted targets at 0, 1 and 23 and left targets at −1, 24 and 25 unchanged. This measures a half-open single-file interval and a producer policy. A conforming reader reconstructs the operand when the service says one, including an out-of-file or wrapping target.

The manual describes the `d` section setting and its 240 MB default. For CALL probes with every target inside a 64-byte file, the explicit settings `d=8b` and `d=9b` selected signed displacements in `[-d,d)` at the measured edges. The three-stream payload and service decision agreed with that policy, and 7-Zip left coder properties empty. The small probes do not independently establish the default's numeric boundary, the producer's per-file eligibility in a solid folder, executable section detection, or how the producer treats unusually large files. [7-Zip BCJ2 manual, section size option](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/method.htm#BCJ2)

## Verification scope

- Confirmed both valid independent solid members and separate non-solid folders. In the retained two-folder archive each folder repeats the exact four raw streams, including both target values and range state. This distinguishes a new folder reset from a solid substream boundary.
- Confirmed direct and compressed inputs under the named graph layouts, as well as physically reordered packed streams in a direct folder. Several cross-reader archive shapes are qualified. Arbitrarily nested graphs, additional compression or crypto combinations, BCJ2 inside an encoded Next Header, and unrelated coder arities have no proof in this study.
- The raw target arithmetic was checked across unsigned 32-bit values and result wraparound. Producing a file or folder beyond 4 GiB was outside the bounded experiments. The specification models positions in that case modulo `2^32`; overflow behavior at the real coordinate threshold remains unmeasured.
- The exact encoder's executable-detection and cross-file target policies remain open. No source changes, product entry point, resource-budget integration, or external publication were part of the research.

## Reproducibility

Run the scratch harness inside WSL. It uses Python 3.12.3, the official 7-Zip 26.06 Linux x64 CLI, and Windows bsdtar/libarchive 3.8.9. The 7-Zip archive download is `7z2606-linux-x64.tar.xz` with SHA-256 `2b539cf067b2ad48e1baa5093dbaa8818b73542d1222a0ffde9dc5f2922ea62e`. The path overrides are `--seven` and `--tar`. Relative paths are resolved from scratch. Bare executable names use `PATH`. The archive byte digests can vary when producer file attributes vary. [7-Zip download](https://www.7-zip.org/download.html), [libarchive project](https://www.libarchive.org/)

| Oracle | Executable SHA-256 |
| --- | --- |
| `7zz` | `f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5` |
| `C:\Windows\System32\tar.exe` | `a3ac62fd4cdf619a7c53f71ca3fe5fb42f72020975670ff29afe3603f6416a8e` |

Copy `study.py`, `container_tools.py` and `sha256.txt` to a fresh scratch
directory. Set `seven_zip` to the 7-Zip executable and `tar_oracle` to the
Windows bsdtar executable as seen by WSL. Run from scratch.

```sh
tr -d '\r' < sha256.txt > expected.sha256 &&
    python3 -B study.py --seven "$seven_zip" --tar "$tar_oracle" &&
    cmp expected.sha256 sha256.txt &&
    sha256sum --check --quiet expected.sha256
```

- `observations.json` records raw streams and global folder topology for small native witnesses, model alternatives, sequence events, exact output hashes, and both readers' results. The `predicted_service_sha256` field hashes the model output. Packed bytes are recorded separately.
- The replay produces `commands.txt` with 290 oracle invocations and exit codes. `sha256.txt` covers the 89 retained synthetic inputs, controls and archive fixtures. The 1,024-decision holdout is regenerated in the harness.

## Staged reads across folders

The `native-spill-then-lzma2.7z` control starts with the pinned
`native-main-lzma2-spill.7z`. In scratch, copy it and append `later.bin`
(nine MiB of byte `0x42`) with the pinned 7-Zip producer:

```bash
7zz a -t7z -ms=off -mhc=off -mtm=off -mtc=off -mta=off -mmt=1 -m0=LZMA2 native-spill-then-lzma2.7z later.bin
```

The two files use separate folders. 7-Zip verifies and extracts both
payloads byte for byte. Staging the BCJ2 folder first requires 18 MiB at
peak. Staging it last requires 27 MiB, since the first member is still
on disk when the BCJ2 folder writes its intermediate stream and output.
