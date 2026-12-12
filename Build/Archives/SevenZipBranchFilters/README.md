# 7z branch filter research

7-Zip 26.06 produced the native 7z fixtures and checked acceptance, rejection and decoded bytes for the native and synthetic cases. XZ Utils 5.4.5 supplied a second observer for the transformed bytes. The study uses published format and processor documentation and black-box commands. The scripts inspect and construct synthetic container metadata, use the installed liblzma to remove the LZMA2 layer, and compare bytes. There is no branch decoder in this directory.

## 7z reader boundary

| Method | Serialized 7z coder ID | Inputs → outputs | Observed 7z properties | Evidence |
| --- | --- | --- | --- | --- |
| x86 BCJ | `03 03 01 03` | 1 → 1 | Absent and explicit length zero accepted. Lengths 1, 4 and 5 rejected, including a four-byte zero. | Copy, LZMA and LZMA2. Native 7-Zip data analysis selected BCJ at level 5 for the inert PE-shaped fixture. |
| ARM | `03 03 05 01` | 1 → 1 | Absent and explicit length zero accepted. Lengths 1, 4 and 5 rejected, including a four-byte zero. | Copy and LZMA2. |
| ARM64 | `0a` | 1 → 1 | Absent and explicit length zero set start to zero. Four bytes hold an unsigned little-endian start, aligned to four bytes. Explicit zero and `4`, `0x1020` and `0xfffffffc` accepted. Wrong lengths and offset 3 rejected. | Copy and LZMA2. The same start values produce identical intermediate bytes in 7z and XZ. |
| BCJ2 | `03 03 01 1b` | 4 → 1 | Absent in all three vendor fixtures. | This study verifies the folder topology and stream roles. The service stream has a separate qualification scope. |

For a simple chain, 7-Zip writes the compressor coder before the filter coder in the decoder graph. The compact descriptor has one input and one output. In each observed two-coder folder, the binder `(InIndex=1, OutIndex=0)` feeds the first coder's output to the filter. Packed input 0 is implicit and output 1 is final. Both output size records equal the folder's uncompressed length because the filter preserves size. Copy, LZMA (`03 01 01`) and LZMA2 (`21`) are the tested upstream methods. Keep folder-global stream indices and actual binds authoritative, including when a filter is the terminal producer in the graph. [7z Format description, Folder and Coders Info](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/7zFormat.txt), [7-Zip Methods](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt)

Treat the final filtered bytes as the folder output. Substream slicing and member CRCs apply to those bytes. The paired `x86-solid-boundary-*.7z` cases split a single CALL after its opcode and after each of its first three operand bytes. Every archive had the same intermediate as the continuous Copy fixture, and both selected members extracted exactly. The decoder's byte position and overlap state belong to the folder. The LZMA2 split fixtures change raw LZMA2 chunk sizes to 1, 2, 3, 4, 5, 7 and 16 bytes, including splitting converted instructions. They preserve final output byte-for-byte through 7-Zip. These exercise representation boundaries, while external reads can use their own buffering.

The invalid property and alias mutations preserve both Next Header and Start Header CRCs. 7-Zip recognizes their archive and reports unsupported method for the relevant member. The tested implementation accepts an empty property payload even when the descriptor enables the properties field. In the 7z fixtures, replacing x86 and ARM's long IDs with `04` and `07` gives unsupported method. The method registry lists both names in the shared ID map, while each container and producer determines accepted combinations. [7-Zip Methods](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt)

## x86 BCJ bytes

- An isolated `E8` or `E9` followed by a little-endian four-byte displacement is a candidate. The relevant x86 address is the byte just after the five-byte instruction. In 2,560 isolated cases across both opcodes, all 256 high-byte values and five lower patterns were tested. An isolated operand with high byte `00` or `ff` is eligible. The forward transform adds `start + position + 5` and retains its low 25 bits sign-extended to 32 bits. The isolated inverse subtracts that base and applies the same normalization. For example, at offset 3, `e8 fc ff ff 00` becomes `e8 04 00 00 ff`. The test includes all long-operand high bytes and retained prefixes shorter than the full five-byte candidate. [Intel CALL](https://cdrdv2-public.intel.com/812383/253666-sdm-vol-2a.pdf#page=249), [Intel JMP](https://intel.github.io/SDM/instruction/JMP.html)
- The filter scans bytes. It can act on synthetic instruction-shaped data. `0f 85` (near conditional jump) and `eb` (short jump), a noncanonical high byte and a partial tail were unchanged in the baseline. Adjacent complete E8 and E9 candidates both transformed. A sample transformed at a later offset inside an inert PE-shaped data file, proving arithmetic beyond the start of the folder.
- An isolated-operand inverse cannot decode arbitrary BCJ. Overlap changes detection and the transformed operand. For from-zero separate XZ blocks, `e8 e9 e9 90 7f 90 00 90 e9 ff 90 90 90 90 90 90` stays unchanged. Changing only its first byte to `90` allows the later candidate to change `90` to `97` at offset 3. Other rows change multiple neighboring operand bytes. The retained 96-byte `x86-overlap.bin` and its 7z/XZ companions preserve three positive/control pairs at continuous positions. The 3,015-row matrix probed each row in an isolated XZ block. A separate continuous pass over the same corpus matched the intermediate bytes from one 7z folder and one XZ block. A separate 5,000-pair seeded history matrix found 443 later-byte differences at start zero and 1,446 at start `0x800000`.
- The follow-up resolved the observed overlap behavior. The [x86 state-machine note](X86-OVERLAP.md) gives the rejection history, conditional operand readjustment, inverse derivation, distinguishing witnesses, and evidence from 56 fitting rows and 4,517 distinct holdout rows at 11 starts. The folder-scoped streaming contract retains history and incomplete operands across chunk boundaries, followed by one end-of-folder tail flush.

## Fixed-width ARM filters

The instruction words are little endian and visit four-byte boundaries from the beginning of each filter context. The evidence includes adjacent positives, unchanged opcode classes, trailing byte counts, starts near the 32-bit boundary, and vendor extraction. Use unsigned wrapping and then preserve the specified immediate field width. [Arm A32 BL / BLX](https://documentation-service.arm.com/static/6762baf227eda361ad4e0735#page=77), [Arm A64 instruction names](https://support.arm.com/documentation/100076/0100/A64-Instruction-Set-Reference/A64-General-Instructions?lang=en)

- **ARM (A32)** changes exactly the tested `eb` high byte class. For each matching 32-bit word with byte position `p`, the encoder adds `(start + p + 8) >> 2` to the low 24-bit field modulo `2^24`. The inverse subtracts the same amount modulo `2^24`. Preserve the high opcode byte. The baseline changes `02 00 00 eb` at 0 to `04 00 00 eb` and `fe ff ff eb` at 4 to `01 00 00 eb`. Unconditional B, conditional BL, BLX and a short final tail are controls. The 1,536-row matrix covers all 256 high bytes and six 24-bit values at three XZ starts, with the 7z matrix checked at its supported zero start.
- **ARM64 BL** changes words with bits 31..26 equal to `0x25`. The encoder adds `(start + p) >> 2` to the low 26-bit field modulo `2^26`; the inverse subtracts it. Preserve the opcode. At start zero, `fe ff ff 97` at offset 4 becomes `ff ff ff 97`. B, B.cond, ADR and trailing bytes remain controls.
- **ARM64 ADRP** uses the A64 split immediate, with bits 30..29 providing its low two bits and bits 23..5 providing its upper 19. The measured candidate set is the signed range `[-131072, 131071]` pages within that 21-bit ISA field. For a candidate, the encoder adds the page index of the wrapped 32-bit byte address `start + p`, sign-extends the low 18 result bits into the full 21-bit field, and preserves the register and opcode. The inverse subtracts that page index with the same signed folding. Outside the candidate range the word is unchanged. At base `0xffc` the instruction at offset 4 crosses onto page 1. `131071` wraps to `-131072`, and `131072` stays unchanged. At base `0xfffffffc` that same instruction wraps to page zero. The 1,128-row matrix crosses both conditions and includes 744 ADRP rows per start (186 immediates and four destination registers). [Arm A64 instruction index, ADRP and BL](https://support.arm.com/documentation/111108/2025-12/Base-Instructions?lang=en)
- The fixed-width rules above are the evidenced compatibility scope. Independent product integration proof still needs caller read partitioning, clean folder restart, malformed graph handling and size/CRC errors through the actual reader. Other instruction families, 7z writer choices and additional filter chains were outside this study.

## BCJ2 graph

The counter-stream order in the 7z header is observable separately from the service coding. BCJ2 encodes one stream into four. In decoder order, local input 0 is main, input 1 holds converted CALL targets, input 2 holds converted JUMP and observed Jcc targets, and input 3 is the compressed service stream. The range-coded service format needs its own qualification. The 7-Zip CLI can compress the first three streams separately. [7-Zip vendor CLI manual mirror, BCJ2 and binding example](https://7zip.bugaco.com/7zip/MANUAL/cmdline/switches/method.htm)

The Copy specimen stores four decoder records `[Copy, Copy, Copy, BCJ2]`. The last has folder inputs 3..6 and output 3. Here `NumBindPairs = 4 - 1 = 3`, and the three pairs are `[(5,0),(4,1),(3,2)]`. The actual packed input indices are `[2,6,1,0]`. The physical stream order and evidence in `x86-bcj2-copy.7z` are:

| Packed ordinal | Folder input | BCJ2 local input | Size | Example bytes |
| --- | --- | --- | --- | --- |
| 0 | 2 | s0, through Copy output 2 | 19 | `90 e8 e9 90 e8 13 57 42 23 0f 85 90 eb f8 90 e8 01 02 03` |
| 1 | 6 | s3, direct | 5 | `00 cf 7f fc 00` |
| 2 | 1 | s1, through Copy output 1 | 4 | `00 00 00 0a` |
| 3 | 0 | s2, through Copy output 0 | 8 | `00 00 00 06 00 00 00 0f` |

The per-output sizes are `[8,4,19,31]`. This shows that the branch opcodes stay in the main stream while selected operands go to the corresponding side stream. The three example side values match big-endian target addresses. One CALL with a large upper operand and the incomplete tail remain in the main stream. Explicit all-LZMA and automatic LZMA2-main/LZMA-side archives have the same bonds, packed mapping, sizes and direct service bytes, and all three extracted correctly.

BCJ2 requires its own multi-input reader. This simple-filter study establishes the graph and stream roles. Separate qualification covers the service stream, targets, termination and supported graph shapes. See the [archive support matrix](../../../Sources/OfficeIMO.Archives/SUPPORT.md) for the available reader profiles.

## XZ applicability

XZ Block Filter Flags carry encoding order. In these fixtures the branch filter (`04`, `07` or `0a`) precedes LZMA2 (`21`), so the inverse runs after LZMA2. Properties are either empty for zero or a four-byte unsigned little-endian start, honoring the alignment of the selected filter. The x86 alignment is 1. ARM and ARM64 alignment is 4. The ARM64 page-relative conversion can benefit from 4096-byte alignment. Patched XZ fixtures with valid Block Header CRCs and offset 3 were rejected by XZ for ARM and ARM64. Each independently compressed XZ Block restarts the filter at its advertised start. The witnesses include branch bytes split across XZ blocks and verify block-local bytes against isolated blocks. The XZ spec's chain and properties rules apply independently from 7z; BCJ2 is absent from the XZ filter list. [XZ file format specification, §§3.1.5, 5.1 and 5.3.2](https://tukaani.org/xz/xz-file-format.txt), [XZ Utils manual](https://tukaani.org/xz/man/xz.1.html)

The staged OfficeIMO `IndependentXzLzip/text-x86.xz` has a real x86 coder declaration and zero transformed bytes across its 145,687 byte input, as shown by stripping only LZMA2 and comparing the result to native XZ extraction. The reader restores the original text. This recognition fixture exercises the filter declaration with zero transformed bytes. The staged `IndependentSevenZip` archives list Copy, LZMA, LZMA2, Delta and AES across their workloads. None of their listed methods contains a branch coder. The scratch `x86-copy.7z`, `x86-lzma.7z`, `x86-lzma2.7z`, and `inert-pe-analyze-9-level-5.7z` are positive x86 BCJ witnesses. `x86-no-filter.7z`, `x86-auto-bin.7z` and `inert-pe-analyze-5.7z` are negatives. On the inert PE-shaped `.bin`, `-myx=9 -mx=5` selected and applied BCJ, while `-myx=9 -mx=9` selected BCJ2. The data has no entry point, executable-image flag or executable section. [Microsoft PE format](https://learn.microsoft.com/en-us/windows/win32/debug/pe-format)

## Reproduction

Run in WSL using Python 3.12.3, XZ Utils/liblzma 5.4.5 and official 7-Zip 26.06 x64 Linux. The official archive used to obtain `7zz` is `7z2606-linux-x64.tar.xz` (SHA-256 `2b539cf067b2ad48e1baa5093dbaa8818b73542d1222a0ffde9dc5f2922ea62e`). The scripts accept explicit paths to the oracles and to the read-only worktree. FAT/NTFS/Unix file attributes can affect complete 7z envelope hashes after regeneration on another host. [7-Zip download](https://www.7-zip.org/download.html)

| Oracle | Observed executable or library SHA-256 |
| --- | --- |
| `7zz` | `f94066e93f9a807547a3bff1021b3ec79d5ea4f57dfead018e9698182ad283b5` |
| `/usr/bin/xz` | `9e38d1c49a0817d6c73e49b912a99baf88b8880da472289b43d3e2adfb2b522e` |
| `/lib/x86_64-linux-gnu/liblzma.so.5` | `26b37d25f7ca2a2d348de8ecabacda12e921cd933b21fa069a179760db77219d` |

Copy the three Python programs and the committed `sha256.txt` to a fresh scratch directory.
Save that manifest as `expected.sha256` before running the replay, which writes its own manifest.
Set `officeimo_checkout` to an OfficeIMO source checkout and `seven_zip` to the 7-Zip
executable. The scripts accept absolute paths and paths relative to the scratch directory.
Bare executable names are resolved through `PATH`. The matrix requires the 7z and XZ fixture
files named in the checkout's comparison manifests, including `text-x86.xz`. Run these commands from scratch.

```sh
tr -d '\r' < sha256.txt > expected.sha256 &&
    python3 -B probe.py --seven "$seven_zip" &&
    python3 -B matrix.py --seven "$seven_zip" --repo "$officeimo_checkout" &&
    python3 -B overlap.py --seven "$seven_zip" &&
    cmp expected.sha256 sha256.txt &&
    sha256sum --check --quiet expected.sha256
```

- `commands.txt` and `matrix-commands.txt` record exit status, oracle arguments and stdin SHA-256 where applicable.
- `observations.json` contains raw 7z Next Headers, decoded folder topology, payload bytes, reported errors and XZ intermediates.
- `matrix-observations.json` contains counts, selected raw oracle pairs, matrix digests, the automatic producer comparisons and existing fixture method checks.
- `overlap-observations.json` and `overlap-commands.txt` capture the separate x86 state-machine qualification.
- `sha256.txt` covers the 98 retained fixtures. The large generated matrix inputs are reproduced by the scripts and summarized by hash. All retained 7z samples are single-file or tiny solid folder witnesses. There were 290 logged commands across the three scripts, with additional programmatic XZ encode/decode partition checks.

## PowerPC, IA-64, Thumb, SPARC and RISC-V

The [small fixtures](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentSevenZipBranchFilters/) use original synthetic instruction fields, including controls and partial tails. From that directory, substitute each method and lowercase stem below in these commands. The native producer was 7-Zip 26.06 on macOS ARM64. The second was p7zip 16.02 on the same host, which predates RISC-V. Copy exposes the intermediate directly at byte 32. File attributes can vary across hosts.

```sh
7zz a -m0=$method -m1=Copy -mhc=off -mtm=off native-$stem.7z $stem.bin
7z a -m0=$method -m1=LZMA2 -mhc=off -mtm=off p7zip-$stem.7z $stem.bin
```

The [method registry](https://raw.githubusercontent.com/ip7z/7zip/main/DOC/Methods.txt) and [XZ filter flags](https://tukaani.org/xz/xz-file-format.txt) identify the methods. The following rules describe observed Copy payloads from black-box probes. Each instruction address is the wrapped 32-bit start plus its byte offset. Subtract the same adjustment to read. A short tail passes unchanged.

* PPC (03 03 02 05) visits aligned big-endian words. A relative branch with link (opcode 18, low bits 01) adds the address to bits 2–25, preserving the opcode and flags.
* SPARC (03 03 08 05) visits aligned big-endian CALL words whose displacement fits signed 23 bits. Add the word address and sign-extend 23 bits into the 30-bit displacement.
* ARMT (03 03 07 01) scans little-endian halfwords. Prefixes 11110 and 11111 form a pair. Concatenate their low 11 bits, add (address + 4) / 2 modulo 2²² and consume both halfwords.
* IA64 (03 03 04 01) uses 16-byte little-endian bundles. After five template bits come three 41-bit slots. Template pairs 16/17, 24/25 and 28/29 select slot 2, 18/19 select 1 and 2, and 22/23 select all. With slot bits 37–40 equal to 5 and 9–11 zero, add the bundle index to bits 13–32 with bit 36 as the high bit, modulo 2²¹.
* RISCV (0b) accepts a little-endian four-byte even start. Scan halfwords with eight bytes of lookahead. For [JAL](https://docs.riscv.org/reference/isa/unpriv/rv32.html) to x1 or x5, store the absolute halfword target modulo 2²⁰ in descending byte order above the low 12 instruction bits and advance four bytes.
* For AUIPC with destination other than x0 or x2, check that the next word has low bits 11 and a matching base register. On mismatch advance six bytes. On match replace the destination with x2 and move the low 20 bits of the second word into the first word's high 20. Store the sum of PC, upper immediate and signed low 12-bit displacement big-endian. Recover the upper immediate by rounding the relative target up at 0x800. An input already shaped like this marker must also survive. Exchange it with the ordinary pair layout using the second word as a little-endian split field without rounding or PC arithmetic. Consume eight bytes for either exchange, four for an unmatched x0 or x2 AUIPC.

Omit `-m1=Copy` for `native-ppc-only.7z` and `native-armt-aes.7z`. Add `-pfiltered` for the latter. The direct branch coder consumes one size record. In the encrypted form AES adds its own output size, and the ciphertext varies with the IV.

For the wrapping RISC-V fixture use `-m0=RISCV:4294967294` and name the archive `native-riscv-wrap.7z`. The ARM64 Copy reference uses the existing `arm64.bin` with `-m0=ARM64`. XZ Utils 5.8.4 produced each two-block reset witness from two copies of the corresponding input. The first representable address before wrap depends on the instruction alignment.

```sh
for spec in ppc:powerpc:4 ia64:ia64:16 armt:armthumb:2 sparc:sparc:4 riscv:riscv:2
do
    stem=${spec%%:*}
    rest=${spec#*:}
    bytes=$(wc -c < "$stem.bin")
    cat "$stem.bin" "$stem.bin" | xz -c --block-size="$((bytes))" \
        --"${rest%:*}"=start="$((4294967296 - ${rest#*:}))" --lzma2 > "$stem-reset.xz"
done
```
