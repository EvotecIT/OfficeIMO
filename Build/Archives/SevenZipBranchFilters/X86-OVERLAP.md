# x86 BCJ overlap and recoding

The state machine below predicted every observed byte in 56 fitting rows and 49,687 independent holdout row/start combinations. A separate continuous 144,544-byte holdout produced the same intermediate bytes in one 7z folder and one XZ block. 7-Zip 26.06 and XZ Utils 5.4.5 both decoded their containers to the original input. The predictor models only the forward transform for comparison with the two oracles. The inverse follows from the arithmetic below. The forward predictor is confined to this experiment.

## Wire rule

Start the state at a 7z folder or an XZ block boundary. Let `p` be the zero-based byte position from that boundary, and `start` the configured offset. The observed 7z x86 coder accepts only empty properties, giving zero start. XZ uses its independent block property rules. [7z and XZ properties](README.md#7z-reader-boundary)

1. Scan for complete five-byte candidates starting with `E8` or `E9`. Return any final incomplete bytes unchanged. The history is the set of byte positions of rejected candidates within the previous three positions. Expire any index whose distance from the current candidate is four or larger.
2. Reject a candidate if its operand's high byte at `p + 4` is neither `00` nor `FF`, or if two or more prior rejections remain. With exactly one prior rejection at distance `d`, also reject if byte `p + 4 - d` is `00` or `FF`. That byte is the preceding candidate's high byte. Rejection preserves the bytes, records `p` as a rejected position, and advances the scanner by one byte.
3. On acceptance, read the four-byte little-endian operand `S`. For encoding, define `A(x) = x + (start + p + 5)`. For decoding, define `A(x) = x - (start + p + 5)`. Position and displacement arithmetic wrap as unsigned integers.
4. Compute `T = A(S)`. With one prior rejection at distance `d`, set `k = 8 × (4 - d)`, giving 24, 16, or 8. Examine operand bits `[k - 8, k)` in `T`. If that byte is `00` or `FF`, compute `T = A(T XOR (2^k - 1))`. The operand's remaining bits keep their value during the XOR. There is only one conditional readjustment.
5. Store the low 25 bits of `T` sign-extended to 32 bits, preserving the opcode. Advance five bytes. No prior failure can still be within the three-byte window after that advance.

An accepted instruction preserves the sign-byte eligibility of the only earlier rejected candidate it can affect. With one rejection, the protected byte is already neither `00` nor `FF` by step 2. If the first arithmetic result would make it canonical, the second adjustment makes the protected low `k` bits equal to the bitwise complement of the original low `k` bits, because `~(S ± PC) ± PC ≡ ~S (mod 2^k)`. The protected byte is therefore still ineligible. If two or more earlier rejections could be affected, step 2 blocks conversion.

The inverse uses the same scan decisions and subtracts the PC in both steps. Let `B` be forward addition and `C` the conditional low-bit complement, working modulo `2^25`. An ordinary result `B(S)` inverts to `S`, whose protected byte is ineligible. A readjusted result `B(C(B(S)))` first inverts to `C(B(S))`. Its protected byte is still canonical because complement exchanges `00` and `FF`. The inverse therefore takes the readjustment path, applies the same complement, and subtracts the PC again to recover `S`. Sign extension preserves the low bits the decision inspects and restores a canonical high byte. The modular expression is equivalent whether the implementation initially wraps at 32 bits or directly retains the low 25 bits.

The streaming contract is to retain the unresolved tail of up to four bytes, the continuous coordinate, and enough history to preserve the preceding three rejection positions. Restart state at the next folder or block. A 7z solid-member boundary carries state into the next member. LZMA2 chunk boundaries carry state within the same folder. Reader integration still needs direct public-path proof of caller-driven partitioning, folder restart, and final-output size/CRC behavior.

## Distinguishing witnesses

The following hex prefixes are from separate start-zero XZ blocks. The trailing `90` bytes are supplied by the script. The real 7z counterparts use the same transform across their continuous folder coordinates.

| What the probe distinguishes | Input prefix | Observed output prefix |
| --- | --- | --- |
| Multiple recent rejections prevent conversion even when the candidate's own high byte is canonical | `e8 e9 90 e8 23 89 25 00` | `e8 e9 90 e8 23 89 25 00` |
| A distance-four rejection has expired, leaving one noncanonical prior high byte | `e8 e9 90 e8 7f e9 90 22 23 00 55` | `e8 e9 90 e8 7f e9 9a 22 23 00 55` |
| The same pattern rejects when the surviving prior high byte is canonical | `e8 e9 90 e8 7f e9 90 00 23 00 55` | `e8 e9 90 e8 7f e9 90 00 23 00 55` |
| Recode lower 24 bits, then add PC again | `e8 e9 fa ff fe 00` | `e8 e9 05 00 01 00` |
| Recode lower 16 bits, then add PC again | `e8 90 e9 f9 fe 00 00` | `e8 90 e9 06 01 00 00` |
| Recode lower 8 bits, then add PC again | `e8 90 90 e9 f7 00 00 00` | `e8 90 90 e9 08 00 00 00` |

For the lower-24-bit example, the candidate at position 1 has operand `0x00fefffa` and PC 6. The first addition produces `0x00ff0000`, which would falsely make the previous sign byte canonical. Complementing the low 24 bits produces `0x0000ffff`. Adding 6 again produces the observed `0x00010005`. Plain addition, complementing the first sum without applying the PC again, and complementing the original operand before adding the PC all produce different bytes.

## Evidence and bounds

- The 56-row fitting corpus isolates all subsets of the three preceding candidate positions, signed high-byte controls, history expiry, overlap bytes that become canonical, and rejections that block later candidates. It contradicts each of the seven tested alternative explanations. The original script was frozen before running the first holdout (SHA-256 `c29339019270d22c75292d58c90276beb0a5a8875773405b917df33b1576fbee`).
- The holdout consists of 4,096 seeded random, mixed and opcode-biased rows, 416 structured rows and five tail cases. The structured rows vary the protected byte at distances one through three and use one row per remaining parameter combination at distance four. The script runs all 4,517 distinct rows at 11 starts from zero to `0xffffffff`, including `0x7ffffe`, `0x800000`, `0x1ffffff`, and starts that wrap within the row. This reaches all three complement widths and both canonical trigger bytes. It compares transformed bytes and verifies XZ extraction for each stream.
- The same holdout runs as one folder through native 7-Zip BCJ+Copy and as one XZ block. The oracles and model agree on intermediate bytes, and both oracles extract the original. The continuous case observes all three recode widths, 66 rejections for a canonical prior high byte, and 989 rejections for multiple recent candidates. The intermediate SHA-256 is `492d703d9c5230a1462f31f4fb737dae9df2757fc40c33ec4654d4b6ba497a25`. The continuous XZ extraction matches the input SHA-256 `169323ae0053f5fc03921f36e68d8913b670106b24989b461d0ebe00b51acf2a`.
- The retained 592-byte `x86-state-machine.bin` contains live recodes of all three widths and the negative state transitions. Its archive examples include native Copy, native LZMA2 and synthetic LZMA2 chunk widths 1, 2, 3, 4 and 7. Both oracle families extract the original bytes. The one-byte representation divides every input instruction across chunk boundaries.
- This is bounded behavioral evidence for the observed 7-Zip and XZ versions. Every tested distinction resolved. Arbitrary-length data and every possible byte string were outside the oracle matrix, and product integration is separate. BCJ2 uses a separate multi-input graph and wire qualification.

Follow the [scratch setup and full reproduction](README.md#reproduction), which saves the
committed manifest as `expected.sha256`. After `probe.py` creates `fixtures/`, you can
rerun just `python3 -B overlap.py --seven "$seven_zip"` from the same directory.
The committed manifest covers outputs from all three scripts. Once those outputs are
present, verify the regenerated manifest and bytes with:

```sh
cmp expected.sha256 sha256.txt
sha256sum --check --quiet expected.sha256
```

`overlap-observations.json` contains the fitting rows, alternatives and counterexamples, holdout outcomes, continuous extraction digest, fixture event offsets and hashes. `overlap-commands.txt` records 47 additional black-box invocations.
