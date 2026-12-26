# RAR 4 filters (version 29)

RAR 4 can store a range of a file in a changed form that compresses better, and
tell the reader which inverse transform to apply. This page covers the command
in the LZ stream, recognition of the five programs RAR 6.24 writes, their
transforms, and how ranges combine. It continues the
[window and volume notes](RAR4-WINDOWS-AND-VOLUMES.md) and the
[names, encryption and links notes](RAR4-SUPPLEMENT.md). The samples named below
are test fixtures where the
[fixture list](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRarLegacy/README.md)
includes them.

Evidence tags:

- **[RAR]** RAR 6.24 for macOS gives this result for a constructed archive that
  depends on the rule.
- **[native]** Seen in archives made by RAR 6.24, decoded to the original bytes
  and the member's CRC-32.
- **[inferred]** Follows from other rules but was not observed.
- **[advice]** A recommendation, not an observed rule. **[open]** Not established.

## 1. Model

1. The LZ decoder produces *raw* bytes. They go into the window unchanged.
2. A command (main symbol 257) names a program, a range of the raw member output
   and parameters. It produces no bytes.
3. An output stage changes each named range after all its raw bytes exist, then
   writes it. Bytes outside ranges are written as they are.

**Matches always copy raw bytes**, inside a member and between members of a solid
group. Filtered bytes never return to the window. **[RAR]** A match that copies a
filtered range yields its raw bytes; the filtered alternative fails.

A command can be issued far ahead of its range, and a match can cover any part
of a range. **[native, RAR]**

**CRC-32 and size.** The member's CRC-32 is that of the *final* bytes, after
filtering. Every filter preserves length, so the unpacked size counts raw and
final bytes alike. **[native, RAR]**

## 2. Command framing

All fields are read most significant bit first. After main symbol 257, continue
in the LZ bit stream, without alignment:

| Field | Size |
| --- | --- |
| Flags | 8 bits |
| Length of the parameter block | from the low 3 flag bits, below |
| Parameter block | that many 8-bit bytes |

With `v = flags & 7`:

| v | Parameter block length in bytes |
| --- | --- |
| 0 to 5 | v + 1 |
| 6 | next 8 bits, plus 7 |
| 7 | next 16 bits, high byte first |

The 16-bit form is allowed for short blocks too. **[RAR]** RAR's own output
used `v` up to 6. **[native]**

After the block, LZ decoding continues at the next bit. The block is its own bit
stream, so parse it separately. Unused bits at its end, including whole extra
bytes, are ignored. **[RAR]** RAR leaves 0 to 7. **[native]** Reading past the end
of the block is an error. **[advice]**

### 2.1 Numbers

Numbers are 32-bit unsigned. A 2-bit selector comes first:

| Selector | Then | Value |
| --- | --- | --- |
| 0 | 4 bits | the 4 bits |
| 1 | 8 bits `b`, and 4 more bits `c` only if `b < 16` | `b` if `b >= 16`, otherwise `FFFFFF00h + 16*b + c` |
| 2 | 16 bits | the 16 bits |
| 3 | 32 bits | the 32 bits |

A value may use a longer form than it needs. **[RAR]** The second row is the easy
one to miss: `01 00001111 0000` is `FFFFFFF0h`, not 15.

### 2.2 Fields of the parameter block

In this order:

| Flag | Field |
| --- | --- |
| `80h` | Program number (number) |
| always | Range start (number); add 258 if flag `40h` is set |
| `20h` | Range length (number) |
| `10h` | Register mask, 7 bits, then one number for each set bit |
| new program only | Program size (number), then that many 8-bit bytes |
| `08h` | Global data size (number), then that many 8-bit bytes |

**Program number.** Keep a list of programs, each with the last length used, and
a current index.

- Number 0: forget all programs and lengths *and all ranges still pending*, then
  use index 0, which is new. **[RAR]**
- Number n > 0: use index n - 1. If it equals the number of known programs, this
  is a new program. If it is larger, the archive is invalid. **[RAR]**
- No number: use the index of the previous command. In an empty list that is
  index 0, a new program. **[RAR]**

There is no other marker for a new program, and flags do not reveal it. A program
body follows exactly when the index equals the list length.

**Start.** Relative to the number of raw bytes the member has produced when the
command is read, computed modulo 2^32. Take the sum after adding 258.

RAR reduces the start distance modulo 4 MiB, whatever the member's dictionary code.
A distance of 4,194,304 acts as 0. **[RAR]** RAR itself stays below that, and its
ranges end no more than 4 MiB ahead. **[native]** Refuse a distance of 4 MiB or
more. **[advice]** This includes "negative" starts. RAR accepts a start of -128 but
does not apply the filter. **[RAR]**

**Length.** Without flag `20h`, use the last length given for *this program*, not
the last length in the stream. A new program without a length has length 0. **[RAR]**
Length 0 has no effect. **[RAR]**

**Registers.** The mask's lowest bit (the last of the 7 read) selects register 0,
the highest register 6. Numbers follow from register 0 upwards. A register that
is not given is 0 for this command; values are not inherited from the previous
one. Only registers 0 and 1 matter to the standard programs, and RAR sets no
others. **[native]** Setting register 4 (which holds the range length) to
another value breaks the member in RAR; 1, 2, 3, 5 and 6 had no effect on E8.
**[RAR]** Refuse a command that sets any of 2 to 6. **[advice]**

**Program body.** The first byte is the XOR of all the others. A wrong check byte,
a size of 0, or a program with one extra zero byte does not decode in RAR. **[RAR]**

**Global data.** RAR never writes it. **[native]** Sizes from 1 to 8,192 are
accepted and do not affect the delta program. **[RAR]** Read and ignore, or refuse.

### 2.3 Worked commands

From `single-m3.rar`, `table.bin`, second command: flags `76h`, length byte `00h`,
so 7 bytes: `82 FF A1 30 00 29 00`.

| Bits | Meaning |
| --- | --- |
| `10 0000101111111110` | start 3,070; flag `40h` adds 258: 3,328 |
| `10 0001001100000000` | length 4,864 |
| `0000001` | mask: register 0 |
| `01 00100000` | register 0 = 32 |
| `000` | unused |

No flag `80h`, so it reuses the current program, delta.

The shortest command RAR writes is flags `00h` with one byte `00h`: current
program, start 0, that program's last length. See the second member of
`solid-m3.rar`. **[native]** It depends wholly on state from the previous member.

### 2.4 What resets

| Event | Programs, lengths, current index | Pending ranges |
| --- | --- | --- |
| New Huffman table in a member | kept **[RAR]** | kept |
| Volume change inside a member | kept **[native]** | kept **[native]** |
| Next member, solid continuation | **kept** **[native, RAR]** | dropped **[RAR]** |
| Next member, independent | cleared **[RAR]** | dropped |
| Program number 0 | cleared **[RAR]** | dropped **[RAR]** |

A reader that skips a member of a solid group still has to parse its filter
commands, though it need not run the transforms.

RAR uses number 0 for the first command of each independent member. In a solid
continuation it goes on with the next free number or reuses old ones. **[native]**

### 2.5 PPMd

- RAR can write its commands in an LZ block, then switch to a PPMd block with a
  new table. The ranges then cover PPMd output. This happened with forced text
  compression (`-mct+`). **[native, framing only; PPMd output was not decoded]**
- Inside a PPMd block, escape code 3 introduces a command. The flag byte, optional
  length bytes and body are the same as in an LZ block, each read as one PPMd
  symbol. See the [PPMd block notes](RAR4-PPMD.md).

## 3. Recognising the programs

Compare the size and CRC-32 of the whole program body, check byte included:

| Program | Size | CRC-32 | Status |
| --- | ---: | --- | --- |
| E8 | 53 | `AD576887` | **[native]** |
| E8/E9 | 57 | `3CD7E57E` | **[native]** |
| RGB | 149 | `1C2C5DC8` | **[native]** |
| Audio | 216 | `BC85E701` | **[native]** |
| Delta | 29 | `0E06077D` | **[native]** |
| Itanium | 120 | `3769893F` | not seen; see below |

The CRC-32 is the ordinary one used for members. RAR 6.24 wrote only the first
five, in over 200 filters on synthetic data.

**Itanium.** RAR 6.24 did not produce it for a synthetic file of IA-64-like
bundles with branches, by default, with `-m5`, or with `-mci+` with every other
filter off. Its size and checksum were not confirmed with an archive, and its
transform is not described here. Treat it as unsupported; use the row only for a better
error message.

**Everything else.** Refuse the member with an "unsupported filter" error that
gives the size and CRC-32. The error can wait until the range is reached, but the
command itself must always be parsed, or later numbers go wrong. In a solid group,
an unsupported program does not harm later members that use other programs,
because the window holds raw bytes. **[advice]**

The archives RAR makes contain its program bodies. A reader needs only the table above, and should not embed them.

## 4. Transforms

`N` is the range length, `in` the raw bytes, `out` the final bytes, `P` the offset
of the range's first byte **in the member** (0 for the first byte, also in solid
groups). **[RAR]** proved both alternatives: group-relative positions fail.
Byte arithmetic is modulo 256.

The `transforms.json` fixture has 28 cases, each accepted by RAR in a constructed
archive. The transforms also matched RAR for 1,000 random ranges tested singly and
1,500 mixed ones.

### 4.1 Delta

Register 0 = channel count `C`.

The input holds channel 0 in full, then channel 1, and so on. Channel `c` owns
output offsets `c, c+C, c+2C, ...` below `N`, so earlier channels can be one byte
longer. In each channel start with `prev = 0`; for every input byte:
`prev = prev - in`, and store `prev`.

Three channels, 7 bytes:
`01 02 03 | 04 05 | 06 07` gives `FF FC FA FD F7 F3 FA`.

More channels than bytes is allowed; the surplus channels are empty. **[RAR]**

### 4.2 E8 and E8/E9

No registers. E8 looks for byte `E8h`; E8/E9 for `E8h` or `E9h`.

Scan from offset `i = 0` while `i + 5 <= N`:

1. If `in[i]` is not an opcode, go to `i + 1`.
2. Otherwise read `a`, the signed 32-bit little-endian value at `i + 1`. Let
   `q = P + i + 1`, the member offset of that *operand*, not of the opcode or the
   next instruction. Let `F = 16,777,216`.
3. If `a >= 0` and `a < F`, store `a - q`.
   If `a < 0` and `a + q >= 0`, store `a + F`.
   Otherwise leave it.
4. Go to `i + 5` in every case, changed or not. Bytes of an operand are never
   opcodes.

Stores are 32-bit little-endian, modulo 2^32.

`F` is a constant. It is neither the file size nor a wrap for positions: past
16 MiB, use the full `q`. **[RAR, native]** An opcode with fewer than four bytes
after it in the range is left alone, even if the next range is adjacent. **[RAR]**

Positions of 2 GiB and more were not tested. **[open]** Computing `q` and
`a + q` in 32 bits and testing the top bit is the likely behaviour, as this is a
32-bit format. **[inferred]**

With `P = 100`:

| Raw | Final | Why |
| --- | --- | --- |
| `90 E8 00 10 00 00 C3` | `90 E8 9A 0F 00 00 C3` | 4096 - 102 |
| `E8 05 00 00 00` | `E8 A0 FF FF FF` | 5 - 101 = -96 |
| `E8 9B FF FF FF` | `E8 9B FF FF 00` | -101 + 101 is 0, so add F |
| `E8 9A FF FF FF` | unchanged | -102 + 101 is below 0 |
| `E8 FF FF FF 00` | `E8 9A FF FF 00` | F - 1 is still in range |
| `E8 00 00 00 01` | unchanged | F is not |
| `E8 E8 00 00 00 E8 02 00 00 00` | `E8 83 00 00 00 E8 98 FF FF FF` | the second `E8` is operand data |

Past 16 MiB, with `P = 16,777,316`: `E8 00 10 00 00` gives `E8 9B 0F 00 FF`.

### 4.3 RGB

Register 0 = `W`, register 1 = `G`. `W` is the row size in bytes **plus 3**: RAR
writes 723 for a 240-pixel row. `G` is 0, 1 or 2 and gives the pixel phase.

The input holds three channels one after another, as in delta with `C = 3`.

*Step 1.* For channel `c = 0, 1, 2`, set `left = 0`, then for each output offset
`i = c, c+3, ...` below `N`:

- If `i < W`, predict `left`.
- Otherwise let `up = out[i - W + 3]` and `upleft = out[i - W]`. With ordinary
  integers, let `t = left + up - upleft`, and take the distances from `t` to
  `left`, `up` and `upleft`. Predict the value with the smallest distance. On a
  tie, prefer `left`, then `up`, then `upleft`.
- `left = predicted - next input byte`; store it in `out[i]`.

*Step 2.* After all three channels: for `i = G, G+3, ...` while `i + 2 < N`, add
`out[i+1]` to `out[i]` and to `out[i+2]`.

Step 2 must not start before step 1 is finished, because step 1 predicts from
values without the addition. Bytes before `G` and incomplete pixels at the end
stay as step 1 left them.

18 bytes, `W = 9`, input `01 02 ... 09 10 11 ... 18` (hex, no `0A` to `0F`):

| G | Output |
| --- | --- |
| 0 | `F8 F9 E6 EE F1 CA E2 E8 AC CE D8 86 B8 C7 5E A0 B5 34` |
| 2 | `FF F9 EA FD EE D3 FA E2 BA F6 CE 9F F1 B8 82 EB A0 7F` |

`W` is always a multiple of 3, between 702 and 8,163 in native samples. **[native]**
RAR's `W` need not match the picture: it is what RAR's own detection chose, and it
appears on non-image data as well.

A `W` of 3, or one not divisible by 3, makes the formula read output that is not
written yet; RAR then uses leftovers from earlier filters. **[RAR]** Refuse
`W < 6`, `W` not divisible by 3, and `G > 2`. **[advice]** `W` up to `N + 3` works,
and above that RAR leaves the range unfiltered. **[RAR]**

### 4.4 Audio

Register 0 = channel count `C`. The layout is the same as delta. Each channel is
decoded alone and starts with everything at zero:

- `last`, the previous output byte (0 to 255);
- `d`, the previous output change (-128 to 127);
- `d1, d2, d3`, a short history;
- weights `k1, k2, k3`;
- seven error sums `s0` to `s6`.

For each sample, numbered `n = 0, 1, 2, ...` within the channel, with ordinary
signed integers unless noted:

1. Update the history, using old values on the right:
   `d3 = d2`, `d2 = d - d1`, `d1 = d`.
2. `t = 8*last + k1*d1 + k2*d2 + k3*d3`. Predict `(t >> 3) & 255`; the shift is
   arithmetic, so it rounds towards minus infinity.
3. `value = (predicted - in) & 255`. Output it.
4. `d` = `value - last` reduced to a signed byte. `last = value`.
5. `e` = the *input* byte as a signed byte, times 8. Add to the sums:
   `s0 += |e|`, `s1 += |e - d1|`, `s2 += |e + d1|`, `s3 += |e - d2|`,
   `s4 += |e + d2|`, `s5 += |e - d3|`, `s6 += |e + d3|`. These are the `d1` to `d3`
   used for this sample, not the new `d`.
6. If `n` is a multiple of 32, **including n = 0**: find the smallest sum, lowest
   index on a tie, and clear all seven. Index 0 changes nothing. Indexes 1, 3, 5
   lower `k1, k2, k3` by 1 if the weight is -16 or more. Indexes 2, 4, 6 raise
   them by 1 if it is below 16.

So weights range from **-17** to 16. **[RAR]** Archives that drive each weight to
its limit are accepted. `d2` and `d3` are not reduced to a byte: `d2` reaches
-255 to 255. **[RAR]**

One channel, `01 02 FF FE 80` gives `FF FD FE 00 80`. Two channels,
`01 02 03 | F0 F1 F2` gives `FF 10 FD 1F FA 2D`. These are too short to adapt; use
the `audio-saturate-*` and `audio-random` cases for that.

## 5. Several ranges

Process commands in the order they were issued. With `done` = the end of the last
range applied:

| Situation | Result |
| --- | --- |
| Next range starts at or after `done` | applied to raw bytes. Touching ranges are independent |
| Next command has exactly the same start *and* length | its input is the previous filter's output; the chain can continue |
| Any other range that starts before `done` | **skipped**, no error; later valid ranges still apply |

All **[RAR]**. Details:

- Chains run in issue order: first command first. Two and three filters were
  tested, including delta then E8.
- Only neighbours in the command list form a chain. If another range comes between
  two identical ones, the second is skipped.
- A range that shares only the start, sits inside the previous one, or overlaps
  its end is skipped as a whole. It is not cut down.
- Order in the file does not help: if the commands name 300-349 and then 100-149,
  only the first is applied. Ranges therefore must not be sorted by start.

**RAR writes none of these cases.** In every native sample the ranges are in order,
do not overlap, and are not chained. **[native]** So a strict reader can refuse
overlap, disorder and chains, which is simpler to make safe, or follow the table.
Do not guess a third behaviour. **[advice]**

**End of the member.**

- A range that starts at or after the end has no effect. In a solid group it does
  not carry into the next member. **[RAR]**
- A range that starts inside and passes the end is an error: RAR loses the bytes
  from its start and reports a bad member. This is so for one byte too many.
  **[RAR]** Clear any pending ranges at the end of each member.

**Window flushes.** A range may lie across any multiple of the window size. It
is still one range with contiguous bytes. **[RAR]** It can be longer than a small
dictionary: 100,000 bytes work with a 64 KiB dictionary code. **[RAR]** So an
output stage that reads ranges back from the window needs one of 4 MiB, or its
own buffer. With `-md64k` RAR itself writes 65,536-byte ranges. **[native]**

**Timing.** RAR issues commands early. Commands were seen at output positions that are
multiples of 4 MiB, for ranges up to 4 MiB ahead: in
`position-17m.rar` the only command is issued at 16,777,216 for a range that starts
at 17,104,896. **[native]** A reader can write everything before the first pending
range at once and buffer only that range.

## 6. Limits

| Item | What RAR writes [native] | What RAR's reader does [RAR] | Suggested limit [advice] |
| --- | --- | --- | --- |
| Range length, E8 and E8/E9 | 256 to 65,536 | works to 262,143; fails from 262,144 | 245,760 |
| Range length, delta, audio, RGB | 768 to 65,536 | works to 131,072; above that, bytes stay unfiltered | 131,072 |
| Range end ahead of the command | up to 4 MiB | start taken modulo 4 MiB | start below 4 MiB |
| Pending ranges | up to 78 (6.7 MB table) | 8,193 accepted | 8,192 |
| Known programs | up to 5 | 1,025 accepted | 1,024, or fewer |
| Program size | 29 to 216 | not probed | 65,536; store only size and CRC-32 |
| Parameter block | up to 225 bytes | 16-bit length | as the format allows |
| Global data | none | 8,192 accepted | 8,192, or refuse |
| Channels, delta | 2 to 32 | 1 to 1,024 | 1 to 1,024 |
| Channels, audio | 1 to 32 | 1 to 128 | 1 to 128 |
| Filters chained on one range | 1 | 3 tested | 8, or refuse |

- Out of range parameters (0 channels, too many channels, `W < 3`, `G > 2`): RAR
  leaves the range unfiltered. **[RAR]** RAR never writes them, so refuse them as
  invalid. If accepted, the CRC-32 decides.
- Memory: one range buffer for the raw bytes and one for the result, at most
  256 KiB each, plus a small record per pending range. Check lengths before
  allocating.
- Work: a two-byte command can request a whole range of work. Without the chain
  limit a small archive could repeat a filter thousands of times on one range.
- Check the declared member size as usual. Filters cannot make output longer.

## 7. Solid groups, volumes, encryption

- **Solid.** Section 2.4: programs carry over, positions restart at 0, matches see
  raw bytes. `solid-m3.rar`, `solid-m5.rar`.
- **Split.** Join the packed parts of the member first, then decode; filters need
  no special step. A range can be produced by several volumes, and the command
  itself can be cut: the command of `tone.wav` starts at the end of
  `split-solid.part02.rar` and continues in part 3. The final part's header holds the CRC-32 of the final bytes; earlier
  parts hold that of their packed bytes, as for unfiltered members. **[native]**
- **Encrypted.** Decrypt, then decode; nothing in the command changes.
  `password.rar` (`-p`) and `split-solid-hp` (`-hp`), password `secret`. **[native]**

## 8. Samples

The inputs are synthetic: random fragments with relative calls, record tables,
sine tones and gradients. None is a program.

| Archive | Covers |
| --- | --- |
| `solid-m3.rar` | E8, delta, audio, and seven ranges of all five kinds in `mixed.bin`; programs reused between members |
| `password.rar`, `split-solid-hp` | encrypted data; encrypted headers, split and solid |
| `position-17m.rar` | E8/E9 past 16 MiB, command issued late. Unpacks to 17 MB |
| `forced-delta-e8.rar` | types chosen with `-mc`; E8 ranges on data with almost no calls |
| `refuse-*.rar` | constructed, must fail. Unknown program, wrong check byte, number gap, empty program |

RAR chose the same filters at `-m3` and `-m5`. It wrote none at `-m1` or `-m2`
for four inputs that it filters at `-m3`. **[native]**

## 9. Easy to get wrong

1. The program list survives into the next solid member; positions do not.
2. Lengths are remembered per program. Registers are not remembered at all.
3. Selector 1 with a value below 16 makes a number close to 2^32.
4. The E8 base is the operand's offset, and always advances five bytes.
5. RGB: `W` includes 3 extra, and the final addition is a separate pass.
6. Audio adapts at sample 0 and lets weights reach -17.
7. The window keeps raw bytes; the CRC-32 is of final bytes.
8. A new program is known only by its number.
9. Clear pending ranges at member end, but keep the programs in a solid group.
