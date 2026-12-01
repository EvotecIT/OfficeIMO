# Binary cpio wire brief

The scope is the late Seventh Edition UNIX binary format used by GNU cpio `-H bin`. The magic is octal `070707` as a binary 16-bit value. PWB cpio shares the magic and little-endian word framing but assigns different mode bits. The two formats cannot reliably be identified by the magic alone. HP's `hpbin` uses different device handling. ASCII `odc`, `newc` and `crc` have their own framing. [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5), [GNU cpio manual](https://www.gnu.org/software/cpio/manual/cpio.pdf#page=13)

## Header and byte order

Each record begins with 26 bytes, made of thirteen 16-bit words. At an archive's start, bytes `c7 71` select little-endian words and `71 c7` select big-endian words. Both decode to `0x71c7`, or octal `070707`. A normal archive keeps that word byte order at each header. Both 32-bit quantities always put their high word first. For example, `0x12345678` is `34 12 78 56` with little-endian words and `12 34 56 78` with big-endian words. [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5), [SunOS cpio(5)](https://www.typewritten.org/Manual/Sun/SunOS/4.1.1/man5/cpio.html)

| Offset | Width | Field |
| ---: | ---: | --- |
| 0 | 2 | Magic |
| 2 | 2 | Device number of archived inode (`dev`) |
| 4 | 2 | Inode number (`ino`) |
| 6 | 2 | Mode, including object type and permissions |
| 8 | 2 | User ID |
| 10 | 2 | Group ID |
| 12 | 2 | Link count |
| 14 | 2 | Device number for character or block special files (`rdev`) |
| 16 | 2 | Modification time, high word |
| 18 | 2 | Modification time, low word |
| 20 | 2 | Pathname byte count, including its terminating NUL |
| 22 | 2 | Body length, high word |
| 24 | 2 | Body length, low word |

Combine each pair as `high × 65536 + low`. Interpret time as seconds after the Unix epoch. GNU cpio and Libarchive both extract `0x80000000` as Unix time `2147483648` (2038-01-19 03:14:08 UTC) and `0xffffffff` as `4294967295` (2106-02-07 06:28:15 UTC). Both producers put `0x12345678` in real headers, and their wide-file fixtures encode `0x00010003` as `01 00 03 00` and `00 01 00 03`. [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5)

The manual and GNU writer document a maximum body of `2,147,483,647` bytes. Both readers listed a truncated `0x80000000` declaration as size `2,147,483,648` before failing for missing data. The signed limit describes the documented format and writer. The control does not establish how either reader handles a complete over-limit body. [GNU cpio manual](https://www.gnu.org/software/cpio/manual/cpio.pdf#page=13), [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5)

## Record boundaries

1. Read the pathname immediately after the fixed header. Its length is the declared byte count, including the final NUL. The pathname excludes that NUL. OfficeIMO also accepts extra terminal NUL bytes in ordinary names, as observed with GNU cpio and Libarchive. Padding still follows the declared pathname byte count. Published descriptions specify NUL termination and identify no universal character encoding. The positive fixtures use ASCII names. A legacy high-byte control produced different displayed names across the tested CLI environments.
2. If the declared pathname byte count is odd, skip exactly one alignment byte before the body.
3. Read exactly the declared body length. For an odd body length, skip one more alignment byte. Lengths exclude their alignment bytes. Both readers accepted values `b7` and `6b` in the name and body alignment slots and Libarchive returned the exact body `XYZ`.
4. Recognize the terminal record by its exact raw name `TRAILER!!!` followed by NUL, with declared pathname length `11`. SunOS documents a zero body. The mandatory name alignment slot makes that record 38 bytes long in canonical streams. Do not list it or pass it to extraction. Readers accept the complete stream without any additional blocking bytes. The two real GNU producers emitted zero padding after this record to the default 512-byte I/O boundary. Both readers stopped at the trailer even with nonzero bytes beyond it. [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5), [SunOS cpio(5)](https://www.typewritten.org/Manual/Sun/SunOS/4.1.1/man5/cpio.html), [SunOS cpio(1)](https://www.typewritten.org/Manual/Sun/SunOS/5.5/SPARC/man1/cpio.html)

For declared `nameLength` and `bodyLength`, the next header begins `26 + nameLength + (nameLength & 1) + bodyLength + (bodyLength & 1)` bytes after this header. A two-byte magic prefix alone does not establish that the remaining stream is valid. An implausible first record leaves the existing bounded prefix detection for RAR5 and opt-in 7z available. A malformed binary cpio archive still reports a cpio error when no other format identifies the input.

## Entry semantics

Match type using the mode masked with octal `0170000`. The real producer fixtures include both empty and nonempty regular records, a directory, two symbolic links and a hard-linked regular pair. The two independent extraction engines reproduced the same types, content, symbolic link targets and hard-link inode identity in both byte orders. [Libarchive cpio(5)](https://man.freebsd.org/cgi/man.cgi?query=cpio&sektion=5), [SunOS cpio(5)](https://www.typewritten.org/Manual/Sun/SunOS/4.1.1/man5/cpio.html)

| Mode type | Meaning | Body |
| --- | --- | --- |
| `0100000` | Regular file | Exactly the declared bytes. Zero makes an empty regular file. |
| `0040000` | Directory | Zero under the documented format. Directory link counts can exceed one without indicating a file hard link. |
| `0120000` | Symbolic link | The target pathname is the entire declared payload, without a terminating NUL in either producer fixture. The payload consumes normal body alignment. Expose link metadata without dereferencing it. |
| `0020000`, `0060000`, `0010000`, `0140000` | Character device, block device, FIFO, socket | Special object types. A managed reader can expose or reject these under its existing supported-entry policy. Device-node materialization lies outside the read contract. |

A binary cpio regular hard link has no pathname field for its target. With `nlink > 1`, the same archived `(dev, ino)` identifies other names for the inode. GNU wrote the full identical payload for each linked name. Both independent extractors produced data `41 00 42` at both paths and one inode. Controls with only the inode in common, or with `nlink = 1`, extracted as separate files. An archived entry can declare more links than are included in the archive, so a link count alone does not establish a missing member. Any implementation that exposes a later occurrence as a hard-link alias still needs to consume its declared on-wire payload and alignment.

For noncanonical related records, the readers disagree. GNU preserved the first payload when the second conflicted, even when the first body was empty. Libarchive instead selected a later nonempty body in both controls. Both preserved the first nonempty body when the later record was empty. This evidence supports canonical duplicate bodies. OfficeIMO keeps the existing cpio policy of taking the first nonempty body in a hard-link group, or the first record when all are empty. Keep a symbolic link target distinct from regular content and from hard-link grouping. Both readers shortened a synthetic embedded-NUL symbolic link target to its prefix. OfficeIMO rejects embedded NUL bytes in the target.

## Validation and resource boundaries

These are the managed-reader decisions for a single complete archive. The oracle results describe independent behavior where it differs.

| Input | Managed decision | GNU cpio 2.15 / Windows bsdtar 3.8.9 observations |
| --- | --- | --- |
| Short fixed header, pathname, pathname pad, payload or payload pad | Report truncation for that record. | Both fail. |
| Complete ordinary record followed by EOF | Report a missing trailer. | Both fail. |
| Terminal name complete, missing its alignment byte | Report truncation. | GNU fails. Libarchive returns success. |
| Nonzero name or body alignment byte | Skip the byte like any other alignment byte. | Both read the control. |
| Arbitrary bytes after a valid terminal record | Accept only zero transport padding. | Both read the control. |
| Trailer with positive length | Reject as an invalid trailer. | Both stop at it successfully. |
| Bad magic or changed header byte order | Reject the boundary without scanning past it. | GNU skips the bad magic with a diagnostic and reads reversed order with a warning. Libarchive fails. |
| Zero pathname length, missing NUL or interior NUL | Reject the malformed or empty name. | GNU can resynchronize after zero length or missing NUL. Libarchive returns success and reports `abZ` for the missing-NUL control. Both truncate the embedded-NUL name to `a`. |
| Nonzero directory body | Reject the invalid record. | Both list the directory with its claimed size and continue. |
| `0x80000000` body declaration or theoretically valid `0x7fffffff` declaration without a body | Enforce the documented size cap, the configured size cap and actual remaining input. | Both fail these short controls. Their diagnostics show an attempted read or skip of the declared size, including alignment where applicable. |

Process lengths and offsets in a checked wide type. Apply entry count, pathname, symbolic link, per-entry and total limits before allocation or I/O when their inputs are available. The wire pathname field caps one record name at 65,535 bytes including the NUL. The configured name limit may be smaller. A size field must never directly drive payload allocation. On seekable input, validate the padded end against the stream bounds before indexing it. On forward-only input, consume through bounded exact reads or skips and fail if the input ends early. Preserve the archive reader's existing cancellation, limits, and path and link safety policy through listing, data streams, and extraction.

Filename encoding beyond ASCII, complete bodies beyond the documented writer limit, very early PWB mode layout, HP `hpbin`, and noncanonical hard-link body precedence are outside the qualified interoperability scope. This evidence covers both real producer byte orders and controls bounded to a few kilobytes or less, aside from the two 65,539-byte wide members.
