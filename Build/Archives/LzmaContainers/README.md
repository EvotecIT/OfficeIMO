# ZIP LZMA and LZMA-alone wire evidence

The [retained fixtures](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentLzmaContainers) contain an original 6,126-byte signal, empty streams, native archives and targeted framing mutations. The [fixture manifest](fixtures.sha256) has SHA-256 `95e887f31132c00ed5f127d9aa47677478f4c6a2a677c1964737087c7ce59e89`. The [oracle results](oracle.json) include executable hashes, ZIP wire fields and the observed status and output for each reader. The standard test suite exercises these bytes without native tools.

## Wire and reader policy

ZIP method 14 starts with two informational LZMA SDK version bytes and a little-endian 16-bit property length. The supported envelope has five property bytes followed by raw LZMA1. The central size bounds this entire envelope. General-purpose bit 1 requires an end marker when set and forbids it when clear. The decoded length, logical consumption of the compressed extent, zero final range code and ZIP CRC-32 must all agree. The producer version need not match a known SDK release. Native examples use ZIP version-needed 63.
[PKWARE APPNOTE §§4.4.3–4.4.5 and 5.8](https://pkware.cachefly.net/webdocs/casestudies/APPNOTE.TXT)

The unencrypted ZIP profile supports classic and ZIP64 local and central sizes plus signed and unsigned data descriptors. The descriptor must end at the next physical local header or central directory, and its CRC and sizes must agree with the central record. Declared ZIP64 sizes require 64-bit descriptor sizes. ZIP64 used only for the local-header offset accepts either width with an exact record boundary. The fixtures use small represented sizes and offsets.

LZMA-alone places the same five properties before a little-endian 64-bit decoded size. All bits set means unknown size and requires an end marker. Every other value gives an exact size, including zero, and permits an end marker at that size. The range initializer starts with a zero byte and a four-byte code below 0xffffffff. Both forms require a zero final code and exact packed consumption, even for empty output. A standalone stream carries no checksum or authenticated fields. The reader accepts one stream and rejects trailing bytes and concatenation.
[XZ Utils LZMA-alone format](https://github.com/tukaani-project/xz/blob/v5.4.5/doc/lzma-file-format.txt) · [LZMA SDK](https://www.7-zip.org/sdk.html)

The first property byte can range from 0 through 224. The following unsigned 32-bit dictionary is rounded up to 4 KiB when smaller. The managed reader permits other dictionary geometries within `MaxWindowBytes` and the managed ceiling of 512 MiB. It charges model initialization, input, decoding and history work under the configured budgets. The retained files exercise a declared dictionary of zero, 6,145 bytes and the largest defined model byte, 224.

## Native observations

| Reader | Observed boundary |
| --- | --- |
| 7-Zip and CPython ZIP | Both recover the native outputs, signed descriptor and both ZIP64 layouts. 7-Zip fails both bit-1 mismatch controls and the nonzero final-code control after emitting all the original bytes. CPython accepts those cases. |
| 7-Zip and XZ standalone | Both fail a trailing byte. XZ also fails concatenation. 7-Zip emits both streams in the concatenated case. |
| CPython `FORMAT_ALONE` | Decodes the zero and 6,145-byte dictionary specimens. 7-Zip and XZ reject those specimens at recognition. CPython can return the complete original bytes without reaching EOF after the final-code mutation. |
| Property byte 224 | 7-Zip produces and decodes the ZIP specimen and decodes the standalone specimen. XZ and CPython reject their unsupported literal context and position combination. |
| Path suffix | 7-Zip recognizes uppercase `.LZMA` and removes the last suffix from the emitted name. XZ's on-disk decompression skips uppercase `.LZMA`. OfficeIMO selects the format case-insensitively and treats decoded TAR bytes as a single file. |

## Descriptor replay

[Descriptor evidence](descriptor-oracle.json) records the exact archive and plaintext hashes, tool identities and native extraction results for the [retained descriptor fixtures](../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentLzmaContainers/Descriptors). Run the supplemental replay with the recorded 7-Zip and Windows bsdtar executables. The compressed LZMA members come from the retained native ZIP files. The script rebuilds their descriptor and ZIP metadata envelopes.

```sh
python3 Build/Archives/LzmaContainers/replay_descriptors.py --7zz "$seven_zip" --bsdtar "$bsd_tar"
```

All positive layouts return the original content with CPython, Windows bsdtar and 7-Zip. 7-Zip returns exit 2 after emitting the exact bytes for the classic unsigned sample without an end marker. The width and CRC controls record the reference readers' recovered output. OfficeIMO requires the descriptor metadata to agree before returning member bytes.

## Replay

Run on Linux x64 using 7-Zip 26.06, XZ Utils 5.4.5 and CPython 3.12.3 with the exact identities in [oracle.json](oracle.json). Run these commands from the repository root with `seven_zip` set to the absolute path of the executable.

```sh
python3 -B Build/Archives/LzmaContainers/replay.py --7zz "$seven_zip" &&
    (cd Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentLzmaContainers &&
        sha256sum --check ../../../Build/Archives/LzmaContainers/fixtures.sha256)
```

The replay regenerates the specimens in private temporary storage and compares 53 fixture hashes, 52 complete oracle results and four path suffix observations. It uses public tool interfaces and independently serialized wrapper fields. The fixture corpus contains no tool binaries.
