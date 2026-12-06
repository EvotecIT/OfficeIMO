# RAR5 AES-256 version-0 read profile

## Scope and evidence

This brief covers standalone, non-solid RAR5 with encrypted regular member data, with either public headers or encrypted headers. The members have known unpacked sizes. The independently qualified data modes are stored and RAR5 algorithm-version 0 method 3. The data envelope also covers exactly block-aligned and empty stored records. The qualified combinations use an archive encryption record with flags 1 when present, member encryption flags 3 with public headers or flags 1 with encrypted headers, and exactly one member integrity field (CRC-32 or BLAKE2sp). Volume continuation, solid history, encrypted service records, encrypted SFX, archives with unknown unpacked size, absent password checks, missing or simultaneous integrity fields, alternate flag combinations, other encrypted compression profiles, and versions other than encryption version 0 need separate evidence.

The archive structures and flags come from the RARLAB format note. CBC, HMAC, SHA-256 and PBKDF2 use their published algorithm definitions. RAR's continuation rounds, verifier folding, keyed checksum transformations, UTF-8 encoding and padding rules were established by comparing independent calculations with the observed native bytes. The research used no other implementation's source.

- [RARLAB format note](https://www.rarlab.com/technote.htm)
- [PBKDF2, RFC 8018 section 5.2](https://www.rfc-editor.org/rfc/rfc8018.html#section-5.2)
- [AES, FIPS 197](https://csrc.nist.gov/pubs/fips/197/final)
- [CBC, NIST SP 800-38A](https://csrc.nist.gov/pubs/sp/800/38/a/final)
- [BLAKE2 and BLAKE2sp](https://www.blake2.net/)

## Encryption records and physical layout

The RAR5 signature precedes the normal framing. The optional archive encryption record has type 4 and precedes the main header. Read and verify its ordinary little-endian header CRC before accessing its fields or deriving keys. In this profile common flags are zero. The type-specific fields are a variable-integer version 0, a variable-integer flag value 1, an octet exponent, a 16-byte salt, and a 12-byte password verifier.

After this record, each header starts with a clear 16-byte IV. CBC plaintext begins with the ordinary RAR5 header CRC-32 and header-size field. Decrypt the first block to obtain the size field, which may occupy up to 3 bytes. Calculate the complete logical length as the four CRC bytes, the encoded size field length, and the declared body length. The physical header is the IV and the ciphertext whose length is this logical length rounded up to a multiple of 16. Verify the header CRC over the logical size field and body. Alignment bytes lie outside the CRC and header body. Main, file, and end headers all use this rule. Each header starts a new CBC chain with its own IV and the archive header key derived from the type-4 salt.

In a file header's extra area, field type 1 contains the member's encryption record. After the ordinary extra-field length and type, its fields are a variable-integer version 0, variable-integer flags, one exponent octet, a 16-byte salt, a 16-byte IV, and the 12-byte verifier when flag 1 is set. The qualified native examples used flags 3 with public headers, and flags 1 when the headers were encrypted. Flag 2 controls the member integrity transformation. Interpret this flag from the member record. The member key comes from its own salt. Each member starts an independent CBC chain with this record's IV. The physical data span begins immediately after the physical file header. There is no separate IV prefix on file data. The ordinary header's data size is the number of ciphertext bytes in this span.

Use the existing checked framing and header budget before block allocation or reads. Validate that the complete IV and physically aligned header and payload spans are available. The next header begins after the full declared ciphertext span even when fewer bytes are needed to decode the member. For stored data the logical packed size is its known unpacked size. For compressed data the logical end is the end of the final byte-aligned compression block reached by the existing normal decoder. Enforce that the declared ciphertext size is the logical packed size rounded up to 16 for this managed profile. RARLAB 7.23 emitted this framing on all retained positives. It also tolerated one authored extra full padding block. Retaining exact packed completion is a deliberate stricter managed admission rule and this synthetic shape remains outside the profile.

Padding occupies 0–15 bytes under that rule. Its contents have no integrity significance. Native source archives included nonzero data padding. Changing only the 11 padding bytes in an authored fixture preserved byte-exact successful output. The 32-byte stored case uses 32 ciphertext bytes with no full padding block. An empty stored file may retain both its encryption record and a declared integrity check while having zero ciphertext bytes. Its password verifier still applies.

## Key derivation and password verifier

Use the caller's exact UTF-8 password bytes. Ordinary ASCII and one case containing accented Latin, CJK, and an astral scalar matched the native fixtures. A canonically equivalent NFD spelling failed the same native archive. Long passwords, embedded NUL, malformed Unicode, and other producer encodings await scoped qualification.

Set N = 2^exponent. For this single 32-byte derivation block, use HMAC-SHA256 with the password as its key.

1. U1 = HMAC(password, salt || 00 00 00 01). The suffix is the PBKDF2 block index encoded big endian.
2. Ui = HMAC(password, U(i−1)) for i > 1.
3. Tj = U1 XOR U2 XOR ... XOR Uj.
4. The AES-256 key is T(N). The member checksum key is T(N+16). The verifier seed is T(N+32).

The checksum and verifier use continued rounds of the **same first block**. No second PBKDF2 block is needed. The observer checked T(N) against Python's standard PBKDF2, searched continuation round counts 0–64 against the native proofs, and found unique matches at 16 and 32. RARLAB 7.23 accepted independently rekeyed fixtures with exponents 0, 7, and 16. Its producer used 15. It rejected the 255 control. The managed profile sets a hard maximum exponent of 16, which permits up to 65,536 base HMAC rounds before the 32 continuation rounds. This is a managed limit. The native upper threshold remains unqualified. Enforce the limit and a cumulative work budget before shifting or deriving keys and account for all work, including failed member checks and total selected entries. Use cancellation-aware bounded derivation and avoid repeating derivation for encrypted archive headers.

Fold the 32-byte verifier seed to 8 bytes by XORing bytes with the same position modulo eight. Append the first four bytes of SHA-256 of those eight bytes. Confirm the trailing digest before evaluating the password. Compare the eight verifier bytes without early exits. The verifier is an early consistency test, and complete header and data integrity checks still determine successful reads.

The native producer emitted a verifier in every encrypted record. A stale verifier digest inside a synthetically re-checksummed header was accepted by RARLAB 7.23, with exact data output. Treating a damaged verifier as corruption is a deliberate strict managed admission choice. A changed verifier with its digest and header CRC recomputed caused the native wrong-password status even with the original password. A structurally valid but mismatching verifier is therefore an authentication failure. If a valid verifier matched and subsequent header CBC or content integrity failed, report the corresponding corrupt data or unsupported profile, and avoid reclassifying the supplied credential as wrong.

## Member integrity

Compute ordinary CRC-32 with the existing RAR5 algorithm over the complete unpacked regular member. Serialize to four little-endian octets. When the member has flag 2 in its encryption record, apply HMAC-SHA256 with T(N+16) as key and the four ordinary CRC bytes as the message. Fold the 32-byte result by XORing bytes with the same position modulo four. Compare those four bytes to the declared CRC field.

For an ordinary BLAKE2sp field, compute its full 32-byte digest across the complete unpacked member. With member encryption flag 2, the expected field is the full HMAC-SHA256 of those 32 bytes, under T(N+16). A flag-2-clear record uses the ordinary bytes directly for whichever checks it declares. The header-encrypted CRC and BLAKE2sp cases verified both ordinary checks. The public-header encrypted cases verified both transformations. The 513-byte BLAKE2sp input covers all eight 64-byte stripes and one additional byte.

The CRC transform checks only a 32-bit value. CBC and these format checks are not a general authenticated-encryption envelope. Verified extraction still requires complete member decode, exact logical length, packed completion, each declared available check, and canonical staging before exposure. Keep irrelevant padding out of member checksum computation.

## Inventory and error behavior

| Input | Native observation | Suggested managed result |
| --- | --- | --- |
| Public headers with encrypted data and no password | Detailed list succeeds with member names and encrypted flags. Test fails. | Inventory is available with password-required member diagnostics. Operations selecting those members require a password. |
| Encrypted headers and no password | Detailed list and test exit 11. No member names are listed. | The archive requires a password before offering any member inventory. |
| Wrong password | Test exits 11 for both archive forms. | Password verification failure. |
| Empty encrypted stored member and no password | A test selecting only this member exits 11. | Require its password even when there are zero ciphertext bytes. |
| Well-formed verifier with false check bytes | Native exit 11. | Credential verification failure. |
| Broken member ciphertext or damaged encrypted-main-header IV | Native exit 3. | Corruption after well-formed admission. |
| Truncated member ciphertext | Native exit 3 and detects unexpected end. | Reject truncated ciphertext before exposure. |
| Exponent 255 | Native reports an unknown encryption method, exit 2. | Stop before any expensive key derivation and report the unsupported or limited KDF. |

## Fixture and replay map

Frozen native archives and synthetic inputs are in `Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption`. See digest-manifest.json for exact unmodified corpus SHA-256s, observations.json for independent wire geometry and exact selected bytes, and controls.json for negative and amended native cases. All payloads and displayed passwords are synthetic. RARLAB 7.23 x64 produced ten archives. Its UnRAR binary returned exact bytes for eighteen selected members. 7-Zip 26.06 independently returned exact bytes for fourteen passworded member selections. Nineteen native controls record the credential, extent, corruption, and bounded-exponent outcomes above.

The source corpus is generated by bake.py. observe.py checks the envelope, derivation and checksums from independent operations and compares payloads to the pinned UnRAR outputs. controls.py builds small fixed-shape mutations from the synthetic fixtures and compares outcomes from native executable readers. replay.py confirms the frozen artifact hashes and compares newly produced normalized observations. Replay requires all eight encrypted archives to have different byte hashes when regenerated with fresh native salts and IVs. It reports byte changes in the two clear controls separately. The frozen corpus was generated on WSL DrvFS, which reported Unix mode 0777 despite the fixture generator requesting 0644. The restrictive-umask replay on WSL's native Linux filesystem retained the requested 0644 mode. The clear controls differ in the archived Unix attributes and their covering header CRCs. The normalized comparison retains wire spans, decisions, visible names, statuses, and payload hashes while omitting permission bits, unused alignment bytes, and vendor diagnostic prose.

The executable tools are research dependencies only. The official [RARLAB Linux x64 7.23 distribution](https://www.rarlab.com/rar/rarlinux-x64-723.tar.gz) had SHA-256 759b4b6aa0d9f77131882162951193f3a0e54bf60e1d8dc4255aa308accab588. The rar and unrar binary hashes are pinned in bake.py. The independent 7zz binary hash is pinned in controls.py. The observer ran with Python 3.12.3 and OpenSSL 3.0.13.

From this directory under WSL, with the original native binaries in rar/ and the pinned 7zz available, rerun with:

    python3 replay.py ../../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentRar5Encryption /absolute/path/to/new/scratch /absolute/path/to/7zz

The replay expects an absent output directory. Review the brief and independently reproduce the evidence before assigning decoder implementation.
