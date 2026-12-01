# Legacy RAR fixture provenance

These archives contain original synthetic text and byte sequences. The reference producers and independent readers were operated as binaries. SHA256SUMS identifies the exact retained archive bytes.

- stored-290.rar came from the RAR 2.90 Linux producer in Store mode. The expected FULL.BIN has 105,600 bytes and SHA-256 3198d9143bc8deede4df4fd034d55db0dd6c6dc11fe96303b77c50250a536b66.
- dos/ contains a native RAR 2.50 DOS old-naming pair with no end records. Its second volume begins with a zero-packed-byte terminal part for A.BIN before B.BIN. Extracted A.BIN and B.BIN hashes are e11c7e74bc49bfba7de4e4334ce77ef45349d4acdb40c57b736cacdf99d4036a and e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d.
- border/ contains RAR 6.24 legacy Store volumes whose boundary occurs between complete members. The only successor signal is the first footer. Extracted A.BIN and B.BIN hashes are 34c1a80727ae15dffe7561e73507e4e006e6799867fbb66e273b6deeecee2588 and e08cffd7a015ccf0586157a37536c5aebad1a6696238aa4baac41dfd1cb9472d.
- split/ is a RAR 6.24 legacy Store set using new volume names. Its exact FULL.BIN matches the standalone expected payload.
- compressed-624.rar is RAR 6.24 legacy method 0x33. Its 114,688 source bytes have SHA-256 148542409a867b58b5764e7957ae693db6cb6a461ed6e1cee191cd650427f6b9. This fixture exercises passive inventory and unsupported reads.
- controls/ retains a damaged main header, a damaged standalone payload, and separately altered split-set volume number, continuation name, intermediate CRC, final CRC and whole-volume CRC. These split controls replace the corresponding unchanged split/ volume.
- bad-border-volume-crc.part2.rar flips the second border volume's represented data CRC and recomputes only its end-header CRC. unmarked-old-last.r00 uses the same native member bytes as the second border volume with the main and end headers expressed in the observed RAR 3.30 old-naming form and resealed with independent CRC-32. The second control retains no first-volume or ordinal marker.

RAR 7.23 and 7-Zip (z) 26.06 independently extracted matching stored originals from the first authored volumes. [RARLAB's legacy technical note](https://sources.debian.org/src/rar/2:4.0.b3-1/technote.txt/) describes the block envelope.
