# Independent RAR5 AES fixtures

RARLAB RAR 7.23 Linux x64 produced the ten native archives. The five
original binary payloads are explicit expected bytes. UnRAR 7.23 returned the
exact bytes for 18 selected members and 7-Zip 26.06 independently returned
the exact bytes for 14 passworded selections. The authored controls change
individual encryption or framing fields in those synthetic archives. The
[wire brief](../../../../Build/Archives/Rar5Encryption/RAR5-AES-WIRE.md) defines
the qualified profile and records the deliberate stricter treatment of stale
verifier digests and excess ciphertext.

The fixture password is `Archive-fixture-2026`. The `*-utf8-password`
archives and the `control-data-*` variants use the exact UTF-8 password
`Zażółć-鍵-🙂`. The `control-header-damaged-iv` variant retains the ordinary
fixture password. The synthetic credentials are public test values.

| Evidence | Contents |
| --- | --- |
| [Native and plaintext digests](digest-manifest.json) | SHA-256 for the ten original native archives and five plaintext payloads |
| [Wire observations](observations.json) | Observed header and payload extents, encryption parameters, and independent plaintext hashes |
| [Authored controls and oracle results](controls.json) | SHA-256 for eleven authored controls, raw native decisions, and independent 7-Zip outcomes |
| [Qualified replay](../../../../Build/Archives/Rar5Encryption/replay-bookkeeping-fresh.json) | Results from regenerating all eight encrypted archives with fresh random salts and IVs and verifying all 26 frozen digests |

## Replay

Under Linux, copy the four Python files from
[Build/Archives/Rar5Encryption](../../../../Build/Archives/Rar5Encryption)
to a private scratch directory. Extract the pinned RARLAB distribution
there so that `rar/rar` and `rar/unrar` are beside the scripts. Use the
pinned 7-Zip executable identified by `controls.py`. Set the three paths
below to the script directory, the repository fixture directory, and the
pinned 7-Zip executable, respectively.

```bash
umask 077
python3 "$replay_dir/replay.py" "$frozen_corpus" "$replay_dir/new-corpus" "$seven_zip"
```

The output directory must be absent. Replay checks all frozen fixture
hashes and compares normalized wire and native outcomes with the fresh
corpus. It records clear-control changes separately from the eight encrypted
archives. Native tools are used only for the fixture replay.
