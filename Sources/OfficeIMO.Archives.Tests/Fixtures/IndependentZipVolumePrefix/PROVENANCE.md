# ZIP volume and prefix test fixtures

The split sets and original prefix controls come from the independent replay in
[`Build/Archives/ZipVolumePrefix`](../../../../Build/Archives/ZipVolumePrefix/EVIDENCE.md).
Info-ZIP 3.0 produced the true split sets from synthetic data. 7-Zip 26.06
produced the five byte slices and independently verified the true split sets.
The replay moves the final split boundary to cut through the signed descriptor
in `descriptor-cross` or through a central header in
`central-record-cross-control`. The latter layout was rejected by the
independent readers.

`decoy-prefix.zip` uses the replay's 193-byte synthetic MZ-shaped prefix.
There is no runnable stub. `decoy-prefix-adjusted.zip` increases just the
classic end record's central offset and the sole central entry's local offset
by 193. `decoy-prefix-mixed.zip` adjusts only the former. Windows bsdtar 3.8.9
independently extracted the relative and adjusted variants as the same
6,642-byte member with SHA-256
`25534ec8163182716fd13aa5d729ec9caa21f6a9aff3e79b7adbde89f6d52a51`.
`zip64-prefix/adjusted.zip` retains the 193-byte synthetic prefix and a
native Deflate member with fixed ZIP64 tail records. See the [ZIP64 replay](../../../../Build/Archives/ZipVolumePrefix/ZIP64-PASSIVE-PREFIX.md)
for the independent reconstruction and direct reader outputs.

The tests use the independent member hashes and lengths from the native
replay. [`SHA256SUMS`](SHA256SUMS) pins the retained inputs.
