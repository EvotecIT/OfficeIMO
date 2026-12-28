# 7z files with Zstandard members

`bsdtar 3.8.9` (libarchive 3.8.9, libzstd 1.5.7), the `tar.exe` of Windows, wrote both files:

    tar.exe -cf solid.7z --format 7zip --options 7zip:compression=zstd numbers.txt noise.bin
    tar.exe -cf branch.7z --format 7zip --options 7zip:compression=zstd calls.exe

`SevenZipZstandardTests` generates the same contents as `numbers.txt`, `noise.bin` and `calls.exe`.

libarchive doesn't combine Zstandard with a branch filter. For `branch.7z` it compressed the output of the x86 filter of
liblzma for `calls.exe`, and the header was then changed to name the 7z x86 filter after the Zstandard coder, with the
checksum of the original bytes.

For `encrypted.7z`, OpenSSL encrypted a skippable frame and the compressed stream of `solid.7z` with AES-256-CBC, and a plain header names the
7z AES coder before the Zstandard coder. The key is the password `secret` in UTF-16, without key derivation.

- `solid.7z`: SHA-256 `c9606ff154c3cee44a4a5851ec2e87665fbdc45b0967ca1aa897ff47ab8b6a78`
- `branch.7z`: SHA-256 `39c9274d3b62a4b43844b5dce07342b8c26facfa0d5b681f511e9d8d0fc80635`
- `encrypted.7z`: SHA-256 `1d23b2842c787c4c21ec29ea571e924c47b59c1280f90c30a49f8c05bbf167b7`
