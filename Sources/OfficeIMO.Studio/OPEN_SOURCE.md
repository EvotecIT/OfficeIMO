# Open-source notices

OfficeIMO Studio and the first-party OfficeIMO libraries are distributed under
the MIT License. The full copyright notice, permission grant, and disclaimer are
included in `OfficeIMO-MIT.txt` beside this file.

Source code: https://github.com/EvotecIT/OfficeIMO

The MIT license permits copying, modification, redistribution, and commercial
use subject to retaining its notice. Installing through an app store does not
change the license of the covered source code. Apple’s store and account terms
also apply to distribution through Apple’s services.

Third-party libraries and native components retain their own licenses. The
WebM/libvpx license and patent grant are included in `libvpx-LICENSE.txt` and
`libvpx-PATENTS.txt`. The embedded US English and German hyphenation pattern notices
are in `hyphenation-en-us-LICENSE.txt` and `hyphenation-de-1996-LICENSE.txt`.
`OfficeIMO.Core-THIRD-PARTY-NOTICES.md` records their provenance and the adapted
Bouncy Castle AES implementation. The embedded sRGB profile terms are in
`sRGB-LICENSE.txt`.
The embedded Adobe CJK character mappings use the BSD 3-Clause License. Their
license texts and pinned source provenance are in `AdobeCMaps/`, and
`OfficeIMO.Pdf-THIRD-PARTY-NOTICES.md` identifies their role in PDF text reading.
Studio for Windows includes the Tesseract text recognition engine and its English and
page-direction data from `tesseract-ocr/tessdata_fast` (both Apache License 2.0), and the
image libraries linked into the engine. The license texts are in `tesseract/licenses/`
(`tesseract.txt` holds the Apache License for the engine and the data). The exact library
versions and the data revision are in `tesseract/runtime.json`, in the installation folder.
Apple packages also include `THIRD_PARTY_NOTICES.txt` and
`runtime-package-inventory.json`, generated from the exact published dependency
graph and reviewed license texts. Packaging fails when a runtime package version
has no reviewed notice coverage. The native Apple targets carry these files in the engine notices resource bundle. The repository’s
[dependency inventory](https://officeimo.com/third-party/) identifies package
dependencies and upstream license information; it is not a substitute for the
notices required by the exact binaries in a distribution.

The software license does not grant rights to documents processed with the app,
third-party fonts or content, or the OfficeIMO and other product trademarks.
