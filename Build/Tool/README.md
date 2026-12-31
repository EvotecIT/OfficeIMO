# Standalone CLI archives

Use the shared PowerForge publisher to build self-contained CLI archives without requiring users to install .NET:

```sh
powerforge dotnet publish --config Build/Tool/powerforge.dotnetpublish.json --validate --rid osx-arm64
powerforge dotnet publish --config Build/Tool/powerforge.dotnetpublish.json --rid osx-arm64
```

Select the target runtime explicitly. The configuration defines Windows, Linux and macOS x64/Arm64 archive candidates under `Artifacts/Tool`. It uses the existing CLI project and command contract. Test the extracted executable on each target platform before distributing it; a successful cross-publish does not establish native runtime compatibility. This configuration does not sign, notarize or publish a release. 
## Native programs in a release

Releases carry smaller, faster native programs for Windows and Linux, built with `powerforge.native.json`: the program itself, the license texts of everything inside it and a CycloneDX component list. The Windows ones are signed.

- `Publish-NativeTool.ps1 -Tag OfficeIMO-v<version>` builds, signs and attaches the Windows programs and starts the workflow that adds the Linux ones. `Build-Release.ps1` runs it.
- `Publish-NativeTool.ps1 -SkipSigning -Runtime win-x64` builds and tries an unsigned archive of this checkout.
- `Test-NativeTool.ps1 -Archive <file>` unpacks an archive and converts documents with it.
- `Tool.Licenses.props` lists the notices of data that OfficeIMO projects embed. `Build/validate_third_party_notices.py` fails when one is missing.

## Provenance verifiers

For provenance verification, users supply their own trust material, and a trusted c2patool executable only to use it instead of the built-in verifier. See the [provenance support matrix](../../Docs/officeimo.provenance-support-matrix.md#configure-a-verifier) for setup and limitations. OfficeIMO source is MIT-licensed; preserve the licenses of packaged dependencies when distributing archives.
