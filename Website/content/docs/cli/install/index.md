---
title: "Install and Pin the OfficeIMO CLI"
description: "Install officeimo as a global .NET tool or pin it per repository with a tool manifest, so scripts and CI jobs run the same version."
layout: docs
---

`OfficeIMO.Tool` is a .NET tool on NuGet. Installing it needs the .NET 10 SDK or later, and running it needs the .NET 10 runtime: the .NET 10 SDK includes it, and a later SDK needs it installed alongside. Microsoft Office is not required. The command it installs is `officeimo`.

The SDK downloads a build compiled ahead of time for Windows, Linux (glibc and musl) and macOS on x64 and Arm64, so the first command spends much less time in the JIT compiler. A platform with no compatible build gets a portable one. The .NET 8 and 9 SDKs can't install this package; `OfficeIMO.Tool` 3.6.2 was the last version they install.

## Install globally

Use a global installation when `officeimo` should be available from any directory on your machine:

```shell
dotnet tool install --global OfficeIMO.Tool
officeimo --version
officeimo help
```

Update or remove it with the standard .NET tool commands:

```shell
dotnet tool update --global OfficeIMO.Tool
dotnet tool uninstall --global OfficeIMO.Tool
```

Add `--version` and a version number to install one exact release. A build agent that should not change its global tools can install into a folder instead and run the tool from there:

```shell
dotnet tool install OfficeIMO.Tool --tool-path .tools
.tools/officeimo --version
```

## Pin it to a repository

For scripts and CI, I recommend a local tool manifest. The manifest records the exact package version, so every clone and build agent runs the same `officeimo`:

```shell
dotnet new tool-manifest
dotnet tool install OfficeIMO.Tool
```

Commit the manifest, `dotnet-tools.json` at the repository root. On a fresh clone or build agent, restore the pinned version and run it through the SDK:

```shell
dotnet tool restore
dotnet tool run officeimo --version
dotnet officeimo help
```

`dotnet officeimo` is the SDK shorthand for `dotnet tool run officeimo`. Move the pin forward deliberately with `dotnet tool update OfficeIMO.Tool`, and commit the changed manifest with the scripts that depend on it.

A GitHub Actions step looks like this:

```yaml
- uses: actions/setup-dotnet@v4
  with:
    dotnet-version: '10.0.x'
- run: dotnet tool restore
- run: dotnet officeimo convert docs/report.docx artifacts/report.pdf
```

## Install without .NET

[Releases on GitHub](https://github.com/EvotecIT/OfficeIMO/releases) after 4.1.0 also carry the command line as a native program for Windows and Linux on x64 and Arm64. It needs no .NET installation and starts faster than the NuGet tool, which matters most for scripts that start it once per document. Download the archive for your platform, unpack it into a folder of its own and put that folder on your `PATH`:

```shell
unzip officeimo-<version>-linux-x64.zip -d officeimo
./officeimo/officeimo --version
```

Compare the download with `officeimo-<version>-SHA256SUMS.txt`. The Windows programs are signed by Evotec. For the Linux ones, `gh attestation verify <archive> --repo EvotecIT/OfficeIMO` shows where they were built. Each archive also holds the licenses and a CycloneDX list of its components.

- The Linux builds need glibc 2.35 or later and the ICU libraries (`libicu`). Use the NuGet tool on Alpine and other musl systems, and on macOS.
- `--ocr-provider-assembly` loads a .NET assembly, which a native program can't do. Use the NuGet tool for it. All other commands are the same.

## Check what your version supports

The commands print their contracts from the installed version, which is the source to trust when scripts move between versions:

```shell
officeimo --version
officeimo convert --help
officeimo reader capabilities --format json
officeimo html capabilities --format json
officeimo provenance capabilities
officeimo help --format json
```

`officeimo convert --help` ends with the list of conversion routes the installed tool runs. `officeimo help --format json` describes every command, option and exit code as JSON. `reader capabilities` lists the extraction handlers and their extensions.

## Optional components

The tool does not include an OCR engine or model. OCR commands load a provider assembly you supply with `--ocr-provider-assembly`; see [PDF workflows](/docs/cli/pdf/#searchable-scans-with-ocr). Invoice standards validation needs pinned rule artifacts and a Saxon runner you provide; see [Invoices](/docs/cli/invoices/#standards-validation). Printing on macOS and Linux uses the system CUPS tools.

## Next steps

- [Convert documents](/docs/cli/convert/)
- [Scripting and CI](/docs/cli/scripting-and-ci/)
- [MCP and agents](/docs/cli/mcp-and-agents/)
