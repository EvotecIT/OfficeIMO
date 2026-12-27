# Upgrading OfficeIMO

OfficeIMO and PSWriteOffice share version numbers, so the same steps apply to both.

## Which sections apply to you

Find the version you use now and apply every later section in order, oldest first. Each section lists only what changed since the one before it.

| You use | Apply, in order |
| --- | --- |
| 4.1 | [4.2](Docs/Migration/4.2/README.md) |
| 4.0 | [4.1](Docs/Migration/4.1/README.md), then [4.2](Docs/Migration/4.2/README.md) |
| 3.6 | [4.0](Docs/Migration/4.0/README.md), then [4.1](Docs/Migration/4.1/README.md), then [4.2](Docs/Migration/4.2/README.md) |
| 3.0 to 3.5 | The notes after your version in [3.5 and earlier](Docs/Migration/3.5-and-earlier.md), then [3.6](Docs/Migration/3.6.md), then [4.0](Docs/Migration/4.0/README.md), then [4.1](Docs/Migration/4.1/README.md), then [4.2](Docs/Migration/4.2/README.md) |
| 2.x | [2.x to 3.0](Docs/Migration/3.5-and-earlier.md#officeimo-2x-to-30) and the 3.x notes after it, then [3.6](Docs/Migration/3.6.md), then [4.0](Docs/Migration/4.0/README.md), then [4.1](Docs/Migration/4.1/README.md), then [4.2](Docs/Migration/4.2/README.md) |
| 1.x | [1.x to 2.0](Docs/Migration/3.5-and-earlier.md#officeimo-1x-to-20), then every section listed for 2.x |

On 3.6.0 or 3.6.1, also read the notes after the reference tables in [3.6](Docs/Migration/3.6.md); some of them came with later 3.6 releases.

The [upgrade page on officeimo.com](https://officeimo.com/upgrading/) shows the same changes for the version you pick, filtered by package and by kind of change, with links to the new APIs.

## Versions

- [4.2](Docs/Migration/4.2/README.md): archive file times, size limits and undeclared ZIP names.
- [4.1](Docs/Migration/4.1/README.md): one options class, setting or diagnostic type where the archive package had several, and JSON in its own package.
- [4.0](Docs/Migration/4.0/README.md): the Open XML SDK is gone from Word, Excel and PowerPoint, and the public API is cleaned up. One page per package.
- [3.6](Docs/Migration/3.6.md): the redesigned PowerShell and C# API, with complete reference tables.
- [3.5 and earlier](Docs/Migration/3.5-and-earlier.md): upgrade notes for 3.x releases up to 3.5, and for 1.x and 2.x.

The pages from 4.0 on are generated from `Build/ApiMap/<version>`; edit the JSON and run `./Build/ApiMap/New-MigrationGuide.ps1 -Version <version>`.
