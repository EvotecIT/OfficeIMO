# OfficeIMO.Comic

Read CBZ, CBT, CB7 and CBR comics as sequences of numbered page images.
CBR supports RAR5 comics, including [supported solid groups and ordered volume sets](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#rar5-reading).
It also supports [single-volume legacy RAR with stored or version-29 LZ pages](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#legacy-rar-reading).
An optional `ComicInfo.xml`
provides the title, contributors, cover and page bookmarks.
A comic named `.cbr` can also contain ZIP or 7z data.

Install the package from NuGet.

```sh
dotnet add package OfficeIMO.Comic
```

```csharp
using OfficeIMO.Comic;
using OfficeIMO.Epub;

ComicDocument comic = ComicDocument.Load("comic.cbt");
EpubPublication epub = comic.ToEpub(new EpubConversionOptions {
    OnReport = report => Console.WriteLine($"{report.Diagnostics.Count} diagnostics")
});
epub.Save("comic.epub");
```

The EPUB retains the page dimensions in a fixed-layout spine. The report's
diagnostics list skipped pages or metadata. `ComicLoadOptions` sets the source
name, input limit and password.

`OfficeIMO.Reader.All` exposes the pages and images. Workflows and the CLI can
convert the comic to EPUB, PDF, HTML or Markdown. Exporting CBT, CB7 or supported CBR
to CBZ retains the image bytes, paths, numeric page order and valid root `ComicInfo.xml`.

```sh
officeimo convert comic.cb7 comic.pdf
officeimo convert comic.cbr comic.epub
officeimo convert comic.cbt comic.cbz
```

In .NET, load the comic and call `SaveAsCbz`:

```csharp
using var comic = ComicDocument.Load("comic.cbt");
OfficeConversionReport report = comic.SaveAsCbz("comic.cbz");
```

The report identifies omitted files, including files whose names start with `.` and files
under `__MACOSX/`. Set `LossPolicy = OfficeLossPolicy.Fail` on the options to reject reported omissions before writing.

Single-archive document loads read up to 128 MiB of compressed input. Set a smaller budget with `ComicLoadOptions.MaxInputBytes`.
The conversion route (`MaxInputBytes` and `MaxOutputBytes` on `OfficeConversionOptions`) stages CBT, CB7 and RAR-backed CBR
on disk and validates one image at a time; the CLI uses it.

For split RAR5 comics, pass the caller-owned streams in volume order to
`ComicDocument.LoadRar5Volumes`, then convert it to EPUB or save it as CBZ.

```sh
officeimo convert collection.cbt collection.cbz --max-input-bytes 220200960 --max-output-bytes 220200960 --require-no-loss
```

[Supported features and limits](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Comic/SUPPORT.md)
