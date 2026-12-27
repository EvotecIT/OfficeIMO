---
title: "OfficeIMO.Archives vs SharpCompress, SharpZipLib"
description: "Compare OfficeIMO.Archives with SharpCompress, SharpZipLib and System.IO.Compression by format, streaming and safety, and map your existing calls."
meta.eyebrow: ".NET archive library comparison"
meta.outcome: "Choose an archive library by format, streaming and safety, then move call by call"
meta.primary_label: "Read the archives guide"
meta.primary_url: "/docs/archives/"
---

SharpCompress and SharpZipLib have been the usual choices for archives in .NET for many years. OfficeIMO.Archives covers more containers, checks each file before handing it over, and extracts with limits and path checks already on. The other two have a much longer record in production, and SharpCompress reads more formats as they arrive. OfficeIMO does that for plain TAR and, on request, ZIP, and stores the rest first.

The facts here were checked on 27 December 2026 against SharpCompress 0.50.12, SharpZipLib 1.4.2 and the [.NET guidance for ZIP and TAR](https://learn.microsoft.com/en-us/dotnet/standard/io/zip-tar-best-practices). The sources are the [SharpCompress format list](https://github.com/adamhathcock/sharpcompress/blob/0.50.12/docs/FORMATS.md), its [usage guide](https://github.com/adamhathcock/sharpcompress/blob/0.50.12/docs/USAGE.md) and the [SharpZipLib repository](https://github.com/icsharpcode/SharpZipLib). All three libraries are managed code under the MIT license.

## Choose System.IO.Compression when

- you read and write ordinary ZIP files with Deflate, or a single gzip or Brotli stream;
- you pack or unpack TAR files with `System.Formats.Tar` on .NET 7 or later;
- the archives come from your own code or build, so one call to `ZipFile.ExtractToDirectory` is enough.

It is part of .NET and needs no package. .NET 11 also [adds ZIP passwords and Zstandard](https://learn.microsoft.com/en-us/dotnet/core/whats-new/dotnet-11/libraries). For files from other people, Microsoft's guidance asks you to add your own size, count and path checks.

## Choose SharpCompress when

- a RAR or a compressed TAR arrives over the network and has to be processed entry by entry without storing it first. `ReaderFactory` does that. `ArchiveReader.Enumerate` does it only for plain TAR, and for ZIP with `ReadZipForward`;
- you write a lot of Zstandard data and speed matters most. In [our measurements](https://github.com/EvotecIT/OfficeIMO/blob/master/Build/Archives/Evidence/archive-codecs-net10.md#zstandard-writes), the ZstdSharp encoder that SharpCompress builds on took about two thirds of OfficeIMO's time on a 4 MiB sheet;
- you need ARC, ARJ or ACE files, or a codec you plug in yourself;
- you want the library most .NET projects already use. It had more than 430 million NuGet downloads on the date above, and OfficeIMO.Archives is new.

## Choose SharpZipLib when

- existing code already uses it for ZIP, TAR, gzip or bzip2 and works well;
- you want a small API that has barely changed in years. Version 1.4.2 is from January 2023, and the package had more than 610 million downloads;
- forward-only ZIP reading with `ZipInputStream` is central to the design.

## Choose OfficeIMO.Archives when

- archives come from customers, email or the web, and input size, expanded size, file count, paths and links need limits without extra code;
- one API should cover ZIP, 7z, RAR, TAR, CAB, MSI, ISO, WIM, RPM and Debian packages;
- password-protected files use different methods, such as LZMA in an AES-encrypted ZIP;
- you create encrypted 7z files, solid 7z files, split archives, or the same bytes for the same input every time;
- a damaged archive should be reported precisely, and optionally [repaired into a new one](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/README.md#recover-members-from-a-damaged-archive).

## Compare the formats

"Read" and "write" refer to the archive APIs of each library. OfficeIMO's details and limits are in its [support matrix](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md), which starts with the [known gaps](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.Archives/SUPPORT.md#known-gaps).

| Format | OfficeIMO.Archives | SharpCompress 0.50.12 | SharpZipLib 1.4.2 |
| --- | --- | --- | --- |
| ZIP with Stored, Deflate, bzip2 | Read, write | Read, write | Read, write |
| ZIP with Zstandard | Read, write | Read, write | No |
| ZIP with XZ | Read, write | Read | No |
| ZIP with LZMA, PPMd | Read | Read, write | No |
| ZIP with Deflate64, Shrink, Reduce, Implode | Read | Read | No |
| Password-protected ZIP | Read with every method above, write AES-256 or ZipCrypto | Read, except LZMA and XZ | Read, write |
| 7z | Read, write; solid and AES-256 too | Read; write LZMA and LZMA2, not solid | No |
| RAR 4 and RAR 5 | Read, including solid, split and encrypted | Read, including solid, split and encrypted | No |
| TAR | Read, write | Read, write | Read, write |
| TAR with gzip, bzip2, lzip | Read, write | Read, write | gzip and bzip2 through its streams |
| TAR with Zstandard, xz | Read, write | Read | No |
| TAR with LZ4, Brotli | Read, write | Not listed | No |
| CAB, ISO 9660, cpio, ar | Read, write | Not listed | No |
| MSI, WIM, XAR, RPM, Debian packages | Read | Not listed | No |
| ARC, ARJ, ACE | No | Read | No |

The libraries also differ in what happens while reading:

| Behavior | OfficeIMO.Archives | SharpCompress | SharpZipLib |
| --- | --- | --- | --- |
| ZIP from a stream that cannot seek | Stored privately first, within `MaxInputBytes`, or read as it arrives with `ReadZipForward` and compared with the directory at the end | Read as it arrives | Read as it arrives |
| When ZIP checksums are checked | Before you get the first byte of a file. With `ReadZipForward` too, but the list of files at the end is compared only when the loop finishes | When extracting to a folder. Reading a damaged file with `OpenEntryStream` raised no error in our check | `ZipInputStream` checks as you read. With `ZipFile` and `FastZip`, call `TestArchive(true)` first |
| Limits on expanded size and file count | On by default, set per call | Dictionary limits for the whole process; output limits are up to you | Up to you |
| Extracting into a folder that has files | Refused unless you choose `Skip`, `Overwrite` or `OverwriteIfNewer` | `Overwrite` option | `FastZip.Overwrite` option |
| Failed extraction | Leaves no partly written folder by default | Files written so far stay | Files written so far stay |

Checking a file first costs memory or temporary disk space for large members. If you only stream trusted data from one place to another, that is work you may not need. It shows most with thousands of very small files in a ZIP: reading them one by one takes longer than with `System.IO.Compression` or SharpZipLib.

## Move from SharpCompress

| Task | SharpCompress | OfficeIMO.Archives |
| --- | --- | --- |
| Find out what a file is | `ArchiveFactory.IsArchive(path, out var type)` | `ArchiveReader.Detect(stream)` |
| Open any archive | `ArchiveFactory.OpenArchive(path)` | `ArchiveReader.Open(path)` |
| Open with a password | `new ReaderOptions { Password = "..." }` | `new ArchiveReaderOptions { Password = "..." }` |
| List files | `archive.Entries`, `entry.Key`, `entry.Size` | `reader.Entries`, `entry.Path`, `entry.Length` |
| Read one file | `entry.OpenEntryStream()` | `reader.OpenRead(path)` or `reader.OpenRead(entry.Ordinal)` |
| Extract everything | `archive.WriteToDirectory(folder)`, the folder must exist | `ArchiveReader.Extract(path, folder)`, the folder is created |
| Solid RAR or 7z in one pass | `archive.ExtractAllEntries()` | `ArchiveReader.Extract` or `reader.ReadFiles()` |
| Go through a stream | `ReaderFactory.OpenReader(stream)`, `MoveToNextEntry()` | `ArchiveReader.Enumerate(stream)`, for ZIP with `ReadZipForward = true` |
| Split archives | `ArchiveFactory.OpenArchive(parts)` | `ArchiveReader.Open(paths)` |
| Write an archive | `WriterFactory.OpenWriter(stream, type, options)` | `ArchiveWriter.Create(path, format)` |
| Pack a folder | `writer.WriteAll(folder, "*", SearchOption.AllDirectories)` | `ArchiveWriter.CreateFromDirectory(folder, path)` |
| Change a ZIP | `ZipArchive.OpenArchive(path)`, `AddEntry`, `SaveTo` | `ArchiveEditor.Update(path, edits => ...)` |
| Compress one stream | `new GZipStream(target, CompressionMode.Compress)` | `ArchiveCodec.Compress(source, target, ArchiveCompression.GZip)` |

## Move from SharpZipLib

| Task | SharpZipLib | OfficeIMO.Archives |
| --- | --- | --- |
| Pack a folder | `new FastZip().CreateZip(path, folder, true, null)` | `ArchiveWriter.CreateFromDirectory(folder, path)` |
| Unpack a ZIP | `new FastZip().ExtractZip(path, folder, null)` | `ArchiveReader.Extract(path, folder)` |
| Find one file | `zip.GetEntry(name)` | `reader.FindEntry(path)` |
| Read one file | `zip.GetInputStream(entry)` | `reader.OpenRead(path)` |
| Test an archive | `zip.TestArchive(true)` | `reader.Verify()` |
| Go through a stream | `new ZipInputStream(stream)`, `GetNextEntry()` | `ArchiveReader.Enumerate(stream)` with `ReadZipForward = true` |
| Open with a password | `zip.Password = "..."` | `new ArchiveReaderOptions { Password = "..." }` |
| Write entries | `new ZipOutputStream(stream)`, `PutNextEntry` | `ArchiveWriter.Create(path, ArchiveFormat.Zip)`, `Add` |
| Write with AES | `entry.AESKeySize = 256`, `zipStream.Password` | `new ZipArchiveWriterOptions { Password = "..." }` |
| Change a ZIP | `BeginUpdate()`, `Add`, `Delete`, `CommitUpdate()` | `ArchiveEditor.Update(path, edits => ...)` |
| Unpack a TAR | `TarArchive.CreateInputTarArchive(stream, encoding)`, `ExtractContents(folder)` | `ArchiveReader.Extract(path, folder)` |
| Compress one stream | `GZip.Compress(source, target, true)`, `BZip2.Compress(source, target, true, 9)` | `ArchiveCodec.Compress(source, target, ArchiveCompression.BZip2)` |

## The same tasks in OfficeIMO

### Extract an upload

Extraction detects the format, so the same call handles ZIP, 7z, RAR and the rest. `AllowedFormats` narrows that down for uploads.

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

try {
    ArchiveExtractionResult result = ArchiveReader.Extract("upload.zip", "upload", new ArchiveExtractionOptions {
        AllowedFormats = new[] { ArchiveFormat.Zip, ArchiveFormat.SevenZip },
        Password = "correct horse",
        MaxInputBytes = 100L * 1024 * 1024,
        MaxExpandedBytes = 500L * 1024 * 1024
    });
    Console.WriteLine($"{result.Files.Count} files extracted");
} catch (OfficePasswordException error) {
    Console.WriteLine($"Password: {error.Reason}");
} catch (OfficeLimitExceededException error) {
    Console.WriteLine($"Too large: {error.LimitName}");
}
```

For your own backups, call `UseTrustedInputLimits()` on the options to lift the size and count limits.

### List and read files

```csharp
using OfficeIMO.Archives;

using ArchiveReader reader = ArchiveReader.Open("backup.rar");
foreach (ArchiveEntry entry in reader.Entries.Where(entry => !entry.IsDirectory)) {
    Console.WriteLine($"{entry.Path}: {entry.Length} bytes");
}

using Stream settings = reader.OpenRead("config/settings.json");
using var text = new StreamReader(settings);
Console.WriteLine(text.ReadToEnd());
```

### Go through a stream once

```csharp
using OfficeIMO.Archives;

using Stream input = File.OpenRead("logs.tar");
foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(input)) {
    if (item.Entry.IsDirectory) continue;
    using Stream content = item.OpenRead();
    Console.WriteLine($"{item.Entry.Path}: {content.Length} bytes");
}
```

For a ZIP, `ReadZipForward` avoids storing the whole archive first. Its list of files is at the end, so nothing is confirmed until the loop finishes without an exception. Keep what you wrote apart until then. It refuses ZIP files that give a size only after the content, unless that content is unencrypted Deflate. Some programs write encrypted or stored files that way. If you must accept those, leave `ReadZipForward` off from the start, because a network stream can't be read twice.

```csharp
using OfficeIMO.Archives;

using Stream input = File.OpenRead("upload.zip");
foreach (ArchiveStreamEntry item in ArchiveReader.Enumerate(input, new ArchiveReaderOptions { ReadZipForward = true })) {
    if (item.Entry.IsDirectory) continue;
    using Stream content = item.OpenRead();
    content.CopyTo(Stream.Null);
    Console.WriteLine(item.Entry.Path);
}
Console.WriteLine("The archive is complete.");
```

### Read a password-protected archive

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using ArchiveReader reader = ArchiveReader.Open("reports.zip", new ArchiveReaderOptions { Password = "correct horse" });
using Stream report = reader.OpenRead("report.pdf");
OfficeFile.Write("report-copy.pdf", target => report.CopyTo(target), OfficeFileConflictPolicy.Fail);
```

### Create a password-protected ZIP

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

var options = new ZipArchiveWriterOptions { Password = "correct horse", FileConflict = OfficeFileConflictPolicy.Fail };
ArchiveWriteEntry report = ArchiveWriteEntry.FromFile("report.pdf"); // fails here if the file is missing
using ArchiveWriter writer = ArchiveWriter.Create("reports.zip", ArchiveFormat.Zip, options);
writer.Add(report);
writer.Complete();
```

`Fail` refuses to replace an existing file. The default is to replace it. The password uses AES-256, which Windows Explorer cannot open. `Encryption = ZipEncryptionMethod.WeakZipCrypto` writes the old, weak ZIP encryption that it can.

Call `Complete` when every file is in; it returns a report. Disposing the writer without it also finishes the archive with the files added so far, even when your own code threw between two files. So prepare the entries before you create the writer, as here; otherwise a missing file leaves an empty archive, which can also replace a good one when `FileConflict` is not set. After an `Add` or `Complete` that failed or was cancelled, disposal leaves no archive and keeps an existing one. The one exception is an entry with its own compression outside ZIP, whose refusal doesn't stop the writer. A progress callback that throws once the archive is in place doesn't undo it.

### Change files in a ZIP

```csharp
using OfficeIMO.Archives;

ArchiveEditor.Update("site.zip", edits => {
    for (int ordinal = 0; ordinal < edits.Names.Count; ordinal++) {
        if (edits.Names[ordinal] == "old.html") edits.Remove(ordinal);
    }
    edits.Add(ArchiveWriteEntry.FromFile("index.html"));
});
```

### Compress one stream

```csharp
using OfficeIMO;
using OfficeIMO.Archives;

using (Stream source = File.OpenRead("events.log")) {
    OfficeFile.Write("events.log.zst", target => ArchiveCodec.Compress(source, target, ArchiveCompression.Zstandard), OfficeFileConflictPolicy.Fail);
}

using (Stream source = File.OpenRead("events.log.zst")) {
    // The file appears only when everything was read, and an existing one is never replaced.
    OfficeFile.Write("events-copy.log", target => ArchiveCodec.Decompress(source, target), OfficeFileConflictPolicy.Fail);
}
```

## Check when you switch

- Names use forward slashes in `ArchiveEntry.Path`. `RawName` keeps the stored name.
- An archive with duplicate names, or names Windows cannot store, fails by default. `UnsupportedMembers` can skip or rename those files.
- Links are refused by default. Set `Links` to `Skip` or `Create`.
- Packed files get a fixed date, 1 January 1980 in a ZIP, so the same input gives the same archive. `ArchiveWriteEntry.FromDirectory(folder, preserveFileTimes: true)` and `FromFile` with the same argument keep the real dates.
- Limits are on: 512 MiB of input, 200,000 files, 256 MiB for one file and 1 GiB in total. For your own archives, call `UseTrustedInputLimits()` on the options.
- `CreateFromDirectory` replaces an existing archive. Set `FileConflict` to `Fail` to keep it.
- Damaged input raises `OfficeInvalidFileException`, often with the byte position.

Continue with the [archives guide](/docs/archives/), the [API reference](/api/archives/) and the [PowerShell commands](/docs/pswriteoffice/).
