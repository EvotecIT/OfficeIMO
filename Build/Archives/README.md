# Archive qualification consumer

`PackageConsumer` is an opt-in executable outside the solution. It restores the
packed Archives and Reader ZIP APIs and checks the independently produced ZIP
fixtures against their manifest hashes, names and member bytes. It exercises
inspection, grouped reads, verification, verified copying, strict memory reads,
filesystem extraction and document ingestion. Producer tools are validation-only;
OfficeIMO does not install, ship or invoke them.

Use the candidate version and an isolated NuGet package cache when testing a local
feed. Keep the feed, cache, build artifacts and output directory under the configured
scratch root. An unconfigured restore is inert so repository-wide dependency discovery can scan this opt-in project. Building or running it still requires `OfficeIMOQualificationVersion`; no public default or placeholder package version is used.

The fourth version segment used by local qualification is private
build identity; it is not a public dependency pin or release version.

```sh
dotnet restore Build/Archives/PackageConsumer \
  --property:OfficeIMOQualificationVersion="$candidate_version" \
  --source "$candidate_feed" --source https://api.nuget.org/v3/index.json \
  --packages "$qualification_cache" --artifacts-path "$scratch/artifacts"
dotnet run --no-restore --project Build/Archives/PackageConsumer -c Release -f net10.0 \
  --property:OfficeIMOQualificationVersion="$candidate_version" \
  --property:RestorePackagesPath="$qualification_cache" \
  --artifacts-path "$scratch/artifacts" -- \
  Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentZip \
  "$scratch/output-net10" "$scratch/package-net10.json"
```

The candidate feed
must contain the matching `OfficeIMO.Core`, `OfficeIMO.Archives`,
`OfficeIMO.Reader.Core` and `OfficeIMO.Reader.Archives` packages. Standard project
`dotnet pack` builds are sufficient for unsigned local qualification; release
packaging and signing remain owned by the repository's PowerForge release lane.
Do not publish qualification packages to the ordinary cache or public feeds.

Additional optional positional arguments are:

```text
<ordinary MSI> <independently extracted payload directory> <makecab CAB> <original member>
```

The MSI route compares the complete multiset of SHA-256 payload hashes from
inspection and published extraction with an independent extraction. The CAB route
compares a complete makecab-produced member with its original file. No installer,
custom action or extracted executable is run. Use both the package hash and the
producer/tool identity when recording an external qualification run.

The small ZIP fixtures contain original public-domain text. Their
`manifest.json` records producer commands, exact input hashes, expected member
hashes and explicit encodings. The macOS 7-Zip `-mcl=on -mcp=1250` run actually
produces unflagged UTF-8 bytes; it is labelled and read as code page 65001.
CP1250 qualification uses CPython's ZIP writer with an explicit filename encoder.
The two streaming fixtures use nonseekable CPython output, with and without
forced ZIP64 member descriptors. None was written by OfficeIMO.

Native Windows Explorer creation of Polish filenames, newer MSI producer
families and Windows runtime execution remain distinct qualification outcomes.
Compilation for `net472`, macOS execution, a package signature and green managed
fixtures must not be reported as those outcomes. Keep current coverage in
`Sources/OfficeIMO.Archives/SUPPORT.md` and open acceptance work in `Docs/Roadmap/archives.md`.

The [2026-10-17 qualification record](Evidence/2026-10-17.json) records the
independent input identities, private package hashes, executed runtimes and
remaining acceptance gaps. The [verified-copy benchmark](../../Sources/OfficeIMO.Archives.Benchmarks/README.md#verified-member-copying)
is opt-in and checks equal payload hashes before reporting allocations or time.

## Large CBT repack evidence

The large CBT fixture uses David Revoy's
[Pepper & Carrot Book 1 print PDF](https://www.peppercarrot.com/extras/print/2020-08-13_B0A_inside_72pages_8.5x11_final.pdf)
under [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/). The source PDF
SHA-256 is `3779797879ce88fd0e974f52c965bcc360f0be628a53168c85b0e7db2c011167`.
Poppler rasterized the pages at 170 DPI. Python's `tarfile` wrote a 170,967,040-byte
USTAR file with 73 PNG pages in reverse physical order and a root `ComicInfo.xml`
declaring the cover. The art and archives stay in scratch and are excluded from packages.

The CLI, `ComicWriter`, `OfficeConverter` and `OfficeWorkflowRunner` produced the
same CBZ bytes. Python's ZIP reader checked every member CRC, compared the SHA-256
of every page and `ComicInfo.xml` with the TAR members, and checked natural order
and the cover index. A damaged final page, CLI interruption during capture and
.NET cancellation at the publication guard each preserved an existing destination
and removed temporary staging.

## Large ZIP input evidence

The package consumer also provides an opt-in allocation probe. It creates a ZIP
slightly above 64 MiB if the input path is absent, then checks inspection,
metadata traversal and Reader ingestion of the same small text member. It
records per-thread managed allocations separately for each workflow. Synthetic
source I/O failure and cancellation check private snapshot cleanup, source
position restoration and caller ownership.

After restoring the chosen candidate as above, replace the consumer's positional
arguments with:

```text
--large-input-evidence <task-owned ZIP path> <JSON report>
```

Reuse the identical ZIP input when comparing candidates. The report retains its
SHA-256, runtime and assembly version. The probe is outside normal correctness
CI; allocation totals are neither peak/RSS measurements nor timing guarantees.

To measure Reader's live temporary storage, use:

```text
--reader-snapshot-evidence <same large ZIP> <JSON report> 1
```

Run this probe in a process with an isolated `TMPDIR` (or `TEMP` on Windows),
without parallel consumers. A custom text handler observes private snapshot files
while the outer ZIP inspection is alive. The report checks one input-sized
snapshot for path and stream dispatch, caller stream ownership and position,
and cleanup after completion, cancellation and handler failure.
The final argument is the expected number of input copies, allowing the same
probe to reproduce an earlier candidate with two copies. This is opt-in disk
usage evidence outside correctness CI.

Use `--snapshot-restore-evidence <same ZIP> <JSON report> 0` in the same
isolated environment to check that synchronous Reader snapshots, asynchronous
Reader snapshots and traversal release their files when restoring the source
position fails after a successful copy. The last argument is the expected leaked
file count per route; use `1` to reproduce an earlier candidate's cleanup defect.

## ZIP64 writer and native producer evidence

The package consumer accepts `--zip64-writer-evidence <task-owned output directory>`
on .NET 8 and .NET 10. It writes one 4,294,967,419-byte synthetic member in each
ZIP64 mode and checks the length and SHA-256 with the platform ZIP reader.
Use fresh output paths. The expanded bytes are generated on demand and the
probe retains only the compressed archives.

With 7-Zip 26.06 and Info-ZIP UnZip 6.00 on Linux, `7zz t` and `unzip -t`
accepted both archives. `7zz x -so` produced
`7cbc2f852667c46e11794fd84b3f3e9e11d4c72620dcb2f11d487b7caa419834` for both
members. This qualifies the writer's staged and descriptor size encodings.

The [independent TAR corpus](../../Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentTar/manifest.json)
includes GNU tar 1.35 ustar, pax and incremental archives and Windows inbox
`tar.exe` ustar. Run `new_tar_producer_fixtures.py` with `gnu` on Linux under
`LC_ALL=C.UTF-8`, or with `windows` on Windows. The corpus checks exact names,
payloads, fractional and base-256 timestamps and GNU incremental directories.
The opt-in ZIP, TAR and gzip writer round trips also passed with GNU tar on
Linux and Windows inbox tar.exe, using Info-ZIP, gzip and CPython in both runs.

The 7-Zip interoperability test checks both the Copy and LZMA2 writers.
It verifies every archive and compares the extracted bytes, UTF-16 member
names, empty files and directories.

Windows Installer's read-only database APIs matched all 36 authored properties
and six selected summary fields in the 7-Zip 26.04 x64 MSI (SHA-256
`0b01334a418654293513449f61d6bfc99e5196ca371e3c3dc961eda57cd535c6`).
That package had zero CustomAction rows. The synthetic MSI fixture checks
an authored row and its literal source and target.

## MSZIP CAB writer interoperability

Windows `expand.exe` 5.00 (WinBuild.160101.0800) and bsdtar 3.8.9
(libarchive 3.8.9) independently extracted every member of the cabinet below
on Windows 10.0.26300.0. Both produced the same relative paths and SHA-256
hashes as the source tree. The 9,442,059-byte cabinet crosses the writer's 8 MiB
spill threshold and contains compressible data, pseudorandom data, a nested
Unicode name and an empty member.

| File | SHA-256 |
| --- | --- |
| `written.cab` | `58aa38d18156bd064d28ab58a7357ba53d14298962a8c55b6c934a9e6a071bc1` |
| `compressible.txt` | `8b5be667ddbc7fb867874044ddd8c72b22ab784fa99a091656c7f1e5c9e7cce0` |
| `empty.txt` | `e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855` |
| `nested/żółć.txt` | `a68d2c1fb7fe86f0e17d46f2fd2461846955aec8d192207c2dabdde6b402217f` |
| `noise.bin` | `70fa51f4671123f978b5bf879946aeb990596ba915ed7be34f1091658ff6bf61` |

To reproduce it, create a .NET 10 console project in a fresh scratch
directory and reference `Sources/OfficeIMO.Archives/OfficeIMO.Archives.csproj` from
the checkout. Replace its `Program.cs` with the following source. The
recorded run used .NET SDK 10.0.404.

```csharp
using OfficeIMO.Archives;

string root = args[0];
string source = Path.Combine(root, "source");
Directory.CreateDirectory(Path.Combine(source, "nested"));
File.WriteAllText(Path.Combine(source, "compressible.txt"),
    string.Concat(Enumerable.Repeat("Managed MSZIP cross-boundary check\n", 1428)));
File.WriteAllText(Path.Combine(source, "nested", "żółć.txt"), "Unicode CAB path");
File.WriteAllBytes(Path.Combine(source, "empty.txt"), []);
using (var output = File.Create(Path.Combine(source, "noise.bin"))) {
    var random = new Random(7119);
    var block = new byte[32_768];
    for (int i = 0; i < 288; ++i) {
        random.NextBytes(block);
        output.Write(block);
    }
}
using (ArchiveWriter cab = ArchiveWriter.Create(Path.Combine(root, "written.cab"), ArchiveFormat.Cab)) {
    foreach (ArchiveWriteEntry entry in ArchiveWriteEntry.FromDirectory(source)) {
        if (!entry.IsDirectory) cab.Add(entry); // CAB stores files only
    }
    cab.Complete();
}
```

Pass the fresh scratch directory as the console program's first argument.
From that directory, extract with the two tools and compare the relative paths
and member hashes for `source`, `expanded` and `bsd`.

```powershell
New-Item -ItemType Directory -Path expanded, bsd
expand.exe written.cab '-F:*' expanded
tar.exe -xf written.cab -C bsd  # bsdtar on Windows
Get-FileHash -Algorithm SHA256 -LiteralPath written.cab
foreach ($tree in 'source', 'expanded', 'bsd') {
    $root = (Resolve-Path -LiteralPath $tree).Path
    Get-ChildItem -LiteralPath $root -File -Recurse | ForEach-Object {
        [pscustomobject]@{
            Tree = $tree
            Member = [IO.Path]::GetRelativePath($root, $_.FullName)
            SHA256 = (Get-FileHash -Algorithm SHA256 -LiteralPath $_.FullName).Hash
        }
    }
}
```

## Solid-folder read evidence

Use `--cab-read-evidence <task-owned CAB/MSI path> <JSON report>` after the same
isolated restore. If the input is absent, the runner creates a reproducible
32 MiB synthetic LZX folder with two small members, including a range across
frames. It compares separate `OpenRead` calls with one grouped `ReadMembers`
call and checks that their complete member hashes agree. An existing native CAB
or MSI can be supplied instead; its two smallest supported nonempty members are
selected without executing content.

Reuse the identical input for before/after candidate comparisons. Input inventory
is outside the measured region. Reports retain the input hash, runtime, package
identity, member hashes, decoded-byte/work charges and per-thread read allocations.
This is opt-in allocation evidence, not a timing or peak-memory benchmark. The
synthetic producer does not establish native CAB compatibility.

## Verified archive member copy evidence

Use the packed consumer's `--member-copy-evidence` mode with an archive path,
a source ordinal, the SHA-256 of the original member and a JSON report path.
The run compares the complete payload from `OpenRead` and `CopyTo`, then
checks destination failure and cancellation for nonempty members. An empty
member has no destination writes, so the report lists both probes in
`skippedOperations`. The report records selected and decoded bytes, work
charges, calling-thread allocations and live private spool size.
The allocation measurement excludes inventory and is separate from peak
process memory.

## Verified CAB/MSI copy evidence

Use `--cab-copy-evidence <task-owned CAB> <JSON report>` with the packed consumer
on .NET 8 or .NET 10. Run in a process with isolated `TMPDIR` or `TEMP`, without
parallel consumers. If the CAB is absent, the runner creates a reproducible
32 MiB LZX workload whose first member spans the complete folder. It compares
`OpenRead` and `CopyTo` through a hashing sink, verifies equal complete payloads,
and records per-thread allocation outside input inventory. Destination I/O and
cancellation probes check private-file cleanup and caller stream ownership.
This is opt-in allocation evidence, not a timing or peak-memory benchmark.

The Windows archive CI lane also packs unsigned candidates into an isolated
feed and runs the consumer on .NET 10 and the net472 target. It compares
all 106 payloads of the pinned 7-Zip MSI against the retained independent hash
manifest, checks native makecab content, and exercises verified copying.

`Invoke-WindowsQualification.ps1` accepts `-OutputPath`, `-FeedPath` and
`-Version` to perform the same Windows runtime qualification against a fresh
scratch directory and explicit private candidate. CI uploads the context and
three runtime reports as `archives-windows-qualification`.

On a suitable Windows machine, add `-IncludeNativeFixture` to also use Windows
Shell's compressed-folder handler to produce a Polish-filename ZIP. For a local
checkout of the exact candidate, set `$env:OFFICEIMO_QUALIFICATION_HEAD` to
`git rev-parse HEAD` before invoking the script. For example, after packing the
four candidate packages into a private feed, use that feed/version and set
`$qualification_output` to a fresh directory under the configured scratch root:

```powershell
$env:OFFICEIMO_QUALIFICATION_HEAD = git rev-parse HEAD
& Build/Archives/Invoke-WindowsQualification.ps1 -OutputPath $qualification_output -FeedPath $candidate_feed -Version $candidate_version -IncludeNativeFixture
```

The native run records Windows and Explorer/zipfldr versions, input hashes, raw
name bytes and the exact admitted encoding policy, then runs the native fixture
through all three packed consumers. Retain the complete `reports` directory,
including `windows-producer.json`, the ZIP, `native-net8.0.json`,
`native-net10.0.json`, `native-net472.json` and `context.json`. Check the source
head, package hashes, authored names and complete payload hashes before accepting
the fixture. Explicitly requested native production or consumer failures fail the
run; partial ZIPs and `producer-attempt.json` are diagnostics only.

Native production is not attempted by ordinary CI. The hosted ACP1252 runner's
recorded attempt produced no members, so native Polish-filename qualification
remains open for a suitable Windows target. Shell COM production and interactive
Explorer UI acceptance are separate checks. Neither installers nor extracted
executables run. Optional allocation probes are excluded from net472; the
ordinary packed-consumer contracts run on that target. The net472 target on
.NET Framework 4.8 does not establish execution on an installed 4.7.2 runtime.

## ar and cpio interoperability

Run the managed writer output check on a host with GNU ar and GNU cpio.
The test lists the BSD ar and ASCII cpio files and reads their complete payloads
with those tools.

```sh
OFFICEIMO_RUN_PACKAGE_ARCHIVE_TOOL_INTEROP=1 dotnet test Sources/OfficeIMO.Archives.Tests/OfficeIMO.Archives.Tests.csproj -c Release -f net10.0 --filter FullyQualifiedName~GnuArAndCpioReadTheManagedWriterArtifacts
```

To regenerate the independent reader fixtures with GNU ar, GNU cpio, GCC,
bsdtar and dpkg-deb, run `sh Build/Archives/New-PackageContainerFixtures.sh Sources/OfficeIMO.Archives.Tests/Fixtures/IndependentPackages`.
The fixture manifest records the producer versions and SHA-256 values.

## XAR archives and macOS installer packages

On a Mac, `python3 Build/Archives/New-MacPackageFixtures.py` regenerates the fixtures in
`Sources/OfficeIMO.Archives.Tests/Fixtures/Xar` with pkgbuild, productbuild and xar.
Its manifest holds the listing and SHA-256 values of what pkgutil and xar expand them to.
The script needs no signing identity, installs nothing and replaces the owner, inode and
time fields that describe the build machine.
