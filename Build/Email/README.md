# Email interoperability qualification

Run selected lanes from the repository root with PowerShell:

```powershell
./Build/Email/Test-EmailInteroperability.ps1 -Lane Managed -Framework net10.0

# Windows with Microsoft Inbox Repair Tool installed. No Outlook profile is opened.
./Build/Email/Test-EmailInteroperability.ps1 -Lane ScanPst
./Build/Email/Test-EmailInteroperability.ps1 -Lane ScanPstLarge

# Windows host using libpff already installed in a WSL distribution:
$env:OFFICEIMO_EMAIL_STORE_LIBPFF_WSL = 'Ubuntu'
./Build/Email/Test-EmailInteroperability.ps1 -Lane Managed,LibPff -OutputPath ./artifacts/email-qualification
```

`OutputPath` must be new or empty. The default creates a unique temporary directory.
`NoBuild` and `NoRestore` are available for an already built test assembly. Supported
frameworks are `net10.0`, and Windows `net472`.
`ArtifactsPath` forwards the SDK's build-output option; use a separate directory
when Windows and Linux validate the same mounted source checkout.

| Lane | Evidence | Existing opt-in prerequisite |
| --- | --- | --- |
| Managed | Ordinary email artifact, store, address-book, Reader and HTML regression tests, including generated independent-producer fixtures; excludes `Category=Performance` | None |
| ApplePartial | Pinned independent partial EMLX and decoded sibling payload, MIME-part recovery and EML export byte verification | `OFFICEIMO_EMAIL_APPLE_PARTIAL_CORPUS` containing the catalog's `Messages` and `Attachments` paths |
| Nsf | Four public mail databases, one documentation database and four applications made by Notes and Domino, checked against the senders' DKIM body hashes, the expected folders and the expected contents | `OFFICEIMO_EMAIL_NSF_CORPUS` containing the nine files listed in the [NSF design page](../../Docs/officeimo.email-nsf-design.md#sample-databases) |
| NativeKeychain | Caller-selected non-extractable native RSA identity, AES-CBC envelopes, signing, S/MIME processing, reopen and lock/unlock authorization | macOS and .NET 8 or later; `OFFICEIMO_EMAIL_NATIVE_KEYCHAIN=1` and `OFFICEIMO_EMAIL_KEYCHAIN_SCRATCH` naming an existing task scratch directory |
| MsgReader | MSGReader sample corpus with per-artifact semantic comparison | `OFFICEIMO_EMAIL_CORPUS_ROOT` or `EVOTEC_GITHUB_ROOT` containing `MSGReader` |
| MimeKit | MIME, TNEF and mbox sample corpus, adversarial scenarios and duplicate-header order | The same corpus root containing `MimeKit` |
| LibPff | Generated Unicode PST inspection and semantic export through libpff | `OFFICEIMO_EMAIL_STORE_PFFINFO` and the corresponding export tool, or Windows `OFFICEIMO_EMAIL_STORE_LIBPFF_WSL` |
| Outlook | Artifact exchange, basic PST scan and classic Outlook mount/read/remove | Installed classic Outlook on Windows with both `OFFICEIMO_EMAIL_OUTLOOK_INTEROP=1` and `OFFICEIMO_EMAIL_STORE_OUTLOOK_INTEROP=1` |
| ScanPst | Six scan-only PSTs covering a basic store, OLE, row indexes, a full final row block, FMap and a 60,000-row folder | Microsoft Inbox Repair Tool (SCANPST.EXE) on Windows |
| ScanPstLarge | Scan-only multi-gigabyte PST, resumed from a checkpoint, with an FPMap trailer check and attachment reopen | SCANPST.EXE on Windows and at least 5 GB of scratch space for the generated PST and scan copy |
| NativeOutlookMailbox | Interrupted and resumed migration from a synthetic classic Outlook PST, with independent MIME and attachment readback of its Thunderbird mailbox tree | `OFFICEIMO_EMAIL_NATIVE_OUTLOOK_MAILBOX_CORPUS` pointing to the fixture directory produced below |
| Zimbra | Four pinned exports written by Zimbra servers between 2011 and 2016, read against independently listed contents and converted to a new archive | `OFFICEIMO_EMAIL_ZIMBRA_CORPUS` containing the four files described below |
| Smime | Caller-provided real Outlook signed/encrypted artifacts | `OFFICEIMO_EMAIL_SMIME_CORPUS`; follow the existing corpus test's certificate/expected-result contract |
| PrivateStores | Bounded read of caller-owned PST/OST stores | `OFFICEIMO_EMAIL_STORE_CORPUS` |
| PrivateStoreConversion | Bounded conversion, strict semantic verification and source preservation | The store corpus plus `OFFICEIMO_EMAIL_STORE_CORPUS_CONVERT=1` |

The native Keychain lane creates and removes an isolated synthetic keychain. It trusts
only the current .NET executable, verifies that private export fails, and checks that
the user keychain search list is unchanged after cleanup. It does not select personal
identities or modify the login keychain. Deleting a keychain file does not invalidate
every cached native handle; the caller must discard revoked identities.

The runner does not download corpora or enable Outlook automation. Select external
lanes only after their prerequisites are configured. Outlook tests may launch the
installed application and use its configured profile. Corpus provenance and licenses
are described in [the producer catalog](../../Sources/OfficeIMO.Email.Tests/Corpora/producer-corpora.json).
For MSGReader and MimeKit, check out the exact catalog revisions with Git.
Keep the sample directories complete and clean, including ignored files. Use
`core.autocrlf=false` and `core.eol=lf` when cloning to retain the original message bytes. The
runner checks the revision and compares each tracked sample with its original
Git blob before checking the listed SHA-256 values. The test host receives the
absolute path to the verified corpus root. A verified input revision in `coverage.json` identifies
the checkout even if the subsequent semantic tests fail.

The scan-only lanes write the scanner versions, logs, and SHA-256 values before
and after each scan under the lane's output directory. Generated PSTs and scan
copies are temporary. Both lanes run without opening an Outlook profile.
Host-dependent measurements have a separate [email performance evidence lane](../../Sources/OfficeIMO.Email.Tests/README.md).

The `ApplePartial` fixture comes from the MIT-licensed `qqilihq/partial-emlx-converter`
repository at the revision and hashes in the producer catalog. Copy its five identified
files from `test/__testdata/input` into the same relative paths under the corpus root.
This qualifies that storage example; the fixture does not identify its Apple Mail
version and does not qualify current native Mail import/export. No downloaded fixture
is required by the runtime package or ordinary tests.

The `Zimbra` files are test data in Zimbra's public `zm-selenium` and `zm-soap-harness`
repositories, at the revisions and hashes in the producer catalog. Copy the four files
into one directory. The repositories state no licence for them, so they are not
redistributed here. `5-0-18.tgz` fails its own gzip checksum, so it also shows that a damaged export stays
readable. The lane shows that these exports are read; it does not import a
written archive into a server.

Each requested lane must produce a TRX result with at least one test, no skips or
failures, and every named test executed. A missing prerequisite, zero-test selection,
or partially selected external lane fails qualification even when `dotnet test`
returns success. Unrequested lanes appear as `disabled` in `qualification.json`.
The report records source commit, modified-source status, SDK, framework, filters,
counts and timing. TRX files live in each lane's subdirectory.

For a host coverage summary, use `coverage.json`. It records the operating system
and version, target framework, source revision, working copy modification flag
and each test group's outcome (`passed`, `failed` or `disabled`). It omits paths,
diagnostics and individual test output. A pass records execution on that host.
Producer qualification also needs the fixture revision, hashes, expected results
and producer version. Keep `qualification.json` and TRX files local.

A successful managed lane does not qualify disabled external producers. The report
describes the selected operation and host; it does not claim coverage of every mail
producer, installed Outlook version or platform. Private corpus TRX files can contain
local paths and test diagnostics. Keep that evidence local and review it before sharing.

## Compare with other parsers

`Compare-EmailParsers.ps1` reads the same messages with OfficeIMO.Email, MimeKit and Python's email package and
compares headers, addresses, dates, texts, parts and attachment hashes. The
[results](../../Docs/officeimo.email-parser-comparison.md) list the cause of every difference and who reads it right.

```powershell
$env:OFFICEIMO_EMAIL_CORPUS_ROOT = 'D:/samples'   # MimeKit and MSGReader checkouts, see above
./Build/Email/Compare-EmailParsers.ps1 -EnronPath D:/samples/enron_mail_20150507.tar.gz

# Every Enron message, and write the results page
./Build/Email/Compare-EmailParsers.ps1 -EnronPath D:/samples/enron_mail_20150507.tar.gz -Full -UpdatePage
```

It needs Python 3.10 or later. Without `EnronPath` only the MimeKit and MSGReader samples are read, and
`-UpdatePage` keeps the Enron numbers that the page has. The Enron archive
comes from [Carnegie Mellon University](https://www.cs.cmu.edu/~enron/) (443 MB) and has to match the hash in the
producer catalog. It is read without unpacking it. It holds mail of real people, who did not choose to publish it: keep the
archive and `differences.jsonl` local, and never copy a message into a test, an issue or a page.

A difference without a known cause fails the run. Find out why the parsers differ, then fix the reader with a small
made-up message as a test, or describe the cause in `ParserComparison/DifferenceCauses.cs` of the comparison project.

## Safe HTML in a browser

`Test-SafeHtmlInBrowser.ps1` opens the output of `ProjectBody` and `ToHtml` for attack samples in a headless browser. It
fails when a script runs, a request is sent, active content is left or a second cleaning changes the result.

```powershell
./Build/Email/Test-SafeHtmlInBrowser.ps1 -DomPurifyPath D:/samples/expect.mjs
```

Our own samples are in `SafeHtmlBrowser/samples.json`. `expect.mjs` is `test/fixtures/expect.mjs` of
[DOMPurify](https://github.com/cure53/DOMPurify) at the revision in the producer catalog and is not part of this
repository. The pages are served on 127.0.0.1, the browser starts with an empty profile, and its only proxy
refuses and records every other request, so nothing leaves the computer. The browsers are those Playwright installed;
Chromium is the default, and `-Browser Firefox` selects the other. The run takes several minutes.

## Native Outlook mailbox migration

Use a dedicated classic Outlook profile with no email accounts. Start that profile
in a dedicated Windows desktop session. Microsoft documents how to create a
[no-account Outlook profile](https://support.microsoft.com/en-us/outlook/use-outlook-without-an-email-account).
From Windows PowerShell 5.1 in the same interactive session, generate the fixture
into a new directory:

```powershell
$fixture = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-outlook-fixture-' + [Guid]::NewGuid().ToString('N'))
./Build/Email/New-NativeOutlookMailboxFixture.ps1 -OutlookProfile OfficeIMOMigrationFixture -OutputPath $fixture
```

The producer checks the profile name and account count before mounting its new
PST. Outlook creates the store, folders and messages, then detaches the store.
`fixture.json` records the Outlook version, the executable build when available,
source SHA-256, independently observed attachment digests, and the expected
message states. Reproducing the fixture creates equivalent content with a new
PST identity and timestamps.

Run the migration lane wherever the same two fixture files and .NET test host are
available. It reads the detached PST without launching Outlook.

```powershell
$env:OFFICEIMO_EMAIL_NATIVE_OUTLOOK_MAILBOX_CORPUS = $fixture
./Build/Email/Test-EmailInteroperability.ps1 -Lane NativeOutlookMailbox -Framework net10.0
```

The test interrupts after a completed checkpoint and opens a new migration
session to resume. It checks the Thunderbird folder layout and reopens every
mbox with MimeKit in both the resumed and uninterrupted outputs. It verifies
folder membership, an empty child, flags, exact attachment digests and complete
message counts. The source hash must stay unchanged. The results describe
classic Outlook fixture production and independent mbox readback.

### Public Outlook ANSI reference

The public `known_answer.pst` fixture was generated using classic Outlook 2024
and Extended MAPI. Use the
[pinned fixture and expected manifest](https://github.com/oblomsky42-dev/email-date-range/tree/3cf7cb8478d79b1ed30d7871f52062f3a91cb446/tests/fixtures)
under their [MIT license](https://github.com/oblomsky42-dev/email-date-range/blob/3cf7cb8478d79b1ed30d7871f52062f3a91cb446/LICENSE).
The 2,302,976-byte fixture has SHA-256
`4ac7a1fc793c4a3ea2775e58e7f0da1dc83026b1b04b37dd3ad09e30faacde77`.

The CLI stopped with Ctrl+C after persisting eight messages and resumed in a
fresh process with `--loss-policy warn`. It published all 380 visible messages
across six mailbox files and left the source hash unchanged. Python's standard
`mailbox` reader reopened the result and matched the producer's per-month counts
across 118 months. All 380 messages carried Thunderbird's read flag. This ANSI
fixture contains no attachments. The Windows producer above creates a Unicode
fixture with attachment payloads and mixed flags.

### Public classic Outlook attachment reference

The [Digital Corpora M57-Jean scenario](https://digitalcorpora.org/corpora/scenarios/m57-jean/)
includes a classic Outlook profile with an ANSI PST. The
[pinned extraction](https://github.com/Amar-DR/2009-M57-Jean/blob/5056bec606a200254ac43322c97e640e84d4848f/Evidance/File%20Evidance/outlook.pst)
is 2,326,528 bytes and has SHA-256
`e17b8c393fc3478c9a6bd59628d551798c4bf35d2a68ac891341dc611bbf1119`.
The case is a simulation. Digital Corpora releases its original scenario data
under [CC0 with exceptions for third-party material](https://digitalcorpora.org/about-digitalcorpora/terms-of-use/).
Keep the archive and migrated bundles in a local scratch directory.

Run the CLI with `--loss-policy warn --checkpoint-interval 8` against the pinned
PST. After a durable checkpoint, interrupt the CLI and resume with the same
source, destination, and policy using `--resume`. Run the migration again into
a separate destination without interrupting it. Compare each published bundle
with the native archive using Python 3.10 or later and the opt-in
`libpff-python==20261030` verifier dependency.

```text
officeimo mailbox verify <bundle>
python Build/Email/verify_classic_outlook_migration.py <outlook.pst> <bundle>
```

In the recorded run, interruption returned exit code 130 after eight committed
messages. Both runs published the same 258 items in 16 folders, including 12
empty folders, with zero skipped items. Libpff and Python's standard-library
mbox and MIME readers independently matched folder membership, subjects,
Message-IDs, the read/replied/forwarded flags, and all nine attachment SHA-256
digests. Both runs also matched 68 plain-text and 207 HTML bodies against the
native property bytes decoded with each message's declared code page. The
verifier normalizes line endings and reports one plain-text case where libpff's
file-level Windows-1252 projection differs from the declared ISO-8859-1 body.
The single RTF body is outside this comparison. The source hash remained
unchanged. Warn reported unrepresentable native envelope addresses while
retaining the affected message and attachments.

## Migration scale evidence

Build the opt-in email comparison project and run the PowerForge suite in a
task scratch directory. `Baseline` generates 2,000 messages. `Large` generates
20,000, and `Smoke` runs a 16-message case. Each case includes nested and empty
folders and a deterministic 64 KiB attachment on every eighth message.

```powershell
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('officeimo-mailbox-scale-' + [Guid]::NewGuid().ToString('N'))
$compiled = Join-Path $scratch 'compiled'
dotnet build Sources/OfficeIMO.Email.Benchmarks.Comparisons/OfficeIMO.Email.Benchmarks.Comparisons.csproj -c Release -f net10.0 --artifacts-path $compiled
$probe = Join-Path $compiled 'bin/OfficeIMO.Email.Benchmarks.Comparisons/release_net10.0/OfficeIMO.Email.Benchmarks.Comparisons.dll'
./Build/Email/Measure-ThunderbirdMailboxMigration.ps1 -ProbeAssembly $probe -OutputRoot (Join-Path $scratch 'evidence') -Case Baseline
```

PowerForge times each fresh child process and records the sample artifacts.
Fixture generation is outside timing. The child records time to the first
durable checkpoint, migration time through verified publication, process peak
working set through migration, and subsequent independent reopen time. On
each sample, MimeKit checks every message's membership, body, sender, date,
flags and decoded attachment hash. Source and output digests and accepted
loss diagnostics are in `measurement.json`. It also identifies whether the
working-set peak came from the operating system or sampling during migration.

These measurements use generated PSTs. Keep the fixture directory and
evidence until validation is complete, then remove the task scratch directory.
Successful runs delete their mailbox bundles. Failed samples retain output for
diagnosis. Timings are opt-in observations on the reported host.
