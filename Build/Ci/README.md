# Pull-request validation

`select.py` follows tracked `ProjectReference` edges in reverse, from changed
projects to their consumers. `pr-suites.json` assigns executable contracts to
jobs and Ubuntu partitions. Conditional references are included for every host;
PowerShell's repository-root references resolve to the same graph. Shared source,
fixtures, build configuration and unknown paths select all managed contracts.
Linked source and resource inputs also select their consumers. A directly
changed test project without a declared executable route fails selection so a
new project cannot silently receive a passing aggregate without running tests.
`test_selection.py` also checks that a partition runs every test project it lists, and
that a suite runs those that no partition does. The other projects of a suite only start it.

The Ubuntu `Cross-platform build` job is where the libraries are analyzed: it runs
whenever a project is affected and compiles every affected library in the solution.
The other jobs set `OfficeIMOLibrariesAnalyzedSeparately`, so they compile those
libraries for `net10.0` and `netstandard2.0` without analyzers. Studio, tests,
.NET Framework builds and projects outside the solution keep their analyzers in
the jobs that build them.

A PR is compared with the first parent of the merge commit that CI checks out, so
only its own changes count. `fetch-pr-base.sh` confirms that the merge belongs to
the PR; if it cannot confirm or fetch the base, every check runs.

The `documentation_only` list records reviewed prose paths and patterns whose mentions in
source or evidence do not establish a build or test dependency. Linked inputs
and fixture rules still take precedence. Website routing is independent:
`website_docs_inputs` selects the short documentation check, `website_inputs` the
full site build. A merge with documentation builds the full site on `master`, unless
its other files start the deployment (`website_deployed`).

Ordinary PRs run affected Windows .NET Framework contracts and the newest Linux
TFM. The smaller platform matrices retain Windows, Linux and macOS on the newest
TFM. The macOS smoke retains its full-run TFM and uses the newest TFM on PRs; its PR build includes only the projects it executes. Full runs retain the original macOS solution build. Website, JavaScript,
PowerShell and renderer comparisons use the same selection; their own assets
also select their owning suite. Grouped Ubuntu partitions restore, build and test
only affected projects inside the selected partition. Each partition restores
its affected test projects through one generated solution and builds them
through one generated traversal project, so shared libraries are evaluated and
compiled once per job. The traversal passes `Configuration` and
`TargetFramework` to each test project exactly as a per-project `dotnet build`
does; tests then run per project with `--no-build`.

Selected Windows `net472` contracts are balanced into at most eleven shards.
The selector retains the original `windows` inventory and adds `windows_shards`;
grouping never changes which projects are selected. Small selections create only
as many jobs as selected projects. `windows_shard_seconds` contains median
restore, test and optional CodeGlyphX-pack durations from five successful full
runs (43966051373, 43966066962, 43966200215, 43966733078 and 44002772640).
The longest estimated contract goes to the lightest shard, with stable name
ordering for ties. Unmeasured new contracts use 180 seconds until refreshed.
These weights affect scheduling only.

Each contract keeps its own restore and test process, `net472`, Release
configuration, test filter and TRX directory. Failures are collected while the
remaining contracts continue. The CodeGlyphX contract still packs all
five bridge/adaptor projects after its tests pass. The Windows matrix remains
a dependency of `PR validation`; other jobs and full-run triggers are unchanged.
Results and execution manifests are uploaded as `test-results-net472-Shard-*`.

To measure a change, apply the `net472-shard-evidence` PR label (reapply it for
a later revision), or manually dispatch `netframework-shard-evidence.yml` once
that workflow exists on the default branch. This opt-in workflow runs three
fresh-runner samples of the same complete Windows inventory with one project
per job and with grouped shards. Both layouts use the same source, setup,
package-cache action, commands and parallelism limit. It compares every
per-project TRX test identity and outcome, including skips, and requires all
restore/test/CodeGlyphX-pack obligations. Missing or duplicated evidence fails.
The comparison artifact and job summary report total runner duration and job
span for each sample. Runner duration is elapsed time, not billed minutes;
job span includes scheduling and is not a controlled queue-latency comparison.
This verification workflow is independent of the existing required aggregate.

The ordinary library build uses maintained solution membership; opt-in
verification and comparison executables outside that solution keep their own
validation routes and dependencies.

`master-build.yml` compiles the libraries each merge affects, for `net10.0` and
without analyzers. Full master runs queue behind each other and only the newest
waiting one is kept, so this is what shows within minutes that two merged pull
requests don't compile together.

Master pushes, nightly runs, manual dispatch and the `full-ci` PR label retain
the full managed matrices and managed/native AOT qualification. Adding or
removing that label reevaluates PR jobs. Full runs retain all native scenario
groups. The conversion comparison also runs on master and nightly.

A PR without the label also gets a full run when its diff contains website data,
website app sources, generated or fixture Markdown and other prose that a build or
test reads; `ci-coverage.yml` decides that. Otherwise it runs the NativeAOT jobs
only when it changes one of the `native_aot_inputs` in `pr-suites.json`, or the
definition of those jobs in `dotnet-tests.yml`.

Run the selector and its focused contracts locally:

```sh
python -m unittest discover -s Build/Ci -p 'test_*.py'
python Build/Ci/select.py --base origin/master
python Build/Ci/select.py --files Sources/OfficeIMO.Word/WordDocument.cs
python Build/Ci/select.py --full
```

The `PR validation` job always reports, accepts intentional skips, and fails on
failed or cancelled dependencies or failed selection. It aggregates the .NET
workflow; the separate website, PowerShell and conversion workflows retain their
own results. Configure required checks explicitly when adopting that aggregate;
the workflow does not alter repository protection or reviewer configuration.

Font data and ordinary NuGet restores use local composite actions. The NuGet
action resolves the configured global package directory; package-consumer
qualification keeps its isolated caches. Complete default-branch builds populate
the immutable NuGet key; small suites restore it without saving partial graphs.
PowerShell tests cache exact module versions. `Save-PowerShellTools.ps1` retrieves
the three dependency-free tools listed in `powershell-tools.json` directly from
the Gallery CDN and verifies their SHA-256 and module manifests. Both PowerShell
hosts and website preparation use that bootstrap, avoiding Gallery discovery
requests and NuGet provider setup. Recheck package dependencies when updating pins.

Checks download their files with `Save-CheckDownload.ps1`. HTTP 5xx, 429 and 408
responses, connection errors and broken transfers are retried with growing pauses
for a few minutes. A missing file, a file above its size limit or a wrong hash
fails at once. After the `check-downloads` action, files with an expected hash are
kept between runs and used only when their hash still matches.
Chromium installation belongs to HtmlTinkerX;
the comparison tool delegates installation to that owner and caches its output.

Test declarations and format fixtures are retained. The redundant complete
LegacyImport invocation in the Excel partition is owned by `legacy-imports`;
distinct Excel legacy-reader tests remain in their partition. An obsolete
absence audit for the retired aggregate test project is removed. New routing
contracts cover dependency propagation, conditional references, shared inputs,
unmapped projects, docs/website/JavaScript changes and the full-matrix override.

Lanes outside the .NET project graph declare their inputs in `path_suites`.
They run when one of those paths changes, when a `shared_inputs` path (the
selector and its action, SDK, MSBuild and NuGet configuration) changes, and on
every full run. Studio Apple uses this: its workflow, Swift sources, project and
the one linked PDF fixture select the native qualification, while its
`CI validation` job always reports. The
PSWriteOffice macOS lanes use `powershell-macos`: module sources, tests,
examples and test-module installation, plus the batch, path, file-system and
font-discovery code that differs on macOS (such as `/var` resolving to
`/private/var`).

Hosted macOS runners are scarce. Other workflow and `Build/Ci` edits still fail
open for the Linux and Windows lanes, but the `macos_suites` (the Apple ImageIO
lane) then follow only the projects the PR actually changes. Master pushes, the
schedule, manual runs and the `full-ci` label run every macOS lane.

Website PR selection uses `website_inputs` rather than the managed dependency
closure. Website assets, browser sources, PowerShell content, documentation,
site generators and build/dependency configuration select it. Ordinary library
implementation and unrelated CI edits retain their own correctness lanes. Full
site/API generation remains on master publication, scheduled publication,
manual dispatch and `full-ci` requests.

PSWriteOffice content sync reuses the checked-in snapshot only when its producer
commit has identical module, engine, shared build and snapshot-processing inputs. It also checks the
API component hashes and command inventory, documentation/catalog/navigation
fingerprints, and current working inputs. Shallow checkouts may fetch the
producer's tree. Missing provenance, changed inputs or damaged outputs use the
normal unsigned fresh export. Reused source links retain their actual producer
revision; they are not relabeled as a new build.

CodeQL analyses pull requests with C# `build-mode: none`, so a PR scan no
longer compiles the solution, Studio and the AI example first. Master pushes,
the weekly schedule and manual runs retain the full manual production build and
the same query suite. Docs- and asset-only PRs skip CodeQL through the shared
coverage gate. The comparison procedure below applies to changes in that
manual build.
`Invoke-CodeQLBuild.ps1` selects net10 for multi-targeted projects through
`OfficeIMOCodeQLBuild`; single-targeted projects keep their own framework
identity. This avoids duplicate instances writing to the same outputs. The
standalone generator retains netstandard2.0. Compiler analyzers, source generators
and binary logs remain enabled. `-OriginalFrameworkSelection` supplies the old
solution-wide framework selection for paired diagnostics. Compare both finalized databases with `CodeQL/ExtractedFiles.ql`
(CSV output), then run the same complete query suite to SARIF and compare:

```sh
python Build/Ci/compare_codeql.py before-files.csv after-files.csv before.sarif after.sarif expected-query-ids.json --query-metadata expected-query-metadata.json --before-query-results before.zip --after-query-results after.zip --output comparison.json
```

The comparison requires identical extracted source paths/line counts, query IDs
and alert locations/supporting locations/messages/flows. Keep product source, CLI/query versions,
output paths, cache policy and query options the same for both runs. Changed
project scans, cached compilation outputs and no-build extraction are not used.
Resolve `expected-query-ids.json` and query metadata (`id` and absolute `query`
path per entry) from the unchanged full C# query suite. Analyze each clean
database with that suite, then retain `codeql database bundle --include-results`
ZIPs. Each resolved query must have its BQRS result in both bundles; SARIF
descriptors alone do not prove execution. Empty, unsuccessful or equally
incomplete analysis evidence cannot pass comparison. SARIF invocations are
optional, but any recorded failure or error notification rejects the evidence.

The report's `equal` field covers that extracted inventory, rule and executed-query
ID sets, and projected SARIF alerts. BQRS files attest execution and ZIP integrity;
the comparison does not decode their rows or compare diagnostic notification
messages. It does not claim that every metric or diagnostic result is identical.
