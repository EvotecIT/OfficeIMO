# Access verification

This project is an executable public API consumer and an opt-in Windows producer/oracle route. It has no production dependency on Access or DAO. `New-AccessCorpus.ps1` and `New-AccessApplicationCorpus.ps1` require an installed Windows engine and always create a fresh output directory. They never open user databases or replace existing output.

```powershell
$scratchRoot = $env:EVOTEC_SCRATCH_ROOT
if (-not $scratchRoot) { throw 'Configure and verify a development scratch volume first.' }
./Sources/OfficeIMO.Access.Verification/Test-QueryParameters.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-query-parameters') -ArtifactsDirectory (Join-Path $scratchRoot 'access-verification-build')
./Sources/OfficeIMO.Access.Verification/Test-JoinKeys.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-join-keys') -ArtifactsDirectory (Join-Path $scratchRoot 'access-verification-build')
./Sources/OfficeIMO.Access.Verification/New-AccessCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-table-corpus')
./Sources/OfficeIMO.Access.Verification/New-AccessApplicationCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-application-corpus')
./Sources/OfficeIMO.Access.Verification/New-AccessProfileCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-profile-corpus')
./Sources/OfficeIMO.Access.Verification/New-AccessReaderCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-reader-corpus')
./Sources/OfficeIMO.Access.Verification/New-AccessGenerationCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-generation-corpus')
./Sources/OfficeIMO.Access.Verification/New-AccessDesignerCorpus.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-designer-corpus') -IncludeDataMacro -IncludeEmbeddedMacro
./Sources/OfficeIMO.Access.Verification/Test-NativeBootstrap.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-bootstrap-control')
./Sources/OfficeIMO.Access.Verification/Test-NativeCreation.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-native-creation') -ArtifactsDirectory (Join-Path $scratchRoot 'access-verification-build')
./Sources/OfficeIMO.Access.Verification/Test-NativeRowEdits.ps1 -OutputDirectory (Join-Path $scratchRoot 'access-native-row-edits') -ArtifactsDirectory (Join-Path $scratchRoot 'access-verification-build')
```

For a filesystem check, run `dotnet run --project Sources/OfficeIMO.Access.Verification -c Release -- --offline-faults <scratch-directory>`. It creates a unique subdirectory containing synthetic MDB and ACCDB files. A filesystem watcher injects cancellation, a destination lock and an external replacement during staging. The run verifies cleanup, a successful retry and the exact surviving bytes. A missed notification or a filesystem that cannot perform the replacement fails the run. Keep this scheduling-dependent exercise outside the ordinary correctness suite.

`Test-NativeBootstrap` is a failed-creation negative control; its rejection is not writer qualification. `Test-NativeCreation` runs the production `Create`/`Save` API without seeds, then independently checks MDB/ACCDB tables, scalar/long values, AutoNumber seeds, primary/text/composite index seeks and relationships through DAO. Boundary cases include 255 ordinary and long-value columns and allocation beyond 512 pages. Separate owned Access instances disable macros, reopen copies, reject constraint violations, update/append/delete rows and save. OfficeIMO independently reads those saved changes. Compact JSON observations record the files and hashes. The portable generation route is `--create <fresh-directory>`; independent Access consumption requires Windows.

Run `Test-NativeSchema.ps1 -OutputDirectory <fresh-folder> -ArtifactsDirectory <build-folder>` for independent table, column, index and relationship changes. DAO checks the physical schema and Access exercises the widened field and constraint failures. The observations are in `schema.json`.

Run `Test-NativeConversion.ps1 -OutputDirectory <fresh-folder> -ArtifactsDirectory <build-folder>` on Windows with DAO and Access. It generates both source profiles, checks strict and explicit-loss conversion, compares DAO and desktop AutoNumber allocation against separate controls, exercises referential integrity and reloads the desktop edits. See `conversion.json` for hashes and reports.

Test native row edits with Windows Access and DAO using the command above. The script adds indexed tables to fresh copies of the synthetic Jet 4 and ACE 12 application fixtures. It verifies that OfficeIMO rejects a save while DAO has a live write-capable session, adds a column, changes related rows in one update scope and checks the results through DAO primary index seeks. Access opens the edited copies with macros disabled, appends a row and reopens them. The ACE 12 append verifies the next sequential AutoNumber. The script compares the form, report, macro and VBA exports across all three states and writes `independent-row-edits.json` in the output directory.

`Test-NativeIndexedRowEdits.ps1` uses DAO to add a primary key, a unique text index and a descending composite index to fresh copies of the application corpus. An unrelated calculated, Large Number or Date/Time Extended field sets the physical ACE 14, 16 or 17 profile. The public API changes only unindexed scalar fields. DAO checks the values and seeks each index. Access reopens the copies with macros disabled, rejects a duplicate unique value, appends a row, and reopens them. The form, report, macro and VBA exports match across the original, edited and Access-resaved files. The script records those observations in `independent-indexed-row-edits.json`.

Run the CLI checks over those same files. Set `$toolAssembly` to the built `OfficeIMO.Tool.dll` before running the second command.

```powershell
$indexedOutput = Join-Path $scratchRoot 'access-native-indexed-row-edits'
./Sources/OfficeIMO.Access.Verification/Test-NativeIndexedRowEdits.ps1 -OutputDirectory $indexedOutput -ArtifactsDirectory (Join-Path $scratchRoot 'access-verification-build')
./Sources/OfficeIMO.Access.Verification/Test-AccessAuditWorkflow.ps1 -NativeOutputDirectory $indexedOutput -OfficeToolAssembly $toolAssembly -OutputDirectory (Join-Path $scratchRoot 'access-cli-workflow')
```

The CLI check compares the database hashes and row changes with the native observations. It verifies repeatable inventories, CSV and XLSX contents, and an attachment export against the original attachment bytes.

The application corpus creates and exports a simple form/report, inert module and `StopMacro`, exports the report to PDF, and releases its owned application. The designer corpus adds bound sources, sections/controls, CP1250 VBA source, ACE embedded/data macros and independent text exports. The profile corpus creates only synthetic protection inputs, BigInt values and an extended date/time definition; it records the unavailable Jet 3 producer. Signature/protection operations remain separate qualification work.

The reader corpus qualifies typed scalars, deleted/grown rows, composite relationships/indexes, rich text, lookup properties, multivalued text and attachment metadata/bytes. It uses the installed ACE OLE DB engine only to define Decimal precision/scale, then independently observes persisted data through read-only DAO. The generation corpus uses Access format 9/10 MDB creation and read-only DAO observations for legacy values and saved queries. It also qualifies calculated-field opaque representations, Large Number and extended dates. A controlled scale-seven extended-date value mutation is explicitly labeled in its manifest and independently consumed by DAO; the host's producer persists scale zero. Neither producer route enters the shipped library or its dependency graph.

The executable consumer exercises the public native API, `DataTable.Load`, selective schema loading, incremental binary access, structured values, redacted inert links, precision-sensitive values and unsupported query authoring/conversion. The checked-in fixture manifests own hashes, byte sizes, provenance and observations.

To prove unchanged application preservation, run `--preserve Sources/OfficeIMO.Access.Tests/Fixtures <fresh-directory>`, then `Test-NativePreservation.ps1 -OutputDirectory <fresh-directory>`. The managed route checks whole-file bytes and application-stream hashes; Access independently reopens and re-exports the preserved objects. All application content remains inert.

Run the consumer and generate the operation contract from the canonical library catalog:

```sh
dotnet run --project Sources/OfficeIMO.Access.Verification/OfficeIMO.Access.Verification.csproj -- Sources/OfficeIMO.Access.Tests/Fixtures
dotnet run --project Sources/OfficeIMO.Access.Verification/OfficeIMO.Access.Verification.csproj -- --catalog OfficeIMO.Access
dotnet test Sources/OfficeIMO.Access.Tests/OfficeIMO.Access.Tests.csproj -c Release
```

The generated JSON and Markdown describe implemented behavior and unsupported operations. Human-authored README and roadmap wording is not pinned by product unit tests. The verification executable stays outside the normal solution; the library and deterministic Access contract tests are in the solution and established test workflow.
