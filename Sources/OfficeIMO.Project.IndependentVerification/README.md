# Independent Project file verification

This opt-in console tool reads OfficeIMO-generated files with MPXJ.Net and exports MSPDI, MPX, or JSON for independent inspection. It is outside the normal solution, is not packable, and is never referenced by the OfficeIMO runtime projects. Building it restores the MPXJ/IKVM dependency tree; normal OfficeIMO builds do not need it.

## Run a comparison

Run from the repository root and choose new output paths:

```powershell
dotnet build Sources/OfficeIMO.Project.Verification -c Release
dotnet build Sources/OfficeIMO.Project.IndependentVerification -c Release

dotnet run --project Sources/OfficeIMO.Project.Verification -c Release --no-build -- `
    conversion-matrix ./artifacts/project/conversions

dotnet run --project Sources/OfficeIMO.Project.IndependentVerification -c Release --no-build -- `
    batch-mspdi ./artifacts/project/conversions '*-to-*'

dotnet run --project Sources/OfficeIMO.Project.Verification -c Release --no-build -- `
    native-corpus ./artifacts/project/conversions ./artifacts/project/comparison '*-to-*'
```

`batch-mspdi` exports each MPP, MPT, or MPX match to a sibling `.xml` and writes `independent-batch.json`. It refuses existing output paths. The batch manifest binds each input and export by SHA-256 and records the reader assembly. The comparison rejects changed pairs. It keeps both values in `comparison.json` for differences such as generated summary rows, priority defaults and remaining work derived from actual work. The MPXJ 16.7 classifications require a matching batch entry. Unexplained differences fail the comparison.

For example, the XML-to-MPP9, MPP12 and MPP14 cases leave priority unset on Delivery and Build and set Design to 600. Project 16.0.20625.20206 reported 500, 500 and 600 respectively for those three tasks. MPXJ supplied 0 for the two absent values. A classified difference does not establish agreement between applications.

For one file, use `<input> <new-output> <MSPDI|MPX|JSON>`. For example:

```powershell
dotnet run --project Sources/OfficeIMO.Project.IndependentVerification -c Release --no-build -- `
    ./artifacts/project/authored.mpp ./artifacts/project/authored.xml MSPDI
```

## Interpret the evidence

An independent reader accepting a file does not prove that Microsoft Project will open it or preserve every stored value. Run the [application oracle](../../Build/Project/README.md) separately for supported installed formats. Some independent exports derive critical flags, remaining duration, or WBS; the comparison retains these differences instead of changing the imported model to match the oracle.

The [historical fixture manifest](../../Build/Project/historical-fixtures.json) identifies selected upstream binaries by immutable URL and SHA-256. They remain external verification inputs under the upstream repository's license; no fixture binary, implementation code, or runtime dependency is copied into OfficeIMO. A listed fixture can represent an unsupported dialect: consult the package's [support matrix](../OfficeIMO.Project/SUPPORT.md) before treating it as a passing case.

## Raw assignment work

The independent MSPDI export can omit work intervals. For the Project 2000
assignment fixture in [historical-fixtures.json](../../Build/Project/historical-fixtures.json),
verify the downloaded SHA-256, then run both commands from the repository root.
Use a new JSON path for each export.

```powershell
$inputFile = 'assignment-assignments-project2000-mpp9.mpp'
dotnet run -c Release --project Sources/OfficeIMO.Project.IndependentVerification -- raw-work $inputFile work.json
dotnet run -c Release --project Sources/OfficeIMO.Project.Verification -- raw-work $inputFile work.json
```

The reference has five regular work intervals, including a lunch break and a weekend.
The export requires raw work in minutes and rejects an empty result.
`raw-work` does not infer a curve from scalar work totals.
