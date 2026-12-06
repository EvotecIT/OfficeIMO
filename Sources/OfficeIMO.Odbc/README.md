# OfficeIMO.Odbc

OfficeIMO.Odbc lets Windows x64 applications query an `.xlsx` workbook through ODBC. Each worksheet becomes a read-only table, with its first row supplying column names. The driver takes a snapshot when a physical connection opens. Open a new physical connection to see changes made to the workbook.

OfficeIMO.Excel reads the workbook. DbaClientX supplies an embedded SQLite engine for SQL queries against the snapshot. Users do not need Microsoft Office, the Microsoft Excel ODBC driver, a database server, or a SQLite database file.

## Obtain the Windows x64 driver

The [Excel ODBC contracts workflow](https://github.com/EvotecIT/OfficeIMO/actions/workflows/odbc-contracts.yml) provides a versioned Windows x64 ZIP and a SHA-256 sidecar for successful runs. The job runs the Windows Driver Manager tests against the extracted archive before uploading it. The archive has both DLLs, licensing notices, and a manifest with the source commit, resolved package versions, and file hashes.

Compare the ZIP's `Get-FileHash -Algorithm SHA256` output with the digest in its `.zip.sha256` sidecar before extracting it. Keep both DLLs from the same archive together. The driver runs in a 64-bit Windows application without a .NET installation.

Build from source on Windows x64 using the repository's .NET SDK and Visual Studio Build Tools' **Desktop development with C++** workload, which NativeAOT requires:

```powershell
dotnet publish Sources/OfficeIMO.Odbc/OfficeIMO.Odbc.csproj -c Release -r win-x64 -p:OfficeIMOOdbcNative=true -o artifacts/odbc
```

## Register, upgrade and remove

Deploy `OfficeIMO.Odbc.dll` and `e_sqlite3.dll` together in a trusted directory. The PDB and XML files in source builds are optional debugging and API documentation artifacts.

Windows resolves the `DRIVER` connection attribute through its driver registry. Register the deployed DLL from an elevated **64-bit PowerShell** session, choosing a stable installation path:

```powershell
$driverPath = (Resolve-Path './artifacts/odbc/OfficeIMO.Odbc.dll').Path
$driverKey = 'HKLM:\SOFTWARE\ODBC\ODBCINST.INI\OfficeIMO Excel'
New-Item -Path $driverKey -ErrorAction Stop
New-ItemProperty -Path $driverKey -Name Driver -Value $driverPath -PropertyType String
New-ItemProperty -Path $driverKey -Name APILevel -Value '0' -PropertyType String
New-ItemProperty -Path $driverKey -Name FileUsage -Value '2' -PropertyType String
New-ItemProperty -Path $driverKey -Name DriverODBCVer -Value '03.00' -PropertyType String
New-ItemProperty -Path $driverKey -Name ConnectFunctions -Value 'NYN' -PropertyType String
New-ItemProperty -Path $driverKey -Name CPTimeout -Value '0' -PropertyType String
New-ItemProperty -Path 'HKLM:\SOFTWARE\ODBC\ODBCINST.INI\ODBC Drivers' -Name 'OfficeIMO Excel' -Value Installed -PropertyType String
```

For an upgrade, close the applications that use the driver. Extract the new archive to a separate versioned directory and update the existing registration's `Driver` value to the new DLL path. Keep the prior directory until a connection and query succeed. To roll back, close the clients and restore the previous `Driver` value.

To uninstall, close the applications that use the driver, remove the `OfficeIMO Excel` driver key and its matching value under `ODBC Drivers`, then remove the deployed files. NativeAOT libraries stay loaded until their host process exits.

## Connect and query

Use a connection string with an absolute local workbook path:

```text
DRIVER={OfficeIMO Excel};DBQ={C:\Data\Customers.xlsx};ReadOnly=1;
```

Braces protect paths containing semicolons; double any `}` inside a braced value. Use `SQLDriverConnect` with `SQL_DRIVER_NOPROMPT`. The connection attributes are `DRIVER`, `DBQ`, and optional `ReadOnly=1`. Registered DSNs and connection dialogs are not supported.

For a worksheet named `Customers` with `Name`, `Country`, and `Amount` headers:

```sql
SELECT "Name", "Amount"
FROM "Customers"
WHERE "Country" = ?
ORDER BY "Amount" DESC
```

Queries use SQLite's SELECT syntax and positional ODBC `?` parameters. Quote worksheet and column identifiers with double quotes. Table names are the worksheet names, without an Excel `$` suffix.

The driver uses `SQL_NOSCAN_ON`: it does not translate ODBC date, time or function escapes. Use SQLite literals and functions. Input parameters support matching C and SQL types for text, bit, signed integers, floating-point numbers, dates and timestamps, including `SQL_C_DEFAULT`. Text can use ANSI or Unicode C buffers. Cross-type conversions, such as binding C text as SQL integer, return `07006`; bind an integer buffer instead. Text values must fit the declared SQL column size, and timestamp values must be exactly representable at the declared precision of zero through seven fractional digits.

Binary query results can be read as bytes or as hexadecimal text. Request `SQL_C_BINARY` only for binary SQL results; converting other result types to binary is unsupported. Numeric-to-text buffers must preserve the whole part of the number. Text-to-number reads require a numeric literal and reject values outside the target type's range.

An application using `System.Data.Odbc` can execute that query as follows:

```csharp
using System.Data.Odbc;

using var connection = new OdbcConnection(
    @"DRIVER={OfficeIMO Excel};DBQ={C:\Data\Customers.xlsx};ReadOnly=1;");
connection.Open();
using var command = connection.CreateCommand();
command.CommandText = "SELECT \"Name\", \"Amount\" FROM \"Customers\" WHERE \"Country\" = ?";
command.Parameters.Add("country", OdbcType.NVarChar, 32).Value = "Poland";
using var rows = command.ExecuteReader();
while (rows.Read())
    Console.WriteLine($"{rows.GetString(0)}: {rows.GetDouble(1)}");
```

`SQLTables`, `SQLColumns`, `SQLDescribeCol`, and `SQLGetTypeInfo` expose metadata for import tools. Unicode and ANSI entry points, input parameters, bound columns, chunked column reads, forward-only cursors, and cancellation are supported. ANSI data and metadata use the Windows ANSI code page. If a value contains a character outside that code page, conversion fails with `22018`. Use the Unicode APIs or request `SQL_C_WCHAR` to retrieve the original text. Applications can reuse the completed connection string returned by `SQLDriverConnect`. For `SQLColumns`, pass the workbook filename literally as the catalog. Table and column filters support ODBC search patterns.

Each connection serializes access to its snapshot and cursors. Separate connections operate independently. The registration example disables Driver Manager pooling for this driver so a reconnect sees the current workbook. If the application has its own pool, dispose of the underlying connection or restart the client to force a new snapshot. The query timeout applies to execution and active fetches, excluding time the application spends processing returned rows. An expired query deadline returns `HYT00`, an explicit cancellation returns `HY008`, and an expired snapshot-import deadline returns `HYT01`. The driver implements this documented ODBC subset and does not claim full Core interface conformance; applications can check individual functions with `SQLGetFunctions`.

## Data and limits

Column types are inferred across the complete worksheet. Numeric columns become doubles, Boolean columns become bits, dates become timestamps, and mixed columns become invariant text. Missing cells are SQL NULL; an explicit empty text cell is an empty string. Formula values use the workbook's saved results; the driver does not calculate formulas or run macros.

OfficeIMO.Excel supplies generated names for empty headers and disambiguates duplicate headers. The resulting column names must be unique ignoring case and at most 255 characters. Worksheet names must be unique ignoring case and must not start with `sqlite_`. The driver accepts `.xlsx` files on local absolute paths. UNC paths, mapped network drives and paths through reparse points are rejected. The workbook filename is the ODBC catalog name.

| Limit | Value |
| --- | --- |
| Source workbook | 64 MiB |
| Worksheets | 64 |
| Columns per worksheet or query result | 256 |
| Imported data rows across the workbook | 100,000 |
| Imported cells across the workbook | 1,000,000 |
| Imported text across the workbook | 32 Mi characters |
| SQL statement | 64 Ki characters; one SELECT |
| Parameters | 256 scalar input values |
| Result rows | 100,000, or a lower `SQL_ATTR_MAX_ROWS` |
| Snapshot import cancellation deadline | 60 seconds, observed during file reads, parsing and row import |
| Query deadline | 30 seconds by default; configurable up to 300 seconds |
| Open driver connections | 32 per process |
| Driver handles | 4,096 per process |

Driver calls are serialized within each connection; independent connections can make progress concurrently. `SQLCancel` can interrupt a running query from another thread. Each statement has its own query reader. For chunked column reads the connection can retain one partially read value of up to 1 MiB. Larger values remain readable without that cache. The driver buffers workbook data for import, so it is intended for bounded spreadsheet imports rather than large database workloads. Opening a filesystem handle and reading its attributes use synchronous platform calls; the cancellation deadline is not a hard wall-clock bound on those calls.

Prepared-result metadata is inspected without evaluating the query or reading bound parameter buffers. A result expression whose type depends on its value reports `SQL_UNKNOWN_TYPE` until execution supplies a value; worksheet columns retain their declared types. Metadata inspection does not open a fetch cursor.

The driver rejects writes, transactions, SQL batches, CTEs, PRAGMA/ATTACH commands, stored procedures, asynchronous ODBC execution, parameter arrays, explicit descriptors, scrollable cursors, and row arrays larger than one. It does not translate another database's SQL dialect or schema conventions. Compatibility with a specific business application depends on the ODBC operations and SQL that application uses. Entity Framework needs an appropriate provider; an ODBC driver alone does not supply one.

## Verify

The optional driver and its verification projects stay outside the main solution so ordinary OfficeIMO consumers do not acquire SQLite. Run managed contracts, publish the native driver, build the independent .NET client, then exercise both clients through Windows' driver manager:

```powershell
dotnet test Sources/OfficeIMO.Odbc.Tests/OfficeIMO.Odbc.Tests.csproj -c Release
dotnet publish Sources/OfficeIMO.Odbc/OfficeIMO.Odbc.csproj -c Release -r win-x64 -p:OfficeIMOOdbcNative=true -o artifacts/odbc
dotnet build Sources/OfficeIMO.Odbc.Verification/OfficeIMO.Odbc.Verification.csproj -c Release -o artifacts/odbc-client
python Sources/OfficeIMO.Odbc.Verification/native_smoke.py --driver artifacts/odbc/OfficeIMO.Odbc.dll --ado-consumer artifacts/odbc-client/OfficeIMO.Odbc.Verification.dll
```

The verification creates its own workbook and a private registry hive, redirects registry lookup only inside its child test processes, and removes both afterward. It does not require administrator rights or modify installed ODBC drivers. It checks Unicode, numeric and null values, parameter and column binding, metadata, truncation, timeout and cancellation diagnostics, and that queries leave the source workbook unchanged. Both clients verify that replacing a workbook leaves an open snapshot intact and that a new physical connection sees the replacement.
