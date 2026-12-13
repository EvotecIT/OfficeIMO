# Microsoft Access desktop oracle

Access version 16.0, executable build 16.0.20625.20142 (x64), created
`Batches.accdb` and `Batches.mdb` as fresh ACE 12 and Jet 4 databases. A
separate DAO connection reopens each file read-only and captures the saved
query and its ordered row values in the adjacent JSON. The content is
synthetic. Neither file contains macros or VBA, and automation forces macros
off. The script does not change trusted locations.

Run `Build/Project/New-AccessProjectOracle.ps1 -Product Access -OutputDirectory
<fresh-directory>` in Windows PowerShell to regenerate the pairs. The portable
tests check native row reading, saved query reconstruction and exact
same-profile preservation. Cross-generation Access conversion remains outside
this evidence.

## Saved action queries

`LocalQueries.mdb.gz` and `LocalQueries.accdb.gz` contain synthetic Jet 4 and
ACE 12 files after a Microsoft Access 16.0 design save. OfficeIMO creates
the tables and query definitions. Access saves the definitions with active
content disabled. DAO inspects the SQL and parameter types without running
the queries. The portable tests exercise replacement and rollback, including
the extra UPDATE predicate argument and the DELETE options record.

Run `Sources/OfficeIMO.Access.Verification/Test-NativeQueries.ps1` with fresh
`-OutputDirectory` and `-ArtifactsDirectory` paths in Windows PowerShell.
Compress the resulting `local.mdb` and `local.accdb` individually with gzip.
Use the files whose hashes match `localEdits` in the generated `queries.json`.
Native timestamps and predicate arguments can differ between runs.

## Delimited action parameters

The two `DelimitedActions` fixtures start from the corresponding decompressed
`LocalQueries` database. DAO 16 saves the following definitions through
`QueryDef.SQL` without executing them. Replace `ChangeById` with the UPDATE and
`RemoveById` with the DELETE. For the ACCDB file, omit the brackets
around `NewName` in the declaration only. Compress each closed database with gzip.

```sql
PARAMETERS [MatchId] Long, [NewName] Text(255);
UPDATE [Customers] SET [Last Name] = [NewName] WHERE [Customers].[CustomerId] = [MatchId];
```

```sql
PARAMETERS [MatchId] Long;
DELETE FROM [Customers] WHERE [Customers].[CustomerId] = [MatchId];
```

## Delimited SELECT parameters

For each `DelimitedSelect` fixture, decompress the matching `LocalQueries`
file. Use DAO 16 to assign these definitions to `AddedLookup` and `ByName`
respectively through `QueryDef.SQL`. For ACCDB, remove the brackets around
`PickPrice` in the declaration only. Close the database and compress it with gzip.

```sql
PARAMETERS [InputId] Long;
SELECT [Customers].[CustomerId], [Customers].[Price]
FROM [Customers] WHERE [Customers].[CustomerId] = [InputId];
```

```sql
PARAMETERS [PickId] Long, [PickPrice] Currency;
SELECT [Customers].[CustomerId], [Customers].[Last Name] AS ContactName, [Customers].[Price]
FROM [Customers]
WHERE [Customers].[CustomerId] = [PickId] AND [Customers].[Price] = [PickPrice]
ORDER BY [Customers].[Last Name];
```

## Saved inner joins

For `Joined.mdb.gz` and `Joined.accdb.gz`, decompress the matching `LocalQueries`
file. Assign these definitions to `ByName` and `AddedLookup` respectively with
DAO 16 `QueryDef.SQL`. Close the database and compress it with gzip.

```sql
SELECT [Customers].[CustomerId], [Customers].[Last Name] AS ContactName, [Other].[ItemId] AS Product
FROM [Customers] INNER JOIN [Other] ON [Customers].[CustomerId] = [Other].[ItemId];
```

```sql
SELECT [Other].[ItemId], [Customers].[Price]
FROM [Other] INNER JOIN [Customers] ON [Other].[ItemId] = [Customers].[CustomerId];
```

For `OuterJoins.mdb.gz` and `OuterJoins.accdb.gz`, repeat this procedure
from the same `LocalQueries` inputs. Change `INNER JOIN` to `LEFT JOIN` in
`ByName` and `RIGHT JOIN` in `AddedLookup`. Keep table and key order unchanged.

## Parameterized joins

For `OrderedJoins.mdb.gz` and `OrderedJoins.accdb.gz`, use the same local
query files and DAO procedure. Save the following queries as `ByName` and
`AddedLookup`. For ACCDB use `Text(255)` in place of `Text` in the second
declaration to cover the explicit width produced by a DAO resave.

```sql
PARAMETERS [PickId] Long, PickPrice Currency;
SELECT [Customers].[CustomerId], [Customers].[Last Name] AS ContactName, [Other].[ItemId] AS Product
FROM [Customers] LEFT JOIN [Other] ON [Customers].[CustomerId] = [Other].[ItemId]
WHERE [Other].[ItemId] = [PickId] AND [Customers].[Price] = [PickPrice]
ORDER BY [Customers].[Last Name] DESC, [Other].[ItemId];
```

```sql
PARAMETERS PickName Text;
SELECT [Other].[ItemId], [Customers].[Price]
FROM [Other] RIGHT JOIN [Customers] ON [Other].[ItemId] = [Customers].[CustomerId]
WHERE [Customers].[Last Name] = [PickName]
ORDER BY [Other].[ItemId] DESC;
```

## Imported navigation groups

`CustomGroups.mdb.gz` and `CustomGroups.accdb.gz` contain synthetic query
catalogs with a navigation pane imported by Access 16.0. Two queries have
shortcuts in the built-in Queries group and a custom group. One shortcut
uses the alias `Customer shortcut`. The import assigns fresh navigation IDs.

The same verification script exports the default pane, adds the two
shortcuts to the exported XML and imports it with active content disabled.
Compress `custom.mdb` and `custom.accdb` individually with gzip. Their hashes
are recorded under `navigation.source` in `queries.json`.
