---
title: "Moving to OfficeIMO.Toml"
description: "Move from Tomlyn, CsToml or Tomlet to OfficeIMO.Toml. Check typed settings, edit a port and verify that the comment survives."
order: 61
packages:
  - OfficeIMO.Toml
search_terms:
  - Tomlyn
  - CsToml
  - Tomlet
---

Start with one file your application reads today. Install `OfficeIMO.Toml` in a test consumer and keep the original file as a fixture. Use a typed model to check the settings your application sees. Use the document model when you need to save changes to someone else's file.

## Move a configuration setting

This .NET console example reads a port, changes it and checks both its value and the comment on the same line.

```csharp
using System;
using OfficeIMO.Toml;

const string source = "Port = 8080  # local\n";
var settings = TomlSerializer.Deserialize<Settings>(source);
if (settings?.Port != 8080) throw new InvalidOperationException("Unexpected port");

using var document = TomlDocument.Parse(source);
document.Set("Port", 8443);
string edited = document.ToString();
if (edited != source.Replace("8080", "8443")) throw new InvalidOperationException(edited);
if (TomlSerializer.Deserialize<Settings>(edited)?.Port != 8443)
    throw new InvalidOperationException("The update did not survive reloading");
Console.Write(edited);

public sealed class Settings {
    public int Port { get; set; }
}
```

## Map an existing TOML workflow

| Existing code | OfficeIMO equivalent | Check before switching |
|---|---|---|
| Tomlyn `TomlSerializer.Deserialize<T>` | `TomlSerializer.Deserialize<T>` from `OfficeIMO.Toml` | Qualify the namespace while both libraries are installed. Compare naming policy, date-time handling and unknown members. |
| Tomlyn syntax tree | `using var doc = TomlDocument.Load(path)`, then `Select`, `Set` and `Save` | Compare a one-value edit with the original. Include comments, dotted keys and arrays of tables. |
| CsToml byte input | `TomlDocument.Load(stream)` or `TomlSerializer.Deserialize<T>(stream)` | Use UTF-8. Match the TOML specification version when testing newlines in inline tables and times without seconds. |
| Tomlet object mapping | `TomlSerializerOptions` and a typed model | Check quoted keys containing dots, numbers with separators and local dates. |
| PowerShell object conversion | `ConvertFrom-OfficeToml` in PSWriteOffice | Use `-AsHashtable` when keys differ only by case. Keep dates outside the CLR range in their native TOML representation. |

## Verify the result

Check an invalid fixture as well as a valid one. For example, declaring the same table twice must fail. OfficeIMO checks TOML 1.1 rules while building the document. For a Tomlyn comparison include its syntax parser with semantic validation enabled. Compare typed values separately from whether the parser accepts the file.

Use `document.Select("package[0].name")` for the first array-of-tables entry. A literal key that contains dots needs brackets, as in `document.Select("tool[\"my.plugin\"]")`. When the file is application configuration, check the flattened keys that reach options binding.

See [typed TOML](/docs/toml/read-typed/), [editing](/docs/toml/edit-write/), [configuration](/docs/toml/configuration/) and [benchmark evidence](/benchmarks/toml/).
