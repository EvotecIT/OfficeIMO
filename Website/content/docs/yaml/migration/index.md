---
title: "Moving to OfficeIMO.Yaml"
description: "Move from YamlDotNet, OneYaml, SharpYaml or VYaml to OfficeIMO.Yaml. Check typed settings, edit a port and verify that the comment survives."
order: 56
packages:
  - OfficeIMO.Yaml
search_terms:
  - YamlDotNet
  - OneYaml
  - SharpYaml
  - VYaml
---

Start with one file your application reads today. Install `OfficeIMO.Yaml` in a test consumer and keep the original file as a fixture. Use a typed model to check the settings your application sees. Use the document model when you need to save changes to someone else's file.

## Move a configuration setting

This .NET console example reads a port, changes it and checks both its value and the comment on the same line.

```csharp
using System;
using OfficeIMO.Yaml;

const string source = "Port: 8080  # local\n";
var settings = YamlSerializer.Deserialize<Settings>(source);
if (settings?.Port != 8080) throw new InvalidOperationException("Unexpected port");

using var document = YamlDocument.Parse(source);
document.Set("Port", 8443);
string edited = document.ToString();
if (edited != source.Replace("8080", "8443")) throw new InvalidOperationException(edited);
if (YamlSerializer.Deserialize<Settings>(edited)?.Port != 8443)
    throw new InvalidOperationException("The update did not survive reloading");
Console.Write(edited);

public sealed class Settings {
    public int Port { get; set; }
}
```

## Map an existing YAML workflow

| Existing code | OfficeIMO equivalent | Check before switching |
|---|---|---|
| YamlDotNet `DeserializerBuilder` and `SerializerBuilder` | `YamlSerializer.Deserialize<T>` and `YamlSerializer.Serialize` with `YamlSerializerOptions` | Match property names, aliases and custom converters. Test plain `yes`, `on` and numeric-looking strings against your chosen schema. |
| YamlDotNet `YamlStream` or OneYaml document editing | `using var doc = YamlDocument.Load(path)`, then `Select`, `Set` and `Save` | Compare the diff including anchors, tags, comments, line endings and document markers. Dispose the document after using its nodes. |
| VYaml or OneYaml generated models | A generated `YamlSerializerContext` and its type metadata | Regenerate metadata for each root type. Measure from the same input encoding. |
| SharpYaml representation trees | `YamlDocument.Documents` and each part's `Root` | Check multi-document streams individually. Typed deserialization expects one document. |
| PowerShell `ConvertFrom-Yaml` | `ConvertFrom-OfficeYaml` in PSWriteOffice | Use `-AsHashtable` for case-distinct keys and `-AllDocuments` for a stream. |

## Keep validation separate from editing

For syntax validation, set `YamlLoadOptions.Strict` or use `Test-OfficeYaml -Strict`. The CLI's `yaml lint --strict` makes warnings fail the command. These switches serve different purposes. Default document loading accepts common indentation extensions and warns on duplicate keys. Configuration providers reject keys that collide after flattening.

If a downstream parser rejects an edited file with an empty mapping key, an implicit document boundary or tabs on a blank line, try `document.ToString(new YamlSaveOptions { Reformat = true })` on a copy. Compare the data in the target application before replacing the file. Reformatting can change unrelated lines.

See [typed YAML](/docs/yaml/read-typed/), [editing and merging](/docs/yaml/edit-merge/), [configuration](/docs/yaml/configuration/) and [benchmark evidence](/benchmarks/yaml/).
