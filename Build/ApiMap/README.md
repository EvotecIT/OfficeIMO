# API map

The API map records how the public PowerShell and C# API changes between breaking releases. It is the source for the upgrade guide in `Docs/Migration`, the [Upgrading page](https://officeimo.com/upgrading/) on officeimo.com, the replacement test, and the removed-command hints in PSWriteOffice. Edit the map, not the generated outputs.

- `powershell/{area}.json` and `csharp/{package}.json`: the 3.6 redesign described in the [API design](../../Docs/officeimo.api-design.md), with the target commands and the old-to-new mapping for each PSWriteOffice area and C# package.
- `{version}/`, from 4.0 on: the changes in that release, one file per package or area, described under [Release notes for 4.0 and later](#release-notes-for-40-and-later).

## Release notes for 4.0 and later

Each version folder holds `release.json` and one file per package or area. Package-level changes (target frameworks, package moves and merges, the Open XML SDK) have their own file, so two pull requests only conflict when they change the same package. [`upgrade.schema.json`](upgrade.schema.json) describes both file shapes.

`release.json` names the version, the `baseline` release its changes are measured from, an `intro` in Markdown, and `files`: the area files in reading order. An area file has an `id` that matches its file name, a `title`, the `packages` it covers (`["*"]` for every package), an optional `intro`, optional `groups` (`title` and `intro`) that split the page, and `entries`:

| Field | Meaning |
| --- | --- |
| `id` | Lowercase words joined by hyphens, unique in the file. Used for links on the website. |
| `title` | Short Markdown heading for the change. |
| `action` | `remove`, `rename`, `merge`, `move`, `seal`, `readonly`, `property`, `internalize`, `change`, `behavior` (compiles but behaves differently), `package` or `framework`. The website filters by it. |
| `group` | The group the entry belongs to, when the file has groups. |
| `old` | The 3.x API names the entry affects, when there are specific ones. |
| `new` | The API names to use instead. The website links each one to its API page. |
| `replacement` | Markdown: what to change, and why when it is not obvious. No headings. With `renames`, one or two sentences on the rule; the table carries the names. |
| `renames` | Optional list of `old` and `new` names, plain code without backticks, with an optional Markdown `note` per row. Use it when an entry maps several names; the guide and the website show it as a Before/After table. |
| `reason` | Optional, when the reason does not fit the replacement text. |
| `example` | Optional `language` (`csharp` or `powershell`), `before` and `after`. The `after` code must compile against the release. |

Generate the Markdown after editing, and check it in CI:

```powershell
./Build/ApiMap/New-MigrationGuide.ps1 -Version 4.0          # writes Docs/Migration/4.0
./Build/ApiMap/New-MigrationGuide.ps1 -Version 4.0 -Check   # fails when Docs/Migration/4.0 is out of date
```

The website reads the same files at build time through `Website/scripts/Build-Releases.ps1`. A breaking change also needs a change file that lists its entries under `breaking`; [`Build/Changes/README.md`](../Changes/README.md) describes the rule.

## PowerShell file

```json
{
  "area": "excel",
  "commands": [
    {
      "name": "Import-OfficeExcel",
      "alias": null,
      "status": "existing",
      "synopsis": "Reads rows from a worksheet, range or table as objects.",
      "outputType": "PSCustomObject",
      "parameterSets": [
        {
          "name": "Path",
          "default": true,
          "parameters": [
            { "name": "Path", "type": "string[]", "mandatory": true, "position": 0, "pipeline": "none", "wildcards": true },
            { "name": "Sheet", "type": "OfficeSheetSelector", "mandatory": false }
          ]
        }
      ],
      "notes": "Optional implementation notes."
    }
  ],
  "map": [
    {
      "old": "Get-OfficeExcelData",
      "kind": "cmdlet",
      "action": "merge",
      "new": "Import-OfficeExcel",
      "parameterSet": "Path",
      "parameters": { "SheetIndex": "Sheet", "SheetName": "Sheet" },
      "hint": "Import-OfficeExcel -Path .\\Book.xlsx -Range A1:D20",
      "reason": "Four commands read rows; one command with -Sheet, -Range and -Table covers them."
    }
  ]
}
```

`commands` lists every command the area has after the redesign, with its complete parameter sets. Each command also carries `examples`: a list of `{ "title", "description", "code" }` objects, at least two per command (the smallest useful call and a realistic job). Help pages are generated from them, and the validator parses each one and checks every OfficeIMO command and parameter it uses against the target surface. Common parameters (`-Verbose`, `-WhatIf`, …) are not listed; a command that supports `-WhatIf` says so with `"shouldProcess": true`.

Parameter `pipeline` values are `none`, `byValue`, `byPropertyName`, or `byValueAndPropertyName`, matching the native PowerShell binding flags.

Each `map` entry covers one current command or alias:

| Field | Meaning |
| --- | --- |
| `old` | Current command or alias name |
| `kind` | `cmdlet` or `alias` |
| `action` | `keep` (same name), `rename`, `merge` (folded into another command), `parameter` (became a parameter or parameter set of another command), `cross-format` (moved to a `Verb-OfficeDocument*` command), or `remove` |
| `new` | The replacing command or alias; `null` only for `remove` |
| `parameterSet` | The parameter set of `new` that replaces it, when relevant. Alternatives are written `A | B`; a parenthesized note after the name is allowed, as in `Path (-To Pdf)` |
| `parameters` | Renamed, moved or removed parameters: `"Old": "New"`; `"Old": "Other-OfficeCommand -Parameter"` when it moved to another command; `"Old": "Options.Property"` when it moved into the `-Options` object; `"Old": null` when removed |
| `hint` | One line shown when a script calls a removed or renamed command |
| `reason` | Why it changed. Required for every action except `keep` |

Every current command and alias appears exactly once in `map`. A retired alias may point to a command instead of a new alias.

Run `Test-ApiMap.ps1` after every change. It checks coverage, targets, parameter sets, moved parameters, approved verbs, alias rules and banned parameter names.

`remove` means the capability is gone and needs a reason that holds up to review; duplicates are `merge`, not `remove`.

## C# file

```json
{
  "package": "OfficeIMO.Word",
  "changes": [
    {
      "old": "OfficeIMO.Word.WordDocument.AsFluent()",
      "kind": "method",
      "action": "remove",
      "new": null,
      "replacement": "Use the WordDocument object model directly.",
      "reason": "One authoring model per format."
    }
  ],
  "packageMoves": [
    { "from": "OfficeIMO.Word", "to": "OfficeIMO.Word.Pdf", "scope": "Layout/ (PDF export)", "reason": "Format packages do not carry other format engines." }
  ]
}
```

`kind` is `type`, `method`, `property`, `constructor`, `enum`, `namespace` or `package`. `action` is `rename`, `remove`, `move`, `merge`, `change` (signature or return type) or `internalize`.


## Shipped public API baselines

Core, Word, Excel, PowerPoint, Access, Pdf, Markdown, Yaml, Toml and the `OfficeIMO` front door use
`Microsoft.CodeAnalysis.PublicApiAnalyzers` as a private build dependency. The
compiler checks public declarations and their nullable annotations against each
package's `PublicAPI.Shipped.txt` and `PublicAPI.Unshipped.txt`. Normal builds keep
`TreatWarningsAsErrors` enabled, so unrecorded additions and removals fail.

Review an intentional API change with its C# map entry. Record additions and
removals in the unshipped file; promote accepted declarations to the shipped
baseline for the release. `New-PublicApiBaseline.ps1` can bootstrap a baseline
from the compiler's RS0016 SARIF declarations. It does not modify source or
suppress other diagnostics.

The common shipped file applies to every target. A deliberate framework-specific
surface can use `PublicAPI/<target-framework>/PublicAPI.Shipped.txt`; the build
selects it only for that framework. Run all supported framework builds when
changing a public declaration. The Windows-only net472 target and the existing
restore-lock selection remain unchanged.

## 4.0 fluent ledger

`FluentLedger/` inventories every exported member of the authoring receivers from the built assemblies and
classifies its 4.0 form under the fluent API proposal (#3344). Its generated output is in `fluent/`; the tool's
README explains the treatments and how the caller migration uses them.
