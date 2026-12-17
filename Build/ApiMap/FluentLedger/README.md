# 4.0 fluent symbol ledger

The ledger lists every exported member of every authoring receiver, one row per overload, and gives each its 4.0
form under the [#3344](https://github.com/EvotecIT/OfficeIMO/issues/3344) language and migration maps. It is read
from the built assemblies, not grepped from source, so it can be regenerated once the Open XML SDK removal has
changed the engines. Its output is [`Build/ApiMap/fluent`](../fluent/README.md): one JSON file per package and a
generated summary. Edit the rules or `fluent-ledger.json`, never the output.

## Regenerate

The ledger covers every package the release publishes: the keys of `ExpectedVersionMap` in
`Build/project.build.json`. `fluent-ledger.json` lists each of them under `packages` or under `exclusions` with the
reason it has no authoring surface, and the tool stops when a released package is in neither list or a listed one is
not released. A package is read only for the frameworks its project targets, so a `net10.0`-only package is skipped
in the `netstandard2.0` pass.

Build the Release solution for every configured framework, then run the tool:

```sh
dotnet build OfficeIMO.slnx -c Release -m:2
dotnet run --project Build/ApiMap/FluentLedger -c Release -- .
```

`--framework <tfm>` (repeatable) overrides the configured frameworks, `--config` and `--output` override the paths.
The configured set is `net10.0` and `netstandard2.0`; a row present in only some of them lists them in
`frameworks`. `net472` builds only on Windows, so the committed ledger does not cover it. On Windows, add
`--framework net10.0 --framework netstandard2.0 --framework net472` to include it; a package that targets `net472`
but was not built for it stops the run rather than being skipped.

The tool reuses the surface inventory's metadata loader and source matcher (`../SurfaceAnalysis`). Source is read
only to find each member's file and line and what its body returns.

## Consumer checks

For each framework the ledger compiles property calls on public, non-generic classes marked `[Fluent]` and on options, requests, limits and settings classes even if a generator attribute is missing. It checks writable properties classified as `generated` with a typed value in the receiver namespace and respects explicit `[NoFluent]` exclusions. Each call must bind unambiguously and return the concrete receiver, including inherited generic extensions. The full Linux build runs this check against both release surfaces. The inventory also describes generation candidates outside these families.

## What is in scope

A public class, struct or interface is an authoring receiver when it has a public settable property, or a public
instance method that is `Set...`, `With...`, `Add...` or returns the receiver, or when a public extension method
targets it that way. Exceptions and attributes are left out. Every public member of a receiver gets a row:
methods, extension methods (listed under the type they extend, with `declaredIn` naming the static class),
constructors, properties, indexers, fields and events. A static class appears only when `fluent-ledger.json` has a
decision or retirement for it. A member inherited from a base type appears once, under the type that declares it.

## Row fields

| Field | Meaning |
| --- | --- |
| `id` | Documentation comment ID: the stable key for codemods (`DocumentationCommentId.GetFirstSymbolForDeclarationId`). |
| `receiver`, `declaredIn` | The configured type and, for an extension method, the static class declaring it. |
| `kind`, `member`, `signature`, `returns` | The current exported shape, including parameter names and defaults. |
| `treatment` | The 4.0 form (below). |
| `proposed` | The 4.0 call for `rename`, `generate*`, `retire` and decisions that already have a proposal. |
| `powerForge` | What PowerForge.Generators produces for the member once its receiver is `[Fluent]` (below). |
| `semantics` | What the body returns: `returns-receiver` (mutation), `returns-new` (copy), `mixed`, `delegates`, `void` or `no-source`. |
| `reason` | Why, when the treatment alone does not say. |
| `flags` | Extra facts and decision codes (below). |
| `frameworks` | Present only when the member is missing from some configured framework builds. |
| `source` | File and line of the declaration. |

## Treatments

| Treatment | 4.0 form |
| --- | --- |
| `rename` | A `Set...` configuration method becomes the property-named extension in `proposed` (`SetBold` to `Bold()` / `Bold(false)`). Also property renames from `fluent-ledger.json`. |
| `generate` | A public settable property gets a generated `X(value)` extension; `bool` and `bool?` get `X(bool value = true)`, `IsX` becomes `X()`. Assignment keeps working. |
| `generate-nested` | A read-only property holding an option object gets `X(o => ...)`, configured in place. |
| `generate-verb` | A delegate-valued property gets a method named by a verb (`[Fluent("FormatLabels")]`), never a same-named call, which would invoke it. |
| `keep-action` | An explicit editing action keeps its verb (`ApplyTheme`, `ReplaceAll`, `RemoveX`), including keyed `Set...` writes. |
| `keep-copy` | A genuine `With...` copy keeps its name and copy semantics. |
| `keep-add` | `Add...` keeps returning the created native child. |
| `keep-lifecycle` | Constructors, static factories, `Create`/`Load`/`Save` and disposal. |
| `keep-conversion` | `To...`, `SaveAs...`, `Convert...`, export and import adapters. |
| `keep-selector` | Getters, indexers and `Get`/`Find`/`Is...` reads. |
| `keep-property` | Init-only or non-public setters: initializer or read-only state. |
| `keep-fluent` | Already returns the receiver under a property-named or content-scope name (`Margins(...)`, `Paragraph(...)`). |
| `keep` | Object contracts, operators, overrides and other domain members. |
| `retire` | Removed in 4.0; `proposed` is the replacement. |
| `decision` | Needs a decision before the rename; the code is in `flags`. |

## Flags

Decision codes: `name-collision` (the 4.0 name already names a method, static factory, nested type or event on
the receiver or a derived receiver), `returns-other` (a `Set...` that returns something other than the receiver
or `void`), `with-mutates` (a `With...` that returns the same mutated receiver), `use-prefix` (`Use...`
configuration, which #3344 has no family for), `bare-set` (`Set(...)` with nothing to name), `static-set`,
`set-returns-copy`, `generic-set` (a generic `Set...<T>`, whose type parameters a generated mutator call does not carry),
`getter-wraps` (a read-only option property whose getter builds a new object through a constructor that may copy
it, or from state whose type is not known to be a reference), `struct-property` (a setter on a value type, which an extension would apply to a copy),
`public-field`, and the open #3344 decisions configured in `fluent-ledger.json` (`pdf-run-factories`,
`markdown-shorthand`, `word-run-type`, `conversion-request`).

Facts: `void-setter` (the 4.0 extension returns the receiver where the method returned nothing), `no-property`
(no property of that name, so the extension must call a mutator), `multi-value` (a `Set...` with several values
and no matching property, renamed with its arguments), `keyed-set` (the first argument addresses what is written,
so it stays an action), `merges-set` (a property whose `Set...` method maps to the same extension: one generated
method), `is-prefix`, `property-rename`, `struct-receiver` (a value-type handle: the extension must call a handle
mutator), `interface-member`, `init-only`, `non-public-setter`, `set-method`, `collection`, `returns-parent`,
`returns-void`, `getter-computed` (a collection getter that builds the list each time, so adding to it is lost),
`collection-collision` (a collection's one-item or range method name is already a method), `getter-copies` (a read-only option property whose getter returns a copy or a detached new object, so it gets no in-place
callback), `getter-view` (the getter returns a new wrapper over the receiver or a reference it holds, so the callback
edits the receiver), `copy-unverified` (a `With...` on a mutable type whose body was not proven to copy),
`matches-property` and `callback`.

## PowerForge.Generators

The extensions come from [PowerForge.Generators](https://github.com/EvotecIT/PSPublishModule/tree/main/PowerForge.Generators),
the build-time generator ConsoleMonster and the other Evotec libraries already use, referenced with
`PrivateAssets="all"` so it adds no runtime dependency. A receiver opts in with `[PowerForge.Fluent.Fluent]`; every
public settable property then gets `X(value)` (`X(bool value = true)` for a `bool`, `IsX` becoming `X`), a settings
object gets `X(o => ...)` configured in place, and an `ICollection<T>` gets one-item and range methods named after
the singular. `[Fluent("Name")]` renames a method, `[Child("Name")]` renames a collection's one-item methods and
`[NoFluent]` leaves a member out; a collision is build error PFF002.

`[FluentMutator]` on an internal `Set...` method generates the property-named method that calls it, with the same
parameters and defaults, so a write path without a public setter or with several values becomes `Resolved()` or
`Zones(left, center, right)`. `[Fluent]` on a struct generates by-value extensions for its mutators that return the same
handle, and `[Fluent]` on a public nested class gives it its own methods. A getter that builds a new object on every
read gets no in-place or add-item methods (PFF015).

`powerForge` records the outcome per row for PowerForge.Generators 3.0.198:

| Value | Meaning |
| --- | --- |
| `generated` | A property setter (`bool` and `bool?` get `X(value = true)`), or a `Set...` method with one value of the type of a property with a public setter (the method then retires). |
| `generated-configure` | `X(o => ...)` on a read-only settings property, including an abstract settings type, which is configured only when set. |
| `generated-collection` | One-item and range methods on a stored collection. |
| `configure` | A delegate property: set through the shared `Configure(x => x.Prop = ...)`; `[Fluent("Verb")]` only where a direct verb reads better. |
| `[FluentMutator]` | A `Set...` method with no public setter behind it, or with several values, or on a value-type handle: mark it and make it internal. |
| `[FluentMutator("Name")]`, `[Fluent("Name")]` | The generated name collides (`name-collision`): PFF002 until it is renamed or left out. Also a configured property rename (`property-rename`). |
| `[Fluent]` | A live view over the receiver (`getter-view`) whose getter builds a new wrapper: the generator would leave it out (PFF015). |
| `[Child("Name")]` | A collection whose one-item or range name is taken (`collection-collision`). |
| `PFF015` | Left out by the generator: a getter that copies (`getter-copies`), or a collection that is computed (`getter-computed`) or read-only. |
| `gap:generic-mutator` | A generic or static `Set...` method: `[FluentMutator]` takes only non-generic instance methods. |
| `gap:receiver-shape` | A static or generic non-sealed type, or one nested in a generic or non-public type. |

## Migrating callers

The rename runs after the SDK removal, against a regenerated ledger. It is mechanical because every row is keyed
by `id` and carries its `proposed` call.

1. **Add before removing.** Reference PowerForge.Generators, mark the receivers `[Fluent]` and add the attributes the
   `powerForge` field names. A `gap:` row is a generator change, made in PSPublishModule. The generated `Bold()` coexists with
   the public `SetBold()` (different names), so every caller still compiles.
2. **Rewrite C# callers with a Roslyn codemod.** It opens each project with `MSBuildWorkspace` (Microsoft.Build.Locator
   and Microsoft.CodeAnalysis.Workspaces.MSBuild, build-time only), resolves every `rename` and `retire` row from its
   `id` in the engine compilation, and finds references with `SymbolFinder`. A `rename` reference becomes the
   `proposed` name with the same arguments; a named argument is renamed when the proposed parameter name differs
   (`isBold:` to `value:`), and a renamed property (`Strike` to `Strikethrough`) is rewritten where it is accessed.
   A `retire` or unresolved `decision` reference is not rewritten: the codemod lists it with the replacement and
   fails until none remain. Projects, in this order:
   - engines and converters that call each other (`OfficeIMO.*`), so internal callers move first;
   - tests (`*.Tests`, `*.Verification`, `*.AotSmoke`, benchmarks);
   - `OfficeIMO.Examples`, Studio, `OfficeIMO.Tool`, `OfficeIMO.Workflows` and the other hosts;
   - PSWriteOffice's C# cmdlets and services (`PowerShell/PSWriteOffice/Sources`). Cmdlet names, parameters and
     output stay as they are.
   - `Build/DocumentationExamples/*` (they are projects), then `powerforge docs sync --config Build/docs-sync.json --apply`
     regenerates the README and guide blocks from them.
3. **Rewrite code that is not a project by syntax.** Fenced `csharp` blocks in `Docs/` and `Website/content/docs`
   and PowerShell scripts that call .NET members (`$paragraph.SetBold()`, found with the PowerShell AST) have no
   semantic model. Their calls are renamed only when the member name maps to one 4.0 name for every receiver in
   the ledger; any other call is reported. `Build/Test-DocsCodeExamples.ps1` then compiles the website blocks and the
   Pester tests cover the scripts.
4. **Remove the old surface.** Make the `Set...` methods internal (they stay the canonical write paths) or
   delete them where a property setter already is the write path, rebuild, and regenerate the ledger: no public
   `rename` rows may remain.
5. **Generate the migration notes.** Describe the applied renames in the package's file under `Build/ApiMap/4.0`;
   `New-MigrationGuide.ps1 -Version 4.0` builds `Docs/Migration/4.0` from it.

`.SetBold(` is a useful progress indicator while this runs, not a measure of completeness: the ledger is.
