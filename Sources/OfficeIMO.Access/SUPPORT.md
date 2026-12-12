# Access support

The public contract covers a typed model, bounded native reading and application inspection, qualified Jet 4/ACE 12/14 VBA editing, unchanged snapshot preservation, and seed-free Jet 4/ACE 12 table creation. [CAPABILITIES.md](CAPABILITIES.md) and [operations.json](operations.json) are generated from `AccessCapabilities.cs`. The executable consumer in `OfficeIMO.Access.Verification` owns the public examples. Offline editing supports related tables, added columns and explicit save-back or copy within the profiles below. Table conversion between Jet 4 and ACE 12 requires the complete database described below.

## Qualified foundation

The library builds for `netstandard2.0`, `net10.0`, and Windows `net472`. The synthetic Jet 4/ACE 12 corpus comes from the installed Microsoft DAO 16 engine, independently reopens read-only, and exports typed schema and values. Its manifest records byte lengths, SHA-256, producer, profile, fixture license and limitations. The separate [Jet 3 corpus](../OfficeIMO.Access.Tests/Fixtures/Jet3/sources.json) contains Apache-2.0 fixture copies from a pinned Jackcess revision and observations from an independent reader.

Foundation tests cover stream ownership and position, byte/page budgets, malformed and unknown headers, cancellation, rollback identity, detached objects, omitted versus null values, binary ownership, reader leases, typed relationships, source replacement and stale reports. They also prove that unsupported saves leave nonexistent destinations and existing streams untouched. A separate public consumer exercises these contracts without internal access.

## Profiles and qualification boundaries

| Profile | Header code / page size | Independent producer evidence | Current operations |
| --- | --- | --- | --- |
| Jet 4 MDB | `1` / 4096 | DAO 16 tables, typed values, indexes, relationships and queries; Access format 9 (2000) and 10 (2002/2003) files; independent creation reopen/edit/save | Catalog/schema/rows, application/VBA inventory, whole-file preservation, qualified VBA persistence and creation; compact designers are preserve-only |
| ACE 12 ACCDB | `2` / 4096 | DAO 16 scalar/fragmented tables, attachments and multivalued fields; independent application exports and creation reopen/edit/save | Same read/preserve/create API, qualified VBA persistence, structured-value reading and qualified version-21 designer metadata |
| Jet 3 MDB | `0` / 2048 | Six independent Jackcess fixtures; schema, typed rows, indexes and query records compared with Jackcess 3.0.1 using Windows-1252 and UTC. Original Access 97 execution is not claimed | Unprotected catalog/schema/rows, inert query records, index definitions and whole-file preservation; legacy property maps and application definitions remain preserve-only |
| ACE 14 | `3`, subversion `1` / 4096 | DAO calculated field and independent value observation; native rich designer and code-behind editing; separate password-required fixture | Unprotected catalog/rows and qualified VBA persistence; calculated payload is exact opaque data with diagnostics. Protected catalogs remain unavailable |
| ACE 16 | `5` / 4096 | DAO BigInt definition and independently observed `5,000,000,000` value | Catalog/rows and native signed 64-bit integers |
| ACE 17 | `6` / 4096 | DAO type `26` values outside ordinary Date/Time range and controlled fractional probe independently read by DAO | Catalog/rows, Large Number and Date/Time Extended with scale-sensitive 100 ns precision |

Generation codes are physical compatibility gates, not a claim about the producing application's marketing version. Modern Access produced the format 9/10 fixtures; this is not execution evidence from original Access 2000/2003 applications. Unknown signatures/generations are rejected before a page size is assumed. Header-only inspection keeps catalogs not decoded, protection not assessed and structure unvalidated beyond alignment. Loading an unprotected supported profile decodes the catalog separately. Path loading rejects cross-family suffixes and compiled/add-in/package/template suffixes; stream loading uses content. No reader operation authenticates users or decrypts protected pages.

## Native reader contract

The reader uses one schema and `DbDataReader` API for MDB and ACCDB. Required system catalogs are separate from selected user tables. The catalog retains unknown object types and exact native records; application inventory and per-object decoding have separate availability. Linked definitions expose redacted connection metadata and never open their targets. Explicit raw catalog records may contain credentials and require caller-controlled handling.

| Feature | Qualified read behavior and evidence |
| --- | --- |
| Catalog and properties | Table/column names, storage flags, database code page/sort metadata and Jet 4/ACE MR2 property maps; Jet 3 KKD and other unqualified maps retain exact bytes and diagnostics |
| Rows | Forward-only owned-page scans with deleted rows skipped, overflow pointers followed, fragmented/grown row layout and declared live-count verification at EOF |
| Indexes and relationships | Primary/unique/foreign flags, ordered fields, descending members and composite cascade relationships; index-root page validation. Index key lookup and constraint execution are outside this reader contract |
| Numeric values | Boolean, Byte, Int16, Int32/AutoNumber, Single, Double, Currency, qualified Decimal precision up to 28 and Large Number Int64. Wider/undeclared Decimal precision retains opaque bytes |
| Text and binary | Jet 4/ACE UTF-16 and compressed Unicode, Polish/Arabic/CJK/emoji, null versus empty, Memo/long text, inline/chained OLE and binary bytes. Jet 3 uses single-byte 1250/1252/437/850/MacRoman maps; independent fixtures cover Windows-1252, with controlled column-byte probes for each map. Unsupported column encodings retain opaque bytes; unsupported catalog encodings remain header-only |
| Dates and identities | Ordinary Date/Time including pre-epoch/leap dates, GUID and extended Date/Time with persisted scale 0–7; dates have unspecified timezone |
| Field presentation | Rich-text markup, hyperlink strings and lookup properties/keys retained without rendering, navigation or value substitution |
| Complex values | Multivalued text and attachments retain parent key, typed backing schema/rows and exact encoded content; attachment decode checks the native envelope, zlib checksum and expansion limit. Other backing structures expose native rows without claiming a qualified convenience interpretation |
| Queries | Exact native records and qualified parameter inventory; qualified simple single-table SELECT (including wildcard/expressions) and two-part UNION reconstruction. Sized parameters, external-source qualifiers, unavailable name/expression encodings and other unqualified shapes keep `HasSql=false` and diagnostics; no SQL is executed |
| Calculated/unknown fields | Exact `AccessOpaqueValue`, expression metadata and column diagnostics; no evaluation or silent coercion |
| Security metadata | Catalog owner SID bytes and system permission records are inspectable; no authentication, permission enforcement or security-policy changes |

Loading retains one bounded file snapshot, rather than mapping the file or materializing all rows. Defaults are 64 MiB input, 16,384 pages, 4,096 catalog objects, 4 MiB total decoded metadata, 32 MiB per value/attachment, one million rows traversed per reader and 16,384 chain links. Total metadata accounting includes repeated references. Table selection limits user-schema decoding; required system metadata still consumes its budget. Row/field decoding is lazy. `IsDBNull` does not load a long value, and binary streams advance through native chunks. Attachment content and ordinary `GetValue` binary access allocate only when requested. Complex scans count every backing row traversed against their row limit.

Readers expose deterministic schema before the first row and support `DataTable.Load`. Cancellation and document disposal invalidate traversal/streams. Offline table editing and VBA use their own explicit persistence workflows. Malformed definition/overflow/long-value chains, bad page/row references, truncation, duplicate schema names and excessive budgets fail explicitly. A damaged late user row does not prevent opening its earlier valid rows; failure occurs when the scan reaches it. This bounds the qualification claim to traversed/decoded structures, rather than certifying every page on load.

## MDB and ACCDB feature assessment

`AssessSave` and `Save` support Jet 4 MDB to ACE 12 ACCDB and the reverse for complete table databases. The target gets a fresh catalog. Inputs require built-in permissions, code page 1252, sort order 1033, supported scalar and long-value fields, qualified ascending indexes and enforced single-field relationships, including qualified Int32 update and delete actions. A partial catalog, saved queries, application storage, links, custom permission records, unsupported physical field layouts and values that cannot be re-encoded exactly block output. The source keeps its profile and file association.

The default policy rejects loss. `AllowLoss` accepts only omitted field captions or descriptions. Each omission has an object ID and a diagnostic (`access.conversion.loss.caption` or `access.conversion.loss.description`) in the returned report. The following diagnostics identify features that still block output even when loss is allowed.

The Windows conversion check compares each generated file with its own DAO input. With the highest AutoNumber deleted, DAO allocated 3 on both files. Desktop Access allocated 2 on both files after first open. The writer preserves the stored counter. An application can subsequently reset it.

| Feature/target | Diagnostic code |
| --- | --- |
| Attachments, multivalued and other complex fields to MDB | `access.conversion.loss.complex.<kind>` |
| Rich text to MDB | `access.conversion.loss.rich-text` |
| Large Number to Jet or ACE 12/14 | `access.conversion.loss.large-number` |
| Date/Time Extended to profiles other than ACE 17 | `access.conversion.loss.extended-date` |
| Calculated field to Jet or ACE 12 | `access.conversion.loss.calculated` |
| Opaque property metadata to a different family/profile without a qualified mapping | `access.conversion.loss.opaque-properties` |
| Linked tables and field lookup sources | `access.conversion.blocked.link`, `access.conversion.blocked.lookup` |
| Saved queries, forms, reports, action macros and table data macros | `access.conversion.blocked.query`, `.form`, `.report`, `.macro`, `.data-macro` |
| Application storage and VBA projects | `access.conversion.blocked.application-storage`, `.vba` |
| Possible signature or other unqualified VBA storage | `access.conversion.blocked.vba-storage` |
| Password or encryption marker encountered during catalog decoding | `access.conversion.blocked.protection` |

Conversion reports independent application blockers by modeled object ID when available. They omit SQL text, connection details and module source. The VBA storage diagnostic does not establish that a signature exists or is valid.

Unsupported property maps, calculated values and application carriers stay exact opaque metadata or explicitly undecoded. Opaque property mappings are diagnosed when the target family/profile changes. Same-profile whole-file preservation retains these definitions without interpreting or rebuilding them.

## Application and VBA inspection

The Access adapter reads Jet `MSysAccessObjects` compound storage and ACE `MSysAccessStorage` hierarchies. It retains native row/catalog identities, storage paths, base/delta/compiled streams and exact opaque payloads. Malformed hierarchy cycles, ambiguous paths and excessive metadata budgets fail explicitly. Ambiguous object-directory slots leave their application group preserve-only. Directory, designer and macro parsing debit the aggregate metadata allowance before copying input, including unsupported representations. `DecodeApplicationObjects = false` leaves this inventory `NotDecoded` while preserving the full snapshot.

| Content | Qualified interpretation | Preserve-only boundary |
| --- | --- | --- |
| Forms and reports | Jet compact version 19 Detail layouts and expanded version 21 property trees, native sections/control kinds, Name/Caption, record/control/row sources, explicit size properties and Open, Click and AfterUpdate bindings | Other compact layouts, unknown node/property semantics and delta merging; missing defaults are not invented |
| Action macros | One or two argument-free `Beep`, `StopMacro` or `StopAllMacros` actions in canonical version 33 records. `Macros.Add` and `SetActions` create and edit standalone definitions in loaded Jet 4 and ACE 12 applications. Automatic macros are excluded. New names support ASCII letters, digits and underscores. `Test-NativeMacroEdits.ps1` verifies creation in empty and populated applications, Access rename and reopen, and ordered actions in Access exports | Other actions/argument layouts retain exact streams; action macros are distinct from VBA |
| Table data macros | MR2 wide-property map with exact XML, event and statement names. `SetDataMacro` sets AfterInsert, AfterUpdate or AfterDelete on a local ACE 14 table with 1–32 comments or integer SetLocalVar assignments per event. Sibling events retain their XML and native ordering. `Test-NativeDataMacros.ps1` checks both Access exports and reimport into a clean fixture copy | Unknown actions in the selected event, other event types and additional map properties block replacement. DTDs and external resolution are disabled. The library never executes actions or evaluates expressions |
| Resources | `MSysResources` identity/type/name metadata and attachment access through the existing reader | No automatic theme unpacking, rendering or OLE activation |
| Startup settings | Qualified database property maps, including AppTitle and stored AccessVersion | Unknown property records retain exact payloads |
| VBA | Shared Core MS-OVBA directory/source inspection, declared modules, source offsets/flags and stored library references; CP1250 source fixture includes Polish text | Missing compiled-source text, unsupported code pages, built-in implicit references and signatures; referenced libraries are never loaded |
| Dependencies | Observed relationship fields, qualified query table records and designer sources, with unresolved references labeled | Partial inventory; no arbitrary SQL/VBA parsing, expression resolution or automatic rewrites |

`ChangeJournal` records object identities, revisions and operations; rollback removes its entries. Qualified native VBA application records `vba.apply`; column additions record `column.add` and committed keyed changes record `rows.edit` per affected table.

VBA inspection shares one expansion allowance across the directory and module sources, bounded by `MaxMetadataBytes`. Bytes expanded before malformed source fails still consume that allowance. The native storage reader bounds encoded input before supplying project streams. Duplicate module names or stream identities make the project inventory opaque, so the inspector does not decode the same stream repeatedly. After expansion-budget exhaustion, declared module metadata remains available and unread source remains opaque with a limit diagnostic. Cancellation reaches module and compressed-chunk traversal.

## Native VBA persistence

`GetVbaProject` detaches a bounded compound project from native Jet storage or the ACE storage hierarchy. `SetVbaProject` builds and rereads a complete native candidate before staging it. Core owns source normalization, PROJECT declarations, MS-OVBA directory/compression and compilation-cache invalidation; Access owns native carriers, ordinary-module catalog/directory slots, permissions, allocation and index updates.

| Area | Qualified boundary |
| --- | --- |
| Input | Unprotected Jet 4 and ACE 12/14 applications with decoded source and qualified storage, permission and index layouts |
| Modules | Source replacement; standard/class add, remove and rename; first project in an existing native empty application |
| Code-behind | New and existing native form/report `DocClass` modules on existing objects; retained modules keep their name, kind and `VB_Base`; code-only changes retain designer/event bytes |
| Events | Jet compact version 19 Detail layouts support form/report Open, label/text-box Click and text-box AfterUpdate. Expanded version-21 form/report Open, label/text-box/combo-box Click, text-box/combo-box AfterUpdate; inert expression/macro-name/procedure binding and clearing. Replacing Click removes its associated embedded macro carrier |
| Identity | Existing ordinary module native IDs, storage slots and logical catalog identities survive repeated staging; new identities receive distinct catalog and permission entries |
| Preservation | Unrelated native pages, application streams, catalog payloads and existing permission bytes remain retained; obsolete allocated pages require separate compaction |
| Bounds | Shared project/expansion limits; encoded native input and metadata limits; default 64 MiB recovery budget; cancellation in parsing, allocation, index traversal and writing |
| Commit | Explicit Save; same-source replacement uses Core's guarded atomic commit, including displaced-source validation and rollback on mismatch |
| Application creation | `BuildApplication()` builds Jet 4 MDB or ACE 12 ACCDB with Access 09.50 storage from a new model. The returned document supports the same qualified object additions as a loaded application. |
| Report page sections | `AccessDesign.PageSections` creates a page header and footer together. Both accept static labels. Access 16 design view, save and reopen checks include both sections alongside a group header in Jet 4 and ACE 12. Pagination and rendering remain unqualified. |
| Report grouping | `AccessDesign.GroupBy` adds one ascending group on a local Int32 column and a header of the requested height. Supply `footerHeight` to include a group footer. Position controls with `AccessSection.GroupHeader` and `AccessSection.GroupFooter`. `GroupSource` exposes the inert reference. Multiple group levels and calculated totals remain unsupported. |
| Designer creation | `Forms.Add` and `Reports.Add` with `AccessDesign` in a loaded Jet 4 or ACE 12 application. One Detail section, explicit dimensions in twips, labels, command buttons without handlers and text boxes on one local table. ASCII letters, digits and underscores for object, control, table and field identifiers. `Test-NativeDesignerCreation.ps1` checks both file families in design view, a second Access edit and reopened state with an inert code-behind Click procedure, standalone macro, AfterUpdate and report Open bindings. |
| Form and report size | `SetWidth` checks the controls in every supported section. `SetSectionHeight` checks the selected Detail section, page header, page footer, group header or group footer. Both require explicit Jet 4 or ACE 12 dimensions and reject clipping or unrecognized layouts. |
| Control bounds | `SetControlBounds` updates explicit Int16 Left, Top, Width and Height on simple Jet 4 and ACE 12 labels, buttons and text boxes in Detail or a group header or footer, plus labels in page sections. Unknown control properties, nested controls, ambiguous fields, missing dimensions and moves outside the section are rejected. |
| Designer properties | Existing explicit captions on forms, reports, labels and buttons and existing text box ControlSource bindings to local Integer (Long), AutoNumber or Short Text fields in the same record source. Compact version 19 Detail layouts on Jet 4 and expanded version 21 on Jet 4, ACE 12 and 14. `Test-NativeDesignerEdits.ps1` checks design view and re-export in Access before and after resave. |
| Embedded Click | `SetClickMacro` sets one or two argument-free Beep, StopMacro or StopAllMacros actions on a named ACE 14 expanded form label. Unknown embedded payloads block the edit. The designer verification compares Access exports before and after a design save. |
| Unqualified | General schema edits, other compact designer layouts, nonempty designer deltas, other control/event layouts, other embedded actions, signed/protected edits, signature validation and other native generations |

Run `OfficeIMO.Access.Verification/Test-NativeDesignerCreation.ps1 -NewApplication` with fresh output and build directories to check template-free creation. DAO checks related tables and the saved parameter query before and after the Access saves. Access exports the standalone macro, bound form with inert code-behind and grouped report, saves both designers twice and verifies the edits on reopen. The check uses design view with automation security set to force-disable.

Independent Access proof covers four application/designer files, ordinary class/standard module source and growth, first projects in existing native applications, and new/existing form/report code-behind. The ACE event oracle observes inserted, replaced and cleared bindings, including replacement of a Click macro and a first form class in a native application without source modules. Access reopens output, reads exact edited source and event state, verifies ordinary versus host module inventories, and compiles in VBE with macros disabled. No code is executed. Native signed-project fixtures have not been qualified; unknown VBA/signature carriers are preserve-only.

Portable source tests retain code-page-1250 Polish text exactly. The native oracle's Windows ANSI code page is 1252: the unchanged native fixture itself displays the Polish comment through that code page. Native exact-text qualification uses characters representable with identical bytes in both code pages. Native Polish-text qualification requires a compatible locale; the library does not change machine language settings.

## Unchanged preservation

Same-family/profile save retains the entire loaded snapshot without byte changes, including unknown pages, application payloads, linked metadata, compiled content and protection/signature carriers. Header-only and protected loads can preserve their snapshots without decoding the catalog. A loaded path is checked against its accepted SHA-256 before saving; a changed source fails before destination output. This is byte preservation, not signature validity, decryption or security-policy qualification. Signature validation remains unqualified.

Path saves stage output beside the destination and commit atomically with an explicit conflict policy. The default is `OfficeFileConflictPolicy.Fail`. Replacing the same unchanged source path requires no write. Caller streams remain open; seekable output rewinds and truncates. Unsupported assessment and pre-cancellation preserve the previous destination. A caller-provided stream can remain partially written on an I/O failure; it has no atomic replacement mechanism.

Independent Access reopening and object re-export compare both file families and both simple/rich application corpora after a byte-identical save. Fixtures contain inert AutoExec/StopMacro, VBA, bound forms/reports and ACE embedded/data macros. Access automation forces macros disabled. No module, macro, event, link or data-macro action is invoked by the library.

## Native creation contract

New table models produce unprotected Jet 4 or ACE 12 files without reading seeds/templates, shipping blank databases, calling Microsoft Access/DAO, or adding a runtime dependency. The writer generates headers, system catalog/permission records, property maps, chained table definitions, global/table/column usage maps, packed rows, long-value chains and linked index leaf/branch pages. A complete bounded creation plan is assessed before destination I/O.

| Area | Qualified creation boundary |
| --- | --- |
| Schema | Empty and multiple-table databases; 1–255 fields per table; native rows up to 4060 bytes; up to 32 indexes including generated relationship indexes |
| Values | Boolean, Byte, Int16, Int32/AutoNumber, Currency, Single, Double, ordinary Date/Time, GUID, ShortText, LongText, Binary and Decimal precision up to 28 with declared scale; Unicode values retain exact text |
| Exactness | Decimal values must fit precision/scale without rounding; ordinary Date/Time must round-trip through native OLE dates at the same ticks; unpaired Unicode surrogates and unsupported representations are rejected |
| Omitted/null | Omitted Yes/No becomes false; explicit null Yes/No or AutoNumber is rejected. Omitted sequential AutoNumber is allocated in the output without changing the model. Other omissions become null; text/binary retain empty versus null |
| AutoNumber | One positive sequential Int32 field per table, seed ≥1, explicit values advance the persisted counter; increment/custom generator profiles are unqualified |
| Indexes | Ascending primary, unique, ordinary and composite indexes over Byte, Int16, Int32/AutoNumber and bounded ShortText; duplicate primary/unique keys and null primary members are rejected |
| Collation | Code page 1252 and General legacy sort order 1033. Qualified text keys use ASCII letters, digits, underscores and spaces, case-insensitive weights and trailing-space equivalence. Indexed Unicode outside this subset and keys over 510 bytes are rejected |
| Names | Table and relationship catalog keys require the qualified text subset. Columns/index names can be Unicode. Access-forbidden punctuation/control characters and leading/trailing whitespace are rejected; MSys table names are reserved |
| Relationships | Enforced single-field references to a unique parent index, including self references; nullable child references are allowed. Distinct Int32 tables can declare cascade actions. AutoNumber parents support cascading deletes only. Composite relationship authoring remains unqualified |
| Properties | DatabaseTitle persists as AppTitle; authored text columns allow zero-length strings. AccessVersion is initialized by Access when it creates its application carrier, rather than guessed by the native table writer |
| Resources | `MaxOutputBytes` bounds planned pages (default 64 MiB). Unsupported models fail assessment; cancellation reaches plan construction and writing. The plan is invalidated by model mutations |

New Jet 4 and ACE 12 databases can include typed single-table SELECT queries. Project explicit columns, combine equality parameters with AND (Long, Text, DateTime, Currency) and optionally order by one Int32, AutoNumber or Short Text column. Combine two unordered, parameter-free projections with matching scalar types using `AccessUnion`. The default removes duplicate rows. A modeled rename follows the bound table and column identities. In new models, `Replace` updates parameters and native flags in place, `Rename` checks the shared table/query namespace and `Queries.Remove` detaches the definition. Other unparsed queries block these operations. Removing a referenced field or table fails. The same creation profiles support UPDATE and DELETE with one equality parameter, a single UPDATE assignment, one row and pivot heading with Count, and record-returning ODBC pass-through text with no configured endpoint. Changes to loaded queries, SQL parsing and cross-format query conversion remain unsupported.

`Test-NativeQueries.ps1` in the verification project builds both databases, checks DAO parameter order and SQL, exports the design with Access, resaves the definition and reopens it with DAO and the native reader. No query is executed.

Arbitrary SQL authoring, general designer/macro authoring, descending and other scalar index key codecs, modern complex/rich-text/calculated/Int64/extended-date fields, encryption and signatures remain unsupported. Existing native VBA applications use the persistence contract above; offline edits use the same explicit save lifecycle.

The portable `--create` example produces empty, multi-table and boundary databases. Independent DAO checks both file families with 255 ordinary fields, 255 long-value fields, 6000 wide rows beyond the inline allocation map, inline/single/chained long-value boundaries, scalar precision and primary/text/composite index seeks. Microsoft Access opens separate owned copies without repair, rejects duplicate keys and orphan references, updates/appends/deletes rows and re-saves. DAO and OfficeIMO independently reopen those saved files and verify the retained schema, relationships, values and edits. Fragmented/deleted/overflow input reading remains covered by the independent reader corpus; fresh creation packs new rows rather than manufacturing fragmentation.

## Offline row editing

Load a complete catalog in read/write mode. Call `table.EditRows(edits)` with one edit per ascending Int32 primary key. Pass field values separately from the key. An omitted update field keeps its value. An omitted insert field becomes null where allowed, or false for Yes/No. Supply explicit positive keys for sequential AutoNumber inserts. Saving advances the stored counter without reusing deleted keys.

| Operation | Qualified scope |
| --- | --- |
| Insert, update and delete | Unprotected Jet 4 MDB and ACE 12 ACCDB with dense, supported row layouts. Includes ordinary scalar fields, Short Text, Memo and OLE, with ascending integer or qualified General legacy text indexes. Changed secondary keys are rebuilt. |
| Update without changing index keys | ACE 12, 14, 16 and 17 at header subversion 0 also support unindexed Boolean, Byte, Int16, Int32, Currency, Single, Double, ordinary Date/Time, GUID and Short Text changes on direct rows with retained indexes, including descending indexes. These patches must fit the original page. |
| Related edits | `BeginUpdate()` groups tables. `Commit()` checks enforced single-field Int32 relationships against the final rows, so a new child may precede its parent. Use `AccessRowEdit.ChangeKey(oldKey, newKey)` for a non-AutoNumber Int32 key. The replacement key must be unused. Direct update cascades follow the change. Use `AccessRowEdit.Delete(key, cascade: true)` to delete matching direct children of a cascading relationship. The default delete requires you to address related rows explicitly. Conflicting edits and unmatched children block commit. |
| Table catalogs | In fully loaded Jet 4 and ACE 12 table databases with built-in owners and permissions, define new tables inside `BeginUpdate()`. Rename or remove independent tables with `table.Rename` or `Tables.Remove`. These operations reject saved queries, application storage and links. |
| Column changes | In the same table-only profile, rename or remove an independent field, widen Byte to Int16 or Int32, Int16 to Int32, Single to Double, or resize Short Text if all values fit. Table rebuilds require reproducible field and index layouts without relationship links or unmapped properties. |
| Relationships | Add and remove enforced single-field relationships between separate persisted tables with a unique ascending Int32 or sequential AutoNumber parent and an Int32 child. Existing child rows must match. Specify `AccessCascade.Update`, `AccessCascade.Delete` or both when adding an Int32 relationship. AutoNumber parents support delete only. Offline propagation requires a single Int32 parent primary key, a child with its own separate Int32 primary key and matching link metadata. Self-links, transitive propagation and changes that would renumber other relationship links are outside this operation. |
| Field rules | Set `column.IsRequired` or `column.AllowZeroLength` on qualified Jet 4 and ACE 12 fields. Tightening a rule checks stored rows first. A converted database retains stored empty strings even when the field now disallows new ones. |
| Standalone indexes | `Indexes.Add`, `AddUnique`, `AddPrimaryKey` and `Remove` support qualified Jet 4 and ACE 12 tables. New ascending keys support Byte, Int16, Int32, sequential AutoNumber and General legacy Short Text. Shared trees, affected relationship coordinates and duplicate unique keys prevent the change. |
| Add a column | `table.Columns.Add` appends an ordinary scalar or Short Text field to qualified Jet 4 and ACE 12 tables with fully decoded catalogs. Existing rows receive null or false for Yes/No. AutoNumber, Decimal, Memo and OLE column additions, sparse layouts and observed dependent query tables are outside this operation. |

The editor rejects local tables with data-macro storage, validation expressions, lookup sources or unqualified properties. Empty text requires an explicit AllowZeroLength property. Text beginning with U+FEFF is outside the qualified representation. Inserting values never evaluates a default expression. The editor keeps unused native pages allocated. It does not compact the database.

Outside a scope, `EditRows` validates the batch immediately. Inside a scope, row edits become visible when the scope commits. Disposing an uncommitted scope rolls back its changes. Neither action writes a file. `Save()` writes the associated database and `Save(path)` writes a copy, with the existing file conflict policy. Edited path sources are checked for identity changes and write-sharing conflicts. Database lock files block saving, including replacement of a different database. Explicit replacement verifies the original file identity even after displacement. Windows denies concurrent writers. Unix path edits use an exclusive advisory lock, which also excludes cooperating readers. Programs that ignore advisory locks are outside that guarantee. A failed or cancelled staged write leaves the destination unchanged. Caller-owned streams have no filesystem rollback guarantee.

The [offline verification run](../OfficeIMO.Access.Verification/README.md) interrupts staging, creates a destination lock while a copy is being written and replaces the source during save-back. These scenarios cover Jet 4 and ACE 12 on Windows and Linux. Unix advisory locks require cooperation from other writers.

`Test-NativeSchema.ps1` starts with a fresh DAO table database, adds and removes tables, changes names and column layouts, and replaces a relationship. DAO checks the catalog and looks up a stored row. DAO verifies the result of a native key change and a cascading delete. Access appends a value above the old field width, propagates a second key change and delete, rejects an orphan and a duplicate, and saves the file for an independent read.

`Test-NativeRowEdits.ps1` adds related tables to synthetic Jet 4 and ACE 12 applications. DAO seeks updated foreign keys and the new unique index, verifies index removal and checks Currency, Memo and binary values. Access changes the added field, rejects null in a required field, rejects an orphan, appends a row and re-exports unrelated application objects. DAO checks the Access-saved copies again.

`Test-NativeIndexedRowEdits.ps1` verifies Microsoft Access-created files at physical header versions 2, 3, 5, and 6. DAO checks scalar values, secondary index seeks and uniqueness. Microsoft Access opens each result, appends a row, and re-exports unrelated forms, reports, macros, and module source. `Test-AccessAuditWorkflow.ps1` also runs inspection, comparison, and export against those source and output files.

## Audit, comparison and extraction

`AccessAudit.Inspect` reports the snapshot profile and SHA-256, catalog and application coverage, table and index shapes, relationship fields, and available query, form, report, macro, and VBA inventories. It marks table-filtered inventories. Each reference reports a resolved local name, an external link, or an unresolved reference. The report excludes raw SQL, expressions, VBA source, connection strings, link paths, and row data. The available fingerprints cover stored definitions, opaque streams, and redacted linked-table connection metadata. Dependency coverage is limited to observed metadata.

`AccessAudit.Compare` requires complete catalog loads. It compares available object shapes, fingerprints, and references, and reports decoder coverage and diagnostic codes for both inputs. Selecting one local table adds keyed row differences. Both tables must have a compatible single-column primary key of integer, GUID, or Short Text type. Short Text keys match by ordinal text, including case and whitespace. Scalar and binary fields are compared by decoded value, with opaque representations fingerprinted where available. Structured fields require their separate export path. Row results identify the explicit key and change kind only.

`AccessExtraction.ExportAttachments` exports one qualified attachment column. The scan reads parent keys and visits the native backing table once. The completed output is published to a new directory on a file system that supports exclusive directory rename. File names are numbered and keep stored names as report metadata. The manifest includes source row numbers, byte counts, and SHA-256. Exports enforce the selected table row cap, the aggregate decoded-byte cap, per-value limits, and a 10,000-file cap. The CLI exposes inventory, comparison, attachments and [scalar CSV and XLSX table export](../OfficeIMO.Workflows/README.md#access-databases). The [Reader adapter](../OfficeIMO.Reader.Access/README.md) returns an inventory by default and requires explicit local table names for row extraction.

## Reusable owners

| Capability | Owner and boundary |
| --- | --- |
| Document access/persistence and loss/conflict vocabulary | OfficeIMO.Core; Access uses the established public contracts |
| Bounded snapshots and caller-stream ownership | OfficeIMO.Core's stream reader |
| Physical catalog, pages, allocation, indexes, rows and application carriers | OfficeIMO.Access; ZIP or compound-file APIs cannot substitute for an Access codec |
| MS-OVBA decompression, VBA metadata and signature canonicalization | Existing OfficeIMO.Core primitives are reusable after an Access-specific carrier yields qualified project data |
| VBA signature packaging | Existing OPC carrier handling is not proof for Access's direct project or ACCDC package carriers |
| Preservation and loss assessment | Shared operation vocabulary; Access must supply generation-specific semantic and byte-preservation proof |
| Report drawing and conversion destinations | OfficeIMO.Core Drawing and the owning document engines after Access report decoding/evaluation is qualified |
| SQL execution, providers and database transactions | DbaClientX; it has no Access provider in the inspected baseline. No database execution engine is introduced here |

## Independent corpus and native feasibility

The Jet 3 fixtures cover continued table definitions, deleted-column layouts, variable offsets across 256-byte boundaries, scalar values, Memo/OLE payloads, primary/unique/descending indexes and saved queries. Tests compare every user-table column and typed row value with the checked-in oracle observations, including binary lengths and SHA-256. Query kinds outside the qualified SQL reconstruction subset retain their exact native records. Unchanged saves are checked byte for byte. The test-only Jackcess reader is separate from OfficeIMO's implementation; original Access 97 producer/consumer execution and Jet 3 writing remain open qualification work.

`New-AccessCorpus.ps1` creates fresh databases through DAO, with indexed tables, a relationship, typed rows and a parameterized query. `New-AccessApplicationCorpus.ps1` uses a new owned Access instance with `AutomationSecurity=3`, creates only new synthetic databases, exports forms/reports/module definitions and PDF output, and closes the instance. It does not change trust policy or invoke module code. Its module import uses the documented but unsupported `LoadFromText` oracle surface; native carrier qualification remains separate. Producer build evidence is Microsoft Access `16.0.20430.20092`, 64-bit, and DAO `16.0`.

The table corpus is checked in with independent expected-value exports. Schema, index definitions and relationships are observed after a read-only DAO reopen. Application-object fixtures and exports are also project-owned synthetic evidence. Access creates and re-exports a form, report, inert VBA module and inert `StopMacro` action macro in both file families. Macro text import uses the `SaveAsText` envelope rather than clipboard XML. No macro or module is executed.

`New-AccessProfileCorpus.ps1` creates the profile/protection corpus under `Fixtures/Profiles`. DAO rejects an open without the synthetic password and independently reopens the protected files with it. OfficeIMO reports protection as not assessed and does not decrypt these files. Modern feature definitions raise physical compatibility gates independently of the producer's application version. Jet 3 creation through the installed engine fails with “Could not find installable ISAM”; a genuine legacy producer remains required. Signature validation and additional protection variants remain unqualified.

`New-AccessReaderCorpus.ps1` produces [the scalar/complex corpus](../OfficeIMO.Access.Tests/Fixtures/Readers/manifest.json), including deleted/grown rows, composite indexes/relationships, Unicode/Memo/OLE, exact Currency/Decimal boundaries, rich text, lookup properties, multivalued text and attachment files. The installed ACE OLE DB engine defines Decimal precision/scale in this validation-only producer; DAO independently reopens the files read-only and exports schema, rows, complex children and decoded attachment bytes. Neither engine is a product dependency.

`New-AccessGenerationCorpus.ps1` produces [the generation corpus](../OfficeIMO.Access.Tests/Fixtures/Generations/manifest.json). Access explicitly creates format 9 and 10 MDB files; independent read-only DAO observations retain their values and saved query text. Synthetic self/password links are inventory-only. Separate DAO-produced ACE files cover calculated representations, Int64 and extended dates. The installed producer persists the extended date at scale zero; a controlled 42-byte mutation creates the seven-digit fractional probe, and an independent read-only DAO consumer confirms all fractional digits. The manifest distinguishes this controlled mutation from an Access-produced value. Native reader tests compare the persisted scale and do not silently round it.

`Test-NativeBootstrap.ps1` is a negative control: it writes a header and page-type skeleton without copying a seed file. DAO rejects both MDB and ACCDB controls (`0x800A0C0F`). This proves that header recognition is insufficient; it does **not** prove template-free native creation. No native writer is enabled by this result.

`Test-NativeCreation.ps1` runs the public `AccessDocument.Create`/`Save` examples, independent DAO/Access qualification and the OfficeIMO reader over Access-resaved files. The fixed feasibility fixtures under [Fixtures/Native](../OfficeIMO.Access.Tests/Fixtures/Native/manifest.json) remain earlier format evidence; their generator has been replaced by the public creation route. Header-derived SID masking uses the generated creation date and password region; only the observed unprotected profile is qualified.

`New-AccessDesignerCorpus.ps1` produces [the designer corpus](../OfficeIMO.Access.Tests/Fixtures/Designer/manifest.json), with independent text exports of bound forms/reports, module source, StopMacro and ACE embedded/data macros. Its fresh owned Access instance disables macro execution and imports synthetic definitions. `Test-NativePreservation.ps1` reopens and re-exports unchanged copies. Exact stream hashes and whole-file bytes are checked separately from qualified typed metadata. Direct VBA-signature validation and ACCDC distribution-package handling remain unqualified.

## Engine alternatives and deployment

The selected product boundary remains managed native codecs with no new external runtime dependency. The installed Windows Access/DAO engine is an independent qualification tool. Adopting ACE/DAO as an optional product provider would require a separate DbaClientX integration, explicit dependency approval, Windows/bitness/install policy and documented deployment limits. It would not satisfy template-free native creation.

The independently maintained [Jackcess](https://github.com/jahlborn/jackcess) Java library has an Apache-2.0 license and useful codec coverage; its database creation uses bundled empty-database resources, so adopting that creation path would not satisfy this program's seed-free requirement. [MDB Tools](https://github.com/mdbtools/mdbtools) documents Jet 3/4 page structures and provides independent reading/export; its libraries and tools have different LGPL/GPL boundaries. OfficeIMO.Access references and ships neither engine. Apache-2.0 Jet 3 fixture copies belong only to the test project. Reading format documentation and using an independent test oracle do not introduce a production dependency.

Primary references: [DAO database creation](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/dbengine-createdatabase-method-dao), [Access automation security](https://learn.microsoft.com/en-us/office/vba/api/access.application.automationsecurity), [Access object text import](https://learn.microsoft.com/en-us/office/client-developer/access/desktop-database-reference/application-load-from-text), [Access VBA and package signatures](https://support.microsoft.com/en-us/access/show-trust-by-adding-a-digital-signature-to-an-access-database), and [MDB Tools physical-format notes](https://github.com/mdbtools/mdbtools/blob/dev/HACKING.md).
