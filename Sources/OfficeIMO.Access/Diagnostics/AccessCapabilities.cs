namespace OfficeIMO.Access {
    /// <summary>One operation's qualified boundary. A detected extension or profile does not imply support.</summary>
    public sealed class AccessOperationCapability {
        internal AccessOperationCapability(string operation, bool supported, string boundary) { Operation = operation; IsSupported = supported; Boundary = boundary; }
        /// <summary>Stable operation identifier.</summary>
        public string Operation { get; }
        /// <summary>Whether the described operation has implemented qualification.</summary>
        public bool IsSupported { get; }
        /// <summary>Exact evidence and limitation boundary.</summary>
        public string Boundary { get; }
    }

    /// <summary>Canonical operation catalog used by consumers and the generated support matrix.</summary>
    public static class AccessCapabilities {
        /// <summary>Current capability contracts. Native header recognition remains distinct from catalog decoding.</summary>
        public static IReadOnlyList<AccessOperationCapability> Operations { get; } = Array.AsReadOnly(new[] {
            new AccessOperationCapability("model.create", true, "New Jet4/ACE12-targeted in-memory model with separately assessed native creation."),
            new AccessOperationCapability("model.edit", true, "Typed tables, columns, primary-key definitions, relationships, inert query text and rows; rollback and read leases."),
            new AccessOperationCapability("model.rows.read", true, "Forward-only DbDataReader over modeled or qualified native tables; modeled input retains omitted/null distinctions."),
            new AccessOperationCapability("native.header.inspect", true, "Inert bounded header/profile, page-alignment, byte/page limits and snapshot SHA-256. Independent Jet3/Jet4/ACE12/ACE14/ACE16/ACE17 fixtures. Protection and feature values are not decoded."),
            new AccessOperationCapability("native.catalog.read", true, "Unprotected Jet3/Jet4 and ACE12/14/16/17 catalogs, selected table/column schemas, index definitions, relationships and inert links. Jet4/ACE properties are qualified; Jet3 property maps retain opaque bytes. System/unknown catalog entries remain separate."),
            new AccessOperationCapability("native.rows.read", true, "Bounded forward-only native scans, deleted/overflow/fragmented rows, lazy fields and incremental binary streams. Qualified Jet3 single-byte scalar/Memo/OLE and Jet4/ACE Unicode, complex-value, attachment, BigInt and extended-date profiles; calculated/unknown values retain bytes and diagnostics."),
            new AccessOperationCapability("native.query.records.read", true, "Exact inert Jet3/Jet4/ACE query records and typed parameter inventory. SQL reconstruction covers simple single-table SELECT, two-part UNION and qualified action, count crosstab and unconfigured pass-through records; other query SQL remains explicitly unavailable."),
            new AccessOperationCapability("native.create", true, "Seed-free unprotected Jet4/ACE12 output from new table models; qualified scalar/Unicode/long values, sequential AutoNumber seeds, primary/unique/composite indexes enforced single-field relationships and typed SELECT, UNION, parameterized UPDATE and DELETE, count crosstab and unconfigured pass-through definitions. General legacy ASCII collation subset; unsupported types, keys, queries and lossy values fail before output."),
            new AccessOperationCapability("native.preserve", true, "Immutable native snapshot copied without byte changes to the same family/profile, including opaque/protected/compiled content. Source identity is checked; signature validity and protected-content decoding are not assessed."),
            new AccessOperationCapability("native.rows.edit", true, "Offline keyed edits through EditRows and Save. Jet4/ACE12 support related scalar, Memo and OLE tables with one ascending Int32 primary key, qualified ascending indexes and enforced single Int32 relationships. Ordinary Int32 primary keys can change to unused values. Declared direct cascades support key changes and explicit cascading deletes. ACE12/14/16/17 subversion 0 additionally support updates to unindexed scalar fields."),
            new AccessOperationCapability("native.columns.add", true, "Add nullable scalar or Short Text fields to qualified Jet4/ACE12 tables. Existing rows, indexes, relationships and unrelated application objects are retained."),
            new AccessOperationCapability("native.indexes.edit", true, "Jet 4 and ACE 12 standalone ascending index creation and removal. Relationship coordinates and shared trees are protected."),
            new AccessOperationCapability("native.columns.rules", true, "Jet 4 and ACE 12 Required and AllowZeroLength rules on ordinary fields. Stored rows must satisfy newly imposed rules."),
            new AccessOperationCapability("native.tables.edit", true, "Jet 4 and ACE 12 table-only catalogs with built-in permissions. Add tables inside BeginUpdate, rename or remove independent tables, change supported unindexed fields and manage single Int32 relationships."),
            new AccessOperationCapability("native.edit", false, "General native schema editing remains unqualified. Check the individual table, row, column and index operations."),
            new AccessOperationCapability("native.convert", true, "Jet 4 and ACE 12 table databases with qualified fields, indexes, permissions and relationships. AssessSave checks the actual input. Only Caption and Description omissions can be accepted explicitly."),
            new AccessOperationCapability("application.objects.read", true, "Jet3 catalog identities and exact catalog payloads with preserve-only definitions; Jet4/ACE application inventory and exact payloads; qualified ACE version-21 designer sections/controls/sources/event metadata, one or two argument-free Beep, StopMacro or StopAllMacros actions, table data-macro XML and resource metadata. Jet version-19 Detail layouts have bounded decoding. Unknown definitions are preserve-only. Dependency references are partial and inert."),
            new AccessOperationCapability("application.objects.write", false, "General designer changes are unqualified. Use application.designer.create for a Detail section. Code-behind uses vba.edit; selected inert event edits use application.events.write."),
            new AccessOperationCapability("application.create", true, "Build an independent editable Jet 4 or ACE 12 application from a new relational model with optional typed saved queries."),
            new AccessOperationCapability("application.data-macro.write", true, "ACE 14 local tables. A single AfterInsert definition with comments and integer SetLocalVar assignments. Other properties and unknown actions block replacement."),
            new AccessOperationCapability("application.macro.create", true, "Add a standalone non-automatic macro in a loaded Jet 4 or ACE 12 application with a qualified directory and permission profile."),
            new AccessOperationCapability("application.macro.edit", true, "Existing standalone non-startup macros in Jet 4 and ACE 12. One or two argument-free Beep, StopMacro or StopAllMacros actions."),
            new AccessOperationCapability("application.designer.create", true, "Create a form or report in a loaded Jet 4 or ACE 12 application with one Detail section, labels, buttons and local text box bindings. Reports can include one integer group with controls in its header."),
            new AccessOperationCapability("application.designer.edit", true, "Qualified compact version-19 or expanded version-21 form, report, label and button captions and local text box bindings in Jet 4, ACE 12 and 14. Simple Jet 4 and ACE 12 layouts with explicit dimensions support control bounds, designer width and Detail or group header height."),
            new AccessOperationCapability("application.events.write", true, "Jet compact version-19 Detail layouts support Open, label/text-box Click and text-box AfterUpdate. Expanded version-21 form/report Open, label/text-box/combo-box Click and text-box/combo-box AfterUpdate binding/clearing without execution. Replacing Click removes its associated embedded macro. ACE 14 expanded form labels support one or two typed embedded Click actions. Other compact layouts, nonempty deltas and other control/event layouts reject edits."),
            new AccessOperationCapability("vba.inspect", true, "Access Jet4 compound storage and ACE hierarchy adapt to shared Core MS-OVBA parsing. Jet3 VBA storage remains unqualified. Module source and stored references are decoded when available; compiled/unknown streams remain exact. Built-in references and signature validation are outside this contract."),
            new AccessOperationCapability("vba.edit", true, "Detached shared Core project editing and explicit native Jet4/ACE12/14 persistence. Qualified unsigned/unprotected storage supports ordinary module source/add/remove/rename and new/existing code-behind on existing forms/reports; retained host bindings, catalog identities and unrelated pages remain preserved. First projects require an existing qualified native application. Unknown storage/permission/index/signature layouts reject mutation."),
            new AccessOperationCapability("protection.inspect", false, "Password, encryption and signature state is NotAssessed."),
            new AccessOperationCapability("report.render", false, "Native report definitions and expression evaluation are not qualified.")
        });
    }
}
