namespace OfficeIMO.Access {
    /// <summary>An inert table data-macro definition with native provenance and exact XML source.</summary>
    public sealed class AccessDataMacroInfo {
        internal AccessDataMacroInfo(AccessCatalogEntry source, string propertyName, string xml, string[] statements, AccessDataMacroStatement[]? body) {
            Body = body == null ? null : Array.AsReadOnly(body);
            NativePropertyName = propertyName;
            EventKind = AccessNativeDataMacro.EventKind(propertyName);
            CatalogEntry = source; Xml = xml; Statements = Array.AsReadOnly(statements);
        }
        /// <summary>Typed statements for a qualified table event definition. Other layouts retain their original XML.</summary>
        public IReadOnlyList<AccessDataMacroStatement>? Body { get; }
        /// <summary>Source table catalog entry; its NativePayloads retain the exact MR2 macro map.</summary>
        public AccessCatalogEntry CatalogEntry { get; }
        /// <summary>Table event identified by the native property, or null for an unrecognized property.</summary>
        public AccessDataMacroEvent? EventKind { get; }
        /// <summary>Access event name, or the original property name when unknown.</summary>
        public string Event => EventKind?.ToString() ?? NativePropertyName;
        /// <summary>Exact property key in the table's native macro map.</summary>
        public string NativePropertyName { get; }
        /// <summary>Exact decoded macro XML. External entities and DTDs are prohibited during inspection.</summary>
        public string Xml { get; }
        /// <summary>Command element names in stored order, without expression/action evaluation.</summary>
        public IReadOnlyList<string> Statements { get; }
    }

    /// <summary>Native application resource metadata, separate from evaluating a form or report.</summary>
    public sealed class AccessResourceInfo {
        internal AccessResourceInfo(int id, string? name, string? type, string? extension, AccessComplexValue? data, byte[] nativeRecord) {
            NativeId = id; Name = name; Type = type; Extension = extension; Data = data;
            NativeRecord = new AccessOpaqueValue(0, nativeRecord, "Exact resource row; embedded content and paths remain inert.");
        }
        /// <summary>Persisted resource row identity.</summary>
        public int NativeId { get; }
        /// <summary>Stored resource name.</summary>
        public string? Name { get; }
        /// <summary>Stored resource kind, without inferring rendering support.</summary>
        public string? Type { get; }
        /// <summary>Stored resource extension; no file is created or resolved.</summary>
        public string? Extension { get; }
        /// <summary>Lazy embedded attachments for the qualified structured resource layout.</summary>
        public AccessComplexValue? Data { get; internal set; }

        /// <summary>Replaces the single embedded PNG of a qualified ACE 12 or ACE 14 image resource without opening any file or URL.</summary>
        /// <remarks>Retains the resource identity, name, attachment metadata and existing designer bindings.</remarks>
        public void ReplacePng(byte[] png, CancellationToken cancellationToken = default) {
            if (png == null) throw new ArgumentNullException(nameof(png));
            cancellationToken.ThrowIfCancellationRequested();
            var data = Data ?? throw new NotSupportedException("The resource has no embedded storage.");
            data.Definition.Table.Database.Document.ReplaceResourcePng(this, data, png, cancellationToken);
        }

        /// <summary>Exact row including unknown fields and native payload references.</summary>
        public AccessOpaqueValue NativeRecord { get; }
    }
}
