namespace OfficeIMO.Access {
    /// <summary>Inert native form, report or action-macro definition. Unknown properties and designer bytes remain preserve-only.</summary>
    public abstract class AccessApplicationObject : AccessNamedObject {
        internal AccessApplicationObject(AccessDocument document, string name, AccessCatalogEntry catalog, string? storagePath) : base(document, name) {
            CatalogEntry = catalog; StoragePath = storagePath;
        }
        /// <summary>Whether this object's payload has a typed definition. Some properties can still be opaque.</summary>
        public abstract bool HasDefinition { get; }

        /// <summary>Native catalog provenance, including flags and exact catalog row.</summary>
        public AccessCatalogEntry CatalogEntry { get; }
        /// <summary>Qualified application storage path; null means the catalog object has no qualified carrier mapping.</summary>
        public string? StoragePath { get; }
        /// <summary>Object payloads including base, delta, type and unknown streams, without evaluating active content.</summary>
        public IReadOnlyList<AccessStorageStream> Streams { get; internal set; } = Array.AsReadOnly(Array.Empty<AccessStorageStream>());
    }

    /// <summary>A preserved application stream with source storage provenance.</summary>
    public sealed class AccessStorageStream {
        internal AccessStorageStream(string path, byte[] bytes, int? nativeId) { Path = path; NativeId = nativeId; Payload = new AccessOpaqueValue(11, bytes, "Native application payload retained without execution or recompilation."); }
        /// <summary>Native storage path. Some infrastructure names contain a leading control character.</summary>
        public string Path { get; }
        /// <summary>ACE storage-row identity; Jet compound entries have no ACE row identity.</summary>
        public int? NativeId { get; }
        /// <summary>Exact uninterpreted stream bytes, returned defensively.</summary>
        public AccessOpaqueValue Payload { get; }
    }

    /// <summary>A qualified form/report node. Numeric identifiers preserve native property identity without inventing unknown semantics.</summary>
    public sealed partial class AccessDesignerNode {
        internal bool ExtendedCompact { get; }
        internal bool IncludesDelta { get; }
        internal AccessDesignerNode(ushort kind, AccessDesignerProperty[] properties, AccessDesignerNode[] children,
            bool extendedCompact = false, bool includesDelta = false) {
            IncludesDelta = includesDelta;
            ExtendedCompact = extendedCompact || includesDelta;
            NativeKind = kind; Properties = Array.AsReadOnly(properties); Children = Array.AsReadOnly(children);
            EventBindings = AccessNativeDesigner.ReadBindings(kind, properties);
        }
        internal AccessFormView? FormView {
            get {
                if (NativeKind != 150) return null;
                var settings = Properties.Where(p => p.NativeCode == 147 || p.NativeId == 48).ToArray();
                if (settings.Length == 0) return AccessFormView.Continuous;
                if (settings.Length != 1 || settings[0].NativeId != 48 || settings[0].NativeCode != 147 ||
                    settings[0].NativeType != 2 || settings[0].NativeDefaultWidth != 1) return null;
                return settings[0].Value switch {
                    (byte)0 => AccessFormView.Single,
                    (byte)1 => AccessFormView.Continuous,
                    _ => null
                };
            }
        }

        internal IEnumerable<AccessDesignerNode> DescendantsAndSelf() {
            yield return this;
            foreach (var child in Children)
                foreach (var nested in child.DescendantsAndSelf()) yield return nested;
        }

        /// <summary>Native object/control kind, including unrecognized values.</summary>
        public ushort NativeKind { get; }
        /// <summary>Persisted properties. Expressions and event bindings remain inert strings or opaque values.</summary>
        public IReadOnlyList<AccessDesignerProperty> Properties { get; }
        /// <summary>Nested sections and controls in native order.</summary>
        public IReadOnlyList<AccessDesignerNode> Children { get; }
        /// <summary>Qualified Open, Click and AfterUpdate bindings, with available embedded Click actions. Other event codes remain native properties.</summary>
        public IReadOnlyList<AccessDesignerEvent> EventBindings { get; }
        /// <summary>Qualified Name property when present in this payload.</summary>
        public string? Name => Properties.FirstOrDefault(x => x.NativeCode == 20)?.Value as string;
        /// <summary>Qualified Caption property when present in this payload.</summary>
        public string? Caption => Properties.FirstOrDefault(x => x.NativeCode == 17)?.Value as string;
        /// <summary>Inert form/report record source. SQL text is not executed or inferred as a resolved dependency.</summary>
        public string? RecordSource => Properties.FirstOrDefault(x => x.NativeCode == 156)?.Value as string;
        /// <summary>Inert grouping field or expression for a report group level.</summary>
        public string? GroupSource => NativeKind == 159 && Properties.Any(p => p.NativeCode is 175 or 176) ? ControlSource : null;
        /// <summary>Source of a sort-only report level with no group header or footer.</summary>
        public string? OrderSource => NativeKind == 159 && Properties.Count == 1 ? ControlSource : null;
        /// <summary>Inert control field/expression source.</summary>
        public string? ControlSource => Properties.FirstOrDefault(x => x.NativeCode == 27)?.Value as string;
        /// <summary>Inert combo/list row source.</summary>
        public string? RowSource => Properties.FirstOrDefault(x => x.NativeCode == 91)?.Value as string;
        /// <summary>Inert combo/list row-source kind, such as Table/Query.</summary>
        public string? RowSourceType => Properties.FirstOrDefault(x => x.NativeCode == 93)?.Value as string;
        internal int? LeftTwips => Integer(54);
        internal int? TopTwips => Integer(141);
        // Only use after layout validation. Access omits a zero Top on desktop report text boxes.
        internal int LayoutTop => TopTwips.GetValueOrDefault();
        internal int? WidthTwips => Integer(150);
        internal int? HeightTwips => Integer(44);
        /// <summary>Horizontal position relative to the owning section.</summary>
        public OfficeLength? Left => AccessTwips.Length(LeftTwips);
        /// <summary>Vertical position relative to the owning section.</summary>
        public OfficeLength? Top => AccessTwips.Length(TopTwips);
        /// <summary>Stored form, report or control width.</summary>
        public OfficeLength? Width => AccessTwips.Length(WidthTwips);
        /// <summary>Stored section or control height.</summary>
        public OfficeLength? Height => AccessTwips.Length(HeightTwips);
        private int? Integer(ushort code) => Properties.FirstOrDefault(x => x.NativeCode == code)?.Value is short number ? number
            : Properties.FirstOrDefault(x => x.NativeCode == code)?.Value is int value ? value : (int?)null;
    }

    /// <summary>An inert designer event binding. Procedures, expressions and action macros are never called.</summary>
    public sealed class AccessDesignerEvent {
        internal AccessDesignerEvent(AccessEventKind kind, string expression, AccessOpaqueValue? payload, AccessActionMacroInfo? macro) {
            Kind = kind; Expression = expression; NativeEmbeddedMacro = payload; EmbeddedMacro = macro;
        }
        /// <summary>Event used by SetEventBinding.</summary>
        public AccessEventKind Kind { get; }
        /// <summary>Stored expression, procedure or action-macro binding.</summary>
        public string Expression { get; }
        /// <summary>Exact bytes for a single associated embedded payload, including unknown actions. Inspect node properties for conflicting records.</summary>
        public AccessOpaqueValue? NativeEmbeddedMacro { get; }
        /// <summary>Qualified embedded actions, or null when this event has no qualified embedded action decoder.</summary>
        public AccessActionMacroInfo? EmbeddedMacro { get; }
    }

    /// <summary>An independently qualified inert action-macro definition, distinct from VBA source.</summary>
    public sealed class AccessActionMacroInfo {
        internal AccessActionMacroInfo(AccessMacroAction[] actions) { Actions = Array.AsReadOnly(actions); }
        /// <summary>Qualified actions and arguments in stored order. Reading or saving never runs them.</summary>
        public IReadOnlyList<AccessMacroAction> Actions { get; }
    }

    /// <summary>One native designer property and its exact payload.</summary>
    public sealed class AccessDesignerProperty {
        internal AccessDesignerProperty(uint id, ushort code, uint type, uint width, byte[] bytes, object? value, int start, int payloadOffset) {
            RecordOffset = start;
            PayloadOffset = payloadOffset;
            NativeId = id; NativeCode = code; NativeType = type; NativeDefaultWidth = width;
            Payload = new AccessOpaqueValue(type, bytes, "Exact designer property payload."); Value = value;
        }
        internal int RecordOffset { get; }
        internal int PayloadOffset { get; }
        /// <summary>Native record identity, used by base/delta representations.</summary>
        public uint NativeId { get; }
        /// <summary>Native property code.</summary>
        public ushort NativeCode { get; }
        /// <summary>Persisted value type.</summary>
        public uint NativeType { get; }
        /// <summary>Persisted default-width metadata; zero-length defaults are not fabricated as values.</summary>
        public uint NativeDefaultWidth { get; }
        /// <summary>Qualified typed value or an opaque value for unsupported/default representations.</summary>
        public object? Value { get; }
        /// <summary>Exact property payload.</summary>
        public AccessOpaqueValue Payload { get; }
    }
}
