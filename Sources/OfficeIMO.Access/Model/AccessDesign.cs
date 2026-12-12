namespace OfficeIMO.Access {
    /// <summary>Section that owns a control and its relative position.</summary>
    public enum AccessSection {
        /// <summary>Repeats for each record.</summary>
        Detail,
        /// <summary>Precedes the records of each report group.</summary>
        GroupHeader
    }

    /// <summary>A form or report layout. All measurements are in twips (1,440 per inch).</summary>
    public sealed class AccessDesign {
        internal readonly List<(short Kind, string Name, string? Caption, AccessColumn? Field, int Left, int Top, int Width, int Height, AccessSection Section)> Controls = new();
        internal AccessTable? Source { get; private set; }

        /// <summary>Creates a layout with one Detail section.</summary>
        public AccessDesign(string caption, int width = 8640, int detailHeight = 2880) {
            ValidateCaption(caption);
            if (width is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(width));
            if (detailHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(detailHeight));
            Caption = caption;
            Width = width;
            DetailHeight = detailHeight;
        }

        /// <summary>Caption of the form or report.</summary>
        public string Caption { get; }
        /// <summary>Width in twips.</summary>
        public int Width { get; }
        /// <summary>Detail section height in twips.</summary>
        public int DetailHeight { get; }

        /// <summary>Add a static label to a section.</summary>
        public AccessDesign Label(string name, string caption, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(100, name, caption, null, left, top, width, height, section);

        /// <summary>Bind a text box to a field. All bound fields must belong to the same local table.</summary>
        public AccessDesign TextBox(string name, AccessColumn field, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(109, name, null, field ?? throw new ArgumentNullException(nameof(field)), left, top, width, height, section);

        /// <summary>Add a command button without an event handler.</summary>
        public AccessDesign Button(string name, string caption, int left, int top, int width, int height, AccessSection section = AccessSection.Detail) =>
            Add(104, name, caption, null, left, top, width, height, section);

        internal AccessColumn? GroupField { get; private set; }
        internal int GroupHeight { get; private set; }

        /// <summary>Groups a report by one local integer field with a group header measured in twips.</summary>
        public AccessDesign GroupBy(AccessColumn field, int headerHeight) {
            if (field == null) throw new ArgumentNullException(nameof(field));
            field.EnsureAttached();
            if (headerHeight is < 1 or > 31680) throw new ArgumentOutOfRangeException(nameof(headerHeight));
            if (GroupField != null) throw new InvalidOperationException("Only one group level is supported.");
            if (field.DataType != AccessDataType.Int32) throw new NotSupportedException("Group by an Int32 field.");
            if (Source != null && Source != field.Table) throw new ArgumentException("Bind to one table.", nameof(field));
            Source = field.Table;
            GroupField = field;
            GroupHeight = headerHeight;
            return this;
        }

        internal static void ValidateCaption(string caption) {
            if (string.IsNullOrEmpty(caption) || caption.Length > 255 || caption.IndexOf('\0') >= 0)
                throw new ArgumentException("Supply 1 to 255 text characters without nulls.", nameof(caption));
        }

        internal static void ValidateName(string name) {
            AccessNamedObject.ValidateName(name);
            if (name.Any(c => !(c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z' || c >= '0' && c <= '9' || c == '_')))
                throw new ArgumentException("Use letters A-Z, digits and underscores.", nameof(name));
        }

        private AccessDesign Add(short kind, string name, string? caption, AccessColumn? field,
            int left, int top, int width, int height, AccessSection section) {
            int sectionHeight = section switch {
                AccessSection.Detail => DetailHeight,
                AccessSection.GroupHeader when GroupField != null => GroupHeight,
                AccessSection.GroupHeader => throw new InvalidOperationException("Call GroupBy before adding group header controls."),
                _ => throw new ArgumentOutOfRangeException(nameof(section))
            };
            ValidateName(name);
            if (name.Equals("Detail", StringComparison.OrdinalIgnoreCase) || Controls.Any(c => name.Equals(c.Name, StringComparison.OrdinalIgnoreCase)))
                throw new ArgumentException("Choose a unique control name.", nameof(name));
            if (Controls.Count >= 754) throw new NotSupportedException("The designer control limit was reached.");
            ValidateBounds(Width, sectionHeight, left, top, width, height);
            if (field == null) ValidateCaption(caption!);
            else {
                field.EnsureAttached();
                if (Source != null && Source != field.Table) throw new ArgumentException("Bind to one table.", nameof(field));
                Source = field.Table;
            }
            Controls.Add((kind, name, caption, field, left, top, width, height, section));
            return this;
        }

        internal static void ValidateBounds(int sectionWidth, int sectionHeight, int left, int top, int width, int height) {
            if (left < 0 || left >= sectionWidth) throw new ArgumentOutOfRangeException(nameof(left));
            if (top < 0 || top >= sectionHeight) throw new ArgumentOutOfRangeException(nameof(top));
            if (width < 1 || width > sectionWidth - left) throw new ArgumentOutOfRangeException(nameof(width));
            if (height < 1 || height > sectionHeight - top) throw new ArgumentOutOfRangeException(nameof(height));
        }

        internal void Validate(AccessDocument document) {
            if (Source == null) return;
            Source.EnsureAttached();
            GroupField?.EnsureAttached();
            if (GroupField != null && (Controls.Any(c => c.Name.Equals("GroupHeader0", StringComparison.OrdinalIgnoreCase))
                || Source.Columns.Any(c => c.Name.Equals("GroupHeader0", StringComparison.OrdinalIgnoreCase))))
                throw new ArgumentException("GroupHeader0 is reserved for the report section.");
            ValidateName(Source.Name);
            if (Source.Document != document || !document.Tables.Contains(Source) || Source.IsLinked)
                throw new ArgumentException("Bind to a local table in this database.");
            foreach (var column in Source.Columns) {
                ValidateName(column.Name);
                if (Controls.Any(c => c.Name.Equals(column.Name, StringComparison.OrdinalIgnoreCase)))
                    throw new ArgumentException("Control names and bound table fields must be distinct.");
            }
            foreach (var control in Controls) {
                if (control.Field is not AccessColumn field) continue;
                field.EnsureAttached();
                ValidateName(field.Name);
                if (field.Table != Source || field.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber or AccessDataType.ShortText))
                    throw new NotSupportedException("Bind an integer, AutoNumber or Short Text field from the same table.");
            }
        }
    }
}
