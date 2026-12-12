using System.Text;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // Desktop Jet stores control templates before the sections. Only the section
        // child lists change. The printer settings, templates and retained controls
        // retain their original bytes, including class and event identities, except for a shifted tab index.
        internal static AccessDesign ReadDesktopLayout(AccessDesigner host) {
            var root = host.Definition!;
            var sections = GeometrySections(root);
            var table = host.Document.Tables.SingleOrDefault(t => t.Name == root.RecordSource);
            if (table == null || table.IsSystem || table.IsLinked || root.Width is not int width ||
                sections.Single(s => s.NativeKind == 152).Height is not int height ||
                host.Document.Queries.Any(q => q.Name.Equals(table.Name, StringComparison.OrdinalIgnoreCase)))
                throw new NotSupportedException("The desktop designer requires a local table and explicit dimensions.");
            var layout = new AccessDesign(root.Caption!, width, height).Bind(table);
            if (root.NativeKind == 150)
                layout.FormView(host.DefaultView ?? throw new NotSupportedException("Unknown form view."));
            else
                layout.PageSections(sections[0].Height ?? 0, sections[2].Height ?? 0);

            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var section in sections) {
                var slot = DesktopSection(section);
                foreach (var control in section.Children) {
                    var first = GeometryId(control, true);
                    int left = Coordinate(control, first, 54), top = Coordinate(control, first + 1, 141);
                    int w = Coordinate(control, first + 2, 150), h = Coordinate(control, first + 3, 44);
                    AccessDesign.ValidateBounds(width, section.Height!.Value, left, top, w, h);
                    var name = control.Name!;
                    AccessDesign.ValidateName(name);
                    if (!names.Add(name) || names.Count > 754 || control.Properties.Count(p => p.NativeCode == 376) != 1)
                        throw new NotSupportedException("A unique named control with a native identity is required.");
                    if (control.NativeKind == 100 && control.Caption != null) {
                        layout.Label(name, control.Caption, left, top, w, h, slot);
                        continue;
                    }
                    if (root.NativeKind == 150 && control.NativeKind == 109 &&
                        control.ControlSource is string source && source.StartsWith("=", StringComparison.Ordinal)) {
                        RequireDesktopTextSource(root);
                        layout.CalculatedTextBox(name, AccessExpression.Parse(source), left, top, w, h, slot);
                        continue;
                    }
                    var field = table.Columns.SingleOrDefault(c => c.Name == control.ControlSource);
                    if (root.NativeKind != 150 || field == null || control.NativeKind is not (109 or 111))
                        throw new NotSupportedException("Only local bound fields and static labels are qualified.");
                    if (control.NativeKind == 111) {
                        if (control.Properties.SingleOrDefault(p => p.NativeCode == 93)?.Value as string != "Table/Query")
                            throw new NotSupportedException("The combo box must use a table or query source.");
                        ValidateComboSource(host.Document, control.RowSource);
                    }
                    // Preserve the actual kind so that a combo box can never be
                    // treated as a text box when matching the edited controls.
                    layout.Controls.Add(((short)control.NativeKind, name, null, field, left, top, w, h, slot, null));
                }
            }
            layout.Validate(host.Document);
            return layout;
        }

        internal static string ComboSource(AccessDocument document, AccessColumn value, AccessColumn display) {
            value.EnsureAttached();
            display.EnsureAttached();
            var table = value.Table;
            if (table != display.Table || !document.Tables.Contains(table) || table.IsLinked || table.IsSystem ||
                value.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber) ||
                display.DataType != AccessDataType.ShortText)
                throw new ArgumentException("Choose a local integer key and Short Text label from the same table.");
            AccessDesign.ValidateName(value.Name);
            AccessDesign.ValidateName(display.Name);
            AccessDesign.ValidateName(value.Table.Name);
            string sql = $"SELECT [{value.Name}], [{display.Name}] FROM [{value.Table.Name}]; ";
            ValidateComboSource(document, sql);
            return sql;
        }

        private static (AccessColumn Key, AccessColumn Label) ValidateComboSource(AccessDocument document, string? sql) {
            // Accept only a plain SELECT of local columns. No expressions, parameters,
            // forms references, external names or SQL execution.
            var statement = (sql ?? "").Trim();
            if (statement.EndsWith(";", StringComparison.Ordinal)) statement = statement.Substring(0, statement.Length - 1);
            var words = statement.Split(' ');
            bool Plain(string text) => text.Length != 0 && char.IsLetter(text[0]) &&
                text.All(c => char.IsLetterOrDigit(c) || c == '_');
            if (words.Length == 5 && words[0] == "SELECT" && words[1].EndsWith(",", StringComparison.Ordinal) &&
                words[3] == "FROM") {
                string Unquote(string token) => token.Length > 2 && token[0] == '[' && token[token.Length - 1] == ']'
                    ? token.Substring(1, token.Length - 2) : token;
                var name = Unquote(words[4]);
                var first = Unquote(words[1].Substring(0, words[1].Length - 1));
                var second = Unquote(words[2]);
                var table = document.Tables.SingleOrDefault(t => t.Name == name);
                if (table != null && !table.IsLinked && !table.IsSystem && Plain(name) && Plain(first) && Plain(second) &&
                    !document.Queries.Any(q => q.Name.Equals(table.Name, StringComparison.OrdinalIgnoreCase)) &&
                    table.Columns.Any(c => c.Name == first) && table.Columns.Any(c => c.Name == second))
                    return (table.Columns[first], table.Columns[second]);
            }
            throw new NotSupportedException("The combo box must select two plain fields from a local table.");
        }

        internal static AccessDesign ReadDesktopPreview(AccessDesigner host, AccessComboBoxLookup? lookup) {
            if (!host.CanEditCompactProperties || host.CompactHasModule != false ||
                host.Definition is not { NativeKind: 150 } root)
                throw new NotSupportedException("Preview requires a classless Jet form without events or pending changes.");
            RequireDesktopTextSource(root);
            var layout = ReadDesktopLayout(host);
            var combos = root.Children.Single(n => n.NativeKind == 152).Children.Where(n => n.NativeKind == 111).ToArray();
            if (combos.Length == 0) {
                if (lookup != null) throw new ArgumentException("The form has no combo box.", nameof(lookup));
                return layout;
            }
            if (combos.Length != 1 || layout.Controls.Single(c => c.Kind == 111).Field?.DataType != AccessDataType.Int32)
                throw new NotSupportedException("Preview supports one Int32-bound combo box.");
            var fields = ValidateComboSource(host.Document, combos[0].RowSource);
            if (fields.Key.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber) ||
                fields.Label.DataType != AccessDataType.ShortText)
                throw new NotSupportedException("The lookup requires a local integer key and Short Text label.");
            if (lookup != null && (fields.Key != lookup.ValueField || fields.Label != lookup.DisplayField))
                throw new ArgumentException("Supply the saved lookup's key and display fields.", nameof(lookup));
            return layout;
        }

        internal static void ReadDesktopReportSections(AccessDesignerNode root,
            Dictionary<AccessSection, AccessDesignerNode> sections) {
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var section in GeometrySections(root)) {
                if (section.Height is not int height || height is <= 0 or > 31680)
                    throw new NotSupportedException("Expected an explicit desktop section height.");
                sections.Add(DesktopSection(section), section);
                foreach (var label in section.Children) {
                    if (label.NativeKind != 100 || label.Children.Count != 0 || label.Name is not string name ||
                        !names.Add(name) || names.Count > 754 || label.Caption == null ||
                        label.Left is not int x || label.Top is not int y ||
                        label.Width is not int width || label.Height is not int h ||
                        label.Properties.Any(p => p.NativeCode is not (54 or 141 or 150 or 44 or 20 or 17 or 376 or 587 or 588 or 589 or 590)))
                        throw new NotSupportedException("Expected a named static label with explicit bounds.");
                    AccessDesign.ValidateBounds(root.Width!.Value, height, x, y, width, h);
                }
            }
        }

        private static AccessSection DesktopSection(AccessDesignerNode node) => node.NativeKind switch {
            152 when node.Name == "Detail" => AccessSection.Detail,
            155 when node.Name == "PageHeaderSection" => AccessSection.PageHeader,
            156 when node.Name == "PageFooterSection" => AccessSection.PageFooter,
            _ => throw new NotSupportedException("Unqualified desktop section.")
        };

        internal static void RequireDesktopTextSource(AccessDesignerNode root) {
            // Access stores table and column GUIDs separately in NameMap. Replacing
            // ControlSource alone would leave stale references in those layouts.
            if (root.NativeKind != 150 || root.Properties.Any(p => p.NativeId == 209 || p.NativeCode == 377))
                throw new NotSupportedException("Desktop input changes require a form without a saved NameMap.");
        }

        internal static byte[] EditDesktopControls(byte[] blob, AccessDesignerNode root, AccessDesign layout,
            Action applyEdit, int maximumBytes, int maximumNodes, CancellationToken cancellation) {
            // Snapshot immutable expressions and field identities before the callback.
            // Re-parsing the same expression would produce a different reference.
            var old = layout.Controls.ToDictionary(c => c.Name, StringComparer.OrdinalIgnoreCase);
            layout.DesktopForm = root.NativeKind == 150;
            var source = layout.Source;
            var view = layout.View;
            var pages = (layout.PageHeaderHeight, layout.PageFooterHeight);
            try { applyEdit(); }
            finally { layout.DesktopForm = false; }
            if (source != layout.Source || layout.Query != null || view != layout.View ||
                pages != (layout.PageHeaderHeight, layout.PageFooterHeight) ||
                layout.GroupField != null || layout.OrderField != null || layout.FormHeaderHeight != 0 || layout.ReportHeaderHeight != 0)
                throw new NotSupportedException("Desktop control edits retain the source, view and sections.");
            var added = layout.Controls.Where(c => !old.ContainsKey(c.Name) || layout.Removed.Contains(c.Name)).ToArray();
            foreach (var control in layout.Controls) {
                if (old.TryGetValue(control.Name, out var previous) && !layout.Removed.Contains(control.Name) &&
                    !control.Equals(previous))
                    throw new NotSupportedException("Existing desktop controls retain their original bindings.");
            }
            foreach (var item in added) {
                if (item.Kind is not (100 or 109 or 111) || layout.Controls.Any(c => c.Name != item.Name && c.Section == item.Section &&
                    c.Left < item.Left + item.Width && item.Left < c.Left + c.Width &&
                    c.Top < item.Top + item.Height && item.Top < c.Top + c.Height))
                    throw new NotSupportedException("Desktop edits require nonoverlapping labels, text boxes or combo boxes.");
            }
            var replacements = added.Where(c => c.Kind == 109).ToArray();
            int removedText = old.Values.Count(c => c.Kind == 109 && layout.Removed.Contains(c.Name));
            bool removeCombo = old.Values.Any(c => c.Kind == 111 && layout.Removed.Contains(c.Name));
            var newCombo = added.SingleOrDefault(c => c.Kind == 111);
            bool appendText = false;
            if (newCombo.Kind == 111 || removeCombo || removedText != 0 || replacements.Length != 0) {
                RequireDesktopTextSource(root);
                var inputs = root.Children.Single(n => n.NativeKind == 152).Children.Where(n => n.NativeKind != 100).ToArray();
                int textCount = inputs.FirstOrDefault()?.NativeKind == 109 ? 1 : 0;
                var combo = inputs.ElementAtOrDefault(textCount);
                if (inputs.Length > textCount + 1 || (combo != null && combo.NativeKind != 111) ||
                    removedText > textCount || (removeCombo && combo == null) ||
                    textCount - removedText + replacements.Length > 1 || replacements.Any(c => c.Section != AccessSection.Detail))
                    throw new NotSupportedException("Keep at most one Detail text box followed by an optional combo box.");
                if (combo != null) {
                    var index = combo.Properties.SingleOrDefault(p => p.NativeId == 110);
                    if (textCount == 0 ? index != null : index?.Value is not (short)1)
                        throw new NotSupportedException("The combo box has an unexpected tab index.");
                    if (removeCombo && !combo.Properties.Where(p => p.NativeId != 110).Select(p => p.NativeId)
                        .SequenceEqual(new uint[] { 53, 68, 99, 100, 101, 102, 188, 190, 220, 221, 222, 223 }))
                        throw new NotSupportedException("Only a simple combo box without event bindings can be removed.");
                }
                // With no retained combo, a new input has no tab index to shift.
                appendText = (combo == null || removeCombo) && removedText == 0 && replacements.Length == 1;
            }

            using var output = new MemoryStream();
            using var writer = new BinaryWriter(output);
            int position = 0;
            foreach (var section in GeometrySections(root)) {
                cancellation.ThrowIfCancellationRequested();
                var slot = DesktopSection(section);
                int marker = EndOfProperties(section);
                int count = section.Children.Count;
                if (blob[marker] != (count == 0 ? 253 : count == 1 ? 254 : 255))
                    throw new NotSupportedException("Noncanonical section child count.");
                writer.Write(blob, position, marker - position);
                position = marker + (count > 1 ? 3 : 1);
                int remaining = section.Children.Count(c => !layout.Removed.Contains(c.Name!)) + added.Count(c => c.Section == slot);
                writer.Write((byte)(remaining == 0 ? 253 : remaining == 1 ? 254 : 255));
                if (remaining > 1) writer.Write(checked((ushort)remaining));
                foreach (var control in section.Children) {
                    int end = EndOfProperties(control);
                    if (blob[end] != 253) throw new NotSupportedException("Expected a leaf control.");
                    if (control.NativeKind == 111 && !layout.Removed.Contains(control.Name!) && removedText != replacements.Length) {
                        if (removedText == 0) WriteBox();
                        WriteShiftedCombo(writer, blob, control, position, end + 1, removedText == 0);
                    } else if (!layout.Removed.Contains(control.Name!)) writer.Write(blob, position, end + 1 - position);
                    else if (control.EventBindings.Count != 0 || control.NativeKind is not (100 or 109 or 111))
                        throw new NotSupportedException("Removing an event target or unknown control is unsupported.");
                    else if (control.NativeKind == 109) {
                        if (!control.Properties.Select(p => p.NativeId).SequenceEqual(new uint[] { 55, 70, 96, 97, 98, 99, 220, 221, 250 }) ||
                            control.Properties[0].Value is not (byte)85 || control.Properties[1].Value is not (byte)3)
                            throw new NotSupportedException("Unknown desktop text box properties.");
                        if (replacements.Length != 0) WriteBox();
                    }
                    position = end + 1;
                }
                if (appendText && slot == AccessSection.Detail) WriteBox();
                if (newCombo.Kind == 111 && slot == AccessSection.Detail)
                    WriteDesktopCombo(writer, newCombo.Name, newCombo.Field!.Name, layout.AddedComboSource!,
                        newCombo.Left, newCombo.Top, newCombo.Width, newCombo.Height, layout.Controls.Any(c => c.Kind == 109));
                foreach (var label in added.Where(c => c.Kind == 100 && c.Section == slot)) {
                    WriteDesktopControl(writer, label.Kind, label.Name, label.Caption!, label.Left, label.Top, label.Width, label.Height);
                    if (output.Length > maximumBytes) throw new InvalidDataException("Designer exceeds MaxMetadataBytes.");
                }
            }
            writer.Write(blob, position, blob.Length - position);
            if (output.Length > maximumBytes) throw new InvalidDataException("Designer exceeds MaxMetadataBytes.");
            var result = output.ToArray();
            if (ReadCompact(result, maximumNodes, cancellation) == null)
                throw new InvalidDataException("The edited compact designer could not be decoded.");
            return result;

            void WriteBox() {
                var box = replacements.Single();
                WriteDesktopControl(writer, box.Kind, box.Name, box.Field?.Name ?? box.Expression!.Source,
                    box.Left, box.Top, box.Width, box.Height);
            }
        }

        private static void WriteShiftedCombo(BinaryWriter writer, byte[] blob, AccessDesignerNode combo,
            int start, int end, bool second) {
            // Compact properties are strictly ordered. Copy both sides of
            // TabIndex verbatim, including the identity, row source and events.
            var next = combo.Properties.First(p => p.NativeId >= 110);
            writer.Write(blob, start, next.RecordOffset - start);
            int resume = next.RecordOffset;
            if (second) {
                writer.Write((byte)110);
                writer.Write((short)1);
            } else {
                resume = next.PayloadOffset + next.Payload.Length;
            }
            writer.Write(blob, resume, end - resume);
        }

        private static int EndOfProperties(AccessDesignerNode node) {
            var last = node.Properties.Last();
            return checked(last.PayloadOffset + last.Payload.Length);
        }

        private static void WriteDesktopCombo(BinaryWriter writer, string name, string field, string sql,
            int left, int top, int width, int height, bool second) {
            var unicode = new UnicodeEncoding(false, false, true);
            void Number(int id, int value) => WriteCompactProperty(writer, id, BitConverter.GetBytes(checked((short)value)));
            writer.Write((short)111);
            WriteCompactProperty(writer, 53, new byte[] { 85 }); // OverlapFlags
            WriteCompactProperty(writer, 68, new byte[] { 3 });  // IMESentenceMode
            Number(99, left);
            Number(100, top);
            Number(101, width);
            Number(102, height);
            if (second) Number(110, 1);
            // ColumnInfo and the control GUID precede the usual variable-length text records.
            WriteCompactProperty(writer, 188, unicode.GetBytes("\"\";\"\";\"4\";\"4\""), variableLength: true);
            WriteCompactProperty(writer, 190, Guid.NewGuid().ToByteArray(), variableLength: true);
            WriteCompactProperty(writer, 220, unicode.GetBytes(name));
            WriteCompactProperty(writer, 221, unicode.GetBytes(field));
            WriteCompactProperty(writer, 222, unicode.GetBytes("Table/Query"));
            WriteCompactProperty(writer, 223, unicode.GetBytes(sql));
            writer.Write((byte)253);
        }

        private static void WriteDesktopControl(BinaryWriter writer, short kind, string name, string text, int left, int top, int width, int height) {
            var unicode = new UnicodeEncoding(false, false, true);
            WriteControl(writer, unicode, (id, _, _, _, value) => WriteCompactProperty(writer, id, value),
                kind, name, text, left, top, width, height, Guid.NewGuid().ToByteArray(), true, null, desktop: true);
            writer.Write((byte)253);
        }
    }
}
