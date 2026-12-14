using System.Text;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        private static bool MatchesDesktopProperties(AccessDesignerNode node, params (uint, ushort)[] expected) =>
            node.Properties.Select(p => (p.NativeId, p.NativeCode)).SequenceEqual(expected);

        // Desktop Jet stores control templates before the sections. Only the section
        // child lists change. The printer settings, templates and retained controls
        // retain their original bytes, including class and event identities, except for a shifted tab index.
        internal static AccessDesign ReadDesktopLayout(AccessDesigner host) => ReadDesktopLayout(host, expandedPreview: false);

        private static AccessDesign ReadDesktopLayout(AccessDesigner host, bool expandedPreview) {
            var root = host.Definition!;
            var sections = expandedPreview ? DesktopSections(root) : GeometrySections(root);
            var table = host.Document.Tables.SingleOrDefault(t => t.Name == root.RecordSource);
            if (table == null || table.IsSystem || table.IsLinked || root.WidthTwips is not int width ||
                sections.Single(s => s.NativeKind == 152).HeightTwips is not int height ||
                host.Document.Queries.Any(q => q.Name.Equals(table.Name, StringComparison.OrdinalIgnoreCase)))
                throw new NotSupportedException("The desktop designer requires a local table and explicit dimensions.");
            var layout = new AccessDesign(root.Caption!, width, height).Bind(table);
            if (root.NativeKind == 150)
                layout.FormView(host.DefaultView ?? throw new NotSupportedException("Unknown form view."));
            else
                layout.PageSections(sections[0].HeightTwips ?? 0, sections[2].HeightTwips ?? 0)
                    .KeepDetailTogether(AccessDesignReader.HasDetailKeepTogether(sections[1]));

            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var section in sections) {
                var slot = DesktopSection(section);
                foreach (var control in section.Children) {
                    var first = expandedPreview
                        ? ExpandedPreviewGeometryId(control) : GeometryId(control, true);
                    int left = Coordinate(control, first, 54), top = Coordinate(control, first + 1, 141);
                    int w = Coordinate(control, first + 2, 150), h = Coordinate(control, first + 3, 44);
                    AccessDesign.ValidateBounds(width, section.HeightTwips!.Value, left, top, w, h);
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
                    layout.Controls.Add(new AccessDesign.Control((short)control.NativeKind, name, null, field, left, top, w, h, slot, null));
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

        internal static (AccessColumn Key, AccessColumn Label) ValidateComboSource(AccessDocument document, string? sql) {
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

        internal static AccessDesign ReadDesktopPreview(AccessDesigner host, IReadOnlyList<AccessComboBoxLookup>? lookups) {
            if (host.Definition is not { NativeKind: 150 } root || host.CompactHasModule != false ||
                root.DescendantsAndSelf().Any(n => n.EventBindings.Count != 0) ||
                !(host.Document.Profile == AccessFormatProfile.Ace14 ? IsExpandedPreviewForm(host, root) : host.CanEditCompactProperties))
                throw new NotSupportedException("Preview requires a supported classless desktop form without events or pending changes.");
            RequireDesktopTextSource(root);
            var layout = ReadDesktopLayout(host, expandedPreview: host.Document.Profile == AccessFormatProfile.Ace14);
            return ApplyLookups(host, layout, lookups);
        }

        internal static AccessDesign ApplyLookups(AccessDesigner host, AccessDesign layout, IReadOnlyList<AccessComboBoxLookup>? lookups) {
            var root = host.Definition!;
            var supplied = new Dictionary<(AccessColumn Key, AccessColumn Label), AccessComboBoxLookup>();
            if (lookups != null) {
                if (lookups.Count > layout.Controls.Count) throw new ArgumentException("Too many lookup sources.", nameof(lookups));
                foreach (var lookup in lookups) {
                    if (lookup == null || supplied.ContainsKey((lookup.ValueField, lookup.DisplayField)))
                        throw new ArgumentException("Supply each lookup field pair once.", nameof(lookups));
                    supplied.Add((lookup.ValueField, lookup.DisplayField), lookup);
                }
            }
            var matched = new HashSet<AccessComboBoxLookup>();
            if (layout.Controls.Any(c => c.Kind == 111 && c.Field?.DataType != AccessDataType.Int32))
                throw new NotSupportedException("Preview requires Int32-bound combo boxes.");
            foreach (var combo in root.Children.Single(n => n.NativeKind == 152).Children.Where(n => n.NativeKind == 111)) {
                var fields = ValidateComboSource(host.Document, combo.RowSource);
                if (fields.Key.DataType is not (AccessDataType.Int32 or AccessDataType.AutoNumber) ||
                    fields.Label.DataType != AccessDataType.ShortText)
                    throw new NotSupportedException("The lookup requires a local integer key and Short Text label.");
                if (supplied.TryGetValue(fields, out var lookup)) {
                    matched.Add(lookup);
                    layout.PreviewLookups.Add(combo.Name!, lookup);
                }
            }
            if (matched.Count != supplied.Count)
                throw new ArgumentException("Supply only saved lookup key and display field pairs.", nameof(lookups));
            return layout;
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
            var pages = (layout.PageHeaderHeight, layout.PageFooterHeight, layout.DetailKeptTogether);
            try { applyEdit(); }
            finally { layout.DesktopForm = false; }
            if (source != layout.Source || layout.Query != null || view != layout.View ||
                layout.Margins != null || pages != (layout.PageHeaderHeight, layout.PageFooterHeight, layout.DetailKeptTogether) ||
                layout.GroupField != null || layout.OrderField != null || layout.FormHeaderHeight != 0 || layout.ReportHeaderHeight != 0)
                throw new NotSupportedException("Desktop control edits retain the source, view and sections.");
            if (layout.RequestedTabOrders.Keys.Any(s => root.NativeKind != 150 || s != AccessSection.Detail))
                throw new NotSupportedException("Set desktop tab order on the form Detail section only.");
            layout.RequestedTabOrders.TryGetValue(AccessSection.Detail, out var requested);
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
            var newBoxes = added.Where(c => c.Kind == 109).ToArray();
            var newCombos = added.Where(c => c.Kind == 111).ToArray();
            bool editInputs = requested != null || newCombos.Length != 0 || newBoxes.Length != 0 ||
                old.Values.Any(c => c.Kind is 109 or 111 && layout.Removed.Contains(c.Name));
            var tabs = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            if (editInputs) {
                RequireDesktopTextSource(root);
                if (newBoxes.Any(c => c.Section != AccessSection.Detail))
                    throw new NotSupportedException("Add text boxes to Detail only.");
                var inputs = DesktopInputs(root);
                foreach (var input in inputs) {
                    if (input.NativeKind == 111 && layout.Removed.Contains(input.Name!) &&
                        !input.Properties.Where(p => p.NativeId != 110).Select(p => p.NativeId)
                        .SequenceEqual(new uint[] { 53, 68, 99, 100, 101, 102, 188, 190, 220, 221, 222, 223 }))
                        throw new NotSupportedException("Only a simple combo box without event bindings can be removed.");
                }
                var retained = inputs.Where(n => !layout.Removed.Contains(n.Name!)).ToList();
                var order = retained.Select(n => n.Name!).ToList();
                int firstCombo = retained.FindIndex(n => n.NativeKind == 111);
                order.InsertRange(firstCombo < 0 ? order.Count : firstCombo, newBoxes.Select(c => c.Name));
                order.AddRange(newCombos.Select(c => c.Name));
                if (requested != null) {
                    if (requested.Length != order.Count || !new HashSet<string>(requested, StringComparer.OrdinalIgnoreCase).SetEquals(order))
                        throw new ArgumentException("List every Detail text box and combo box exactly once in the tab order.");
                    order = requested.ToList();
                }
                foreach (var name in order) tabs.Add(name, tabs.Count);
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
                bool wroteBoxes = false;
                void AppendBoxes() {
                    if (wroteBoxes || slot != AccessSection.Detail) return;
                    wroteBoxes = true;
                    foreach (var box in newBoxes) {
                        cancellation.ThrowIfCancellationRequested();
                        WriteDesktopControl(writer, box.Kind, box.Name, box.Field?.Name ?? box.Expression!.Source,
                            box.Left, box.Top, box.Width, box.Height, tabs[box.Name]);
                        if (output.Length > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Designer exceeds MaxMetadataBytes.");
                    }
                }
                foreach (var control in section.Children) {
                    int end = EndOfProperties(control);
                    if (blob[end] != 253) throw new NotSupportedException("Expected a leaf control.");
                    if (control.NativeKind is 109 or 111 && editInputs && !layout.Removed.Contains(control.Name!)) {
                        if (control.NativeKind == 111) AppendBoxes();
                        WriteShiftedInput(writer, blob, control, position, end + 1, tabs[control.Name!]);
                    } else if (!layout.Removed.Contains(control.Name!)) writer.Write(blob, position, end + 1 - position);
                    else if (control.EventBindings.Count != 0 || control.NativeKind is not (100 or 109 or 111))
                        throw new NotSupportedException("Removing an event target or unknown control is unsupported.");
                    else if (control.NativeKind == 109) {
                        if (!control.Properties.Where(p => p.NativeId != 107).Select(p => p.NativeId).SequenceEqual(new uint[] { 55, 70, 96, 97, 98, 99, 220, 221, 250 }) ||
                            control.Properties[0].Value is not (byte)85 || control.Properties[1].Value is not (byte)3)
                            throw new NotSupportedException("Unknown desktop text box properties.");
                    }
                    position = end + 1;
                }
                AppendBoxes();
                if (slot == AccessSection.Detail) {
                    foreach (var combo in newCombos) {
                        cancellation.ThrowIfCancellationRequested();
                        WriteDesktopCombo(writer, combo.Name, combo.Field!.Name, layout.ComboSql(combo.Name),
                            combo.Left, combo.Top, combo.Width, combo.Height, tabs[combo.Name]);
                        if (output.Length > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Designer exceeds MaxMetadataBytes.");
                    }
                }
                foreach (var label in added.Where(c => c.Kind == 100 && c.Section == slot)) {
                    WriteDesktopControl(writer, label.Kind, label.Name, label.Caption!, label.Left, label.Top, label.Width, label.Height);
                    if (output.Length > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Designer exceeds MaxMetadataBytes.");
                }
            }
            writer.Write(blob, position, blob.Length - position);
            if (output.Length > maximumBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Access, "MaxMetadataBytes", null, message: "Designer exceeds MaxMetadataBytes.");
            var result = output.ToArray();
            if (ReadCompact(result, maximumNodes, cancellation) == null)
                throw new InvalidDataException("The edited compact designer could not be decoded.");
            return result;
        }

        internal static AccessDesignerNode[] DesktopInputs(AccessDesignerNode root) {
            return OrderedInputs(DesktopSections(root).Single(), desktop: true);
        }

        internal static AccessDesignerNode[] OrderedInputs(AccessDesignerNode section, bool desktop) {
            var controls = section.Children;
            var inputs = new AccessDesignerNode[controls.Count(c => c.NativeKind is not (100 or 103))];
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var control in controls) {
                if (desktop) GeometryId(control, true);
                else if (control.NativeKind is not (100 or 103 or 104 or 106 or 109 or 111) || string.IsNullOrEmpty(control.Name) || control.Children.Count != 0)
                    throw new NotSupportedException("Unsupported form control in the tab order.");
                if (!names.Add(control.Name!)) throw new NotSupportedException("Duplicate desktop control name.");
                if (control.NativeKind is 100 or 103) {
                    if (control.Properties.Any(p => p.NativeCode == 261))
                        throw new NotSupportedException("A static control cannot participate in the tab order.");
                    continue;
                }
                // Access omits the zero TabIndex. Require a complete permutation
                // before changing any index, independent of physical control order.
                var indexes = control.Properties.Where(p => p.NativeCode == 261).ToArray();
                if (!desktop && indexes.Any(p => p.NativeId != TabIndexId(control.NativeKind) || p.NativeType != 3 || p.NativeDefaultWidth != 4 || p.Payload.Length != 2))
                    throw new NotSupportedException("Unrecognized control tab index.");
                int tab = indexes.Length == 0 ? 0 : indexes.Length == 1 && indexes[0].Value is short value && value > 0 ? value : -1;
                if (tab < 0 || tab >= inputs.Length || inputs[tab] != null)
                    throw new NotSupportedException("The inputs lack a complete, unambiguous tab order.");
                inputs[tab] = control;
            }
            return inputs;
        }

        private static void WriteShiftedInput(BinaryWriter writer, byte[] blob, AccessDesignerNode input,
            int start, int end, int tab) {
            // Compact properties are strictly ordered. Copy both sides of
            // TabIndex verbatim, including the identity, row source and events.
            byte id = checked((byte)TabIndexId(input.NativeKind));
            var next = input.Properties.First(p => p.NativeId >= id);
            writer.Write(blob, start, next.RecordOffset - start);
            int resume = next.RecordOffset;
            if (next.NativeId == id) resume = next.PayloadOffset + next.Payload.Length;
            if (tab != 0) {
                writer.Write(id);
                writer.Write(checked((short)tab));
            }
            writer.Write(blob, resume, end - resume);
        }

        private static int EndOfProperties(AccessDesignerNode node) {
            var last = node.Properties.Last();
            return checked(last.PayloadOffset + last.Payload.Length);
        }

        private static void WriteDesktopCombo(BinaryWriter writer, string name, string field, string sql,
            int left, int top, int width, int height, int tab) {
            writer.Write((short)111);
            WriteCompactProperty(writer, 53, new byte[] { 85 }); // OverlapFlags
            WriteCompactProperty(writer, 68, new byte[] { 3 });  // IMESentenceMode
            WriteComboProperties((id, _, _, _, value) => WriteCompactProperty(writer, id, value, variableLength: id is 188 or 190),
                name, field, sql, left, top, width, height, tab, Guid.NewGuid().ToByteArray());
            writer.Write((byte)253);
        }

        internal static void ValidateComboProperties(AccessDesignerNode control) {
            var properties = control.Properties.Where(p => !IsEventCode(p.NativeCode)).ToArray();
            int position = 0;
            void Require(uint id, ushort code, uint type, uint width, int length = -1, string? text = null) {
                if (position >= properties.Length || properties[position++] is not { } p ||
                    p.NativeId != id || p.NativeCode != code || p.NativeType != type || p.NativeDefaultWidth != width ||
                    (length >= 0 && p.Payload.Length != length) || (text != null && p.Value as string != text))
                    throw new NotSupportedException("Unsupported combo box property.");
            }
            Require(99, 54, 3, 4, 2);
            Require(100, 141, 3, 4, 2);
            Require(101, 150, 3, 4, 2);
            Require(102, 44, 3, 4, 2);
            if (properties.Any(p => p.NativeCode == 261)) Require(110, 261, 3, 4, 2);
            Require(188, 346, 12, 4, text: ComboColumnInfo);
            Require(190, 376, 9, 0, 16);
            Require(220, 20, 10, 4);
            Require(221, 27, 12, 4);
            Require(222, 93, 10, 4, text: "Table/Query");
            Require(223, 91, 12, 4);
            if (position != properties.Length) throw new NotSupportedException("Unexpected combo box properties.");
        }

        internal const string ComboColumnInfo = "\"\";\"\";\"4\";\"4\"";

        private static void WriteComboProperties(Action<int, short, int, int, byte[]> property,
            string name, string field, string sql, int left, int top, int width, int height, int tab, byte[] identity) {
            var unicode = new UnicodeEncoding(false, false, true);
            void Number(int id, short code, int value) => property(id, code, 3, 4, BitConverter.GetBytes(checked((short)value)));
            Number(99, 54, left);
            Number(100, 141, top);
            Number(101, 150, width);
            Number(102, 44, height);
            if (tab != 0) Number(110, 261, tab);
            property(188, 346, 12, 4, unicode.GetBytes(ComboColumnInfo));
            property(190, 376, 9, 0, identity);
            property(220, 20, 10, 4, unicode.GetBytes(name));
            property(221, 27, 12, 4, unicode.GetBytes(field));
            property(222, 93, 10, 4, unicode.GetBytes("Table/Query"));
            property(223, 91, 12, 4, unicode.GetBytes(sql));
        }

        private static void WriteDesktopControl(BinaryWriter writer, short kind, string name, string text, int left, int top, int width, int height, int tab = 0) {
            var unicode = new UnicodeEncoding(false, false, true);
            WriteControl(writer, unicode, (id, _, _, _, value) => WriteCompactProperty(writer, id, value),
                kind, name, text, left, top, width, height, Guid.NewGuid().ToByteArray(), true, null, tab: tab, desktop: true);
            writer.Write((byte)253);
        }
    }
}
