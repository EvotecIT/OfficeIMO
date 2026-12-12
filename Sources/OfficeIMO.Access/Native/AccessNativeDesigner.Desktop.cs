using System.Text;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // Desktop Jet stores control templates before the sections. Only the section
        // child lists change. The printer settings, templates and existing controls
        // retain their original bytes, including any class and event identities.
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
                    var field = table.Columns.SingleOrDefault(c => c.Name == control.ControlSource);
                    if (root.NativeKind != 150 || field == null || control.NativeKind is not (109 or 111))
                        throw new NotSupportedException("Only local bound fields and static labels are qualified.");
                    if (control.NativeKind == 111) {
                        if (control.Properties.SingleOrDefault(p => p.NativeCode == 93)?.Value as string != "Table/Query")
                            throw new NotSupportedException("The combo box must use a table or query source.");
                        ValidateComboSource(host.Document, control.RowSource);
                    }
                    // Reserve the original name, binding and rectangle. No new combo
                    // box or text box is synthesized by a desktop label edit.
                    layout.Controls.Add(((short)control.NativeKind, name, null, field, left, top, w, h, slot, null));
                }
            }
            layout.Validate(host.Document);
            return layout;
        }

        private static void ValidateComboSource(AccessDocument document, string? sql) {
            // Accept only a plain SELECT of local columns. No expressions, parameters,
            // forms references, external names or SQL execution.
            var statement = (sql ?? "").Trim();
            if (statement.EndsWith(";", StringComparison.Ordinal)) statement = statement.Substring(0, statement.Length - 1);
            var words = statement.Split(' ');
            bool Plain(string text) => text.Length != 0 && char.IsLetter(text[0]) &&
                text.All(c => char.IsLetterOrDigit(c) || c == '_');
            if (words.Length == 5 && words[0] == "SELECT" && words[1].EndsWith(",", StringComparison.Ordinal) &&
                words[3] == "FROM" && Plain(words[4])) {
                var table = document.Tables.SingleOrDefault(t => t.Name == words[4]);
                var first = words[1].Substring(0, words[1].Length - 1);
                if (table != null && !table.IsLinked && !table.IsSystem && Plain(first) && Plain(words[2]) &&
                    !document.Queries.Any(q => q.Name.Equals(table.Name, StringComparison.OrdinalIgnoreCase)) &&
                    table.Columns.Any(c => c.Name == first) && table.Columns.Any(c => c.Name == words[2])) return;
            }
            throw new NotSupportedException("The combo box must select two plain fields from a local table.");
        }

        private static AccessSection DesktopSection(AccessDesignerNode node) => node.NativeKind switch {
            152 when node.Name == "Detail" => AccessSection.Detail,
            155 when node.Name == "PageHeaderSection" => AccessSection.PageHeader,
            156 when node.Name == "PageFooterSection" => AccessSection.PageFooter,
            _ => throw new NotSupportedException("Unqualified desktop section.")
        };

        internal static byte[] EditDesktopLabels(byte[] blob, AccessDesignerNode root, AccessDesign before,
            AccessDesign after, int maximumBytes, int maximumNodes, CancellationToken cancellation) {
            if (before.Source != after.Source || after.Query != null || before.View != after.View ||
                before.PageHeaderHeight != after.PageHeaderHeight || before.PageFooterHeight != after.PageFooterHeight ||
                after.GroupField != null || after.OrderField != null || after.FormHeaderHeight != 0 || after.ReportHeaderHeight != 0)
                throw new NotSupportedException("Desktop label edits retain the source, view and sections.");
            var old = before.Controls.ToDictionary(c => c.Name, StringComparer.OrdinalIgnoreCase);
            var added = after.Controls.Where(c => !old.ContainsKey(c.Name) || after.Removed.Contains(c.Name)).ToArray();
            foreach (var control in after.Controls) {
                if (old.TryGetValue(control.Name, out var previous) && !after.Removed.Contains(control.Name) &&
                    !control.Equals(previous))
                    throw new NotSupportedException("Existing desktop controls retain their original bindings.");
            }
            foreach (var label in added) {
                if (label.Kind != 100 || after.Controls.Any(c => c.Name != label.Name && c.Section == label.Section &&
                    c.Left < label.Left + label.Width && label.Left < c.Left + c.Width &&
                    c.Top < label.Top + label.Height && label.Top < c.Top + c.Height))
                    throw new NotSupportedException("Add only nonoverlapping labels to a desktop layout.");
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
                int remaining = section.Children.Count(c => !after.Removed.Contains(c.Name!)) + added.Count(c => c.Section == slot);
                writer.Write((byte)(remaining == 0 ? 253 : remaining == 1 ? 254 : 255));
                if (remaining > 1) writer.Write(checked((ushort)remaining));
                foreach (var control in section.Children) {
                    int end = EndOfProperties(control);
                    if (blob[end] != 253) throw new NotSupportedException("Expected a leaf control.");
                    if (!after.Removed.Contains(control.Name!)) writer.Write(blob, position, end + 1 - position);
                    else if (control.NativeKind != 100 || control.EventBindings.Count != 0)
                        throw new NotSupportedException("Only labels without event bindings can be removed.");
                    position = end + 1;
                }
                foreach (var label in added.Where(c => c.Section == slot)) {
                    WriteDesktopLabel(writer, label.Name, label.Caption!, label.Left, label.Top, label.Width, label.Height);
                    if (output.Length > maximumBytes) throw new InvalidDataException("Designer exceeds MaxMetadataBytes.");
                }
            }
            writer.Write(blob, position, blob.Length - position);
            if (output.Length > maximumBytes) throw new InvalidDataException("Designer exceeds MaxMetadataBytes.");
            var result = output.ToArray();
            if (ReadCompact(result, maximumNodes, cancellation) == null)
                throw new InvalidDataException("The edited compact designer could not be decoded.");
            return result;
        }

        private static int EndOfProperties(AccessDesignerNode node) {
            var last = node.Properties.Last();
            return checked(last.PayloadOffset + last.Payload.Length);
        }

        private static void WriteDesktopLabel(BinaryWriter writer, string name, string caption, int left, int top, int width, int height) {
            var unicode = new UnicodeEncoding(false, false, true);
            WriteControl(writer, unicode, (id, _, _, _, value) => WriteCompactProperty(writer, id, value),
                100, name, caption, left, top, width, height, Guid.NewGuid().ToByteArray(), true, null);
            writer.Write((byte)253);
        }
    }
}
