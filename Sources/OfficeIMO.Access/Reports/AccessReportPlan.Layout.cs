namespace OfficeIMO.Access {
    public sealed partial class AccessReportPlan {
        private readonly Dictionary<AccessSection, AccessDesignerNode> _sections = new();
        private readonly Dictionary<string, AccessExpression> _expressions = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, AccessDataType> _fields = new(StringComparer.OrdinalIgnoreCase);
        private readonly string[] _aggregates;

        internal AccessReportPlan(AccessDesigner report) {
            var root = report.Definition;
            if (root == null || root.NativeKind != 151 || root.Width is not int width || root.Caption == null)
                throw new NotSupportedException("The report requires a decoded layout with explicit width and caption.");
            if (root.EventBindings.Count != 0) throw new NotSupportedException("Report events can change the layout.");
            ValidateStorage(report);
            var table = report.Document.Tables.SingleOrDefault(t => t.Name.Equals(root.RecordSource, StringComparison.OrdinalIgnoreCase));
            if (table == null || table.IsLinked) throw new NotSupportedException("The report must reference a single local table.");
            Check(root, 150, 376, 156, 17);
            RecordSource = table.Name;
            Definition = root;
            if (root.Children.Count > 6) throw new NotSupportedException("Unsupported report section count.");
            var group = root.Children.FirstOrDefault(n => n.NativeKind == 159);
            foreach (var node in root.Children) {
                if (node == group) continue;
                AccessSection section = node.NativeKind switch {
                    152 => AccessSection.Detail,
                    155 => AccessSection.PageHeader,
                    156 => AccessSection.PageFooter,
                    157 => AccessSection.GroupHeader,
                    158 => AccessSection.GroupFooter,
                    _ => throw new NotSupportedException($"Unsupported report section {node.NativeKind}.")
                };
                if (_sections.ContainsKey(section) || node.Height == null)
                    throw new NotSupportedException($"Expected one explicit {section} section.");
                if (section is AccessSection.GroupHeader or AccessSection.GroupFooter) Check(node, 75, 44, 20, 376);
                else Check(node, 44, 20, 376);
                _sections.Add(section, node);
            }

            int? Height(AccessSection section) => _sections.TryGetValue(section, out var node) ? node.Height : null;
            var layout = new AccessDesign(root.Caption, width, Height(AccessSection.Detail)
                ?? throw new NotSupportedException("Missing Detail section.")).Bind(table);
            if (Height(AccessSection.PageHeader).HasValue != Height(AccessSection.PageFooter).HasValue)
                throw new NotSupportedException("Page headers and footers must be paired.");
            if (Height(AccessSection.PageHeader) is int header)
                layout.PageSections(header, Height(AccessSection.PageFooter)!.Value);

            AccessColumn RequireField(string name) {
                var column = table.Columns.SingleOrDefault(c => c.Name.Equals(name, StringComparison.OrdinalIgnoreCase))
                    ?? throw new NotSupportedException($"Unresolved field [{name}] on {table.Name}.");
                _fields[column.Name] = column.DataType;
                return column;
            }

            int? footer = Height(AccessSection.GroupFooter);
            if (group != null) {
                if (group.Children.Count != 0 || group.GroupSource == null || Height(AccessSection.GroupHeader) is not int groupHeight)
                    throw new NotSupportedException("The report needs a field group and a group header.");
                if (footer.HasValue) Check(group, 175, 176, 27);
                else Check(group, 175, 27);
                GroupField = RequireField(group.GroupSource).Name;
                layout.GroupBy(table.Columns[GroupField], groupHeight, footer);
            } else if (footer.HasValue || Height(AccessSection.GroupHeader).HasValue)
                throw new NotSupportedException("Missing group definition.");

            foreach (var section in _sections) {
                foreach (var control in section.Value.Children) {
                    if (control.Children.Count != 0 || control.Name is not string name || control.Left is not int x ||
                        control.Top is not int y || control.Width is not int w || control.Height is not int h)
                        throw new NotSupportedException("Controls require explicit names and bounds without nested objects.");
                    if (control.NativeKind == 100 && control.Caption != null) {
                        Check(control, 54, 141, 150, 44, 20, 17, 376);
                        layout.Label(name, control.Caption, x, y, w, h, section.Key);
                    } else if (control.NativeKind == 109 && control.ControlSource is string source) {
                        Check(control, 54, 141, 150, 44, 20, 27, 376);
                        if (source.StartsWith("=", StringComparison.Ordinal)) {
                            var expression = AccessExpression.Parse(source);
                            layout.CalculatedTextBox(name, expression, x, y, w, h, section.Key);
                            foreach (string field in expression.Fields.Concat(expression.AggregateFields)) RequireField(field);
                            _expressions.Add(name, expression);
                        } else layout.TextBox(name, RequireField(source), x, y, w, h, section.Key);
                    } else throw new NotSupportedException($"Unsupported control {name} ({control.NativeKind}).");
                }
            }
            layout.Validate(report.Document);
            _aggregates = _expressions.Values.SelectMany(e => e.AggregateFields).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        }

        private static void Check(AccessDesignerNode node, params ushort[] codes) {
            if (node.EventBindings.Count != 0 || node.Properties.Count != codes.Length ||
                !node.Properties.Select(p => p.NativeCode).OrderBy(c => c).SequenceEqual(codes.OrderBy(c => c)) ||
                node.Properties.Any(p => !IsSupported(p)))
                throw new NotSupportedException($"Events or unqualified properties on {node.Name ?? "report"}.");
        }

        private static bool IsSupported(AccessDesignerProperty property) => property.NativeCode switch {
            75 or 175 or 176 => property.NativeType == 1 && property.Payload.Length == 0,
            376 => property.NativeType == 9 && property.Payload.Length == 16,
            20 => property.NativeType == 10 && property.Value is string,
            17 or 27 or 156 => property.NativeType == 12 && property.Value is string,
            44 or 54 or 141 or 150 => property.NativeType == 3 && property.Value is short,
            _ => false
        };

        private static void ValidateStorage(AccessDesigner report) {
            var path = report.StoragePath;
            if (path == null || report.Streams.Count != 4) throw new NotSupportedException("Unqualified report storage.");
            var properties = AccessNativeDesigner.EmptyProperties();
            foreach (var stream in report.Streams) {
                if (stream.Path == path + "Blob" || stream.Path == path + "TypeInfo") continue;
                if (stream.Path == path + "BlobDelta" && stream.Payload.Length == 0) continue;
                if (stream.Path == path + "PropData" && stream.Payload.Length == properties.Length &&
                    stream.Payload.GetBytes().SequenceEqual(properties)) continue;
                throw new NotSupportedException("Report deltas, class modules and custom property sets are unsupported.");
            }
        }
    }
}
