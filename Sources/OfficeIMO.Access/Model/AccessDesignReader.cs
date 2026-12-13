namespace OfficeIMO.Access {
    internal static class AccessDesignReader {
        private enum Purpose { Edit, Report, Form, UnboundReport }

        internal static AccessDesign ReadForPreview(AccessDesigner host, IReadOnlyList<AccessComboBoxLookup>? lookups = null,
            AccessPreviewMode mode = AccessPreviewMode.RequireEventFree, CancellationToken cancellation = default) {
            ValidateMode(mode);
            if (host.Definition is { ExtendedCompact: true } || host.Document.Profile == AccessFormatProfile.Ace14)
                return AccessNativeDesigner.ReadDesktopPreview(host, lookups);
            var layout = ReadPreview(host, new Dictionary<AccessSection, AccessDesignerNode>(), Purpose.Form, mode, cancellation);
            return AccessNativeDesigner.ApplyLookups(host, layout, lookups);
        }

        private static void ValidateMode(AccessPreviewMode mode) {
            if (mode is not (AccessPreviewMode.RequireEventFree or AccessPreviewMode.StoredLayout))
                throw new ArgumentOutOfRangeException(nameof(mode));
        }

        private static AccessDesign ReadPreview(AccessDesigner host, Dictionary<AccessSection, AccessDesignerNode> sections,
            Purpose purpose, AccessPreviewMode mode, CancellationToken cancellation) {
            bool stored = mode == AccessPreviewMode.StoredLayout;
            var handlers = stored ? host.Document.ReadPreviewHandlers(host, cancellation) : null;
            var layout = Read(host, sections, purpose, handlers, stored, cancellation);
            if (handlers?.Count > 0) throw new NotSupportedException("The designer class has unmatched event procedures.");
            return layout;
        }

        internal static Dictionary<AccessSection, AccessDesignerNode> ReadUnboundReport(AccessDesigner host,
            AccessPreviewMode mode = AccessPreviewMode.RequireEventFree, CancellationToken cancellation = default) {
            ValidateMode(mode);
            var sections = new Dictionary<AccessSection, AccessDesignerNode>();
            if (host.Definition is not { NativeKind: 151, RecordSource: null, WidthTwips: > 0 } root ||
                root.Properties.Any(p => p.NativeCode == 156))
                throw new NotSupportedException("Choose a decoded report without a record source.");
            if (root.ExtendedCompact) {
                if (!host.CanEditAdditiveBaseProperties)
                    throw new NotSupportedException("Expected a classless desktop report with an additive property tree.");
                AccessNativeDesigner.ReadDesktopReportSections(root, sections);
            } else if (host.Document.Profile == AccessFormatProfile.Ace12 && root.Children.FirstOrDefault()?.NativeKind == 100) {
                ValidateStorage(host, hasClass: false);
                AccessNativeDesigner.ReadDesktopReportSections(root, sections);
            } else {
                ReadPreview(host, sections, Purpose.UnboundReport, mode, cancellation);
            }
            if (sections.Keys.Any(k => k is not (AccessSection.PageHeader or AccessSection.Detail or AccessSection.PageFooter)) ||
                sections.Values.SelectMany(n => n.Children).Any(n => n.NativeKind != 103 && (n.NativeKind != 100 || n.Caption == null)))
                throw new NotSupportedException("Use labels or embedded images in Detail and optional page sections.");
            return sections;
        }

        internal static AccessDesign ReadForEditing(AccessDesigner host, HashSet<string>? handlers) =>
            Read(host, new Dictionary<AccessSection, AccessDesignerNode>(), Purpose.Edit, handlers);

        internal static AccessDesign ReadForEvaluation(AccessDesigner host, Dictionary<AccessSection, AccessDesignerNode> sections,
            AccessPreviewMode mode, CancellationToken cancellation) {
            ValidateMode(mode);
            if (host.Definition is not { ExtendedCompact: true, NativeKind: 151, RecordSource: not null } root)
                return ReadPreview(host, sections, Purpose.Report, mode, cancellation);
            if (!host.CanEditCompactProperties || host.CompactHasModule != false || root.DescendantsAndSelf().Any(n => n.EventBindings.Count != 0))
                throw new NotSupportedException("Supply an event-free compact Jet label report without a class module.");
            AccessNativeDesigner.ReadDesktopReportSections(root, sections, boundCompact: true);
            return AccessNativeDesigner.ReadDesktopLayout(host);
        }

        internal static bool HasDetailKeepTogether(AccessDesignerNode detail) =>
            detail.Properties.Any(p => p.NativeId == 0 && p.NativeCode == 75 &&
                p.NativeType == 1 && p.NativeDefaultWidth == 1 && p.Payload.Length == 0);

        internal static void ValidateCompactHandlers(AccessDesigner host, HashSet<string> handlers) {
            foreach (var node in host.Definition!.DescendantsAndSelf())
                ValidateEvents(host, node, true, handlers);
            if (handlers.Count != 0)
                throw new NotSupportedException("Each event procedure must match a designer or control binding.");
        }

        internal static void ValidateStoredEvents(AccessDesigner host, AccessDesignerNode node, HashSet<string>? handlers) {
            // The decoder requires a unique label Click marker and its matching action payload.
            bool embedded = node.EventBindings.Any(e => e.Kind == AccessEventKind.Click && e.EmbeddedMacro != null);
            if (!embedded && node.Properties.Any(p => p.NativeCode == 491))
                throw new NotSupportedException("The designer has an unverified embedded action payload.");
            ValidateEvents(host, node, true, handlers, embedded);
        }

        private static void ValidateEvents(AccessDesigner host, AccessDesignerNode node, bool allowBindings,
            HashSet<string>? handlers, bool embeddedClick = false) {
            var events = node.Properties.Where(p => AccessNativeDesigner.IsEventCode(p.NativeCode)).ToArray();
            if (events.Length != 0) {
                if (!allowBindings || events.Length != events.Select(p => p.NativeCode).Distinct().Count())
                    throw new NotSupportedException("Designer events can change the layout.");
                foreach (var binding in events) {
                    if (binding.NativeId != AccessNativeDesigner.PropertyId(node.NativeKind, binding.NativeCode) ||
                        node.Properties.Any(p => p.NativeId == binding.NativeId && p.NativeCode != binding.NativeCode) ||
                        binding.NativeType != 12 || binding.NativeDefaultWidth != 4 || binding.Value is not string name)
                        throw new NotSupportedException("Unqualified designer event property.");
                    if (embeddedClick && binding.NativeCode == 126) continue;
                    if (name.Equals("[Event Procedure]", StringComparison.OrdinalIgnoreCase)) {
                        if (handlers == null || !handlers.Remove(AccessNativeDesigner.LayoutProcedure(node, binding.NativeCode)))
                            throw new NotSupportedException("The event binding requires a matching private procedure.");
                        continue;
                    }
                    if (host.Document.Macros.ResolveBinding(name) == null)
                        throw new NotSupportedException("Expected a resolved, inert named macro for this event.");
                    AccessDesign.ValidateName(name);
                }
            }
        }

        private static AccessDesign Read(AccessDesigner host, Dictionary<AccessSection, AccessDesignerNode> sections, Purpose purpose,
            HashSet<string>? handlers = null, bool storedLayout = false, CancellationToken cancellation = default) {
            var root = host.Definition;
            if (root is { ExtendedCompact: true })
                throw new NotSupportedException("This compact designer does not support structural editing or rendering.");
            if (root == null || root.NativeKind != (host.Document.Reports.Contains(host) ? 151 : 150) || root.WidthTwips is not int width || root.Caption is not string caption)
                throw new NotSupportedException("The designer requires a decoded layout with explicit width and caption.");
            void Check(AccessDesignerNode node, params ushort[] codes) {
                ValidateEvents(host, node, purpose == Purpose.Edit || storedLayout, handlers);
                CheckProperties(node, codes);
            }
            bool desktopReport = purpose == Purpose.Report && AccessNativeDesigner.HasReportTextBoxTemplate(root);
            if (desktopReport) root = AccessNativeDesigner.ReadExpandedReportLayout(host, root);
            ValidateStorage(host, handlers != null, desktopReport);
            var table = host.Document.Tables.SingleOrDefault(t => t.Name.Equals(root.RecordSource, StringComparison.OrdinalIgnoreCase));
            var query = host.Document.Queries.SingleOrDefault(q => q.Name.Equals(root.RecordSource, StringComparison.OrdinalIgnoreCase));
            if (desktopReport && table == null)
                throw new NotSupportedException("A desktop report with text box defaults requires a local table.");
            if (table?.IsLinked == true || (table != null && query != null) ||
                (table == null && query == null && (purpose == Purpose.Report || root.RecordSource != null)))
                throw new NotSupportedException("The layout requires a local table, single-table SELECT, two-table join or multi-branch UNION.");
            var rootCodes = new List<ushort> { 150, 376, 17 };
            if (root.RecordSource != null) rootCodes.Add(156);
            if (root.NativeKind == 150) {
                if (host.DefaultView == null) throw new NotSupportedException("Unsupported default form view.");
                if (root.Properties.Any(p => p.NativeCode == 147)) rootCodes.Add(147);
            }
            bool hasMargins = root.NativeKind == 151 && root.Properties.Any(p => p.NativeCode == 189);
            if (hasMargins) rootCodes.Add(189);
            Check(root, rootCodes.ToArray());
            if (root.NativeKind == 150 && !root.Children.Select(c => c.NativeKind).SequenceEqual(new ushort[] { 152 }) &&
                !root.Children.Select(c => c.NativeKind).SequenceEqual(new ushort[] { 153, 152, 154 }))
                throw new NotSupportedException("Use one Detail section with an optional paired form header and footer.");
            if (root.Children.Count > 9) throw new NotSupportedException("Unsupported report section count.");
            var group = root.Children.FirstOrDefault(n => n.GroupSource != null);
            var order = root.Children.FirstOrDefault(n => n.OrderSource != null);
            if (order != null) {
                if (order.Children.Count != 0 || root.Children.ElementAtOrDefault(group == null ? 0 : 1) != order ||
                    (group != null && root.Children[0] != group))
                    throw new NotSupportedException("Expected one detail sort level after any grouping.");
                Check(order, 27);
            }
            foreach (var node in root.Children) {
                if (node == group || node == order) continue;
                AccessSection section = node.NativeKind switch {
                    152 => AccessSection.Detail,
                    153 when root.NativeKind == 150 => AccessSection.FormHeader,
                    154 when root.NativeKind == 150 => AccessSection.FormFooter,
                    153 when root.NativeKind == 151 => AccessSection.ReportHeader,
                    154 when root.NativeKind == 151 => AccessSection.ReportFooter,
                    155 => AccessSection.PageHeader,
                    156 => AccessSection.PageFooter,
                    157 => AccessSection.GroupHeader,
                    158 => AccessSection.GroupFooter,
                    _ => throw new NotSupportedException($"Unsupported report section {node.NativeKind}.")
                };
                if (sections.ContainsKey(section) || node.HeightTwips == null)
                    throw new NotSupportedException($"Expected one explicit {section} section.");
                if (section is AccessSection.GroupHeader or AccessSection.GroupFooter ||
                    root.NativeKind == 151 && section == AccessSection.Detail && HasDetailKeepTogether(node))
                    Check(node, 75, 44, 20, 376);
                else Check(node, 44, 20, 376);
                sections.Add(section, node);
            }

            int? Height(AccessSection section) => sections.TryGetValue(section, out var node) ? node.HeightTwips : null;
            var layout = new AccessDesign(caption, width, Height(AccessSection.Detail)
                ?? throw new NotSupportedException("Missing Detail section."));
            if (hasMargins) AccessNativeReportSettings.RestoreMargins(root, layout);
            if (root.NativeKind == 151) layout.KeepDetailTogether(HasDetailKeepTogether(sections[AccessSection.Detail]));
            if (host.DefaultView is AccessFormView view) layout.FormView(view);
            if (Height(AccessSection.ReportHeader).HasValue != Height(AccessSection.ReportFooter).HasValue)
                throw new NotSupportedException("Use paired report sections.");
            if (Height(AccessSection.ReportHeader) is int reportHeader)
                layout.ReportSections(reportHeader, Height(AccessSection.ReportFooter)!.Value);
            if (Height(AccessSection.FormHeader) is int formHeader)
                layout.FormSections(formHeader, Height(AccessSection.FormFooter)!.Value);
            if (table != null) layout.Bind(table);
            if (query != null) {
                layout.Bind(query);
                table = layout.Source;
            }
            if (Height(AccessSection.PageHeader).HasValue != Height(AccessSection.PageFooter).HasValue)
                throw new NotSupportedException("Page headers and footers must be paired.");
            if (Height(AccessSection.PageHeader) is int header)
                layout.PageSections(header, Height(AccessSection.PageFooter)!.Value);

            AccessColumn RequireField(string name) {
                if (table == null) throw new NotSupportedException("Missing local table.");
                var column = layout.FindField(name)
                    ?? throw new NotSupportedException($"Unresolved field [{name}] on {table.Name}.");
                return column;
            }

            if (order != null) {
                if (query != null) layout.OrderBy(order.OrderSource!);
                else layout.OrderBy(RequireField(order.OrderSource!));
            }
            int? footer = Height(AccessSection.GroupFooter);
            if (group != null) {
                if (group.Children.Count != 0 || group.GroupSource == null || Height(AccessSection.GroupHeader) is not int groupHeight)
                    throw new NotSupportedException("The report needs a field group and a group header.");
                var codes = new List<ushort> { 175, 27 };
                if (footer.HasValue) codes.Add(176);
                var keep = group.Properties.FirstOrDefault(p => p.NativeCode == 75);
                if (keep != null) codes.Add(75);
                Check(group, codes.ToArray());
                var together = keep == null ? AccessGroupKeepTogether.None : (AccessGroupKeepTogether)(byte)keep.Value!;
                if (query != null) layout.GroupBy(group.GroupSource, groupHeight, footer, together);
                else layout.GroupBy(RequireField(group.GroupSource), groupHeight, footer, together);
            } else if (footer.HasValue || Height(AccessSection.GroupHeader).HasValue)
                throw new NotSupportedException("Missing group definition.");

            foreach (var section in sections) {
                foreach (var control in section.Value.Children) {
                    if (desktopReport) AccessNativeDesigner.ValidateExpandedReportControl(control);
                    if (control.Children.Count != 0 || control.Name is not string name || control.LeftTwips is not int x ||
                        (!desktopReport && !control.TopTwips.HasValue) || control.WidthTwips is not int w || control.HeightTwips is not int h)
                        throw new NotSupportedException("Controls require explicit names and bounds without nested objects.");
                    int y = control.LayoutTop;
                    void CheckInput(ushort sourceCode) {
                        if (root.NativeKind == 150 && control.Properties.Any(p => p.NativeCode == 261))
                            Check(control, 54, 141, 150, 44, 261, 20, sourceCode, 376);
                        else Check(control, 54, 141, 150, 44, 20, sourceCode, 376);
                    }
                    if (control.NativeKind == 103) {
                        if (host.Document.Profile != AccessFormatProfile.Ace12)
                            throw new NotSupportedException("Embedded images require ACE 12.");
                        var picture = RequireBitmap(control, allowIndexed: purpose != Purpose.Edit, cancellation: cancellation);
                        layout.AddBitmap(name, picture.Payload.GetBytes(), x, y, w, h, section.Key);
                    } else if (control.NativeKind == 100 && control.Caption != null) {
                        Check(control, 54, 141, 150, 44, 20, 17, 376);
                        layout.Label(name, control.Caption, x, y, w, h, section.Key);
                    } else if (purpose is Purpose.Form or Purpose.Edit && control.NativeKind == 104 && control.Caption != null) {
                        CheckInput(17);
                        layout.Button(name, control.Caption, x, y, w, h, section.Key);
                    } else if (control.NativeKind == 106 && control.ControlSource is string flag) {
                        CheckInput(27);
                        layout.CheckBox(name, RequireField(flag), x, y, w, h, section.Key);
                    } else if (root.NativeKind == 150 && table != null && section.Key == AccessSection.Detail &&
                        control.NativeKind == 111 && control.ControlSource is string bound) {
                        ValidateEvents(host, control, purpose == Purpose.Edit || storedLayout, handlers);
                        AccessNativeDesigner.ValidateComboProperties(control);
                        var lookup = AccessNativeDesigner.ValidateComboSource(host.Document, control.RowSource);
                        layout.ComboBox(name, RequireField(bound), lookup.Key, lookup.Label, x, y, w, h);
                        if (layout.ComboSql(name) != control.RowSource)
                            throw new NotSupportedException("The lookup requires a canonical row source.");
                    } else if (control.NativeKind == 109 && control.ControlSource is string source) {
                        if (!desktopReport) CheckInput(27);
                        if (source.StartsWith("=", StringComparison.Ordinal)) {
                            var expression = AccessExpression.Parse(source);
                            layout.CalculatedTextBox(name, expression, x, y, w, h, section.Key);
                        } else if (query != null) layout.TextBox(name, source, x, y, w, h, section.Key);
                        else layout.TextBox(name, RequireField(source), x, y, w, h, section.Key);
                    } else throw new NotSupportedException($"Unsupported control {name} ({control.NativeKind}).");
                }
                if (root.NativeKind == 150 && section.Value.Children.Any(c => c.Properties.Any(p => p.NativeCode == 261)))
                    layout.StoredTabOrders[section.Key] = AccessNativeDesigner.OrderedInputs(section.Value, desktop: false)
                        .Select(n => n.Name!).ToArray();
            }
            layout.Validate(host.Document);
            return layout;
        }

        internal static AccessDesignerProperty RequireBitmap(AccessDesignerNode control, bool allowIndexed = false, CancellationToken cancellation = default) {
            var fields = control.Properties;
            if (fields.Count == 10 &&
                fields[0] is { NativeId: 51, NativeCode: 329, NativeType: 2, NativeDefaultWidth: 1, Value: (byte)0 } &&
                fields[1] is { NativeId: 54, NativeCode: 89, NativeType: 2, NativeDefaultWidth: 1, Value: (byte)1 })
                fields = fields.Skip(2).ToArray();
            if (control.NativeKind != 103 || control.Children.Count != 0 ||
                !fields.Select(p => p.NativeId).SequenceEqual(new uint[] { 96, 97, 98, 99, 220, 223, 227, 235 }) ||
                !fields.Select(p => p.NativeCode).SequenceEqual(new ushort[] { 54, 141, 150, 44, 20, 188, 99, 376 }) ||
                fields.Any(p => p.NativeCode is not (188 or 99) && !IsSupported(p)) ||
                fields[6] is not { NativeType: 11, NativeDefaultWidth: 0xffff0000 } metadata ||
                !metadata.Payload.GetBytes().SequenceEqual(AccessNativeDesigner.BitmapMetadata()) ||
                !control.TryDecodeBitmap(out var bitmap, cancellation, allowIndexed) ||
                bitmap!.Width * AccessDesign.ImageTwipsPerPixel != control.WidthTwips || bitmap.Height * AccessDesign.ImageTwipsPerPixel != control.HeightTwips)
                throw new NotSupportedException("Expected a native-size ACE 12 embedded bitmap.");
            return fields[5];
        }

        private static void CheckProperties(AccessDesignerNode node, ushort[] codes) {
            var properties = node.Properties.Where(p => !AccessNativeDesigner.IsEventCode(p.NativeCode)).ToArray();
            if (properties.Length != codes.Length ||
                !properties.Select(p => p.NativeCode).OrderBy(c => c).SequenceEqual(codes.OrderBy(c => c)) ||
                properties.Any(p => p.NativeCode == 75 && node.NativeKind == 159
                    ? p.NativeId != 48 || p.NativeType != 2 || p.NativeDefaultWidth != 1 || p.Value is not byte mode || mode > 2
                    : !IsSupported(p)))
                throw new NotSupportedException($"Events or unqualified properties on {node.Name ?? "report"}.");
        }

        private static bool IsSupported(AccessDesignerProperty property) => property.NativeCode switch {
            75 or 175 or 176 => property.NativeType == 1 && property.Payload.Length == 0,
            189 => property.NativeId == 234 && property.NativeType == 11 && property.NativeDefaultWidth == 0 && property.Payload.Length == 56,
            147 => property.NativeType == 2 && property.Value is byte,
            376 => property.NativeType == 9 && property.Payload.Length == 16,
            20 => property.NativeType == 10 && property.Value is string,
            17 or 27 or 156 => property.NativeType == 12 && property.Value is string,
            44 or 54 or 141 or 150 or 261 => property.NativeType == 3 && property.Value is short,
            _ => false
        };

        internal static void ValidateEmptyDesktopForm(AccessDesigner host) {
            if (host.Document.Profile == AccessFormatProfile.Jet4) {
                if (!host.CanEditAdditiveBaseProperties)
                    throw new NotSupportedException("Expected a classless desktop form with an additive property tree.");
            } else {
                ValidateStorage(host, hasClass: false);
                if (host.Document.Profile != AccessFormatProfile.Ace12 || host.Definition?.ExtendedCompact != false)
                    throw new NotSupportedException("Expected an expanded ACE 12 desktop form.");
            }
        }

        private static void ValidateStorage(AccessDesigner host, bool hasClass, bool desktopReport = false) {
            var path = host.StoragePath;
            if (path == null || host.Streams.Count != 4) throw new NotSupportedException("Unqualified designer storage.");
            var properties = desktopReport
                ? AccessNativeDesigner.ExpandedReportProperties()
                : AccessNativeDesigner.EmptyProperties();
            if (hasClass) properties[AccessNativeDatabase.HostModuleValueOffset(properties)] = 1;
            foreach (var stream in host.Streams) {
                if (stream.Path == path + "Blob" || stream.Path == path + "TypeInfo") continue;
                if (stream.Path == path + "BlobDelta" && stream.Payload.Length == 0) continue;
                if (stream.Path == path + "PropData" && stream.Payload.Length == properties.Length &&
                    stream.Payload.GetBytes().SequenceEqual(properties)) continue;
                throw new NotSupportedException("Designer deltas, unqualified class bindings and custom property sets are unsupported.");
            }
        }
    }
}
