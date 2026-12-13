using System.Text;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // Two property sets, with no custom properties or attached class.
        internal static byte[] EmptyProperties() {
            var properties = new byte[22];
            properties[4] = 2;
            properties[5] = 1;
            properties[13] = 2;
            return properties;
        }

        private static void WriteControl(BinaryWriter writer, Encoding unicode,
            Action<int, short, int, int, byte[]> property, short kind, string name, string text,
            int left, int top, int width, int height, byte[] identity, bool compact, Action<string>? events, int tab = 0, bool desktop = false) {
            writer.Write(kind);
            if (desktop && kind == 109) {
                property(55, 159, 2, 1, new byte[] { 85 }); // OverlapFlags
                property(70, 379, 2, 1, new byte[] { 3 });  // IMESentenceMode
            }
            property(96, 54, 3, 4, BitConverter.GetBytes((short)left));
            property(97, 141, 3, 4, BitConverter.GetBytes((short)top));
            property(98, 150, 3, 4, BitConverter.GetBytes((short)width));
            property(99, 44, 3, 4, BitConverter.GetBytes((short)height));
            if (tab > 0)
                property(TabIndexId(kind), 261, 3, 4, BitConverter.GetBytes(checked((short)tab)));
            property(220, 20, 10, 4, unicode.GetBytes(name));
            if (kind is 106 or 109) property(221, 27, 12, 4, unicode.GetBytes(text));
            else property(221, 17, 12, 4, unicode.GetBytes(text));
            // Compact records are sorted by ID. Expanded designers append event records after the GUID.
            if (compact) events?.Invoke("control:" + name);
            property(kind switch { 100 => 234, 104 => 245, 106 => 244, 109 => 250, _ => throw new InvalidDataException() },
                376, 9, 0, identity);
            if (!compact) events?.Invoke("control:" + name);
        }

        internal static byte[] BitmapMetadata() => new byte[] { 0, 3, 1, 0, 0, 0, 0, 0, 0, 0, 0, 0 };

        private static int TabIndexId(int kind) => kind switch {
            104 or 106 => 105,
            109 => 107,
            111 => 110,
            _ => throw new NotSupportedException("Unsupported keyboard input.")
        };

        private static Dictionary<string, int> FormTabs(AccessDesign layout, bool report) {
            var tabs = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var section in layout.RequestedTabOrders.Keys.Union(layout.StoredTabOrders.Keys)) {
                if (report) throw new NotSupportedException("Only forms support tab order.");
                if (section != AccessSection.Detail && layout.FormHeaderHeight == 0) {
                    if (layout.RequestedTabOrders.ContainsKey(section))
                        throw new ArgumentException("Add the form section before setting its tab order.");
                    continue;
                }
                var inputs = layout.Controls.Where(c => c.Kind is not (100 or 103) && c.Section == section).Select(c => c.Name).ToArray();
                int index = 0;
                if (layout.RequestedTabOrders.TryGetValue(section, out var requested)) {
                    if (requested.Length != inputs.Length || !new HashSet<string>(requested, tabs.Comparer).SetEquals(inputs))
                        throw new ArgumentException($"List every keyboard input in {section} exactly once.");
                    foreach (string name in requested) tabs.Add(name, index++);
                } else {
                    // Compact the retained order after removals and append newly added inputs.
                    foreach (string name in layout.StoredTabOrders[section])
                        if (!layout.Removed.Contains(name)) tabs.Add(name, index++);
                    foreach (string name in inputs)
                        if (!tabs.ContainsKey(name)) tabs.Add(name, index++);
                }
            }
            return tabs;
        }

        internal static (byte[] Blob, byte[] TypeInfo) Create(bool report, AccessDesign layout, bool compact,
            LayoutState? state = null) {
            if (report && layout.Controls.Any(c => c.Kind == 111))
                throw new NotSupportedException("Combo boxes require a form.");
            if (compact && layout.Controls.Any(c => c.Kind == 103))
                throw new NotSupportedException("Embedded bitmap controls require an expanded ACE 12 layout.");
            var tabs = FormTabs(layout, report);
            byte[] Identity(string key) => state != null && state.Identities.TryGetValue(key, out var value)
                ? value : Guid.NewGuid().ToByteArray();
            var unicode = new UnicodeEncoding(false, false, true);
            using var blob = new MemoryStream();
            using var writer = new BinaryWriter(blob, unicode, true);
            void Property(int id, short code, int type, int defaultWidth, byte[] value) {
                if (compact) {
                    WriteCompactProperty(writer, id, value, variableLength: id is 188 or 190);
                    return;
                }
                writer.Write(id);
                writer.Write(code);
                writer.Write(type);
                writer.Write(defaultWidth);
                writer.Write(value.Length);
                writer.Write(value);
            }
            void Events(string key, uint start = 0, uint end = uint.MaxValue) {
                if (state == null || !state.Events.TryGetValue(key, out var bindings)) return;
                foreach (var binding in bindings)
                    if (binding.NativeId >= start && binding.NativeId < end)
                        Property((int)binding.NativeId, (short)binding.NativeCode, 12, 4, binding.Payload.GetBytes());
            }
            void Marker(byte value) {
                if (compact) writer.Write(value);
                else writer.Write((int)value);
            }
            writer.Write((short)(compact ? 19 : 21));
            writer.Write((short)(compact ? 19 : 20));
            writer.Write(0);
            writer.Write((short)(report ? 151 : 150));
            bool reportSections = layout.ReportHeaderHeight > 0;
            bool formSections = layout.FormHeaderHeight > 0;
            if (report && (layout.View != null || formSections)) throw new ArgumentException("Form views and sections cannot be applied to reports.", nameof(layout));
            if (layout.View == AccessFormView.Single) Property(48, 147, 2, 1, new byte[] { 0 });
            Property(99, 150, 3, 4, BitConverter.GetBytes(checked((short)layout.WidthTwips)));
            Property(208, 376, 9, 0, Identity("$root"));
            if (layout.Source != null) Property(220, 156, 12, 4, unicode.GetBytes(layout.RecordSource!));
            Property(221, 17, 12, 4, unicode.GetBytes(layout.Caption));
            if (layout.Margins is { } margins) {
                if (!report) throw new ArgumentException("Page margins require a report.", nameof(layout));
                // Compact property IDs are ordered. Open precedes PrtMip, Load follows it.
                if (compact) Events("$root", end: 234);
                Property(234, 189, 11, 0, AccessNativeReportSettings.SingleColumnMargins(margins));
                if (compact) Events("$root", start: 235);
                else Events("$root");
            } else Events("$root");
            bool pages = layout.PageHeaderHeight > 0;
            int sectionCount = 1 + (formSections || reportSections ? 2 : 0) + (layout.GroupFooterHeight.HasValue ? 1 : 0) + (pages ? 2 : 0) + (layout.GroupField != null ? 1 : 0);
            int childCount = sectionCount + (layout.GroupField != null ? 1 : 0) + (layout.OrderField != null ? 1 : 0);
            Marker(childCount == 1 ? (byte)254 : (byte)255);
            if (childCount > 1) writer.Write((ushort)childCount);
            if (layout.GroupField != null) {
                writer.Write((short)159); // Group level
                Property(1, 175, 1, 1, Array.Empty<byte>());
                if (layout.GroupFooterHeight.HasValue) Property(2, 176, 1, 1, Array.Empty<byte>());
                if (layout.KeepTogether != AccessGroupKeepTogether.None)
                    Property(48, 75, 2, 1, new byte[] { (byte)layout.KeepTogether });
                Property(220, 27, 12, 4, unicode.GetBytes(layout.OutputName(layout.GroupField)));
                Marker(253);
            }
            if (layout.OrderField != null) {
                writer.Write((short)159); // Sort-only level, no header or footer.
                Property(220, 27, 12, 4, unicode.GetBytes(layout.OutputName(layout.OrderField)));
                Marker(253);
            }
            if (reportSections) Section(153, "ReportHeader", AccessSection.ReportHeader, layout.ReportHeaderHeight);
            if (pages) Section(155, "PageHeaderSection", AccessSection.PageHeader, layout.PageHeaderHeight);
            if (layout.GroupField != null) Section(157, "GroupHeader0", AccessSection.GroupHeader, layout.GroupHeaderHeight);
            if (formSections) Section(153, "FormHeader", AccessSection.FormHeader, layout.FormHeaderHeight);
            Section(152, "Detail", AccessSection.Detail, layout.DetailHeightTwips);
            if (formSections) Section(154, "FormFooter", AccessSection.FormFooter, layout.FormFooterHeight);
            if (layout.GroupFooterHeight is int footerHeight) Section(158, "GroupFooter1", AccessSection.GroupFooter, footerHeight);
            if (pages) Section(156, "PageFooterSection", AccessSection.PageFooter, layout.PageFooterHeight);

            if (reportSections) Section(154, "ReportFooter", AccessSection.ReportFooter, layout.ReportFooterHeight);

            void Section(short kind, string name, AccessSection section, int height) {
                writer.Write(kind);
                if (section is AccessSection.GroupHeader or AccessSection.GroupFooter ||
                    section == AccessSection.Detail && layout.DetailKeptTogether)
                    Property(0, 75, 1, 1, Array.Empty<byte>());
                Property(96, 44, 3, 4, BitConverter.GetBytes(checked((short)height)));
                Property(223, 20, 10, 4, unicode.GetBytes(name));
                Property(231, 376, 9, 0, Identity("section:" + name));
                Controls(section);
            }

            void Controls(AccessSection section) {
                var controls = layout.Controls.Where(c => c.Section == section).ToArray();
                if (controls.Length == 0) {
                    Marker(253);
                    return;
                }
                Marker(255);
                writer.Write((ushort)controls.Length);
                foreach (var control in controls) {
                    if (control.Kind == 103) {
                        writer.Write(control.Kind);
                        if (report && state?.ImplicitImageStyles.Contains("control:" + control.Name) != true) {
                            // Access clips images at desktop DPI unless the control explicitly fits the bitmap.
                            Property(51, 329, 2, 1, new byte[] { 0 }); // OldBorderStyle
                            Property(54, 89, 2, 1, new byte[] { 1 }); // SizeMode = Stretch
                        }
                        Property(96, 54, 3, 4, BitConverter.GetBytes((short)control.Left));
                        Property(97, 141, 3, 4, BitConverter.GetBytes((short)control.Top));
                        Property(98, 150, 3, 4, BitConverter.GetBytes((short)control.Width));
                        Property(99, 44, 3, 4, BitConverter.GetBytes((short)control.Height));
                        Property(220, 20, 10, 4, unicode.GetBytes(control.Name));
                        Property(223, 188, 11, -65536, control.Bitmap!);
                        Property(227, 99, 11, -65536, BitmapMetadata());
                        Property(235, 376, 9, 0, Identity("control:" + control.Name));
                        Marker(253);
                        continue;
                    }
                    if (control.Kind == 111) {
                        writer.Write(control.Kind);
                        WriteComboProperties(Property, control.Name, control.Field!.Name, layout.ComboSql(control.Name),
                            control.Left, control.Top, control.Width, control.Height, tabs.TryGetValue(control.Name, out int index) ? index : 0,
                            Identity("control:" + control.Name));
                        Events("control:" + control.Name);
                        Marker(253);
                        continue;
                    }
                    WriteControl(writer, unicode, Property, control.Kind, control.Name,
                        control.Field != null ? control.Output ?? layout.OutputName(control.Field) : control.Expression?.Source ?? control.Caption!,
                        control.Left, control.Top, control.Width, control.Height, Identity("control:" + control.Name),
                        compact, key => Events(key), tabs.TryGetValue(control.Name, out int tab) ? tab : 0);
                    Marker(253);
                }
            }
            writer.Flush();

            using var info = new MemoryStream();
            using var types = new BinaryWriter(info, Encoding.ASCII, true);
            types.Write(0xaccdeaf7u);
            types.Write(report ? 407 : 150);
            types.Write(-1);
            types.Write(sectionCount + layout.Controls.Count + layout.OutputNames.Count());
            types.Write(Identity("$types"));
            int ordinal = -1;
            if (formSections) SectionType(153, "FormHeader");
            if (reportSections) SectionType(153, "ReportHeader");
            SectionType(152, "Detail");
            if (formSections) SectionType(154, "FormFooter");
            if (reportSections) SectionType(154, "ReportFooter");
            foreach (var control in layout.Controls) {
                types.Write((byte)control.Kind);
                types.Write((byte)(report ? 27 : control.Kind switch { 100 => 13, 103 => 15, 104 => 11, 106 => 6, 109 => 18, 111 => 19, _ => throw new InvalidDataException() }));
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes(control.Name));
                types.Write((byte)0);
                types.Write((byte)0);
            }
            foreach (var output in layout.OutputNames) {
                types.Write((byte)255);
                types.Write((byte)30);
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes(output + "\0\0"));
            }
            if (layout.GroupField != null) SectionType(157, "GroupHeader0");
            if (layout.GroupFooterHeight.HasValue) SectionType(158, "GroupFooter1");
            if (pages) {
                SectionType(155, "PageHeaderSection");
                SectionType(156, "PageFooterSection");
            }
            void SectionType(byte kind, string name) {
                types.Write(kind);
                types.Write((byte)(report ? 25 : 24));
                types.Write((short)0);
                types.Write(++ordinal);
                types.Write(Encoding.ASCII.GetBytes(name + "\0\0"));
            }
            types.Flush();
            return (blob.ToArray(), info.ToArray());
        }
    }
}
