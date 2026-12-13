namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static byte[] ExpandedReportProperties() {
            // Access rewrites both flags when resaving the classless report.
            var properties = EmptyProperties();
            properties[5] = 0;
            properties[14] = 1;
            return properties;
        }

        // Access adds a text box template before the sort levels, plus window, name-map and
        // printer records. Keep the original definition intact for inspection and print settings.
        internal static AccessDesignerNode ReadExpandedReportLayout(AccessDesigner host, AccessDesignerNode root) {
            var template = root.Children[0];
            if (root.NativeKind != 151 || root.ExtendedCompact || host.HasPendingDelta ||
                root.DescendantsAndSelf().Any(n => n.EventBindings.Count != 0) ||
                !MatchesDesktopProperties(root, (99,150), (105,141), (106,129), (107,12), (206,364),
                    (208,376), (209,377), (220,156), (221,17), (234,189), (235,190), (236,191),
                    (305,452), (395,564), (419,679), (420,680)) ||
                template.NativeKind != 109 || template.Children.Count != 0 ||
                !MatchesDesktopProperties(template, (61,11)) ||
                template.Properties[0] is not { NativeType: 2, NativeDefaultWidth: 1, Value: (byte)0 })
                throw new NotSupportedException("Unqualified desktop report or text box defaults.");

            foreach (var p in root.Properties) {
                bool supported = p.NativeCode switch {
                    150 or 141 or 129 or 12 => p.NativeType == 3 && p.NativeDefaultWidth == 4 && p.Value is short,
                    364 => p.NativeType == 8 && p.NativeDefaultWidth == 8 && p.Payload.Length == 8,
                    376 => p.NativeType == 9 && p.NativeDefaultWidth == 0 && p.Payload.Length == 16,
                    377 => p.NativeType == 11 && p.NativeDefaultWidth == 4 && p.Payload.Length > 0,
                    156 or 17 => p.NativeType == 12 && p.NativeDefaultWidth == 4 && p.Value is string,
                    189 => p.NativeType == 11 && p.NativeDefaultWidth == 0 && p.Payload.Length == 56,
                    190 or 191 or 679 or 680 => p.NativeType == 11 && p.NativeDefaultWidth == 0 && p.Payload.Length > 0,
                    452 or 564 => p.NativeType == 1 && p.NativeDefaultWidth == 1 && p.Value is false,
                    _ => false
                };
                if (!supported) throw new NotSupportedException("Unexpected desktop report property.");
            }
            return new AccessDesignerNode(151, root.Properties.Where(p => p.NativeCode is 150 or 376 or 156 or 17).ToArray(),
                root.Children.Skip(1).ToArray());
        }

        // The qualified expanded text box stores a nonzero Top immediately before Width.
        // All other properties, including the field metadata, stay byte-for-byte intact.
        private static byte[] ChangeDesktopTopRecord(byte[] blob, AccessDesignerNode control, int top) {
            int width = Dimension(control, 98, 150).RecordOffset;
            int start = top == 0 ? Dimension(control, 97, 141).RecordOffset : width;
            var result = new byte[checked(blob.Length + (top == 0 ? start - width : 20))];
            using var output = new MemoryStream(result);
            output.Write(blob, 0, start);
            if (top != 0) {
                using var writer = new BinaryWriter(output, System.Text.Encoding.Unicode, true);
                writer.Write(97U);
                writer.Write((ushort)141);
                writer.Write(3U);
                writer.Write(4U);
                writer.Write(2);
                writer.Write(checked((short)top));
            }
            output.Write(blob, width, blob.Length - width);
            return result;
        }

        internal static void ValidateExpandedReportControl(AccessDesignerNode control) {
            if (control.NativeKind == 100) return; // Normal label validation still applies.
            if (control.NativeKind != 109) throw new NotSupportedException("Expected a label or text box.");
            // A missing Top is the desktop default of zero. A missing TabIndex sorts first.
            var expected = new List<(uint, ushort)> { (96,54) };
            if (control.TopTwips.HasValue) expected.Add((97,141));
            expected.Add((98,150));
            expected.Add((99,44));
            if (control.Properties.Any(p => p.NativeCode == 261)) expected.Add((107,261));
            expected.AddRange(new (uint, ushort)[] { (220,20), (221,27), (250,376), (299,0) });
            if (!MatchesDesktopProperties(control, expected.ToArray()))
                throw new NotSupportedException("Unexpected desktop text box properties.");
            foreach (var p in control.Properties) {
                bool supported = p.NativeCode switch {
                    54 or 141 or 150 or 44 or 261 => p.NativeType == 3 && p.NativeDefaultWidth == 4 && p.Value is short,
                    20 => p.NativeType == 10 && p.NativeDefaultWidth == 4 && p.Value is string,
                    27 => p.NativeType == 12 && p.NativeDefaultWidth == 4 && p.Value is string,
                    376 => p.NativeType == 9 && p.NativeDefaultWidth == 0 && p.Payload.Length == 16,
                    0 => p.NativeType == 3 && p.NativeDefaultWidth == 4 && p.Payload.Length == 4 &&
                        p.Payload.GetBytes().All(b => b == 0xff),
                    _ => false
                };
                if (!supported) throw new NotSupportedException("Unexpected desktop text box metadata.");
            }
        }
    }
}
