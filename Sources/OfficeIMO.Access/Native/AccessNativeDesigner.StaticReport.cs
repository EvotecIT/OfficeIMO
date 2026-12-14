using OfficeIMO.Drawing;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static void ReadDesktopReportSections(AccessDesignerNode root,
            Dictionary<AccessSection, AccessDesignerNode> sections, bool boundCompact = false) {
            var bands = DesktopSections(root);
            RequireReportProperties(root, boundCompact);
            var labelCodes = boundCompact
                ? new ushort[] { 54, 141, 150, 44, 20, 17, 376 }
                : new ushort[] { 54, 141, 150, 44, 20, 17, 376, 587, 588, 589, 590 };
            RequireReportProperties(root.Children[0]);
            var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var section in bands) {
                RequireReportProperties(section);
                if (section.HeightTwips is not int height || height is <= 0 or > 31680)
                    throw new NotSupportedException("Expected an explicit desktop section height.");
                sections.Add(DesktopSection(section), section);
                foreach (var label in section.Children) {
                    if (label.NativeKind != 100 || label.Children.Count != 0 || label.Name is not string name ||
                        !names.Add(name) || names.Count > 754 || label.Caption == null ||
                        label.LeftTwips is not int x || label.TopTwips is not int y ||
                        label.WidthTwips is not int width || label.HeightTwips is not int h ||
                        !label.Properties.Select(p => p.NativeCode).SequenceEqual(labelCodes))
                        throw new NotSupportedException("Expected a named static label with explicit bounds.");
                    AccessDesign.ValidateBounds(root.WidthTwips!.Value, height, x, y, width, h);
                    if (!boundCompact) RequireLabelBounds(label, x, y, width, h);
                }
            }
        }

        // A desktop report uses the same section and label records in the Jet
        // additive tree and in the expanded ACE designer. Do not extend the Jet
        // delta decoder or the editable layouts to accept ACE-only properties.
        private static void RequireReportProperties(AccessDesignerNode node, bool boundCompact = false) {
            var ids = new HashSet<uint>();
            foreach (var p in node.Properties) {
                if (!ids.Add(p.NativeId) || !KnownProperty(p))
                    throw new NotSupportedException("Unqualified desktop report, section or label template.");
            }

            bool KnownProperty(AccessDesignerProperty p) {
                if (p.NativeId > 255 && KnownAddition(node.NativeKind, p)) return true;
                return (node.NativeKind, p.NativeId, p.NativeCode) switch {
                    (151, 220, 156) => boundCompact,
                    (151, 2, 143) or (151, 20, 314) or (151, 28, 373) or (151, 56, 244) or
                    (151, 58, 282) or (151, 60, 283) or (151, 61, 309) or (151, 66, 318) or
                    (151, 98, 42) or (151, 99, 150) or (151, 101, 161) or (151, 103, 158) or
                    (151, 106, 129) or (151, 107, 12) or (151, 160, 319) or (151, 206, 364) or
                    (151, 208, 376) or (151, 209, 377) or (151, 221, 17) or (151, 231, 160) or
                    (151, 234, 189) or (151, 235, 190) or (151, 236, 191) => true,
                    (151, 404, 704) or (151, 407, 620) or (151, 410, 616) or
                    (151, 411, 623) or (151, 414, 629) => p.NativeType == 4 && p.Payload.Length == 4,
                    (151, 416, 631) or (100, 296, 621) => p.NativeType == 6 && p.Payload.Length == 4,
                    (100, 50, 29) or (100, 56, 243) or (100, 100, 35) or
                    (100, 157, 8) or (100, 158, 204) or (100, 222, 34) => true,
                    (152, 0, 75) or (152 or 155 or 156, 96, 44) or
                    (152 or 155 or 156, 223, 20) or (152 or 155 or 156, 231, 376) => true,
                    _ => false
                };
            }
        }

        internal static void ValidateDesktopGeometry(byte[] blob, byte[]? delta, int maximumNodes, CancellationToken cancellation) {
            var updated = ReadReport(blob, maximumNodes, cancellation);
            if (delta != null)
                updated = ReadAdditiveDelta(updated, delta, maximumNodes, cancellation)
                    ?? throw new InvalidDataException("The updated report overlay could not be decoded.");
            ReadDesktopReportSections(updated, new Dictionary<AccessSection, AccessDesignerNode>());
            ValidatePrintLayout(updated, AccessNativeReportSettings.Read(updated));
        }

        private static void WriteLabelBounds(byte[] stream, AccessDesignerNode label, int x, int y, int width, int height) {
            // The merged tree retains stream-relative offsets. In Jet only the
            // cached edges live in BlobDelta. In ACE they follow the base fields.
            var edges = new[] { x, y, x + width, y + height };
            for (int i = 0; i < edges.Length; i++) {
                var property = label.Properties.Single(p => p.NativeId == 282 + i);
                if (!KnownAddition(100, property))
                    throw new NotSupportedException("Unexpected cached label edge.");
                int offset = property.PayloadOffset;
                for (int b = 0; b < 4; b++) stream[offset + b] = (byte)((edges[i] >> (8 * b)) & 255);
            }
        }

        private static void RequireLabelBounds(AccessDesignerNode label, int x, int y, int width, int height) {
            // LayoutCachedWidth and LayoutCachedHeight hold right and bottom edges.
            var edges = new[] { x, y, x + width, y + height };
            int start = label.Properties.Count - edges.Length;
            for (int i = 0; i < edges.Length; i++) {
                var property = label.Properties[start + i];
                if (property.NativeId != 282 + i || !KnownAddition(100, property) ||
                    AccessNativeBinary.I32(new OfficeByteView(property.Payload.GetBytes()), 0) != edges[i])
                    throw new NotSupportedException("Cached desktop label bounds disagree with the control rectangle.");
            }
        }
    }
}
