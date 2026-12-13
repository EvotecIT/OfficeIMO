namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static byte[] SetControlBounds(byte[] bytes, string controlName, int left, int top, int width, int height,
            int maximumNodes, CancellationToken cancellation, AccessNativeDatabase.CompactEdit edit, byte[]? delta, AccessFormatProfile profile) {
            bool desktopLabel = edit == AccessNativeDatabase.CompactEdit.DesktopReportGeometry;
            bool expanded = edit == AccessNativeDatabase.CompactEdit.ExpandedReportGeometry;
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a control name.", nameof(controlName));
            var root = Read(bytes, maximumNodes, cancellation);
            if (root?.NativeKind is not (150 or 151) || root.WidthTwips is not int sectionWidth || sectionWidth is < 1 or > 31680)
                throw new NotSupportedException("The designer requires an explicit width.");
            if (delta != null)
                root = ReadAdditiveDelta(root, delta, maximumNodes, cancellation)
                    ?? throw new NotSupportedException("The report overlay cannot be resolved.");
            var matches = GeometrySections(root).Where(s => s.NativeKind is 152 or 153 or 154 or 155 or 156 or 157 or 158)
                .SelectMany(section => section.Children.Select(control => (section, control)))
                .Where(x => string.Equals(x.control.Name, controlName, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new ArgumentException("Choose a unique control in an editable section.", nameof(controlName));
            var (owner, target) = matches[0];
            bool hasTabs = ValidateGeometryTabs(root, owner);
            uint first = desktopLabel || expanded ? 96U : GeometryId(target, root.ExtendedCompact, hasTabs, profile);
            if (owner.HeightTwips is not int sectionHeight || sectionHeight is < 1 or > 31680)
                throw new NotSupportedException("The section requires an explicit height.");
            AccessDesign.ValidateBounds(sectionWidth, sectionHeight, left, top, width, height);
            if (target.NativeKind == 103 && (target.WidthTwips != width || target.HeightTwips != height))
                throw new ArgumentException("Keep the embedded image at its native size.", target.WidthTwips != width ? nameof(width) : nameof(height));

            if (IsCompact(bytes) || desktopLabel || expanded) {
                foreach (var other in owner.Children) {
                    if (other == target) continue;
                    uint id = desktopLabel || expanded ? 96U : GeometryId(other, root.ExtendedCompact, hasTabs, profile);
                    int x = Coordinate(other, id, 54), y = expanded ? other.LayoutTop : Coordinate(other, id + 1, 141);
                    int w = Coordinate(other, id + 2, 150), h = Coordinate(other, id + 3, 44);
                    AccessDesign.ValidateBounds(sectionWidth, sectionHeight, x, y, w, h);
                    if (x < left + width && left < x + w && y < top + height && top < y + h)
                        throw new NotSupportedException("A desktop control move cannot introduce overlapping controls.");
                }
            }

            // Reuse the validated offsets from this exact payload. No unrelated record is re-encoded.
            var result = (byte[])bytes.Clone();
            Set(result, target, first, 54, left);
            if (!expanded || target.TopTwips.HasValue) Set(result, target, first + 1, 141, top);
            Set(result, target, first + 2, 150, width);
            Set(result, target, first + 3, 44, height);
            if (expanded && target.NativeKind == 109 &&
                (target.TopTwips == null && top > 0 || target.TopTwips > 0 && top == 0))
                return ChangeDesktopTopRecord(result, target, top);
            if (desktopLabel) WriteLabelBounds(delta ?? result, target, left, top, width, height);
            return result;
        }

        internal static byte[] Resize(byte[] bytes, AccessSection? section, int size, int maximumNodes, CancellationToken cancellation, AccessNativeDatabase.CompactEdit edit, AccessFormatProfile profile) {
            if (size is < 1 or > 31680) throw new ArgumentOutOfRangeException(section.HasValue ? "height" : "width");
            int kind = section switch {
                null => 0,
                AccessSection.Detail => 152,
                AccessSection.FormHeader or AccessSection.ReportHeader => 153,
                AccessSection.FormFooter or AccessSection.ReportFooter => 154,
                AccessSection.GroupHeader => 157,
                AccessSection.GroupFooter => 158,
                AccessSection.PageHeader => 155,
                AccessSection.PageFooter => 156,
                _ => throw new ArgumentOutOfRangeException(nameof(section))
            };
            var root = Read(bytes, maximumNodes, cancellation);
            if (edit == AccessNativeDatabase.CompactEdit.EmptyFormSize)
                return ResizeEmptyDesktopForm(bytes, root, section, size);
            bool desktopReport = edit == AccessNativeDatabase.CompactEdit.DesktopReportGeometry;
            bool expanded = edit == AccessNativeDatabase.CompactEdit.ExpandedReportGeometry;
            if (root?.NativeKind is not (150 or 151) || (root.NativeKind == 150 && root.FormView == null) ||
                !desktopReport && !expanded && !root.ExtendedCompact && root.Properties.Any(p => p.NativeCode is not (150 or 376 or 156 or 17) &&
                    !(root.NativeKind == 151 && p.NativeCode == 189) && !IsEventCode(p.NativeCode) &&
                    !(root.NativeKind == 150 && p.NativeCode == 147)))
                throw new NotSupportedException("Resizing requires a simple form or report.");
            var sections = expanded ? root.Children.Skip(1).ToArray() :
                desktopReport ? DesktopSections(root) : GeometrySections(root);
            var kinds = sections.Select(n => n.NativeKind).ToArray();
            int index = 0;
            bool Take(ushort expected) {
                if (index >= kinds.Length || kinds[index] != expected) return false;
                index++;
                return true;
            }
            bool grouped = root.NativeKind == 151 && sections.FirstOrDefault()?.GroupSource != null && Take(159);
            if (root.NativeKind == 151 && sections.ElementAtOrDefault(index)?.OrderSource != null) {
                if (sections[index].Children.Count != 0)
                    throw new NotSupportedException("A sort level cannot contain child controls.");
                index++;
            }
            if (section is AccessSection.ReportHeader or AccessSection.ReportFooter && root.NativeKind != 151 ||
                section is AccessSection.FormHeader or AccessSection.FormFooter && root.NativeKind != 150)
                throw new ArgumentException("Choose a section belonging to this designer.", nameof(section));
            bool outerSections = Take(153);
            bool pages = root.NativeKind == 151 && Take(155);
            bool footer = grouped && sections[0].Properties.Any(p => p.NativeCode == 176);
            if ((grouped && !Take(157)) || !Take(152) || (footer && !Take(158)) ||
                (pages && !Take(156)) || (outerSections && !Take(154)) || index != kinds.Length)
                throw new NotSupportedException("The section layout is unsupported.");
            if (section.HasValue && !kinds.Contains((ushort)kind))
                throw new ArgumentException("The designer has no such section.", nameof(section));

            var target = section.HasValue ? sections.Single(n => n.NativeKind == kind) : root;
            foreach (var owner in sections.Where(n => n.NativeKind != 159 && (!section.HasValue || n == target))) {
                if (!desktopReport && owner.Properties.Any(p => p.NativeCode is not (75 or 44 or 20 or 376)))
                    throw new NotSupportedException("The section has unsupported layout properties.");
                bool hasTabs = ValidateGeometryTabs(root, owner);
                foreach (var control in owner.Children) {
                    cancellation.ThrowIfCancellationRequested();
                    uint first = desktopReport || expanded ? 96U : GeometryId(control, root.ExtendedCompact, hasTabs, profile);
                    int start = !section.HasValue ? Coordinate(control, first, 54) :
                        expanded ? control.LayoutTop : Coordinate(control, first + 1, 141);
                    int extent = section.HasValue ? Coordinate(control, first + 3, 44) : Coordinate(control, first + 2, 150);
                    if (start < 0 || extent <= 0 || start + extent > size)
                        throw new ArgumentOutOfRangeException(section.HasValue ? "height" : "width", "The requested size would clip a control.");
                }
            }
            var result = (byte[])bytes.Clone();
            if (section.HasValue) Set(result, target, 96, 44, size);
            else Set(result, target, 99, 150, size);
            return result;
        }

        // The Jet overlay is already validated as additive. Both dimensions must be
        // present in the base stream so its offsets never refer to overlay bytes.
        private static byte[] ResizeEmptyDesktopForm(byte[] bytes, AccessDesignerNode? root, AccessSection? section, int size) {
            if (root is not { NativeKind: 150, FormView: AccessFormView.Single, RecordSource: null, WidthTwips: > 0 } ||
                root.Children.Count != 1 || root.Children[0] is not { NativeKind: 152, Name: "Detail", HeightTwips: > 0 } detail ||
                detail.Children.Count != 0 || root.EventBindings.Count != 0 || detail.EventBindings.Count != 0)
                throw new NotSupportedException("Expected a single, empty desktop form without events.");
            bool known = root.ExtendedCompact
                ? MatchesDesktopProperties(root, (20,314), (28,373), (48,147), (61,309), (66,318), (98,42), (99,150),
                    (101,161), (106,129), (107,12), (160,319), (206,364), (208,376), (209,377), (221,17), (231,160)) &&
                  MatchesDesktopProperties(detail, (96,44), (223,20), (231,376))
                : MatchesDesktopProperties(root, (20,314), (28,373), (48,147), (56,244), (61,309), (66,318), (98,42),
                    (99,150), (101,161), (106,129), (107,12), (160,319), (206,364), (208,376), (209,377), (221,17),
                    (231,160), (305,452), (392,560), (394,562), (397,573), (400,583), (403,593), (404,704), (407,620),
                    (410,616), (411,623), (414,629), (416,631)) &&
                  MatchesDesktopProperties(detail, (96,44), (223,20), (231,376), (256,476), (267,572), (268,629), (270,631), (271,617));
            if (!known) throw new NotSupportedException("Unrecognized desktop form properties.");
            if (section.HasValue && section != AccessSection.Detail)
                throw new ArgumentException("The form only has a Detail section.", nameof(section));
            var changed = (byte[])bytes.Clone();
            if (section.HasValue) Set(changed, detail, 96, 44, size);
            else Set(changed, root, 99, 150, size);
            return changed;
        }

        private static IReadOnlyList<AccessDesignerNode> GeometrySections(AccessDesignerNode root) =>
            root.ExtendedCompact ? DesktopSections(root) : root.Children;

        private static IReadOnlyList<AccessDesignerNode> DesktopSections(AccessDesignerNode root) {
            // Desktop layouts place unnamed control templates before the actual sections.
            ushort[] expected = root.NativeKind == 150 ? new ushort[] { 100, 109, 111, 152 } : new ushort[] { 100, 155, 152, 156 };
            int defaults = root.NativeKind == 150 ? 3 : 1;
            if (!root.Children.Select(n => n.NativeKind).SequenceEqual(expected) ||
                root.Children.Take(defaults).Any(n => n.Name != null || n.Children.Count != 0))
                throw new NotSupportedException("Unqualified desktop control defaults or section order.");
            return root.Children.Skip(defaults).ToArray();
        }

        // An explicit TabIndex is valid only as part of a complete form section order.
        // Leave sections with implicit order and desktop control templates on their own paths.
        private static bool ValidateGeometryTabs(AccessDesignerNode root, AccessDesignerNode section) {
            if (root.NativeKind != 150 || root.ExtendedCompact ||
                !section.Children.Any(c => c.Properties.Any(p => p.NativeCode == 261))) return false;
            OrderedInputs(section, desktop: false);
            return true;
        }

        // Left, Top, Width and Height occupy four consecutive native IDs.
        private static uint GeometryId(AccessDesignerNode control, bool extendedCompact, bool hasTabs = false, AccessFormatProfile? profile = null) {
            if (extendedCompact) {
                if (control.Children.Count != 0 || string.IsNullOrEmpty(control.Name) ||
                    control.NativeKind is not (100 or 109 or 111) ||
                    control.Properties.Any(p => p.NativeCode is not (54 or 141 or 150 or 44 or 20 or 17 or 27 or 376 or
                        159 or 379 or 261 or 346 or 93 or 91) && !IsEventCode(p.NativeCode)))
                    throw new NotSupportedException("Unsupported compact control layout.");
                return control.NativeKind == 111 ? 99U : 96U;
            }
            if (control.NativeKind == 103 && profile == AccessFormatProfile.Ace12) {
                AccessDesignReader.RequireBitmap(control);
                return 96;
            }
            if (control.NativeKind == 111 && control.Children.Count == 0) {
                ValidateComboProperties(control);
                return 99;
            }
            if (control.NativeKind is not (100 or 104 or 106 or 109) || control.Children.Count != 0 ||
                control.Properties.Any(p => p.NativeCode is not (54 or 141 or 150 or 44 or 20 or 17 or 27 or 376) &&
                    !(hasTabs && p.NativeCode == 261) && !IsEventCode(p.NativeCode)))
                throw new NotSupportedException("Only simple controls with explicit geometry can be resized.");
            return 96;
        }

        private static AccessDesignerProperty Dimension(AccessDesignerNode target, uint id, ushort code) {
            var entries = target.Properties.Where(p => p.NativeCode == code || p.NativeId == id).ToArray();
            if (entries.Length != 1 || entries[0].NativeId != id || entries[0].NativeCode != code ||
                entries[0].NativeType != 3 || entries[0].Value is not short)
                throw new NotSupportedException("Geometry edits require explicit Int16 dimensions.");
            return entries[0];
        }

        private static int Coordinate(AccessDesignerNode target, uint id, ushort code) =>
            (short)Dimension(target, id, code).Value!;

        private static void Set(byte[] result, AccessDesignerNode target, uint id, ushort code, int value) {
            int offset = Dimension(target, id, code).PayloadOffset;
            result[offset] = (byte)(value & 255);
            result[offset + 1] = (byte)(value >> 8);
        }
    }
}
