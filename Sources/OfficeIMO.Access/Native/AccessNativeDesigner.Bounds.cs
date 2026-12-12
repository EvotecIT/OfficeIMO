namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static byte[] SetControlBounds(byte[] bytes, string controlName, int left, int top, int width, int height,
            int maximumNodes, CancellationToken cancellation) {
            if (string.IsNullOrWhiteSpace(controlName)) throw new ArgumentException("Supply a control name.", nameof(controlName));
            var root = Read(bytes, maximumNodes, cancellation);
            if (root?.NativeKind is not (150 or 151) || root.Width is not int sectionWidth || sectionWidth is < 1 or > 31680)
                throw new NotSupportedException("The designer requires an explicit width.");
            var matches = root.Children.Where(s => s.NativeKind is 152 or 153 or 154 or 155 or 156 or 157 or 158)
                .SelectMany(section => section.Children.Select(control => (section, control)))
                .Where(x => string.Equals(x.control.Name, controlName, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new ArgumentException("Choose a unique control in an editable section.", nameof(controlName));
            var (owner, target) = matches[0];
            RequireSimpleControl(target);
            if (owner.Height is not int sectionHeight || sectionHeight is < 1 or > 31680)
                throw new NotSupportedException("The section requires an explicit height.");
            AccessDesign.ValidateBounds(sectionWidth, sectionHeight, left, top, width, height);

            // Reuse the validated offsets from this exact payload. No unrelated record is re-encoded.
            var result = (byte[])bytes.Clone();
            Set(result, target, 96, 54, left);
            Set(result, target, 97, 141, top);
            Set(result, target, 98, 150, width);
            Set(result, target, 99, 44, height);
            return result;
        }

        internal static byte[] Resize(byte[] bytes, AccessSection? section, int size, int maximumNodes, CancellationToken cancellation) {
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
            if (root?.NativeKind is not (150 or 151) || (root.NativeKind == 150 && root.FormView == null) ||
                root.Properties.Any(p => p.NativeCode is not (150 or 376 or 156 or 17) && !IsEventCode(p.NativeCode) &&
                    !(root.NativeKind == 150 && p.NativeCode == 147)))
                throw new NotSupportedException("Resizing requires a simple form or report.");
            var kinds = root.Children.Select(n => n.NativeKind).ToArray();
            int index = 0;
            bool Take(ushort expected) {
                if (index >= kinds.Length || kinds[index] != expected) return false;
                index++;
                return true;
            }
            bool grouped = root.NativeKind == 151 && root.Children.FirstOrDefault()?.GroupSource != null && Take(159);
            if (root.NativeKind == 151 && root.Children.ElementAtOrDefault(index)?.OrderSource != null) {
                if (root.Children[index].Children.Count != 0)
                    throw new NotSupportedException("A sort level cannot contain child controls.");
                index++;
            }
            if (section is AccessSection.ReportHeader or AccessSection.ReportFooter && root.NativeKind != 151 ||
                section is AccessSection.FormHeader or AccessSection.FormFooter && root.NativeKind != 150)
                throw new ArgumentException("Choose a section belonging to this designer.", nameof(section));
            bool outerSections = Take(153);
            bool pages = root.NativeKind == 151 && Take(155);
            bool footer = grouped && root.Children[0].Properties.Any(p => p.NativeCode == 176);
            if ((grouped && !Take(157)) || !Take(152) || (footer && !Take(158)) ||
                (pages && !Take(156)) || (outerSections && !Take(154)) || index != kinds.Length)
                throw new NotSupportedException("The section layout is unsupported.");
            if (section.HasValue && !kinds.Contains((ushort)kind))
                throw new ArgumentException("The designer has no such section.", nameof(section));

            var target = section.HasValue ? root.Children.Single(n => n.NativeKind == kind) : root;
            foreach (var owner in root.Children.Where(n => n.NativeKind != 159 && (!section.HasValue || n == target))) {
                if (owner.Properties.Any(p => p.NativeCode is not (75 or 44 or 20 or 376)))
                    throw new NotSupportedException("The section has unsupported layout properties.");
                foreach (var control in owner.Children) {
                    cancellation.ThrowIfCancellationRequested();
                    RequireSimpleControl(control);
                    int start = section.HasValue ? Coordinate(control, 97, 141) : Coordinate(control, 96, 54);
                    int extent = section.HasValue ? Coordinate(control, 99, 44) : Coordinate(control, 98, 150);
                    if (start < 0 || extent <= 0 || start + extent > size)
                        throw new ArgumentOutOfRangeException(section.HasValue ? "height" : "width", "The requested size would clip a control.");
                }
            }
            var result = (byte[])bytes.Clone();
            if (section.HasValue) Set(result, target, 96, 44, size);
            else Set(result, target, 99, 150, size);
            return result;
        }

        private static void RequireSimpleControl(AccessDesignerNode control) {
            if (control.NativeKind is not (100 or 104 or 106 or 109) || control.Children.Count != 0 ||
                control.Properties.Any(p => p.NativeCode is not (54 or 141 or 150 or 44 or 20 or 17 or 27 or 376) && !IsEventCode(p.NativeCode)))
                throw new NotSupportedException("Only simple controls with explicit geometry can be resized.");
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
