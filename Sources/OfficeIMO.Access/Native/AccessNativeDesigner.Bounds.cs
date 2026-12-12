namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static byte[] SetControlBounds(byte[] bytes, string name, int left, int top, int width, int height,
            int maximumNodes, CancellationToken cancellation) {
            var root = Read(bytes, maximumNodes, cancellation);
            if (root?.NativeKind is not (150 or 151) || root.Width is not int sectionWidth || sectionWidth is < 1 or > 31680)
                throw new NotSupportedException("The designer requires an explicit width.");
            var matches = root.Children.Where(s => s.NativeKind is 152 or 157)
                .SelectMany(section => section.Children.Select(control => (section, control)))
                .Where(x => string.Equals(x.control.Name, name, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (matches.Length != 1) throw new ArgumentException("Choose a unique control in Detail or a group header.", nameof(name));
            var (owner, target) = matches[0];
            if (owner.Height is not int sectionHeight || sectionHeight is < 1 or > 31680 ||
                target.NativeKind is not (100 or 104 or 109) || target.Children.Count != 0 ||
                target.Properties.Any(p => p.NativeCode is not (54 or 141 or 150 or 44 or 20 or 17 or 27 or 376 or 126 or 86)))
                throw new NotSupportedException("Only simple controls with explicit geometry can be repositioned.");
            AccessDesign.ValidateBounds(sectionWidth, sectionHeight, left, top, width, height);

            // Reuse the validated offsets from this exact payload. No unrelated record is re-encoded.
            var result = (byte[])bytes.Clone();
            void Set(uint id, ushort code, int value) {
                var entries = target.Properties.Where(p => p.NativeCode == code || p.NativeId == id).ToArray();
                if (entries.Length != 1 || entries[0].NativeId != id || entries[0].NativeCode != code ||
                    entries[0].NativeType != 3 || entries[0].Value is not short)
                    throw new NotSupportedException("Control bounds require four explicit Int16 properties.");
                int offset = entries[0].PayloadOffset;
                result[offset] = (byte)(value & 255);
                result[offset + 1] = (byte)(value >> 8);
            }
            Set(96, 54, left);
            Set(97, 141, top);
            Set(98, 150, width);
            Set(99, 44, height);
            return result;
        }
    }
}
