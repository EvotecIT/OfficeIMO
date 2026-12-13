namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // Access 16 can persist extra properties in a parallel version-21 tree
        // beside a compact version-19 layout. No insertions, moves or overrides.
        internal static AccessDesignerNode? ReadAdditiveDelta(AccessDesignerNode root, byte[] bytes,
            int maximumNodes, CancellationToken cancellation) =>
            ReadAdditiveDelta(root, bytes, maximumNodes, cancellation, out _);

        internal static AccessDesignerNode? ReadAdditiveDelta(AccessDesignerNode root, byte[] bytes,
            int maximumNodes, CancellationToken cancellation, out AccessDesignerFeatures unresolved) {
            unresolved = AccessDesignerFeatures.None;
            if (!root.ExtendedCompact || root.IncludesDelta || IsCompact(bytes)) return null;
            var delta = Read(bytes, maximumNodes, cancellation);
            if (delta == null) return null;
            int remaining = maximumNodes;
            var combined = Combine(root, delta);
            // Retain only feature flags when the two valid trees cannot be merged.
            // Never expose either tree as the effective layout in that case.
            if (combined == null && root.NativeKind == delta.NativeKind)
                unresolved = InspectFeatures(delta, cancellation);
            return combined;

            AccessDesignerNode? Combine(AccessDesignerNode original, AccessDesignerNode additions) {
                cancellation.ThrowIfCancellationRequested();
                if (original.NativeKind != additions.NativeKind || original.Children.Count != additions.Children.Count ||
                    original.Properties.Count + additions.Properties.Count + 2L > remaining) return null;
                remaining -= original.Properties.Count + additions.Properties.Count + 2;
                uint previous = 255;
                foreach (var property in additions.Properties) {
                    if (property.NativeId <= previous || !KnownAddition(original.NativeKind, property)) return null;
                    previous = property.NativeId;
                }
                var children = new AccessDesignerNode[original.Children.Count];
                for (int i = 0; i < children.Length; i++) {
                    var child = Combine(original.Children[i], additions.Children[i]);
                    if (child == null) return null;
                    children[i] = child;
                }
                return new AccessDesignerNode(original.NativeKind,
                    original.Properties.Concat(additions.Properties).ToArray(), children, includesDelta: true);
            }
        }

        private static bool KnownAddition(ushort kind, AccessDesignerProperty property) {
            int length = property.Payload.Length;
            return (kind, property.NativeId, property.NativeCode, property.NativeType, property.NativeDefaultWidth) switch {
                (150 or 151, 305, 452, 1, 1) or (150, 392, 560, 1, 1) or (151, 393, 561, 1, 1)
                    or (150 or 151, 394, 562, 2, 1) or (150 or 151, 403, 593, 1, 1)
                    or (152 or 155 or 156, 256, 476, 1, 1) => length == 1,
                (150 or 151, 391, 581, 4, 4) or (150 or 151, 397, 573, 4, 4)
                    or (150 or 151, 400, 583, 4, 4) or (152, 267, 572, 4, 4)
                    or (152 or 155 or 156, 268, 629, 4, 0) or (152 or 155 or 156, 270, 631, 6, 0)
                    or (152 or 155 or 156, 271, 617, 4, 0) => length == 4,
                (100, 268, 463, 4, 4) or (100, 291, 616, 4, 0) or (100, 292, 617, 4, 0)
                    or (100, 295, 620, 4, 0) or (100, 298, 623, 4, 0) or (100, 299, 624, 6, 0)
                    or (100, 305, 626, 4, 0) or (100, 307, 628, 6, 0)
                    or (100, 282, 587, 3, 4) or (100, 283, 588, 3, 4)
                    or (100, 284, 589, 3, 4) or (100, 285, 590, 3, 4) => length == 4,
                // Opaque printer records remain uninterpreted.
                (151, 419, 679, 11, 0) or (151, 420, 680, 11, 0) => length > 0,
                _ => false
            };
        }
    }
}
