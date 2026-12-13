namespace OfficeIMO.Access {
    [Flags]
    internal enum AccessDesignerFeatures {
        None = 0,
        Attachment = 1,
        EmptyCell = 2,
        WebBrowser = 4,
        Navigation = 8,
        ModernChart = 16,
        EdgeBrowser = 32,
        SplitForm = 64,
        Theme = 128,
        AutoHeight = 256,
        AlternateColor = 512
    }

    internal static partial class AccessNativeDesigner {
        // Inventory persisted records only. A control identifier does not establish
        // a decodable control payload, a working renderer or a target mapping.
        internal static AccessDesignerFeatures InspectFeatures(AccessDesignerNode root, CancellationToken token) {
            var features = AccessDesignerFeatures.None;
            Visit(root, false);
            return features;

            void Visit(AccessDesignerNode node, bool inSection) {
                token.ThrowIfCancellationRequested();
                bool section = node.NativeKind is >= 152 and <= 158;
                // Unnamed control defaults precede the sections in desktop layouts.
                if (inSection && node.NativeKind is >= 126 and <= 134 && !string.IsNullOrEmpty(node.Name)) {
                    features |= node.NativeKind switch {
                        126 => AccessDesignerFeatures.Attachment,
                        127 => AccessDesignerFeatures.EmptyCell,
                        128 => AccessDesignerFeatures.WebBrowser,
                        129 or 130 => AccessDesignerFeatures.Navigation,
                        133 => AccessDesignerFeatures.ModernChart,
                        134 => AccessDesignerFeatures.EdgeBrowser,
                        _ => AccessDesignerFeatures.None
                    };
                }
                foreach (var p in node.Properties) {
                    token.ThrowIfCancellationRequested();
                    if (node == root && node.NativeKind == 150 &&
                        p is { NativeId: 48, NativeCode: 147, NativeType: 2, NativeDefaultWidth: 1, Value: (byte)5 })
                        features |= AccessDesignerFeatures.SplitForm;
                    if (section && p is { NativeId: 256, NativeCode: 476, NativeType: 1, NativeDefaultWidth: 1, Value: true })
                        features |= AccessDesignerFeatures.AutoHeight;
                    if (section && p is { NativeId: 267, NativeCode: 572, NativeType: 4, NativeDefaultWidth: 4, Value: int })
                        features |= AccessDesignerFeatures.AlternateColor;
                    if (p.NativeType == 4 && p.NativeDefaultWidth == 0 && p.Value is int &&
                        (node.NativeKind, p.NativeId, p.NativeCode) is
                            (150 or 151, 410, 616) or (150 or 151, 407, 620) or (150 or 151, 411, 623) or
                            (150 or 151, 414, 629) or (152 or 155 or 156, 268, 629) or (152 or 155 or 156, 271, 617) or
                            (100, 291, 616) or (100, 292, 617) or (100, 295, 620) or (100, 298, 623) or (100, 305, 626))
                        features |= AccessDesignerFeatures.Theme;
                }
                foreach (var child in node.Children) Visit(child, inSection || section);
            }
        }
    }
}
