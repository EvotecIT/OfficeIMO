using System.Text;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // TypeInfo lists controls in insertion order. The designer blob groups them by section.
        // Recover that order and the native GUIDs before verifying the complete pair of streams.
        internal static Dictionary<string, byte[]> RestoreIdentities(AccessDesignerNode root, AccessDesign layout, byte[] types) {
            NotSupportedException Unsupported() => new NotSupportedException("Unrecognized designer control index.");
            if (types.Length < 48 || U32(types, 0) != 0xaccdeaf7u) throw Unsupported();
            byte[] Identity(AccessDesignerNode node) => node.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes();
            var ids = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase) {
                ["$root"] = Identity(root),
                ["$types"] = types.Skip(16).Take(16).ToArray()
            };
            foreach (var section in root.Children.Where(n => n.NativeKind != 159)) {
                ids.Add("section:" + section.Name, Identity(section));
                foreach (var control in section.Children) ids.Add("control:" + control.Name, Identity(control));
            }
            var order = new Dictionary<string, int>(StringComparer.Ordinal);
            int offset = 48; // fixed prefix and Detail entry
            for (int i = 0; i < layout.Controls.Count; i++) {
                if (offset > types.Length - 10) throw Unsupported();
                int start = offset + 8;
                int end = Array.IndexOf(types, (byte)0, start, Math.Min(65, types.Length - start));
                if (end <= start || end >= types.Length - 1) throw Unsupported();
                string name = Encoding.ASCII.GetString(types, start, end - start);
                if (order.ContainsKey(name)) throw Unsupported();
                order.Add(name, i);
                offset = end + 2;
            }
            if (layout.Controls.Any(c => !order.ContainsKey(c.Name))) throw Unsupported();
            layout.Controls.Sort((x, y) => order[x.Name].CompareTo(order[y.Name]));
            return ids;
        }
    }
}
