using System.Text;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal sealed class LayoutState {
            internal readonly Dictionary<string, byte[]> Identities = new(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, AccessDesignerProperty[]> Events = new(StringComparer.OrdinalIgnoreCase);

            internal readonly HashSet<string> ImplicitImageStyles = new(StringComparer.OrdinalIgnoreCase);

            internal void Capture(string key, AccessDesignerNode node) {
                if (node.NativeKind == 103 && !node.Properties.Any(p => p.NativeId == 54))
                    ImplicitImageStyles.Add(key);
                Identities.Add(key, node.Properties.Single(p => p.NativeCode == 376).Payload.GetBytes());
                var events = node.Properties.Where(p => AccessNativeDesigner.IsEventCode(p.NativeCode)).ToArray();
                if (events.Length != 0) Events.Add(key, events);
            }

            internal void Remove(string name) {
                string key = "control:" + name;
                if (Events.ContainsKey(key))
                    throw new NotSupportedException($"Clear the event bindings on '{name}' before removing it.");
                Identities.Remove(key);
                ImplicitImageStyles.Remove(key);
            }
        }

        // TypeInfo lists controls in insertion order. The designer blob groups them by section.
        // Recover that order and the native GUIDs before verifying the complete pair of streams.
        internal static LayoutState RestoreIdentities(AccessDesignerNode root, AccessDesign layout, byte[] types) {
            NotSupportedException Unsupported() => new NotSupportedException("Unrecognized designer control index.");
            if (types.Length < 48 || U32(types, 0) != 0xaccdeaf7u) throw Unsupported();
            var state = new LayoutState();
            state.Capture("$root", root);
            state.Identities.Add("$types", types.Skip(16).Take(16).ToArray());
            foreach (var section in root.Children.Where(n => n.NativeKind != 159)) {
                state.Capture("section:" + section.Name, section);
                foreach (var control in section.Children) state.Capture("control:" + control.Name, control);
            }
            var order = new Dictionary<string, int>(StringComparer.Ordinal);
            int offset = 32; // Native header including the TypeInfo identity.
            int leadingSections = layout.FormHeaderHeight == 0 && layout.ReportHeaderHeight == 0 ? 1 : 3;
            for (int i = 0; i < leadingSections + layout.Controls.Count; i++) {
                if (offset > types.Length - 10) throw Unsupported();
                int start = offset + 8;
                int end = Array.IndexOf(types, (byte)0, start, Math.Min(65, types.Length - start));
                if (end <= start || end >= types.Length - 1) throw Unsupported();
                offset = end + 2;
                if (i < leadingSections) continue; // Section identities are checked by the full stream comparison.
                string name = Encoding.ASCII.GetString(types, start, end - start);
                if (order.ContainsKey(name)) throw Unsupported();
                order.Add(name, i - leadingSections);
            }
            if (layout.Controls.Any(c => !order.ContainsKey(c.Name))) throw Unsupported();
            layout.Controls.Sort((x, y) => order[x.Name].CompareTo(order[y.Name]));
            return state;
        }
    }
}
