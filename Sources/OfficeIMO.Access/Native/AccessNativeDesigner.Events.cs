using OfficeIMO.Core.Internal;
using System.Text;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        internal static bool IsEventCode(ushort code) => code is 77 or 86 or 126;

        // Access binds by the per-control property identity, not just the shared
        // event code. A label's Click identity means RowSource on a combo box.
        internal static uint PropertyId(ushort kind, ushort code) => (kind, code) switch {
            (150, 17) or (151, 17) or (100, 17) or (104, 17) or (109, 27) => 221U,
            (150, 77) or (151, 77) => 227U,
            (100 or 104, 126) => 223U, (106, 126) => 239U, (109, 126) => 242U, (111, 126) => 243U,
            (106, 86) => 226U, (109, 86) => 227U, (111, 86) => 229U,
            _ => throw new NotSupportedException("This control/event combination is outside the qualified form/report, label, command-button, check-box, text-box and combo-box layouts.")
        };

        /// <summary>Changes one qualified expanded-designer text record, copying all other records and terminators exactly.</summary>
        internal static byte[] ReplaceString(byte[] bytes, string? controlName, ushort code, string? expression,
            int maximumNodes, int maximumBytes, CancellationToken cancellation, byte[]? clickMacro = null) {
            AccessDesignerNode root = Read(bytes, maximumNodes, cancellation)
                ?? throw new NotSupportedException("Designer editing requires a qualified compact or expanded designer.");
            AccessDesignerNode[] targets = controlName == null ? new[] { root }
                : root.DescendantsAndSelf().Where(x => string.Equals(x.Name, controlName, StringComparison.OrdinalIgnoreCase)).ToArray();
            if (targets.Length != 1) throw new ArgumentException("The designer control name is missing or ambiguous.", nameof(controlName));
            AccessDesignerNode target = targets[0];
            uint id = PropertyId(target.NativeKind, code);
            AccessDesignerProperty[] existing = target.Properties.Where(x => x.NativeCode == code).ToArray();
            if (code is 17 or 27 && (existing.Length != 1 || existing[0].Value is not string))
                throw new NotSupportedException("This operation requires an existing explicit text property.");
            if (existing.Length > 1 || existing.Any(x => x.NativeId != id || x.NativeType != 12 || x.NativeDefaultWidth != 4))
                throw new NotSupportedException("The text property is outside its qualified native record layout.");
            if (code == 27 && target.ControlSource is string source && source.TrimStart().StartsWith("=", StringComparison.Ordinal)) {
                try {
                    AccessExpression.Parse(source);
                } catch (Exception ex) when (ex is NotSupportedException or FormatException or ArgumentException) {
                    throw new NotSupportedException("The existing text box expression is outside the editable profile.", ex);
                }
            }
            AccessDesignerProperty[] macro = target.Properties.Where(x => x.NativeCode == 491).ToArray();
            bool embedded = existing.Any(p => string.Equals(p.Value as string, "[Embedded Macro]", StringComparison.OrdinalIgnoreCase));
            if (code == 126 && (embedded || macro.Length != 0) &&
                (!embedded || target.NativeKind != 100 || macro.Length != 1 || macro[0].NativeId != 275 ||
                 macro[0].NativeType != 17 || macro[0].NativeDefaultWidth != 4 ||
                 AccessNativeActionMacro.Read(macro[0].Payload.GetBytes()) == null))
                throw new NotSupportedException("The associated Click macro is outside its qualified carrier layout.");
            if (clickMacro != null && (IsCompact(bytes) || target.NativeKind != 100 || code != 126 ||
                target.Properties.Any(x => x.NativeId == 275 && x.NativeCode != 491)))
                throw new NotSupportedException("Choose an expanded label without unrecognized embedded actions.");
            if (code is 77 or 86 && embedded)
                throw new NotSupportedException("The associated embedded event macro has no qualified replacement carrier.");
            byte[]? payload = string.IsNullOrEmpty(expression) ? null : new UnicodeEncoding(false, false, true).GetBytes(expression);
            if (IsCompact(bytes)) return ReplaceCompactProperty(bytes, target, id, payload, maximumBytes);
            using OfficeBoundedMemoryStream output = new OfficeBoundedMemoryStream(maximumBytes);
            using BinaryWriter writer = new BinaryWriter(output, Encoding.Unicode, true);
            output.Write(bytes, 0, 8); int offset = 8, count = 0;
            void Property(uint nativeId) {
                if (payload == null) return;
                writer.Write(nativeId); writer.Write(code); writer.Write(12U); writer.Write(4U);
                writer.Write((uint)payload.Length); writer.Write(payload);
            }
            void Node(AccessDesignerNode node) {
                cancellation.ThrowIfCancellationRequested(); count++;
                output.Write(bytes, offset, 2); offset += 2; bool changed = false;
                while (offset < bytes.Length) {
                    cancellation.ThrowIfCancellationRequested(); int start = offset;
                    uint record = U32(bytes, offset); offset += 4;
                    if (record >= 253 && record <= 255) {
                        if (ReferenceEquals(node, target) && !changed && payload != null) { Property(id); count++; }
                        if (ReferenceEquals(node, target) && clickMacro != null) {
                            writer.Write(275U);
                            writer.Write((ushort)491);
                            writer.Write(17U);
                            writer.Write(4U);
                            writer.Write((uint)clickMacro.Length);
                            writer.Write(clickMacro);
                            if (macro.Length == 0) count++;
                        }
                        output.Write(bytes, start, 4);
                        if (record == 254) Node(node.Children[0]);
                        if (record == 255) {
                            output.Write(bytes, offset, 2); int children = U16(bytes, offset); offset += 2;
                            for (int index = 0; index < children; index++) Node(node.Children[index]);
                        }
                        return;
                    }
                    ushort propertyCode = U16(bytes, offset); uint size = U32(bytes, offset + 10); offset += checked(14 + (int)size); count++;
                    if (ReferenceEquals(node, target) && propertyCode == code) { Property(record); changed = true; }
                    else if (ReferenceEquals(node, target) && code == 126 && propertyCode == 491) {
                        // Access prefers this active carrier over the text binding. Replacing
                        // Click explicitly replaces its qualified label macro.
                    }
                    else output.Write(bytes, start, offset - start);
                }
                throw new NotSupportedException("Designer editing requires explicit native designer terminators.");
            }
            Node(root);
            if (count > maximumNodes || offset != bytes.Length) throw new InvalidDataException("The edited designer exceeds its record boundary or limit.");
            writer.Flush(); return output.ToArray();
        }
    }
}
