using OfficeIMO.Core.Internal;
using System.Text;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static partial class AccessNativeDesigner {
        // A property identity is local to the designer kind. The same number can
        // designate Click on a label and RowSource on a combo box. A class, because NativeAOT on Arm64 loops over a
        // static table of structs of this size through an address it never relocates, which ends the process.
        private sealed class EventProperty {
            internal EventProperty(AccessEventKind kind, ushort code, uint form = 0, uint report = 0,
                uint label = 0, uint button = 0, uint checkBox = 0, uint textBox = 0, uint comboBox = 0) {
                Event = kind;
                Code = code;
                _form = form;
                _report = report;
                _label = label;
                _button = button;
                _checkBox = checkBox;
                _textBox = textBox;
                _comboBox = comboBox;
            }

            private readonly uint _form, _report, _label, _button, _checkBox, _textBox, _comboBox;
            internal AccessEventKind Event { get; }
            internal ushort Code { get; }
            internal bool HasHost => _form != 0 || _report != 0;
            internal bool HasControl => _label != 0 || _button != 0 || _checkBox != 0 || _textBox != 0 || _comboBox != 0;
            internal uint Id(ushort kind) => kind switch {
                150 => _form, 151 => _report, 100 => _label, 104 => _button,
                106 => _checkBox, 109 => _textBox, 111 => _comboBox, _ => 0
            };
        }

        private static readonly EventProperty[] Bindings = {
            new(AccessEventKind.Click, 126, label: 223, button: 223, checkBox: 239, textBox: 242, comboBox: 243),
            new(AccessEventKind.Open, 77, form: 227, report: 227),
            new(AccessEventKind.AfterUpdate, 86, form: 226, checkBox: 226, textBox: 227, comboBox: 229),
            new(AccessEventKind.Load, 127, form: 251, report: 251),
            new(AccessEventKind.Close, 78, form: 228, report: 228),
            new(AccessEventKind.Current, 87, form: 222, report: 222),
            new(AccessEventKind.Activate, 112, form: 244, report: 244),
            new(AccessEventKind.Deactivate, 113, form: 245, report: 245),
            new(AccessEventKind.BeforeUpdate, 85, form: 225, checkBox: 225, textBox: 226),
            new(AccessEventKind.DoubleClick, 224, label: 224, button: 226, checkBox: 229, textBox: 230),
            new(AccessEventKind.Enter, 222, button: 224, checkBox: 227, textBox: 228),
            new(AccessEventKind.Exit, 223, button: 225, checkBox: 228, textBox: 229),
            new(AccessEventKind.GotFocus, 115, button: 235, checkBox: 237, textBox: 240),
            new(AccessEventKind.LostFocus, 116, button: 236, checkBox: 238, textBox: 241),
            new(AccessEventKind.Change, 114, textBox: 243),
            new(AccessEventKind.KeyDown, 104, form: 237, report: 237, button: 229, checkBox: 231, textBox: 234),
            new(AccessEventKind.KeyUp, 105, form: 238, report: 238, button: 230, checkBox: 232, textBox: 235),
            new(AccessEventKind.KeyPress, 106, form: 239, report: 239, button: 231, checkBox: 233, textBox: 236),
            new(AccessEventKind.MouseDown, 107, form: 240, report: 240, label: 225, button: 232, checkBox: 234, textBox: 237),
            new(AccessEventKind.MouseUp, 108, form: 241, report: 241, label: 226, button: 233, checkBox: 235, textBox: 238),
            new(AccessEventKind.MouseMove, 109, form: 242, report: 242, label: 227, button: 234, checkBox: 236, textBox: 239),
            new(AccessEventKind.Resize, 117, form: 248, report: 248),
            new(AccessEventKind.Error, 119, form: 252, report: 252),
            new(AccessEventKind.BeforeInsert, 122, form: 223),
            new(AccessEventKind.Delete, 79, form: 224),
            new(AccessEventKind.Unload, 128, form: 189, report: 189),
            new(AccessEventKind.AfterInsert, 123, form: 190),
            new(AccessEventKind.Filter, 333, form: 201, report: 201),
            new(AccessEventKind.ApplyFilter, 334, form: 202, report: 202),
            new(AccessEventKind.Dirty, 375, form: 207, textBox: 256),
            new(AccessEventKind.Undo, 404, form: 256, textBox: 257),
            new(AccessEventKind.NoData, 121, report: 194),
            new(AccessEventKind.Page, 83, report: 198)
        };

        // Access names the class-level receiver Form or Report, independently of
        // the object name. Only these exact event declarations are qualified.
        internal static string LayoutProcedure(AccessDesignerNode node, ushort code) {
            var binding = Bindings.Single(b => b.Code == code);
            if (binding.Id(node.NativeKind) == 0) throw new NotSupportedException("Invalid event target.");
            string receiver = node.NativeKind switch {
                150 => "Form",
                151 => "Report",
                _ => node.Name ?? throw new NotSupportedException("An event control must have a name.")
            };
            if (node.NativeKind is not (150 or 151) && (receiver.Length == 0 || !char.IsLetter(receiver[0]) ||
                receiver.Equals("Form", StringComparison.OrdinalIgnoreCase) || receiver.Equals("Report", StringComparison.OrdinalIgnoreCase)))
                throw new NotSupportedException("Use an unambiguous control name for an event procedure.");
            string signature = binding.Event switch {
                AccessEventKind.Click or AccessEventKind.Load or AccessEventKind.Close or AccessEventKind.Current
                    or AccessEventKind.AfterUpdate or AccessEventKind.Change or AccessEventKind.Activate
                    or AccessEventKind.Deactivate or AccessEventKind.Resize or AccessEventKind.AfterInsert
                    or AccessEventKind.Enter or AccessEventKind.GotFocus or AccessEventKind.LostFocus
                    or AccessEventKind.Page => binding.Event + "()",
                AccessEventKind.Open or AccessEventKind.BeforeUpdate or AccessEventKind.BeforeInsert
                    or AccessEventKind.Delete or AccessEventKind.Unload or AccessEventKind.Exit
                    or AccessEventKind.Dirty or AccessEventKind.Undo or AccessEventKind.NoData
                    => binding.Event + "(Cancel As Integer)",
                AccessEventKind.DoubleClick => "DblClick(Cancel As Integer)",
                AccessEventKind.Error => "Error(DataErr As Integer, Response As Integer)",
                AccessEventKind.Filter => "Filter(Cancel As Integer, FilterType As Integer)",
                AccessEventKind.ApplyFilter => "ApplyFilter(Cancel As Integer, ApplyType As Integer)",
                AccessEventKind.KeyDown or AccessEventKind.KeyUp => binding.Event + "(KeyCode As Integer, Shift As Integer)",
                AccessEventKind.KeyPress => "KeyPress(KeyAscii As Integer)",
                AccessEventKind.MouseDown or AccessEventKind.MouseMove or AccessEventKind.MouseUp
                    => binding.Event + "(Button As Integer, Shift As Integer, X As Single, Y As Single)",
                _ => throw new NotSupportedException("Unsupported event procedure signature for layout editing.")
            };
            return receiver + "_" + signature;
        }

        internal static bool IsEventCode(ushort code) {
            foreach (var binding in Bindings)
                if (binding.Code == code) return true;
            return false;
        }

        internal static ushort EventCode(AccessEventKind eventKind, string? controlName) {
            foreach (var binding in Bindings) {
                if (binding.Event != eventKind) continue;
                if (controlName == null ? !binding.HasHost : !binding.HasControl)
                    throw new ArgumentException("Choose a form, report or control appropriate for this event.", nameof(controlName));
                return binding.Code;
            }
            throw new ArgumentOutOfRangeException(nameof(eventKind));
        }

        private static int CompactEventCode(ushort kind, byte id) {
            if (id >= 222 && kind is 150 or 151 or 100 or 104 or 106 or 109 or 111) {
                foreach (var binding in Bindings)
                    if (binding.Id(kind) == id) return binding.Code;
            }
            throw new InvalidDataException("Unqualified compact designer property.");
        }

        internal static IReadOnlyList<AccessDesignerEvent> ReadBindings(ushort kind, AccessDesignerProperty[] properties) {
            List<AccessDesignerEvent>? events = null;
            foreach (var binding in Bindings) {
                foreach (var property in properties) {
                    if (property.NativeCode != binding.Code || property.Value is not string value) continue;
                    AccessDesignerProperty? embedded = null;
                    AccessActionMacroInfo? actions = null;
                    if (binding.Event == AccessEventKind.Click && value.Equals("[Embedded Macro]", StringComparison.OrdinalIgnoreCase) &&
                        properties.Count(p => p.NativeCode == binding.Code) == 1 && properties.Count(p => p.NativeCode == 491) == 1) {
                        embedded = properties.First(p => p.NativeCode == 491);
                        if (kind == 100 && property.NativeId == binding.Id(kind) && property.NativeType == 12 && property.NativeDefaultWidth == 4 &&
                            embedded.NativeId == 275 && embedded.NativeType == 17 && embedded.NativeDefaultWidth == 4 &&
                            properties.Count(p => p.NativeId == 275) == 1 && properties.Count(p => p.NativeId == property.NativeId) == 1)
                            actions = AccessNativeActionMacro.Read(embedded.Payload.ToBytes());
                    }
                    (events ??= new List<AccessDesignerEvent>()).Add(new AccessDesignerEvent(binding.Event, value, embedded?.Payload, actions));
                    break;
                }
            }
            return events == null ? Array.Empty<AccessDesignerEvent>() : events.AsReadOnly();
        }

        internal static uint PropertyId(ushort kind, ushort code) {
            if ((kind, code) == (111, 91)) return 223;
            if ((kind, code) is (150 or 151 or 100 or 104, 17) or (109, 27)) return 221;
            foreach (var binding in Bindings) {
                if (binding.Code != code) continue;
                uint id = binding.Id(kind);
                if (id != 0) return id;
            }
            throw new NotSupportedException("This property is unsupported on the selected form, report or control.");
        }

        internal static AccessDesignerNode ResolveTarget(AccessDesignerNode root, string? controlName) {
            if (controlName == null) return root;
            var targets = root.DescendantsAndSelf().Where(x => string.Equals(x.Name, controlName, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
            if (targets.Length != 1) throw new ArgumentException("The designer control name is missing or ambiguous.", nameof(controlName));
            return targets[0];
        }

        /// <summary>Changes one qualified compact or expanded designer text record, copying all other records and terminators exactly.</summary>
        internal static byte[] ReplaceString(byte[] bytes, string? controlName, ushort code, string? expression,
            int maximumNodes, int maximumBytes, CancellationToken cancellation, byte[]? clickMacro = null) {
            AccessDesignerNode root = Read(bytes, maximumNodes, cancellation)
                ?? throw new NotSupportedException("Designer editing requires a qualified compact or expanded designer.");
            AccessDesignerNode target = ResolveTarget(root, controlName);
            if (root.ExtendedCompact && !IsEventCode(code) &&
                !(code == 17 && (target == root || target.NativeKind == 100)) &&
                !(code == 27 && target.NativeKind == 109) &&
                !(code == 91 && target.NativeKind == 111))
                throw new NotSupportedException("Choose an explicit host or label caption, text box source, combo box row source or inert event binding.");
            uint id = PropertyId(target.NativeKind, code);
            if (IsCompact(bytes) && IsEventCode(code) && id is < 222 or > 252)
                throw new NotSupportedException("This event requires an expanded designer.");
            AccessDesignerProperty[] existing = target.Properties.Where(x => x.NativeCode == code).ToArray();
            if (code is 17 or 27 or 91 && (existing.Length != 1 || existing[0].Value is not string))
                throw new NotSupportedException("This operation requires an existing explicit text property.");
            if (target.Properties.Any(x => x.NativeId == id && x.NativeCode != code))
                throw new NotSupportedException("A different native property occupies the requested identity.");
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
                !target.EventBindings.Any(e => e.Kind == AccessEventKind.Click && e.EmbeddedMacro != null))
                throw new NotSupportedException("The associated Click macro is outside its qualified carrier layout.");
            if (clickMacro != null && (IsCompact(bytes) || target.NativeKind != 100 || code != 126 ||
                target.Properties.Any(x => x.NativeId == 275 && x.NativeCode != 491)))
                throw new NotSupportedException("Choose an expanded label without unrecognized embedded actions.");
            if (code != 126 && IsEventCode(code) && embedded)
                throw new NotSupportedException("The associated embedded event macro has no qualified replacement carrier.");
            byte[]? payload = string.IsNullOrEmpty(expression) ? null : new UnicodeEncoding(false, false, true).GetBytes(expression);
            if (IsCompact(bytes)) return ReplaceCompactProperty(bytes, target, id, payload, maximumBytes);
            using OfficeBoundedContentStream output = new OfficeBoundedContentStream(maximumBytes);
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
