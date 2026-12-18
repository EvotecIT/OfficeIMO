using System.Globalization;
using System.Text;
using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    internal static class AccessNativeActionMacro {
        private const int MaximumActions = 32;
        // Header, length, terminator and up to 518 UTF-16 code units with argument terminators.
        private const int MaximumRecordBytes = 36 + 518 * 2;
        private static readonly UnicodeEncoding Text = new(false, false, true);

        // Version 33 has a 40-byte prefix. Each record has a 32-byte header, a
        // byte count, NUL-terminated UTF-16 arguments and a final zero word.
        internal static AccessActionMacroInfo? Read(byte[] bytes) {
            if (bytes.Length < 76 || bytes.Length > 40 + MaximumActions * MaximumRecordBytes) return null;
            var actions = new List<AccessMacroAction>();
            int offset = 40;
            while (offset < bytes.Length) {
                if (actions.Count == MaximumActions || offset > bytes.Length - 36) return null;
                int length = U16(bytes, offset + 32);
                if (length > MaximumRecordBytes - 36 || length % 2 != 0 || length > bytes.Length - offset - 36) return null;
                int code = U16(bytes, offset);
                switch (code) {
                    case 4: actions.Add(AccessMacroAction.Beep); break;
                    case 11: actions.Add(AccessMacroAction.FindNext); break;
                    case 43: actions.Add(AccessMacroAction.ShowAllRecords); break;
                    case 44: actions.Add(AccessMacroAction.StopAllMacros); break;
                    case 45: actions.Add(AccessMacroAction.StopMacro); break;
                    case 14:
                    case 17:
                    case 22:
                        var action = ReadArguments(code, bytes, offset + 34, length);
                        if (action == null) return null;
                        actions.Add(action);
                        break;
                    default: return null;
                }
                offset += 36 + length;
            }
            // Verify every offset, ordinal, condition, flag and terminator before enabling editing.
            var result = actions.ToArray();
            return bytes.SequenceEqual(Write(result)) ? new AccessActionMacroInfo(result) : null;
        }

        private static AccessMacroAction? ReadArguments(int code, byte[] bytes, int start, int length) {
            try {
                string[] args = Text.GetString(bytes, start, length).Split('\0');
                if (args[args.Length - 1] != "") return null;
                if (code == 17) {
                    if (args.Length != 2 || args[0] is not ("0" or "-1")) return null;
                    return AccessMacroAction.Hourglass(args[0] == "-1");
                }
                if (code == 14) {
                    if (args.Length is < 2 or > 4) return null;
                    var values = new int[3];
                    for (int i = 0; i < args.Length - 1; i++)
                        if (!int.TryParse(args[i], NumberStyles.None, CultureInfo.InvariantCulture, out values[i])) return null;
                    return AccessMacroAction.GoToPage(values[0], args.Length >= 3 ? values[1] : null, args.Length == 4 ? values[2] : null);
                }
                if (args.Length is not (4 or 5) || args[1] is not ("0" or "-1") ||
                    !int.TryParse(args[2], NumberStyles.None, CultureInfo.InvariantCulture, out int icon)) return null;
                return AccessMacroAction.MessageBox(args[0], args.Length == 5 ? args[3] : null, (AccessMessageIcon)icon, args[1] == "-1");
            } catch (ArgumentException) {
                return null;
            }
        }

        internal static byte[] Write(AccessMacroAction[] actions) {
            if (actions == null) throw new ArgumentNullException(nameof(actions));
            if (actions.Length is < 1 or > MaximumActions) throw new ArgumentException("Supply 1 to 32 actions.", nameof(actions));
            using var stream = new MemoryStream();
            using var writer = new BinaryWriter(stream, Text);
            var prefix = Header(0, 0);
            prefix[12] = prefix[13] = prefix[15] = 0;
            prefix[14] = 2;
            writer.Write(prefix);
            writer.Write((ushort)4);
            writer.Write(Text.GetBytes("33\0"));
            for (int i = 0; i < actions.Length; i++) {
                var action = actions[i] ?? throw new ArgumentException("Supply a non-null action.", nameof(actions));
                byte code = action == AccessMacroAction.Beep ? (byte)4 :
                    action == AccessMacroAction.FindNext ? (byte)11 :
                    action is AccessGoToPageAction ? (byte)14 :
                    action is AccessHourglassAction ? (byte)17 :
                    action == AccessMacroAction.ShowAllRecords ? (byte)43 :
                    action == AccessMacroAction.StopAllMacros ? (byte)44 :
                    action == AccessMacroAction.StopMacro ? (byte)45 :
                    action is AccessMessageBoxAction ? (byte)22 : throw new NotSupportedException("Unsupported macro action.");
                var header = Header(code, (byte)(i + 1));
                var data = new List<byte>();
                void Argument(int index, string value) {
                    header[12 + index * 2] = (byte)(data.Count & 255);
                    header[13 + index * 2] = (byte)(data.Count >> 8);
                    data.AddRange(Text.GetBytes(value + "\0"));
                }
                if (action is AccessGoToPageAction page) {
                    Argument(0, page.PageNumber.ToString(CultureInfo.InvariantCulture));
                    if (page.RightTwips is int right) Argument(1, right.ToString(CultureInfo.InvariantCulture));
                    if (page.DownTwips is int down) Argument(2, down.ToString(CultureInfo.InvariantCulture));
                } else if (action is AccessHourglassAction cursor) {
                    Argument(0, cursor.Enabled ? "-1" : "0");
                } else if (action is AccessMessageBoxAction message) {
                    Argument(0, message.Message);
                    Argument(1, message.BeepEnabled ? "-1" : "0");
                    Argument(2, ((int)message.Icon).ToString(CultureInfo.InvariantCulture));
                    if (message.Title != null) Argument(3, message.Title);
                }
                writer.Write(header);
                writer.Write(checked((ushort)data.Count));
                writer.Write(data.ToArray());
                writer.Write((ushort)0);
            }
            return stream.ToArray();
        }

        private static byte[] Header(byte code, byte ordinal) {
            var bytes = new byte[32];
            bytes[0] = code;
            bytes[2] = ordinal;
            for (int i = 4; i < bytes.Length; i++) bytes[i] = 255;
            return bytes;
        }
    }
}
