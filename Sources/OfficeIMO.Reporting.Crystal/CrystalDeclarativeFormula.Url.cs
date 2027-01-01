using System.Text;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private static readonly UTF8Encoding StrictUtf8 = new(false, true);

        // These functions convert text locally. No URI resolution or I/O is involved.
        private Operand UrlFunction(string function, Operand[] inputs) {
            Require(inputs.Length is >= 1 and <= 3 && inputs[0].Type == FieldType.String,
                "The URL function requires text and optional encoding scheme and character set numbers.");
            if (inputs.Length > 1) IntegerArgument(inputs[1], 0, 2);
            if (inputs.Length > 2) IntegerArgument(inputs[2], 0, 0);
            string name = _name;
            return Call(FieldType.String, inputs, (values, scope, token) => {
                var value = (string)values[0];
                int scheme = values.Length > 1 ? Integer(values[1], 0, 2, name) : 0;
                if (values.Length > 2) Integer(values[2], 0, 0, name);
                scope.SpendWork(1L + 3L * value.Length);
                try {
                    byte[] bytes = StrictUtf8.GetBytes(value);
                    if (function == "URLENCODE") return Encode(bytes, scheme, name, token);
                    int length = 0;
                    for (int i = 0; i < bytes.Length; i++) {
                        token.ThrowIfCancellationRequested();
                        if (bytes[i] == '%') {
                            if (i + 2 >= bytes.Length) throw OutOfRange(name);
                            bytes[length++] = (byte)(16 * HexValue(bytes[i + 1], name) + HexValue(bytes[i + 2], name));
                            i += 2;
                        } else {
                            bytes[length++] = bytes[i] == '+' && scheme == 1 ? (byte)' ' : bytes[i];
                        }
                    }
                    return StrictUtf8.GetString(bytes, 0, length);
                } catch (Exception error) when (error is DecoderFallbackException or EncoderFallbackException) {
                    throw OutOfRange(name);
                }
            });
        }

        private static string Encode(byte[] bytes, int scheme, string name, CancellationToken token) {
            const string hex = "0123456789ABCDEF";
            string safe = scheme switch { 0 => "$-_.+!*'(),;/?:@&=#", 1 => ".-*_", _ => string.Empty };
            var output = new StringBuilder();
            foreach (byte value in bytes) {
                token.ThrowIfCancellationRequested();
                char ch = (char)value;
                if (ch is >= 'a' and <= 'z' or >= 'A' and <= 'Z' or >= '0' and <= '9' || safe.IndexOf(ch) >= 0)
                    output.Append(ch);
                else if (ch == ' ' && scheme == 1) output.Append('+');
                else output.Append('%').Append(hex[value >> 4]).Append(hex[value & 15]);
                if (output.Length > MaxCharacters) throw StringTooLong(name);
            }
            return output.ToString();
        }

        private static int HexValue(byte value, string name) => (char)value switch {
            >= '0' and <= '9' => value - '0',
            >= 'A' and <= 'F' => value - 'A' + 10,
            >= 'a' and <= 'f' => value - 'a' + 10,
            _ => throw OutOfRange(name)
        };
    }
}
