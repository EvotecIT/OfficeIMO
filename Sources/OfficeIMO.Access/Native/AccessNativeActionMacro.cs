using static OfficeIMO.Access.AccessNativeBinary;

namespace OfficeIMO.Access {
    /// <summary>Argument-free actions supported by the native macro codec. No action runs during editing.</summary>
    public enum AccessMacroAction {
        /// <summary>Request an audible notification.</summary>
        Beep,
        /// <summary>Stop this macro.</summary>
        StopMacro,
        /// <summary>Stop all macros.</summary>
        StopAllMacros
    }

    internal static class AccessNativeActionMacro {
        // Version 33 uses a 40-byte prefix and fixed argument-free records with one-based ordinals.
        internal static AccessActionMacroInfo? Read(byte[] bytes) {
            if (bytes.Length is not (76 or 112)) return null;
            var actions = new AccessMacroAction[(bytes.Length - 40) / 36];
            for (int i = 0; i < actions.Length; i++) {
                switch (U16(bytes, 40 + 36 * i)) {
                    case 4: actions[i] = AccessMacroAction.Beep; break;
                    case 44: actions[i] = AccessMacroAction.StopAllMacros; break;
                    case 45: actions[i] = AccessMacroAction.StopMacro; break;
                    default: return null;
                }
            }
            // Any condition, argument, noncanonical ordinal or unknown flag makes the whole macro opaque.
            return bytes.SequenceEqual(Write(actions)) ? new AccessActionMacroInfo(actions) : null;
        }

        internal static byte[] Write(AccessMacroAction[] actions) {
            if (actions == null) throw new ArgumentNullException(nameof(actions));
            if (actions.Length is not (1 or 2)) throw new ArgumentException("Supply one or two actions.", nameof(actions));
            var bytes = new byte[40 + actions.Length * 36];
            for (int i = 4; i < 32; i++) bytes[i] = 255;
            bytes[12] = bytes[13] = bytes[15] = 0;
            bytes[14] = 2;
            bytes[32] = 4;
            bytes[34] = bytes[36] = (byte)'3';
            for (int i = 0; i < actions.Length; i++) {
                int offset = 40 + 36 * i;
                bytes[offset] = actions[i] switch {
                    AccessMacroAction.Beep => 4,
                    AccessMacroAction.StopAllMacros => 44,
                    AccessMacroAction.StopMacro => 45,
                    _ => throw new ArgumentOutOfRangeException(nameof(actions))
                };
                bytes[offset + 2] = (byte)(i + 1);
                for (int n = 4; n < 32; n++) bytes[offset + n] = 255;
            }
            return bytes;
        }
    }
}
