using System.Globalization;

namespace OfficeIMO.Excel {
    internal static class ExcelProtectionHash {
        // Excel's legacy worksheet/workbook protection hash salt.
        private const int LegacyPasswordSalt = 0xCE4B;

        /// <summary>The attributes of a salted password hash, which a new password replaces.</summary>
        internal static readonly string[] StrongHashAttributes = { "algorithmName", "hashValue", "saltValue", "spinCount" };

        internal static string? ResolveLegacyHash(string? password, string? legacyHash) {
            if (!string.IsNullOrWhiteSpace(legacyHash)) {
                string normalized = legacyHash!.Trim().ToUpperInvariant();
                if (normalized.Length > 4 || normalized.Any(character => !Uri.IsHexDigit(character))) {
                    throw new ArgumentException("Legacy protection hash must be a hexadecimal value up to four characters long.", nameof(legacyHash));
                }

                return normalized;
            }

            return string.IsNullOrEmpty(password) ? null : ComputeLegacyPasswordHash(password!);
        }

        internal static string ComputeLegacyPasswordHash(string password) {
            int hash = 0;
            for (int index = password.Length - 1; index >= 0; index--) {
                hash = Rotate(hash);
                hash ^= password[index];
            }

            hash = Rotate(hash);
            hash ^= password.Length;
            hash ^= LegacyPasswordSalt;
            return (hash & 0xFFFF).ToString("X4", CultureInfo.InvariantCulture);
        }

        private static int Rotate(int value) {
            return ((value >> 14) & 0x0001) | ((value << 1) & 0x7FFF);
        }
    }
}
