namespace OfficeIMO.Access {
    /// <summary>A comparison in an Access expression or table validation rule. Short Text validation supports Equal and NotEqual.</summary>
    public enum AccessComparison {
        /// <summary>Equal to.</summary>
        Equal,
        /// <summary>Different from.</summary>
        NotEqual,
        /// <summary>Less than.</summary>
        LessThan,
        /// <summary>Less than or equal to.</summary>
        LessThanOrEqual,
        /// <summary>Greater than.</summary>
        GreaterThan,
        /// <summary>Greater than or equal to.</summary>
        GreaterThanOrEqual
    }

    internal static class AccessComparisonSyntax {
        // Match two-character operators before their single-character prefixes.
        private static readonly (string Symbol, AccessComparison Comparison)[] Operators = {
            ("<>", AccessComparison.NotEqual), ("<=", AccessComparison.LessThanOrEqual),
            (">=", AccessComparison.GreaterThanOrEqual), ("=", AccessComparison.Equal),
            ("<", AccessComparison.LessThan), (">", AccessComparison.GreaterThan)
        };

        internal static string Symbol(AccessComparison comparison) {
            foreach (var item in Operators)
                if (item.Comparison == comparison) return item.Symbol;
            throw new ArgumentOutOfRangeException(nameof(comparison));
        }

        internal static bool TryRead(string source, ref int position, out AccessComparison comparison) {
            foreach (var item in Operators) {
                if (source.Length - position < item.Symbol.Length ||
                    string.CompareOrdinal(source, position, item.Symbol, 0, item.Symbol.Length) != 0) continue;
                comparison = item.Comparison;
                position += item.Symbol.Length;
                return true;
            }
            comparison = default;
            return false;
        }
    }
}
