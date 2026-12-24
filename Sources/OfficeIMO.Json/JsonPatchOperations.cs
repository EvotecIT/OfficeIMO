using System.Numerics;

namespace OfficeIMO.Json;

/// <summary>The six RFC 6902 operations.</summary>
internal enum JsonPatchOperationKind : byte {
    Add,
    Remove,
    Replace,
    Move,
    Copy,
    Test
}

/// <summary>Reading the <c>op</c> member of an RFC 6902 operation.</summary>
internal static class JsonPatchOperations {
    public static bool TryParse(string name, out JsonPatchOperationKind kind) {
        switch (name) {
            case "add": kind = JsonPatchOperationKind.Add; return true;
            case "remove": kind = JsonPatchOperationKind.Remove; return true;
            case "replace": kind = JsonPatchOperationKind.Replace; return true;
            case "move": kind = JsonPatchOperationKind.Move; return true;
            case "copy": kind = JsonPatchOperationKind.Copy; return true;
            case "test": kind = JsonPatchOperationKind.Test; return true;
            default: kind = default; return false;
        }
    }

    public static bool NeedsFrom(JsonPatchOperationKind kind) => kind is JsonPatchOperationKind.Move or JsonPatchOperationKind.Copy;

    public static bool NeedsValue(JsonPatchOperationKind kind) => kind is JsonPatchOperationKind.Add or JsonPatchOperationKind.Replace or JsonPatchOperationKind.Test;
}

/// <summary>JSON number equality across integer and floating-point values, without rounding either.</summary>
internal static class JsonNumbers {
    /// <summary>
    /// Returns whether an integer equals a floating-point value exactly: the float is finite, whole and the same number.
    /// Converting the integer to <see cref="double"/> instead would round integers above 2^53, so 9007199254740993
    /// would equal 9007199254740992.0.
    /// </summary>
    public static bool IntegerEquals(BigInteger integer, double value) =>
        !double.IsNaN(value) && !double.IsInfinity(value) && Math.Floor(value) == value && new BigInteger(value) == integer;
}
