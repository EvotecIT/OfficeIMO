namespace OfficeIMO.Core.Internal;

internal static class OfficeIntegerMath {
    internal static ulong GreatestCommonDivisor(ulong left, ulong right) {
        while (right != 0) {
            ulong remainder = left % right;
            left = right;
            right = remainder;
        }
        return left;
    }

    internal static bool TryLeastCommonMultiple(ulong left, ulong right, ulong maximum, out ulong value) {
        if (left == 0 || right == 0) {
            value = 0;
            return true;
        }

        ulong factor = right / GreatestCommonDivisor(left, right);
        if (factor > maximum / left) {
            value = left;
            return false;
        }

        value = left * factor;
        return true;
    }
}
