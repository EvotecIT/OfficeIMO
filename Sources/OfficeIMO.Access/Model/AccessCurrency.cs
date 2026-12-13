namespace OfficeIMO.Access {
    // Access Currency stores a signed 64-bit count of ten-thousandths.
    internal static class AccessCurrency {
        internal static bool IsValid(decimal amount) =>
            amount >= -922337203685477.5808m && amount <= 922337203685477.5807m && decimal.Round(amount, 4) == amount;

        internal static decimal Average(decimal total, int count) {
            if (total == 0) return 0m;
            // DAO converts a binary average back to Currency. Multiplying the double by
            // 10000 first can round a near-midpoint to an exact tie. Scale its significand
            // instead, retaining the low bits until the final rounding step.
            double mean = (double)(Math.Abs(total) * 10000m) / 10000d / count;
            long bits = BitConverter.DoubleToInt64Bits(mean);
            int shift = 1075 - (int)(bits >> 52);
            decimal significand = ((bits & ((1L << 52) - 1)) | (1L << 52)) * 10000m;
            // At most one million rows and a nonzero total of at least 0.0001.
            decimal divisor = shift < 63 ? 1L << shift : (decimal)(1L << 62) * (1L << (shift - 62));
            decimal remainder = significand % divisor;
            decimal units = (significand - remainder) / divisor;
            if (remainder * 2 > divisor || (remainder * 2 == divisor && units % 2 != 0)) units++;
            return Require(Math.Sign(total) * units / 10000m);
        }

        internal static decimal Require(decimal amount) => IsValid(amount) ? amount :
            throw new OverflowException("Currency requires a signed 64-bit amount scaled to four decimal places.");
    }
}
