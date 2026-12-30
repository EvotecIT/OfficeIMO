namespace OfficeIMO.Drawing;

internal static class OfficeType2CharStringNumber {
    internal static void Write(Stream output, double value, double maximum = 32767.99D) {
        if (value == Math.Truncate(value) && value >= -32768D && value <= 32767D) {
            int integer = (int)value;
            if (integer >= -107 && integer <= 107) {
                output.WriteByte((byte)(integer + 139));
            } else if (integer >= 108 && integer <= 1131) {
                integer -= 108;
                output.WriteByte((byte)((integer >> 8) + 247));
                output.WriteByte((byte)integer);
            } else if (integer >= -1131 && integer <= -108) {
                integer = -integer - 108;
                output.WriteByte((byte)((integer >> 8) + 251));
                output.WriteByte((byte)integer);
            } else {
                output.WriteByte(28);
                output.WriteByte((byte)(integer >> 8));
                output.WriteByte((byte)integer);
            }
            return;
        }
        double clamped = Math.Max(-32768D, Math.Min(maximum, value));
        int fixedValue = (int)Math.Round(clamped * 65536D);
        output.WriteByte(255);
        output.WriteByte((byte)(fixedValue >> 24));
        output.WriteByte((byte)(fixedValue >> 16));
        output.WriteByte((byte)(fixedValue >> 8));
        output.WriteByte((byte)fixedValue);
    }
}
