namespace OfficeIMO.Excel.LegacyXls.Projection {
    internal static class LegacyXlsDateSerialConverter {
        // Serials in [60, 2950000) convert in both date systems and in both styles:
        // the 1900 system and time style count them from the OLE Automation epoch, and the
        // 1904 offset keeps them below its exclusive 2958466 limit.
        private const double AlwaysConvertibleMinimum = 60d;
        private const double AlwaysConvertibleLimit = 2_950_000d;

        /// <summary>Whether <see cref="TryConvert"/> succeeds, without building the date for common serials.</summary>
        internal static bool CanConvert(double serial, bool uses1904DateSystem, bool calendarStyle = true) =>
            serial >= AlwaysConvertibleMinimum && serial < AlwaysConvertibleLimit
            || TryConvert(serial, uses1904DateSystem, out _, calendarStyle);

        internal static bool TryConvert(double serial, bool uses1904DateSystem, out DateTime value, bool calendarStyle = true) {
            // A serial in the common range is the OLE Automation epoch plus its whole days and its rounded time,
            // which is exactly what the full conversion returns for it in either date system and style.
            if (serial >= AlwaysConvertibleMinimum && serial < AlwaysConvertibleLimit) {
                long wholeDays = (long)serial;
                double fraction = serial - wholeDays;
                long time = fraction == 0d ? 0L
                    : ExcelDateSystemConverter.RoundFractionToMilliseconds(fraction) * TimeSpan.TicksPerMillisecond;
                if (calendarStyle && uses1904DateSystem) wholeDays += (long)ExcelDateSystemConverter.Date1904OffsetDays;
                value = new DateTime(OleAutomationEpochTicks + wholeDays * TimeSpan.TicksPerDay + time);
                return true;
            }
            return TryConvertExactly(serial, uses1904DateSystem, out value, calendarStyle);
        }

        // Ticks of December 30, 1899, OLE Automation date 0.
        private const long OleAutomationEpochTicks = 599_264_352_000_000_000L;

        private static bool TryConvertExactly(double serial, bool uses1904DateSystem, out DateTime value, bool calendarStyle) {
            try {
                value = calendarStyle
                    ? ExcelDateSystemConverter.FromSerial(serial, uses1904DateSystem ? ExcelDateSystem.NineteenFour : ExcelDateSystem.NineteenHundred)
                    : ExcelDateSystemConverter.FromElapsedSerial(serial);
                return true;
            } catch (ArgumentException) {
                value = default;
                return false;
            } catch (OverflowException) {
                value = default;
                return false;
            }
        }
    }
}
