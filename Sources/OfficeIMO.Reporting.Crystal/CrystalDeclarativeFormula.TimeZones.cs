using System.Globalization;
using FieldType = OfficeIMO.Reporting.Crystal.CrystalSavedFieldType;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDeclarativeFormula {
    private sealed partial class Parser {
        private Operand ReadTimeShift(Operand[] arguments) {
            Signature(arguments, FieldType.DateTime, FieldType.String, FieldType.String);
            string name = _name;
            return Call(FieldType.DateTime, arguments, (values, scope, _) => {
                string source = (string)values[1], target = (string)values[2];
                scope.SpendWork(1L + source.Length + target.Length);
                var from = FormulaZone.Parse(source, name);
                var to = FormulaZone.Parse(target, name);
                long utc = from.Utc((DateTime)values[0], name);
                return to.Local(utc, name);
            });
        }

        // Report time zones are self-contained rules. Do not look up zone names on
        // the host or infer the missing side of a repeated local time.
        private readonly record struct FormulaZone(int West, int Shift, FormulaZone.Transition? Start, FormulaZone.Transition? End) {
            internal static FormulaZone Parse(string specification, string name) {
                if (specification.Length is 0 or > 256 || specification.IndexOf('\0') >= 0) throw OutOfRange(name);
                var parts = specification.Split(';');
                var fields = parts[0].Split(',');
                if (parts.Length > 2 || fields.Length is < 2 or > 4 || string.IsNullOrWhiteSpace(fields[0])) throw OutOfRange(name);
                int west = Number(fields[1], -840, 840, name);
                if (fields.Length == 2) {
                    if (parts.Length != 1) throw OutOfRange(name);
                    return new FormulaZone(west, 0, null, null);
                }
                int shift = fields.Length == 3 ? -60 : Number(fields[3], -180, 180, name);
                if (string.IsNullOrWhiteSpace(fields[2]) || shift == 0 || west + shift is < -840 or > 840)
                    throw OutOfRange(name);
                if (parts.Length == 1) return new FormulaZone(west, shift, null, null);
                var pair = parts[1].Split(',');
                if (pair.Length != 2) throw OutOfRange(name);
                return new FormulaZone(west, shift, Transition.Parse(pair[0], name), Transition.Parse(pair[1], name));
            }

            internal long Utc(DateTime local, string name) {
                long standard = local.Ticks + West * TimeSpan.TicksPerMinute;
                if (Shift == 0) return standard;
                long daylight = standard + Shift * TimeSpan.TicksPerMinute;
                bool first = !Summer(standard, name), second = Summer(daylight, name);
                if (first == second) throw OutOfRange(name);
                return first ? standard : daylight;
            }

            internal DateTime Local(long utc, string name) {
                int offset = West + (Shift != 0 && Summer(utc, name) ? Shift : 0);
                return Timestamp(utc - offset * TimeSpan.TicksPerMinute, name);
            }

            private bool Summer(long utc, string name) {
                int year = Timestamp(utc - West * TimeSpan.TicksPerMinute, name).Year;
                if (Start is null && year < 1987) throw OutOfRange(name);
                var start = Start ?? (year < 2007 ? new Transition(4, 1, 0, 120) : new Transition(3, 2, 0, 120));
                var end = End ?? (year < 2007 ? new Transition(10, 5, 0, 120) : new Transition(11, 1, 0, 120));
                long begin = start.At(year) + West * TimeSpan.TicksPerMinute;
                long finish = end.At(year) + (West + Shift) * TimeSpan.TicksPerMinute;
                if (begin == finish) throw OutOfRange(name);
                if (begin < finish) return utc >= begin && utc < finish;
                // Summer time crosses the new year. An end early in January can fall before midnight in standard time.
                return utc < finish || utc >= begin
                    && (year == DateTime.MaxValue.Year || utc < end.At(year + 1) + (West + Shift) * TimeSpan.TicksPerMinute);
            }

            private static DateTime Timestamp(long ticks, string name) =>
                ticks < 0 || ticks > DateTime.MaxValue.Ticks ? throw OutOfRange(name) : new DateTime(ticks);

            private static int Number(string text, int min, int max, string name) =>
                int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) && value >= min && value <= max
                    ? value : throw OutOfRange(name);

            internal readonly record struct Transition(int Month, int Week, int Day, int Minutes) {
                internal static Transition Parse(string value, string name) {
                    var fields = value.Split('/');
                    var day = fields[0].Split('.');
                    if (fields.Length > 2 || day.Length != 3) throw OutOfRange(name);
                    int minutes = 120;
                    if (fields.Length == 2) {
                        var time = fields[1].Split(':');
                        if (time.Length != 2) throw OutOfRange(name);
                        minutes = Number(time[0], 0, 23, name) * 60 + Number(time[1], 0, 59, name);
                    }
                    return new Transition(Number(day[0], 1, 12, name), Number(day[1], 1, 5, name), Number(day[2], 0, 6, name), minutes);
                }

                internal long At(int year) {
                    int first = (int)new DateTime(year, Month, 1).DayOfWeek;
                    int day = 1 + (Day + 7 - first) % 7 + (Week - 1) * 7;
                    if (day > DateTime.DaysInMonth(year, Month)) day -= 7;
                    return new DateTime(year, Month, day).Ticks + Minutes * TimeSpan.TicksPerMinute;
                }
            }
        }
    }
}
