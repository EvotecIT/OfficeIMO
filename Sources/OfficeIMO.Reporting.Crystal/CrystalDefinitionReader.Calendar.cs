namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly Dictionary<int, CrystalFormula> _calendarFormulas = [];
    private readonly List<FieldStyle> _fieldStyles = [];
    private FieldStyle? _fieldStyle;

    // Placements can precede their declarations. Keep just the three bounded views,
    // with the enclosing record offsets, until the field's declared type is known.
    private sealed class FieldStyle(CrystalReportObject item, int offset) {
        internal readonly CrystalReportObject Item = item;
        internal readonly int Offset = offset;
        internal int? Invalid;
        internal int Current = offset;
        internal bool Reported;
        internal int Next;
        internal (int Offset, CrystalRecordReader? Frame) Date, Clock, Combined;
        internal bool HasCalendar;

        internal bool Track(ushort tag, int position, CrystalRecordReader frame) {
            Current = position;
            if (Next == FieldRecords.Length && tag == 0x00bf) return false;
            if (Next < FieldRecords.Length && tag == FieldRecords[Next]) Next++;
            else Invalid ??= position;
            switch (tag) {
                case 0x00f3: Date = (position, frame); break;
                case 0x00f7: Clock = (position, frame); break;
                case 0x00f5: Combined = (position, frame); break;
                default:
                    if ((tag is 0x00f9 or 0x00fb) && frame.Remaining != 0 ||
                        (tag is 0x00ed or 0x00f1) && frame.Remaining == 0) Invalid ??= position;
                    return false;
            }
            HasCalendar |= frame.Remaining != 0;
            return true;
        }
    }

    private void ReadCalendarStyles() {
        var calendar = new CrystalLayoutReader.CalendarReader(_major == 14, value => budget.Text(value));
        foreach (var style in _fieldStyles) {
            token.ThrowIfCancellationRequested();
            if (style.Reported) continue;
            var item = style.Item;
            CrystalSavedFieldType? type = item.Binding switch {
                (0, int index) when !_missingField && (uint)index < (uint)_fields.Count &&
                    item.Field is { } name && _fields[index].MatchesQualifiedName(name) => _fields[index].Type,
                (1, int index) when _calendarFormulas.TryGetValue(index, out var formula)
                    && item.Field == "@" + formula.Name => formula.ResultType,
                _ => null
            };
            if (type is not (CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime)) {
                if (style.HasCalendar) Unknown(style.Offset);
                continue;
            }
            if (style.Invalid.HasValue || style.Next != FieldRecords.Length || style.Date.Frame is not { } date ||
                style.Clock.Frame is not { } clock || style.Combined.Frame is not { } combined) {
                Unknown(style.Invalid ?? style.Offset);
                continue;
            }
            var part = CrystalLayoutReader.CalendarPart.Date;
            try {
                var format = calendar.Read(date, clock, combined, type.Value, out part, inspect: true);
                item.DateTimeFormat = (format.Pattern, format.AppendTwelveHourClock);
            } catch (Exception error) when (error is NotSupportedException or ReportException or InvalidDataException) {
                Unknown(part switch {
                    CrystalLayoutReader.CalendarPart.Combination => style.Combined.Offset,
                    CrystalLayoutReader.CalendarPart.Clock => style.Clock.Offset,
                    _ => style.Date.Offset
                });
            }
        }
        _fieldStyles.Clear();
    }
}
