using CalendarField = OfficeIMO.Reporting.Crystal.CrystalLayoutReader.CalendarField;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly Dictionary<int, CrystalFormula> _fieldFormulas = [];
    private readonly Dictionary<int, CrystalTotal> _totalTypes = [];
    private readonly List<FieldStyle> _fieldStyles = [];
    private FieldStyle? _fieldStyle;

    // Placements can precede their declarations. Keep just the three bounded views,
    // with the enclosing record offsets, until the field's declared type is known.
    private sealed class FieldStyle(CrystalReportObject item, int offset, CrystalTextRun? run = null) {
        internal readonly CrystalReportObject Item = item;
        internal readonly CrystalTextRun? Run = run;
        internal readonly (int Pool, int Index)? Binding = run?.Binding ?? item.Binding;
        internal readonly string? Name = run?.Field ?? item.Field;
        internal CalendarField Special => Binding is { } binding && Name is not null
            ? CrystalLayoutReader.GetCalendarField((Name, binding.Pool, binding.Index)) : CalendarField.None;
        internal int? Defaults;
        internal (string Format, string? Culture)? Currency;
        internal bool Ended;
        internal readonly int Offset = offset;
        internal int? Invalid;
        internal int Current = offset;
        internal bool Reported;
        // An embedded field starts at its font. Its parent owns positioning and borders.
        internal int Next = run is null ? 0 : Array.IndexOf(FieldRecords, (ushort)0x0101);
        internal (int Offset, CrystalRecordReader? Frame) Date, Clock, Combined;
        internal bool HasCalendar;

        internal bool Track(ushort tag, int position, CrystalRecordReader frame) {
            Current = position;
            if (Next == FieldRecords.Length && Run is null && tag == 0x00bf) return false;
            if (Next == FieldRecords.Length && Run is not null && tag == 0x00c5) {
                Ended = frame.Remaining == 0;
                return false;
            }
            if (Next < FieldRecords.Length && tag == FieldRecords[Next]) Next++;
            else Invalid ??= position;
            switch (tag) {
                case 0x00f3: Date = (position, frame); break;
                case 0x00f7: Clock = (position, frame); break;
                case 0x00f5: Combined = (position, frame); break;
                default:
                    if (tag is 0x00ed or 0x00f1 && frame.Remaining == 0) Invalid ??= position;
                    return false;
            }
            HasCalendar |= frame.Remaining != 0;
            return true;
        }
    }

    private void ReadFieldStyles(bool calendarWeek) {
        var calendar = new CrystalLayoutReader.CalendarReader(_major == 14, value => budget.Text(value));
        foreach (var style in _fieldStyles) {
            token.ThrowIfCancellationRequested();
            if (style.Reported) continue;
            var special = style.Special;
            CrystalSavedFieldType? type = style.Binding switch {
                (0, int index) when !_missingField && (uint)index < (uint)_fields.Count &&
                    style.Name is { } name && _fields[index].MatchesQualifiedName(name) => _fields[index].Type,
                (1, int index) when _fieldFormulas.TryGetValue(index, out var formula)
                    && CrystalRecordReader.MatchesName(style.Name, "@", formula.Name) => formula.ResultType,
                (3, _) when special is CalendarField.PrintDate or CalendarField.ModificationDate => CrystalSavedFieldType.DateTime,
                (3, _) when special == CalendarField.DataDate => CrystalSavedFieldType.Date,
                (3, _) when special == CalendarField.DataTime => CrystalSavedFieldType.DateTime,
                (3, _) => CrystalSavedFieldType.Int32,
                _ => ResolveType(style)
            };
            // Each field stores every kind of format. Keep the one that its type uses.
            if (style.Run is null && type is { } known) {
                if (known is CrystalSavedFieldType.Currency && style.Currency is { } currency) {
                    (style.Item.NumberFormat, style.Item.NumberCulture) = currency;
                    style.Item.SuppressZero = null;
                } else if (known is CrystalSavedFieldType.String or CrystalSavedFieldType.Memo or CrystalSavedFieldType.Boolean
                    or CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime) {
                    style.Item.NumberFormat = style.Item.NumberCulture = null;
                    style.Item.SuppressZero = null;
                }
            }
            if (type is not (CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime)) {
                // A field that is not declared is a gap, even when it stores no date format.
                if (type is null && (style.HasCalendar || style.Binding is (0, _) && !_missingField)) Unknown(style.Offset);
                continue;
            }
            bool embedded = style.Run is not null;
            bool database = embedded && style.Binding is (0, _);
            int? defaults = special switch {
                CalendarField.DataTime => 0,
                CalendarField.DataDate => 1,
                _ when embedded => database && type == CrystalSavedFieldType.DateTime ? 0 : 1,
                _ => null
            };
            if (style.Invalid.HasValue || style.Next != FieldRecords.Length || style.Defaults != defaults ||
                embedded && (!style.Ended || special is CalendarField.DataDate or CalendarField.DataTime) ||
                style.Date.Frame is not { } date ||
                style.Clock.Frame is not { } clock || style.Combined.Frame is not { } combined) {
                Unknown(style.Invalid ?? style.Offset);
                continue;
            }
            var part = CrystalLayoutReader.CalendarPart.Date;
            try {
                if (special == CalendarField.DataTime) {
                    if (date.Remaining != 0) throw new NotSupportedException();
                    style.Item.DateTimeFormat = (calendar.ReadRetrievalTime(clock, combined, out part), false);
                    continue;
                }
                var format = calendar.Read(date, clock, combined, type.Value, out part,
                    explicitFormat: special == CalendarField.None ? null : "d", database: database, embedded: embedded,
                    calendarWeek: calendarWeek, refreshed: special == CalendarField.DataDate, inspect: true);
                if (style.Run is { } run) run.DateTimeFormat = format;
                else style.Item.DateTimeFormat = (format.Pattern, format.AppendTwelveHourClock);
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

    private CrystalSavedFieldType? ResolveType(FieldStyle style) {
        if (style.Name is not { } name) return null;
        switch (style.Binding) {
            case (2, int ordinal) when _totalTypes.TryGetValue(ordinal, out var total):
                if (total.AsPercentage || total.Operation is CrystalTotalOperation.Count or CrystalTotalOperation.DistinctCount) return CrystalSavedFieldType.Number;
                return total.Binding is (0, int input) && !_missingField && (uint)input < (uint)_fields.Count
                    && _fields[input].MatchesQualifiedName(total.Field) ? _fields[input].Type
                    : total.Operation is CrystalTotalOperation.Sum or CrystalTotalOperation.Average ? CrystalSavedFieldType.Number : null;
            case (5, _):
                var parameter = _parameters.FirstOrDefault(item => CrystalRecordReader.MatchesName(name, "?", item.Name));
                return parameter is null ? null : parameter.ValueType == typeof(bool) ? CrystalSavedFieldType.Boolean
                    : parameter.ValueType == typeof(double) ? CrystalSavedFieldType.Number
                    : parameter.ValueType == typeof(decimal) ? CrystalSavedFieldType.Currency
                    : parameter.ValueType == typeof(string) ? CrystalSavedFieldType.String : null;
            case (4, _):
                return CrystalSavedFieldType.String;
            default:
                return null;
        }
    }
}
