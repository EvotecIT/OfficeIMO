using System.Globalization;
using System.Text.RegularExpressions;

namespace OfficeIMO.Project;

/// <summary>Explicit MPX locale and unit interpretation; never uses the host's regional settings or current date.</summary>
internal sealed class ProjectMpxValues {
    internal string Currency = "$", DecimalSeparator = ".", GroupSeparator = ",";
    internal int DateOrder, DefaultDurationUnit = 2, DefaultWorkUnit = 1;
    internal string DateSeparator = "/", TimeSeparator = ":", Am = "AM", Pm = "PM";
    internal int MinutesPerDay = 480, MinutesPerWeek = 2400;
    internal TimeSpan DefaultTime = TimeSpan.FromHours(8);
    internal Action<string>? OnLoss;
    private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
    internal static bool Empty(string value) => value.Length == 0 || value.Equals("NA", StringComparison.OrdinalIgnoreCase);
    internal static string Get(string[] record, int index) => index < record.Length ? record[index] : "";
    internal static int Integer(string value) {
        if (!int.TryParse(value, NumberStyles.Integer, Invariant, out int number)) throw new InvalidDataException("Invalid MPX integer: " + value);
        return number;
    }
    internal decimal Number(string value) => ParseNumber(value.Trim());
    internal decimal Money(string value) => ParseNumber(StripCurrencyAffix(value));
    private decimal ParseNumber(string value) {
        var format = (NumberFormatInfo)Invariant.NumberFormat.Clone();
        format.NumberDecimalSeparator = DecimalSeparator; format.NumberGroupSeparator = GroupSeparator;
        if (!decimal.TryParse(value, NumberStyles.Number | NumberStyles.AllowParentheses, format, out decimal number))
            throw new InvalidDataException("Invalid MPX number: " + value);
        return number;
    }
    private string StripCurrencyAffix(string value) {
        value = value.Trim();
        if (Currency.Length == 0 || Currency.Any(character => char.IsWhiteSpace(character) || char.IsDigit(character)) || "+-()%".IndexOfAny(Currency.ToCharArray()) >= 0 ||
            Currency.IndexOf(DecimalSeparator, StringComparison.Ordinal) >= 0 || Currency.IndexOf(GroupSeparator, StringComparison.Ordinal) >= 0)
            return value;
        if (value.StartsWith(Currency, StringComparison.Ordinal)) return value.Substring(Currency.Length).TrimStart();
        if (value.EndsWith(Currency, StringComparison.Ordinal)) return value.Substring(0, value.Length - Currency.Length).TrimEnd();
        if (value.Length > 1 && (value[0] == '+' || value[0] == '-') && value.Substring(1).StartsWith(Currency, StringComparison.Ordinal))
            return value[0] + value.Substring(1 + Currency.Length).TrimStart();
        if (value.Length > 2 && value[0] == '(' && value[value.Length - 1] == ')') {
            string inner = value.Substring(1, value.Length - 2).Trim();
            if (inner.StartsWith(Currency, StringComparison.Ordinal)) return "(" + inner.Substring(Currency.Length).TrimStart() + ")";
            if (inner.EndsWith(Currency, StringComparison.Ordinal)) return "(" + inner.Substring(0, inner.Length - Currency.Length).TrimEnd() + ")";
        }
        return value;
    }
    internal int Percent(string value) {
        decimal number = Number(value.TrimEnd('%'));
        if (number < 0 || number > 100) throw new InvalidDataException("MPX progress must be between 0 and 100 percent.");
        if (number != decimal.Truncate(number)) OnLoss?.Invoke("Fractional progress is rounded to the model's whole percentage; the original lexical value remains in the MPX source bytes.");
        return (int)decimal.Round(number, 0, MidpointRounding.AwayFromZero);
    }
    private (string Yes, string No, string Day, string Hour, string Minute, string Week, string Month, string Elapsed, string[] Constraints, string[] Priorities)? _terms;

    // Header dates precede field tables. Resolve the language from paired text and numeric
    // task definitions before reading any values. The separator alone is ambiguous.
    internal void ReadVocabulary(List<string[]> records, CancellationToken token) {
        for (int i = 1; i + 1 < records.Count; i++) {
            token.ThrowIfCancellationRequested();
            var fields = records[i];
            if (Integer(Get(fields, 0)) != 60) continue;
            int next = i + 1;
            while (next < records.Count && Integer(Get(records[next], 0)) == 0) {
                token.ThrowIfCancellationRequested();
                next++;
            }
            if (next == records.Count) return;
            var ids = records[next];
            if (Integer(Get(ids, 0)) != 61 || fields.Length != ids.Length) continue;
            int name = Array.FindIndex(ids, 1, id => Integer(id) == 1);
            int outline = Array.FindIndex(ids, 1, id => Integer(id) == 3);
            if (name < 1 || outline < 1) return;
            _terms = (fields[name], fields[outline]) switch {
                ("Name", "Gliederungsebene") => ("Ja", "Nein", "t", "h", "m", "w", "mon", "f",
                    new[] { "So früh wie möglich", "So spät wie möglich", "Muss anfangen am", "Muss enden am", "Anfang nicht früher als", "Anfang nicht später als", "Ende nicht früher als", "Ende nicht später als" },
                    new[] { "Am niedrigsten", "Sehr niedrig", "Niedriger", "Niedrig", "Mittel", "Hoch", "Höher", "Sehr hoch", "Am höchsten", "Nicht abgleichen" }),
                ("Nom", "Niveau hiérarchique") => ("Oui", "Non", "j", "h", "m", "s", "ms", "e",
                    new[] { "Dès Que Possible", "Le Plus Tard Possible", "Doit Commencer Le", "Doit Finir Le", "Début Au Plus Tôt Le", "Début Au Plus Tard Le", "Fin Au Plus Tôt Le", "Fin Au Plus Tard Le" },
                    new[] { "Le Plus Bas", "Très Bas", "Plus Bas", "Bas", "Moyen", "Elevé", "Plus Elevé", "Très Elevé", "Le Plus Elevé", "Ne Pas Niveler" }),
                ("Nome", "Livello Esterno") => ("Si", "No", "g", "o", "r", "s", "m", "t",
                    new[] { "Appena Possibile", "Piu' Tardi Possibile", "Deve Cominciare il", "Deve Finire il", "Non iniziare prima di", "Non iniziare piu' tardi di", "Finire non prima", "Finire entro" },
                    new[] { "Il minimo", "Molto Basso", "Piu' Basso", "Basso", "Medio", "Alto", "Piu' Alto", "Molto Alto", "Il maggiore", "Non livellare" }),
                ("Nome", "Nível Externo") => ("Sim", "Não", "d", "h", "m", "s", "mes", "e",
                    new[] { "O Mais Breve Possível", "O Mais Tarde Possível", "Deve Iniciar Em", "Deve Terminar Em", "Não Iniciar Antes De", "Não Iniciar Depois De", "Não Terminar Antes De", "Não Terminar Depois De" },
                    new[] { "Muito Baixa", "Muito Baixo", "Lower", "Baixo", "Média", "Alta", "Higher", "Muito Alta", "Altíssimo", "Não Nivelar" }),
                ("Nombre", "Nivel de Esquema") => ("Sí", "No", "d", "h", "m", "s", "ms", "e",
                    new[] { "Lo antes posible", "Lo más tarde posible", "Debe comenzar el", "Debe finalizar el", "No comenzar antes del", "No comenzar después del", "No finalizar antes del", "No finalizar después del" },
                    new[] { "Mí\u00adnima", "Muy Baja", "Más Baja", "Baja", "Media", "Alta", "Más Alta", "Muy Alta", "Máxima", "No Redistribuir" }),
                _ => null
            };
            return;
        }
    }

    internal int ConstraintIndex(string value) => LocalIndex(_terms?.Constraints, value);
    internal int PriorityIndex(string value) => LocalIndex(_terms?.Priorities, value);
    private static int LocalIndex(string[]? terms, string value) => terms == null ? -1 :
        Array.FindIndex(terms, term => term.Equals(value, StringComparison.OrdinalIgnoreCase));

    internal bool Flag(string value) {
        if (_terms is { } terms) {
            // The Spanish producer writes a trailing soft hyphen after Sí.
            if (value.Equals(terms.Yes, StringComparison.OrdinalIgnoreCase) || (terms.Yes == "Sí" && value == "Sí\u00ad")) return true;
            if (value.Equals(terms.No, StringComparison.OrdinalIgnoreCase)) return false;
        }
        return value.ToUpperInvariant() switch {
            "1" or "YES" or "TRUE" => true, "0" or "NO" or "FALSE" => false,
            _ => throw new InvalidDataException("Invalid MPX flag: " + value)
        };
    }
    internal ProjectDuration Duration(string value, int? defaultUnit = null) {
        value = value.Trim();
        if (_terms is { } terms && value.Length > 1) {
            int length = value.EndsWith("?", StringComparison.Ordinal) ? value.Length - 1 : value.Length;
            int first = length;
            while (first > 0 && char.IsLetter(value[first - 1])) first--;
            if (first < length && length - first <= 4) {
                string suffix = value.Substring(first, length - first).ToLowerInvariant();
                // French appends the elapsed marker. The other four producers prepend it.
                bool french = terms.Day == "j";
                bool localElapsed = suffix.Length > 1 && (french ? suffix.EndsWith(terms.Elapsed, StringComparison.Ordinal)
                    : suffix.StartsWith(terms.Elapsed, StringComparison.Ordinal));
                if (localElapsed) suffix = suffix.Substring(french ? 0 : 1, suffix.Length - 1);
                string? normalized = suffix == terms.Minute ? "m" : suffix == terms.Hour ? "h" :
                    suffix == terms.Day ? "d" : suffix == terms.Week ? "w" : suffix == terms.Month ? "mo" : null;
                if (normalized != null)
                    value = value.Substring(0, first) + (localElapsed ? "e" : "") + normalized + value.Substring(length);
            }
        }
        var match = Regex.Match(value, @"^\s*([+-]?[\d.,]+)\s*(e?)(min(?:ute)?s?|m|h(?:our)?s?|d(?:ay)?s?|w(?:eek)?s?|mon|mo(?:nth)?s?)?\s*(\?)?\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));
        if (!match.Success) throw new InvalidDataException("Invalid MPX duration: " + value);
        string unit = match.Groups[3].Value.ToLowerInvariant();
        var kind = unit.Length == 0 ? (ProjectDurationUnit)(defaultUnit ?? DefaultDurationUnit) :
            unit.StartsWith("mo", StringComparison.Ordinal) ? ProjectDurationUnit.Month : unit[0] switch {
                'm' => ProjectDurationUnit.Minute, 'h' => ProjectDurationUnit.Hour, 'd' => ProjectDurationUnit.Day, 'w' => ProjectDurationUnit.Week,
                _ => throw new InvalidDataException("Unknown MPX duration unit.")
            };
        bool elapsed = match.Groups[2].Success && match.Groups[2].Length != 0;
        return ProjectDuration.FromDecodedValue(Number(match.Groups[1].Value), kind, elapsed, match.Groups[4].Success,
            ProjectTimeUnits.MinutesPerUnit(kind, elapsed, MinutesPerDay, MinutesPerWeek));
    }
    internal decimal Minutes(ProjectDuration value) => value.Minutes(ProjectTimeUnits.MinutesPerUnit(value.Unit, value.IsElapsed, MinutesPerDay, MinutesPerWeek));
    internal decimal Ticks(ProjectDuration value) => value.Ticks(ProjectTimeUnits.MinutesPerUnit(value.Unit, value.IsElapsed, MinutesPerDay, MinutesPerWeek));
    internal ProjectWork Work(string value) {
        var duration = Duration(value, DefaultWorkUnit); decimal ticks = Ticks(duration);
        return ticks == decimal.Truncate(ticks) && ticks >= 0 && ticks <= long.MaxValue
            ? ProjectWork.FromTicks((long)ticks) : new ProjectWork(Minutes(duration));
    }
    internal ProjectUnits Units(string value) => value.EndsWith("%", StringComparison.Ordinal)
        ? ProjectUnits.Percent(Number(value.Substring(0, value.Length - 1))) : ProjectUnits.Fraction(Number(value));
    internal decimal Rate(string value) {
        int slash = value.LastIndexOf('/');
        if (slash < 0) return Money(value);
        decimal minutes = Minutes(Duration("1" + value.Substring(slash + 1)));
        if (minutes <= 0) throw new InvalidDataException("Invalid MPX rate unit.");
        return checked(Money(value.Substring(0, slash)) * 60 / minutes);
    }
    private DateTimeFormatInfo DateFormat(bool localized = true) {
        var format = (DateTimeFormatInfo)Invariant.DateTimeFormat.Clone();
        format.Calendar = new GregorianCalendar { TwoDigitYearMax = 2029 };
        format.DateSeparator = DateSeparator; format.TimeSeparator = TimeSeparator;
        format.AMDesignator = Am; format.PMDesignator = Pm;
        if (localized && _terms?.Day == "t") format.AbbreviatedDayNames = new[] { "So", "Mo", "Di", "Mi", "Do", "Fr", "Sa" };
        return format;
    }
    internal DateTime Date(string value) {
        string date = DateOrder switch { 0 => "M/d/", 1 => "d/M/", 2 => "", _ => throw new InvalidDataException("Invalid MPX date order.") };
        var numeric = DateOrder == 2 ? new[] { "yyyy/M/d", "yy/M/d" } : new[] { date + "yyyy", date + "yy" };
        var baseDates = numeric.Concat(new[] { "d MMMM yyyy", "d MMM yyyy", "d MMMM yy", "d MMM yy", "MMMM d yyyy", "MMM d yyyy", "d-MMM-yyyy", "d-MMM-yy" });
        var dates = baseDates.SelectMany(pattern => new[] { pattern, "ddd " + pattern, "dddd " + pattern, "ddd, " + pattern, "dddd, " + pattern });
        var formats = _terms?.Day == "t" ? new[] { DateFormat(), DateFormat(false) } : new[] { DateFormat() };
        foreach (var format in formats)
        foreach (string pattern in dates) {
            // A date-only record retains midnight. The declared default clock remains a
            // separate setting; loading does not apply application scheduling defaults.
            if (DateTime.TryParseExact(value, pattern, format, DateTimeStyles.AllowWhiteSpaces, out var result)) return result.Date;
            foreach (string time in new[] { " H:m", " H:m:s", " h:m tt", " h:m:s tt", " h tt" })
                if (DateTime.TryParseExact(value, pattern + time, format, DateTimeStyles.AllowWhiteSpaces, out result)) return DateTime.SpecifyKind(result, DateTimeKind.Unspecified);
        }
        throw new InvalidDataException("Invalid MPX date for the declared date order: " + value);
    }
    internal TimeSpan Time(string value) {
        if (DateTime.TryParseExact(value, new[] { "H:m", "H:m:s", "h:m tt", "h:m:s tt", "h tt" }, DateFormat(), DateTimeStyles.AllowWhiteSpaces | DateTimeStyles.NoCurrentDateDefault, out var result))
            return result.TimeOfDay;
        throw new InvalidDataException("Invalid MPX clock time: " + value);
    }
    internal static string Text(object? value) => value switch {
        null => "", bool flag => flag ? "Yes" : "No", DateTime date => date.ToString("yyyy/MM/dd HH:mm", Invariant),
        TimeSpan time => time.ToString(@"hh\:mm", Invariant),
        ProjectDuration duration => duration.Value.ToString(Invariant) + (duration.IsElapsed ? "e" : "") +
            (duration.Unit switch { ProjectDurationUnit.Minute => "m", ProjectDurationUnit.Hour => "h", ProjectDurationUnit.Day => "d", ProjectDurationUnit.Week => "w", _ => "mon" }) + (duration.IsEstimated ? "?" : ""),
        ProjectWork work => work.Minutes.ToString(Invariant) + "m", ProjectUnits units => units.Value.ToString(Invariant),
        double or float => OfficeIMO.OfficeRoundTripNumberText.FormatObject(value, Invariant)!,
        IFormattable number => number.ToString(null, Invariant), _ => value.ToString() ?? ""
    };
}
