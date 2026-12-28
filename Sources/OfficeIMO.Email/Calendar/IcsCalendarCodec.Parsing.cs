namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    /// <summary>Reads the properties of a component, without those of the components inside it.</summary>
    private static List<IcsProperty> ToProperties(ContentLineComponent component) {
        var result = new List<IcsProperty>(component.Properties.Count);
        foreach (ContentLineProperty source in component.Properties) {
            string name = source.Group == null ? source.Name : string.Concat(source.Group, ".", source.Name);
            var property = new IcsProperty(name.ToUpperInvariant(), source.Value);
            foreach (ContentLineParameter parameter in source.Parameters) {
                if (parameter.Values.Count > 0)
                    property.SetParameter(parameter.Name, parameter.Values.Count == 1 ? parameter.Values[0] ?? string.Empty : string.Join(",", parameter.Values));
            }
            result.Add(property);
        }
        return result;
    }

    private static DateTimeOffset? ParseDate(IcsProperty? property, IList<EmailDiagnostic> diagnostics,
        string location, out bool isDateOnly, IcsCalendarZones? zones = null) {
        isDateOnly = property != null && property.Parameters.TryGetValue("VALUE", out string? valueType) &&
            string.Equals(valueType, "DATE", StringComparison.OrdinalIgnoreCase);
        if (property == null || string.IsNullOrWhiteSpace(property.Value)) return null;
        string value = property.Value.Trim();
        if (isDateOnly && DateTime.TryParseExact(value, "yyyyMMdd", CultureInfo.InvariantCulture,
            DateTimeStyles.None, out DateTime date)) return new DateTimeOffset(date, TimeSpan.Zero);
        if (DateTimeOffset.TryParseExact(value, new[] { "yyyyMMdd'T'HHmmss'Z'", "yyyyMMdd'T'HHmm'Z'" },
            CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal,
            out DateTimeOffset utc)) return utc;
        if (DateTime.TryParseExact(value, new[] { "yyyyMMdd'T'HHmmss", "yyyyMMdd'T'HHmm" },
            CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime local)) {
            if (property.Parameters.TryGetValue("TZID", out string? timeZoneId)) {
                if (zones?.FindClock(timeZoneId) is IcsClock clock) return ToDateTimeOffset(local, clock.Resolve(local).UtcTicks);
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_TIMEZONE_UNRESOLVED",
                    string.Concat("The iCalendar time zone '", timeZoneId,
                        "' could not be resolved and the local clock value was interpreted as UTC."),
                    OfficeDiagnosticSeverity.Warning, location));
                return new DateTimeOffset(local, TimeSpan.Zero);
            }
            diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_FLOATING_TIME",
                "A floating iCalendar time could not be associated with a known time zone and was interpreted as UTC.",
                OfficeDiagnosticSeverity.Warning, location));
            return new DateTimeOffset(local, TimeSpan.Zero);
        }
        diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_DATE_INVALID",
            string.Concat("The iCalendar value '", value, "' could not be parsed."),
            OfficeDiagnosticSeverity.Warning, location));
        return null;
    }

    /// <summary>Keeps the local time with its offset. .NET has no offsets with seconds, which old local mean times use.</summary>
    private static DateTimeOffset ToDateTimeOffset(DateTime local, long utcTicks) {
        long offset = local.Ticks - utcTicks;
        return offset % TimeSpan.TicksPerMinute == 0 && Math.Abs(offset) <= 14 * TimeSpan.TicksPerHour
            ? new DateTimeOffset(DateTime.SpecifyKind(local, DateTimeKind.Unspecified), new TimeSpan(offset))
            : new DateTimeOffset(utcTicks, TimeSpan.Zero);
    }

    private static int? ReadBusyStatus(IReadOnlyList<IcsProperty> properties) {
        int? transparency = ParseTransparency(GetValue(properties, "TRANSP"));
        bool isTentative = string.Equals(GetValue(properties, "STATUS")?.Trim(), "TENTATIVE", StringComparison.OrdinalIgnoreCase);
        return ParseBusyStatus(GetValue(properties, "X-MICROSOFT-CDO-BUSYSTATUS")) ?? (isTentative && transparency != 0 ? TentativeBusyStatus : transparency);
    }
}
