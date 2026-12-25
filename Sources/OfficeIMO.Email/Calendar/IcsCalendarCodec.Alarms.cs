namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static readonly HashSet<string> CommonAlarmTexts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Reminder", "Alarm", "Event reminder", "This is an event reminder"
    };

    /// <summary>Outlook has one reminder. A calendar can have any number of alarms, also ones that send mail or do nothing.</summary>
    private static void ApplyReminder(CalendarItem item, OutlookReminder reminder, DateTimeOffset? start, DateTimeOffset? end,
        EmailDocument document, IList<EmailDiagnostic> diagnostics, string location) {
        IcsAlarm alarm = IcsAlarm.Find(item.Component);
        reminder.IsSet = alarm.IsSet ?? ParseBoolean(GetValue(item.Properties, "X-OFFICEIMO-REMINDER-SET"));
        reminder.Time = ParseDate(GetProperty(item.Properties, "X-OFFICEIMO-REMINDER-TIME"), diagnostics, location, out _);
        reminder.SignalTime = ParseDate(GetProperty(item.Properties, "X-OFFICEIMO-REMINDER-SIGNAL-TIME"), diagnostics, location, out _);
        if (alarm.IsSet != true) return;

        ReportAlarmLosses(alarm, item.Properties, document, string.Empty);
        if (alarm.IsAbsolute) {
            reminder.SignalTime ??= ParseDate(alarm.Trigger, diagnostics, location, out _);
            return;
        }
        TimeSpan? before = alarm.GetTimeBefore(end - start ?? TimeSpan.Zero);
        if (alarm.IsRelatedToEnd) Lose(document, "TRIGGER;RELATED=END");
        if (!before.HasValue) {
            Lose(document, "TRIGGER");
            return;
        }
        bool incomplete = false;
        reminder.DeltaMinutes = IcsDurationCodec.ToWholeMinutes(before.Value, diagnostics, location, ref incomplete);
        if (incomplete) Lose(document, "TRIGGER");
    }

    private static void ReportAlarmLosses(IcsAlarm alarm, IReadOnlyList<IcsProperty> properties, EmailDocument document, string suffix) {
        if (alarm.IsSet != true) return;
        if (alarm.HasOthers) Lose(document, "another VALARM" + suffix);
        if (alarm.Action is not ("DISPLAY" or "AUDIO")) Lose(document, "VALARM;ACTION=" + alarm.Action + suffix);
        foreach (IcsProperty property in alarm.Properties) {
            string name = property.Name;
            bool isText = name == "DESCRIPTION" && !IsUsualAlarmText(property.Value, properties);
            if (isText || name is not ("ACTION" or "TRIGGER" or "DESCRIPTION" or "UID" or "ACKNOWLEDGED") &&
                !name.StartsWith("X-", StringComparison.Ordinal)) Lose(document, "VALARM/" + name + suffix);
        }
    }

    private static bool IsUsualAlarmText(string value, IReadOnlyList<IcsProperty> properties) {
        string text = Unescape(value).Trim();
        return text.Length == 0 || CommonAlarmTexts.Contains(text) ||
            string.Equals(text, Unescape(GetValue(properties, "SUMMARY")).Trim(), StringComparison.Ordinal) ||
            string.Equals(text, Unescape(GetValue(properties, "DESCRIPTION")).Trim(), StringComparison.Ordinal);
    }

    private sealed class IcsAlarm {
        private IcsAlarm(bool? isSet, IReadOnlyList<IcsProperty> properties, bool hasOthers) {
            IsSet = isSet;
            Properties = properties;
            HasOthers = hasOthers;
        }

        /// <summary>True with a usable alarm, false when the calendar turns the reminder off, null when it says nothing.</summary>
        internal bool? IsSet { get; }
        internal IReadOnlyList<IcsProperty> Properties { get; }
        internal bool HasOthers { get; }
        internal string Action => ReadAction(Properties);
        internal IcsProperty? Trigger => GetProperty(Properties, "TRIGGER");
        internal bool IsAbsolute => Trigger != null && Trigger.Parameters.TryGetValue("VALUE", out string? type) &&
            type.Equals("DATE-TIME", StringComparison.OrdinalIgnoreCase);
        internal bool IsRelatedToEnd => Trigger != null && Trigger.Parameters.TryGetValue("RELATED", out string? related) &&
            related.Equals("END", StringComparison.OrdinalIgnoreCase);

        /// <summary>Prefers an alarm that shows or plays something, as Outlook's reminder does, then the first of the rest.</summary>
        internal static IcsAlarm Find(ContentLineComponent component) {
            List<IcsProperty>[] alarms = component.GetComponents("VALARM").Select(ToProperties).ToArray();
            // Apple writes ACTION:NONE with a date in 1976 to say that there is no default reminder.
            List<IcsProperty>[] usable = alarms.Where(alarm => ReadAction(alarm) != "NONE").ToArray();
            if (usable.Length == 0) return new IcsAlarm(alarms.Length == 0 ? null : false, Array.Empty<IcsProperty>(), hasOthers: false);
            return new IcsAlarm(true, usable.FirstOrDefault(alarm => ReadAction(alarm) == "DISPLAY") ??
                usable.FirstOrDefault(alarm => ReadAction(alarm) == "AUDIO") ?? usable[0], usable.Length > 1);
        }

        internal TimeSpan? GetTimeBefore(TimeSpan duration) {
            if (IsAbsolute || !(IcsDurationCodec.Parse(Trigger?.Value) is TimeSpan trigger)) return null;
            try {
                return IsRelatedToEnd ? trigger.Negate() - duration : trigger.Negate();
            } catch (OverflowException) {
                return null;
            }
        }

        /// <summary>Gets the minutes between the alarm and the start of one occurrence, or null when Outlook cannot store them.</summary>
        internal int? GetWholeMinutesBefore(long startUtcTicks, long endUtcTicks) {
            TimeSpan? before = !IsAbsolute ? GetTimeBefore(TimeSpan.FromTicks(endUtcTicks - startUtcTicks))
                : IcsTemporalValue.TryParseValue(Trigger!.Value, "DATE-TIME", null, out IcsTemporalValue value) &&
                    value.Kind == IcsTemporalValueKind.UtcDateTime ? TimeSpan.FromTicks(startUtcTicks - value.Value.Ticks)
                : (TimeSpan?)null;
            return before.HasValue && before.Value.Ticks % TimeSpan.TicksPerMinute == 0 && Math.Abs(before.Value.TotalMinutes) < int.MaxValue
                ? (int)before.Value.TotalMinutes : (int?)null;
        }

        private static string ReadAction(IReadOnlyList<IcsProperty> alarm) =>
            GetValue(alarm, "ACTION")?.Trim().ToUpperInvariant() ?? "DISPLAY";
    }

    private static void WriteReminderMetadata(EmailContentLineOutput output, DateTimeOffset? reminderTime,
        DateTimeOffset? reminderSignalTime) {
        AppendDateTime(output, "X-OFFICEIMO-REMINDER-TIME", reminderTime);
        AppendDateTime(output, "X-OFFICEIMO-REMINDER-SIGNAL-TIME", reminderSignalTime);
    }

    private static void WriteAlarm(EmailContentLineOutput output, bool? isSet, int? deltaMinutes,
        DateTimeOffset? absoluteTime, string? subject) {
        if (isSet != true) {
            AppendBoolean(output, "X-OFFICEIMO-REMINDER-SET", isSet);
            return;
        }
        AppendLine(output, "BEGIN:VALARM");
        AppendLine(output, "ACTION:DISPLAY");
        AppendText(output, "DESCRIPTION", string.IsNullOrWhiteSpace(subject) ? "Reminder" : subject);
        if (deltaMinutes.HasValue) AppendLine(output, string.Concat("TRIGGER:",
            IcsDurationCodec.Format(TimeSpan.FromMinutes(-(double)deltaMinutes.Value))));
        else if (absoluteTime.HasValue) AppendLine(output,
            string.Concat("TRIGGER;VALUE=DATE-TIME:", FormatUtc(absoluteTime.Value)));
        else AppendLine(output, "TRIGGER:PT0S");
        AppendLine(output, "END:VALARM");
    }
}
