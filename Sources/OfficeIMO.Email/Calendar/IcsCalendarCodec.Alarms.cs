namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static readonly HashSet<string> CommonAlarmTexts = new HashSet<string>(StringComparer.OrdinalIgnoreCase) {
        "Reminder", "Alarm", "Event reminder", "This is an event reminder"
    };

    /// <summary>Outlook has one reminder. A calendar can have any number of alarms, also ones that send mail or do nothing.</summary>
    private static void ApplyReminder(CalendarItem item, OutlookReminder reminder, DateTimeOffset? start, DateTimeOffset? end,
        IcsCalendarZones zones, IList<EmailDiagnostic> diagnostics, string location) {
        IcsAlarm alarm = IcsAlarm.Find(item.Component);
        reminder.IsSet = alarm.IsSet ?? ParseBoolean(GetValue(item.Properties, "X-OFFICEIMO-REMINDER-SET"));
        reminder.Time = ParseDate(GetProperty(item.Properties, "X-OFFICEIMO-REMINDER-TIME"), diagnostics, location, out _);
        reminder.SignalTime = ParseDate(GetProperty(item.Properties, "X-OFFICEIMO-REMINDER-SIGNAL-TIME"), diagnostics, location, out _);
        if (alarm.IsSet != true) return;

        // Outlook plays the sound of its settings unless the item says that it has its own setting.
        if (alarm.Action == "AUDIO") reminder.Override = reminder.PlaySound = true;
        if (alarm.IsAbsolute) {
            reminder.SignalTime ??= ParseDate(alarm.Trigger, diagnostics, location, out _);
            return;
        }
        // Outlook counts the minutes, so a day before is 23 or 25 hours when the clocks change in it. A series has one number for
        // all occurrences, of which most have days of 24 hours.
        IcsClock? clock = item.Component.GetFirstProperty("RRULE") == null
            ? zones.FindClock(item.Component.GetTemporalValue("DTSTART")?.TimeZoneId ?? item.Component.GetTemporalValue("DUE")?.TimeZoneId) : null;
        long first = (start ?? end ?? DeterministicEpoch).UtcTicks;
        if (!(alarm.GetTime(first, (end ?? start ?? DeterministicEpoch).UtcTicks, clock ?? IcsCalendarZones.UtcClock) is long time)) return;
        bool incomplete = false;
        reminder.DeltaMinutes = IcsDurationCodec.ToWholeMinutes(TimeSpan.FromTicks(first - time), diagnostics, location, ref incomplete);
    }

    private static bool IsUsualAlarmText(string value, IReadOnlyList<IcsProperty> properties) {
        string text = ContentLineText.Unescape(value).Trim();
        return text.Length == 0 || CommonAlarmTexts.Contains(text) ||
            string.Equals(text, ContentLineText.Unescape(GetValue(properties, "SUMMARY")).Trim(), StringComparison.Ordinal) ||
            string.Equals(text, ContentLineText.Unescape(GetValue(properties, "DESCRIPTION")).Trim(), StringComparison.Ordinal);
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

        /// <summary>
        /// Gets when the alarm of an occurrence goes off, or null without a usable trigger. Days and weeks follow the clock, and
        /// hours are exact.
        /// </summary>
        internal long? GetTime(long startUtcTicks, long endUtcTicks, IcsClock clock) {
            if (Trigger == null) return null;
            if (IsAbsolute) {
                return IcsTemporalValue.TryParseValue(Trigger.Value, "DATE-TIME", null, out IcsTemporalValue value) &&
                    value.Kind == IcsTemporalValueKind.UtcDateTime ? value.Value.Ticks : (long?)null;
            }
            string text = Trigger.Value.Trim();
            bool isBefore = text.StartsWith("-", StringComparison.Ordinal);
            if (!IcsSpan.TryRead(isBefore ? text.Substring(1) : text, out IcsSpan span)) {
                if (!(IcsDurationCodec.Parse(text) is TimeSpan exact) || exact == TimeSpan.MinValue) return null;
                span = new IcsSpan(0, exact.Duration().Ticks);
            }
            long time = IsRelatedToEnd ? endUtcTicks : startUtcTicks;
            int sign = isBefore ? -1 : 1;
            if (Math.Max(span.Days, span.ExactTicks / TimeSpan.TicksPerDay) > 3652059) return null;
            if (span.Days != 0) {
                long local = clock.ToLocal(time).Ticks + sign * span.Days * TimeSpan.TicksPerDay;
                if (local != IcsClock.Clamp(local)) return null;
                time = clock.Resolve(new DateTime(local)).UtcTicks;
            }
            return time + sign * span.ExactTicks;
        }

        /// <summary>Gets the minutes between the alarm and the start of one occurrence, or null when Outlook cannot store them.</summary>
        internal int? GetWholeMinutesBefore(long startUtcTicks, long endUtcTicks, IcsClock clock) {
            if (!(GetTime(startUtcTicks, endUtcTicks, clock) is long time)) return null;
            long before = startUtcTicks - time;
            return before % TimeSpan.TicksPerMinute == 0 && Math.Abs(before / TimeSpan.TicksPerMinute) < int.MaxValue
                ? (int)(before / TimeSpan.TicksPerMinute) : (int?)null;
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
        DateTimeOffset? absoluteTime, string? subject, bool hasSound) {
        if (isSet != true) {
            AppendBoolean(output, "X-OFFICEIMO-REMINDER-SET", isSet);
            return;
        }
        AppendLine(output, "BEGIN:VALARM");
        AppendLine(output, hasSound ? "ACTION:AUDIO" : "ACTION:DISPLAY");
        if (!hasSound) AppendText(output, "DESCRIPTION", string.IsNullOrWhiteSpace(subject) ? "Reminder" : subject);
        if (deltaMinutes.HasValue) AppendLine(output, string.Concat("TRIGGER:",
            FormatExact(-(long)deltaMinutes.Value)));
        else if (absoluteTime.HasValue) AppendLine(output,
            string.Concat("TRIGGER;VALUE=DATE-TIME:", FormatUtc(absoluteTime.Value)));
        else AppendLine(output, "TRIGGER:PT0S");
        AppendLine(output, "END:VALARM");
    }
    /// <summary>Writes minutes as hours and minutes, because a day in a duration follows the clock and can have 23 or 25 hours.</summary>
    private static string FormatExact(long minutes) {
        long length = Math.Abs(minutes);
        string text = (minutes < 0 ? "-PT" : "PT") + (length >= 60 ? (length / 60).ToString(CultureInfo.InvariantCulture) + "H" : string.Empty);
        return length % 60 != 0 ? text + (length % 60).ToString(CultureInfo.InvariantCulture) + "M" : length == 0 ? "PT0S" : text;
    }

    /// <summary>The sound of a reminder only counts when the item overrides the setting of its owner.</summary>
    private static bool HasSound(OutlookReminder reminder) => reminder.PlaySound == true && reminder.Override == true;
}
