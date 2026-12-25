namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    /// <summary>Two changes of the clocks a year, over fifty years. A series that needs more is reported instead.</summary>
    private const int MaxWrittenEnds = 100;

    /// <summary>
    /// The occurrences of an Outlook series during which the clocks change. Outlook ends them at the usual clock time, while a
    /// calendar gives each occurrence the length of the first, so each of these is written with its own end.
    /// </summary>
    private sealed class SeriesEnds {
        internal static SeriesEnds None { get; } = new SeriesEnds();

        internal List<OutlookRecurrenceIcsException> Occurrences { get; } = new List<OutlookRecurrenceIcsException>();
        /// <summary>Whether there are more than can be written.</summary>
        internal bool IsIncomplete { get; private set; }
        /// <summary>Whether the end of the first occurrence does not give the length of the others.</summary>
        internal bool StartsWithOther { get; private set; }

        internal static SeriesEnds Find(OutlookRecurrence recurrence, OutlookTimeZoneDefinition? timeZone, IcsTemporalValue start) {
            if (timeZone == null || start.Kind != IcsTemporalValueKind.ZonedDateTime || recurrence.Duration <= TimeSpan.Zero ||
                recurrence.Duration.Ticks % TimeSpan.TicksPerDay == 0 || timeZone.Rules.Count == 1 && !timeZone.Rules[0].HasDaylightSaving) return None;
            var result = new SeriesEnds();
            try {
                SeriesTime series = ReadSeriesTime(timeZone, start);
                var span = new IcsSpan(0, recurrence.Duration.Ticks);
                result.StartsWithOther = series.ToUtcTicks(series.Start.Add(recurrence.Duration)) != series.GetEndTicks(series.Start, span);
                bool isEndless = recurrence.RangeKind == OutlookRecurrenceRangeKind.NoEnd;
                HashSet<DateTime> dates = series.FindOtherEnds(recurrence, span, isWhole: !isEndless);
                result.IsIncomplete = dates.Count > 0 && isEndless || dates.Count > MaxWrittenEnds;
                if (result.IsIncomplete) return result;
                foreach (DateTime occurrence in dates.OrderBy(date => date).Select(date => date.Add(series.Start.TimeOfDay))) {
                    IcsTemporalValue original = OutlookRecurrenceIcsConverter.ToTemporal(occurrence, start.TimeZoneId, dateOnly: false);
                    result.Occurrences.Add(new OutlookRecurrenceIcsException {
                        OriginalStart = original, Start = original,
                        End = OutlookRecurrenceIcsConverter.ToTemporal(series.GetClockEnd(occurrence, recurrence.Duration), start.TimeZoneId, dateOnly: false)
                    });
                }
                return result;
            } catch (Exception exception) when (exception is InvalidOperationException or ArgumentException or NotSupportedException or InvalidDataException) {
                return None; // The pattern or its time zone is incomplete, which their conversion reports.
            }
        }

        /// <summary>Reads the time zone as a calendar program would from the calendar that is written.</summary>
        private static SeriesTime ReadSeriesTime(OutlookTimeZoneDefinition timeZone, IcsTemporalValue start) {
            var output = new EmailContentLineOutput(long.MaxValue, CancellationToken.None);
            AppendLine(output, "BEGIN:VCALENDAR");
            WriteTimeZone(output, timeZone, start.Value.Year);
            AppendLine(output, "END:VCALENDAR");
            string text = output.ToString();
            return new SeriesTime(start, new IcsCalendarZones(IcsDocument.Parse(text, ContentLineLoadOptions.ForOwnOutput(Encoding.UTF8.GetBytes(text)))));
        }
    }

    /// <summary>Tells whether a calendar made from the item has occurrences that end at another time than in Outlook.</summary>
    internal static bool HasUnwrittenSeriesEnds(EmailDocument document) {
        OutlookAppointment appointment = document.Appointment!;
        if (!(appointment.Recurrence is OutlookRecurrence recurrence) || appointment.IsAllDay == true || GetMethod(document) == "COUNTER" ||
            HasOpaqueAppointmentState(appointment)) return false;
        OutlookTimeZoneDefinition? timeZone = ResolveSeriesTimeZone(appointment, recurrence, out string? id);
        return SeriesEnds.Find(recurrence, timeZone, OutlookRecurrenceIcsConverter.ToTemporal(GetFirstOccurrence(recurrence), id, dateOnly: false)).IsIncomplete;
    }

    /// <summary>Formats an exact length. A length in days would follow the clock.</summary>
    private static string FormatExact(TimeSpan value) => string.Concat("PT", ((long)value.TotalHours).ToString(CultureInfo.InvariantCulture), "H",
        value.Minutes == 0 && value.Seconds == 0 ? string.Empty : value.Minutes.ToString(CultureInfo.InvariantCulture) + "M",
        value.Seconds == 0 ? string.Empty : value.Seconds.ToString(CultureInfo.InvariantCulture) + "S");
}
