using OfficeIMO.Email;
using Xunit;

namespace OfficeIMO.Email.Tests;

public sealed class OutlookRecurrenceIcsConverterTests {
    private const string MicrosoftWeeklyWithException =
        "043004300B2001000000C0210000010000000000000032000000222000000C0000000000000001000000A096BC0C" +
        "01000000A096BC0C8020BC0C20ADBC0C0630000009300000580200007602000001003499BC0C5299BC0CF898BC0C" +
        "11002200210053696D706C6520526563757272656E6365207769746820657863657074696F6E730800070033342F" +
        "34313431000000000400000000000000000000003499BC0C5299BC0CF898BC0C2100530069006D0070006C006500" +
        "200052006500630075007200720065006E0063006500200077006900740068002000650078006300650070007400" +
        "69006F006E0073000700330034002F0034003100340031000000000000000000";

    private const string MicrosoftPacificRecurrenceDefinition =
        "0201300002001500500061006300690066006900630020005300740061006E0064006100720064002000540069006D00" +
        "6500020002013E000000D6070000000000000000000000000000E001000000000000C4FFFFFF00000A00000005000200" +
        "0000000000000000040000000100020000000000000002013E000300D7070000000000000000000000000000E00100" +
        "0000000000C4FFFFFF00000B0000000100020000000000000000000300000002000200000000000000";

    [Fact]
    public void ExportsMicrosoftSeriesWithoutTreatingModifiedOccurrenceAsDeleted() {
        OutlookRecurrence recurrence = OutlookRecurrenceBinary.DecodeAppointment(
            FromHex(MicrosoftWeeklyWithException));
        recurrence.TimeZoneId = "Pacific Standard Time";

        OutlookRecurrenceIcsExportResult result = recurrence.ToIcs(new OutlookRecurrenceIcsExportOptions {
                TimeZone = OutlookTimeZoneBinary.DecodeDefinition(
                    FromHex(MicrosoftPacificRecurrenceDefinition))
            });

        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.False(result.Report.HasLoss);
        Assert.Equal("FREQ=WEEKLY;BYDAY=MO,TH,FR;COUNT=12;WKST=SU", result.Rule!.ToString());
        Assert.Empty(result.ExcludedDates);
        IcsRecurrenceOverride exception = Assert.Single(result.Exceptions);
        Assert.Equal(IcsTemporalValueKind.ZonedDateTime, exception.OriginalStart.Kind);
        Assert.Equal("Pacific Standard Time", exception.OriginalStart.TimeZoneId);
        Assert.Equal(new DateTime(2007, 4, 16, 10, 0, 0), exception.OriginalStart.Value);
        Assert.Equal(new DateTime(2007, 4, 16, 11, 0, 0), exception.Start.Value);
        Assert.Equal("Simple Recurrence with exceptions", exception.Subject);
    }

    [Fact]
    public void ExportNamesTheTextOfAChangedOccurrenceAndImportKeepsIt() {
        OutlookRecurrence recurrence = OutlookRecurrenceBinary.DecodeAppointment(FromHex(MicrosoftWeeklyWithException));
        recurrence.Exceptions[0].Description = "Only today";

        OutlookRecurrenceIcsExportResult result = OutlookRecurrenceIcsConverter.Export(recurrence);

        OfficeDiagnostic issue = Assert.Single(result.Report.Diagnostics);
        Assert.Equal("ICAL_EXCEPTION_DESCRIPTION_OMITTED", issue.Code);
        Assert.Equal(OfficeConversionLossKind.Omission, issue.LossKind);
        Assert.True(result.Report.HasLoss);
        var options = new OutlookRecurrenceIcsImportOptions { Start = IcsTemporalValue.Floating(recurrence.Start), Duration = recurrence.Duration };
        options.Exceptions.Add(result.Exceptions[0]);
        Assert.Equal("Only today", OutlookRecurrenceIcsConverter.Import(result.Rule!, options).Recurrence!.Exceptions[0].Description);
    }

    [Fact]
    public void ImportsExportedRuleExceptionsAndZoneSemantics() {
        OutlookTimeZoneDefinition timeZone = OutlookTimeZoneBinary.DecodeDefinition(
            FromHex(MicrosoftPacificRecurrenceDefinition));
        OutlookRecurrence source = OutlookRecurrenceBinary.DecodeAppointment(
            FromHex(MicrosoftWeeklyWithException));
        source.TimeZoneId = timeZone.KeyName;
        OutlookRecurrenceIcsExportResult exported = source.ToIcs(new OutlookRecurrenceIcsExportOptions { TimeZone = timeZone });
        var options = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Zoned(source.Start, timeZone.KeyName!),
            Duration = source.Duration,
            TimeZone = timeZone
        };
        foreach (IcsTemporalValue value in exported.ExcludedDates) options.ExcludedDates.Add(value);
        foreach (IcsRecurrenceOverride value in exported.Exceptions) options.Exceptions.Add(value);

        OutlookRecurrenceIcsImportResult result = exported.Rule!.ToOutlookRecurrence(options);

        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal(source.Frequency, result.Recurrence!.Frequency);
        Assert.Equal(source.DaysOfWeek, result.Recurrence.DaysOfWeek);
        Assert.Equal(12, result.Recurrence.OccurrenceCount);
        Assert.Equal("Pacific Standard Time", result.Recurrence.TimeZoneId);
        Assert.Equal(new DateTime(2007, 4, 16, 11, 0, 0),
            Assert.Single(result.Recurrence.Exceptions).Start);
    }

    [Fact]
    public void ConvertsZonedEndDateToUtcUntil() {
        OutlookTimeZoneDefinition timeZone = OutlookTimeZoneBinary.DecodeDefinition(
            FromHex(MicrosoftPacificRecurrenceDefinition));
        var recurrence = new OutlookRecurrence {
            Frequency = OutlookRecurrenceFrequency.Daily,
            PatternKind = OutlookRecurrencePatternKind.Day,
            Start = new DateTime(2007, 7, 15, 10, 0, 0),
            Duration = TimeSpan.FromMinutes(30),
            RangeKind = OutlookRecurrenceRangeKind.EndDate,
            EndDate = new DateTime(2007, 7, 20),
            TimeZoneId = "Pacific Standard Time"
        };

        OutlookRecurrenceIcsExportResult result = recurrence.ToIcs(new OutlookRecurrenceIcsExportOptions { TimeZone = timeZone });

        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal("20070720T170000Z", result.Rule!.GetValue("UNTIL"));
    }

    [Fact]
    public void ImportPreservesDateTimeUntilOccurrenceBoundary() {
        IcsRecurrenceRule rule = IcsRecurrenceRule.Parse("FREQ=DAILY;UNTIL=20260703T080000");
        var options = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Floating(new DateTime(2026, 7, 1, 9, 0, 0)),
            Duration = TimeSpan.FromHours(1)
        };

        OutlookRecurrenceIcsImportResult result = rule.ToOutlookRecurrence(options);
        OutlookRecurrence recurrence = Assert.IsType<OutlookRecurrence>(result.Recurrence);
        OutlookRecurrenceExpansionResult expanded = recurrence.Expand(new OutlookRecurrenceExpansionOptions { MaxOccurrences = 10 });

        Assert.DoesNotContain(result.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.True(result.Report.HasLoss);
        Assert.Equal(new DateTime(2026, 7, 2), recurrence.EndDate);
        Assert.Equal(new[] { new DateTime(2026, 7, 1, 9, 0, 0), new DateTime(2026, 7, 2, 9, 0, 0) },
            expanded.Occurrences.Select(value => value.Start));
        Assert.Contains(result.Report.Diagnostics, issue => issue.Code == "ICAL_UNTIL_TIME_NORMALIZED");
    }

    [Fact]
    public void ReportsUnsupportedRulePartsAndRejectsUnrepresentablePattern() {
        IcsRecurrenceRule withExtension = IcsRecurrenceRule.Parse("FREQ=DAILY;X-TEST=1");
        var options = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Floating(new DateTime(2026, 1, 1, 9, 0, 0)),
            Duration = TimeSpan.FromHours(1)
        };

        OutlookRecurrenceIcsImportResult warning = withExtension.ToOutlookRecurrence(options);
        OutlookRecurrenceIcsImportResult error = IcsRecurrenceRule.Parse("FREQ=DAILY;BYDAY=MO").ToOutlookRecurrence(options);

        Assert.DoesNotContain(warning.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.True(warning.Report.HasLoss);
        OfficeDiagnostic warningIssue = Assert.Single(warning.Report.Diagnostics,
            issue => issue.Code == "ICAL_RRULE_PART_UNSUPPORTED");
        OfficeConversionReport warningReport = warning.Report;
        Assert.Equal(OfficeConversionLossKind.Omission, warningIssue.LossKind);
        Assert.Equal(OfficeConversionLossKind.Omission,
            Assert.Single(warningReport.Diagnostics,
                diagnostic => diagnostic.Code == "ICAL_RRULE_PART_UNSUPPORTED").LossKind);
        Assert.True(warningReport.HasLoss);
        Assert.ThrowsAny<OfficeConversionException>(warningReport.ThrowIfLoss);
        Assert.Null(error.Recurrence);
        Assert.Contains(error.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        OfficeDiagnostic errorIssue = Assert.Single(error.Report.Diagnostics,
            issue => issue.Code == "ICAL_DAILY_FILTER_UNSUPPORTED");
        Assert.Equal(OfficeConversionLossKind.Failure, errorIssue.LossKind);
        Assert.Equal(OfficeConversionLossKind.Failure,
            Assert.Single(error.Report.Diagnostics,
                diagnostic => diagnostic.Code == "ICAL_DAILY_FILTER_UNSUPPORTED").LossKind);
    }

    [Theory]
    [InlineData("FREQ=DAILY;BYMONTH=1", "ICAL_DAILY_FILTER_UNSUPPORTED")]
    [InlineData("FREQ=WEEKLY;BYMONTH=1", "ICAL_WEEKLY_FILTER_UNSUPPORTED")]
    [InlineData("FREQ=MONTHLY;BYMONTH=1", "ICAL_MONTHLY_BYMONTH_UNSUPPORTED")]
    public void RejectsByMonthFiltersThatOutlookWouldSilentlyBroaden(string value, string issueCode) {
        var options = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Floating(new DateTime(2026, 1, 1, 9, 0, 0)),
            Duration = TimeSpan.FromHours(1)
        };

        OutlookRecurrenceIcsImportResult result = IcsRecurrenceRule.Parse(value).ToOutlookRecurrence(options);

        Assert.Null(result.Recurrence);
        Assert.Contains(result.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.Contains(result.Report.Diagnostics, issue => issue.Code == issueCode);
    }

    [Theory]
    [InlineData(null, false)]
    [InlineData("America/New_York", true)]
    public void ZonedExclusionOfAUtcSeriesIsReported(string? timeZoneId, bool isReported) {
        // 19:30 in New York is 00:30Z on the next day, the start of the series.
        DateTime local = new DateTime(2026, 1, 1, 0, 30, 0);
        var options = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Utc(new DateTimeOffset(local, TimeSpan.Zero)), Duration = TimeSpan.FromHours(1)
        };
        options.ExcludedDates.Add(timeZoneId == null ? options.Start : IcsTemporalValue.Zoned(local.AddHours(-5), timeZoneId));

        OutlookRecurrenceIcsImportResult result = IcsRecurrenceRule.Parse("FREQ=DAILY;COUNT=3").ToOutlookRecurrence(options);

        Assert.Equal(isReported, result.Report.HasLoss);
        Assert.Equal(isReported, result.Report.Diagnostics.Any(issue => issue.Code == "ICAL_TIMEZONE_UNRESOLVED"));
    }

    [Fact]
    public void SupportsMultiYearOutlookPeriodAndExpansion() {
        var recurrence = new OutlookRecurrence {
            Frequency = OutlookRecurrenceFrequency.Yearly,
            PatternKind = OutlookRecurrencePatternKind.MonthDay,
            DayOfMonth = 6,
            Interval = 2,
            Start = new DateTime(2026, 7, 6, 9, 0, 0),
            Duration = TimeSpan.FromHours(1),
            RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount,
            OccurrenceCount = 3
        };

        OutlookRecurrence decoded = OutlookRecurrenceBinary.DecodeTask(
            OutlookRecurrenceBinary.EncodeTask(recurrence));
        OutlookRecurrenceExpansionResult expanded = decoded.Expand(new OutlookRecurrenceExpansionOptions { MaxOccurrences = 10 });

        Assert.True(decoded.StateDecoded, decoded.DecodeError);
        Assert.Equal(2, decoded.Interval);
        Assert.Equal(new[] { 2026, 2028, 2030 }, expanded.Occurrences.Select(value => value.Start.Year));
    }

    [Fact]
    public void EmlWriterEmitsTimeZoneRuleExclusionsAndExceptionComponents() {
        OutlookRecurrence recurrence = OutlookRecurrenceBinary.DecodeAppointment(
            FromHex(MicrosoftWeeklyWithException));
        OutlookTimeZoneDefinition timeZone = OutlookTimeZoneBinary.DecodeDefinition(
            FromHex(MicrosoftPacificRecurrenceDefinition));
        recurrence.TimeZoneId = timeZone.KeyName;
        var source = EmailDocument.Create()
            .Format(EmailFileFormat.OutlookMsg)
            .OutlookItemKind(OutlookItemKind.Appointment)
            .MessageId("series@example.com")
            .Subject("Recurring")
            .Appointment(new OutlookAppointment {
                Start = new DateTimeOffset(2007, 3, 26, 10, 0, 0, TimeSpan.FromHours(-7)),
                End = new DateTimeOffset(2007, 3, 26, 10, 30, 0, TimeSpan.FromHours(-7)),
                Recurrence = recurrence,
                RecurrenceTimeZone = timeZone
            });

        byte[] eml = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        EmailReadResult read = new EmailDocumentReader().ReadDocument(eml);
        EmailAttachment calendar = Assert.Single(read.Document.Attachments,
            attachment => string.Equals(attachment.ContentType, "text/calendar",
                StringComparison.OrdinalIgnoreCase));
        IcsDocument ics = IcsDocument.Load(Assert.IsType<byte[]>(calendar.Content));
        ContentLineComponent[] events = ics.GetComponents("VEVENT").ToArray();
        ContentLineComponent master = Assert.Single(events,
            component => component.GetFirstProperty("RECURRENCE-ID") == null);
        ContentLineComponent exception = Assert.Single(events,
            component => component.GetFirstProperty("RECURRENCE-ID") != null);

        Assert.Equal("FREQ=WEEKLY;BYDAY=MO,TH,FR;COUNT=12;WKST=SU",
            master.GetFirstProperty("RRULE")!.Value);
        Assert.Equal("Pacific Standard Time", master.GetFirstProperty("DTSTART")!
            .GetParameter("TZID")!.Values.Single());
        Assert.Equal("Simple Recurrence with exceptions",
            exception.GetFirstProperty("SUMMARY")!.Value);
        Assert.Single(ics.GetComponents("VTIMEZONE"));
        Assert.DoesNotContain(ics.Validate(), issue => issue.Severity == OfficeDiagnosticSeverity.Error);
        Assert.NotNull(read.Document.Appointment!.Recurrence);
        Assert.Equal(12, read.Document.Appointment.Recurrence!.OccurrenceCount);
        Assert.Equal(new DateTime(2007, 4, 16, 11, 0, 0),
            Assert.Single(read.Document.Appointment.Recurrence.Exceptions).Start);
    }

    [Fact]
    public void EmlWriterExportsEditableAppointmentRecurrenceWithoutNativeState() {
        var recurrence = new OutlookRecurrence {
            Frequency = OutlookRecurrenceFrequency.Weekly,
            PatternKind = OutlookRecurrencePatternKind.Week,
            Start = new DateTime(2026, 7, 6, 9, 0, 0),
            Duration = TimeSpan.FromHours(1),
            DaysOfWeek = OutlookRecurrenceDays.Monday,
            RangeKind = OutlookRecurrenceRangeKind.OccurrenceCount,
            OccurrenceCount = 4
        };
        recurrence.DeletedOccurrenceDates.Add(new DateTime(2026, 7, 13, 9, 0, 0));
        recurrence.Exceptions.Add(new OutlookRecurrenceException {
            OriginalStart = new DateTime(2026, 7, 20, 9, 0, 0),
            Start = new DateTime(2026, 7, 20, 11, 0, 0),
            End = new DateTime(2026, 7, 20, 12, 0, 0),
            Subject = "Moved occurrence"
        });
        var source = EmailDocument.Create()
            .OutlookItemKind(OutlookItemKind.Appointment)
            .MessageId("editable-series@example.test")
            .Subject("Editable series")
            .Appointment(new OutlookAppointment {
                Start = new DateTimeOffset(2026, 7, 6, 9, 0, 0, TimeSpan.Zero),
                End = new DateTimeOffset(2026, 7, 6, 10, 0, 0, TimeSpan.Zero),
                IsRecurring = true,
                Recurrence = recurrence
            });

        byte[] eml = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        EmailAttachment calendar = Assert.Single(new EmailDocumentReader().ReadDocument(eml).Document.Attachments,
            attachment => string.Equals(attachment.ContentType, "text/calendar",
                StringComparison.OrdinalIgnoreCase));
        IcsDocument ics = IcsDocument.Load(Assert.IsType<byte[]>(calendar.Content));
        ContentLineComponent[] events = ics.GetComponents("VEVENT").ToArray();
        ContentLineComponent master = Assert.Single(events,
            component => component.GetFirstProperty("RECURRENCE-ID") == null);

        Assert.False(recurrence.StateDecoded);
        Assert.Null(recurrence.RawState);
        Assert.Equal("FREQ=WEEKLY;BYDAY=MO;COUNT=4;WKST=SU",
            master.GetFirstProperty("RRULE")!.Value);
        Assert.Equal("20260713T090000", master.GetFirstProperty("EXDATE")!.Value);
        Assert.Equal("Moved occurrence", Assert.Single(events,
            component => component.GetFirstProperty("RECURRENCE-ID") != null)
            .GetFirstProperty("SUMMARY")!.Value);
    }

    [Fact]
    public void EmlWriterExportsIcsImportedTaskRecurrenceWithoutNativeState() {
        var importOptions = new OutlookRecurrenceIcsImportOptions {
            Start = IcsTemporalValue.Floating(new DateTime(2026, 7, 6, 9, 0, 0)),
            Duration = TimeSpan.FromHours(1)
        };
        importOptions.ExcludedDates.Add(IcsTemporalValue.Floating(
            new DateTime(2026, 7, 13, 9, 0, 0)));
        OutlookRecurrenceIcsImportResult imported = IcsRecurrenceRule.Parse("FREQ=WEEKLY;BYDAY=MO;COUNT=4").ToOutlookRecurrence(importOptions);
        OutlookRecurrence recurrence = Assert.IsType<OutlookRecurrence>(imported.Recurrence);
        var source = EmailDocument.Create()
            .OutlookItemKind(OutlookItemKind.Task)
            .Subject("Imported recurring task")
            .Task(new OutlookTask {
                IsRecurring = true,
                Start = new DateTimeOffset(2026, 7, 6, 9, 0, 0, TimeSpan.Zero),
                Due = new DateTimeOffset(2026, 7, 6, 10, 0, 0, TimeSpan.Zero),
                Recurrence = recurrence
            });

        byte[] eml = new EmailDocumentWriter().ToBytes(source, EmailFileFormat.Eml);
        EmailAttachment calendar = Assert.Single(new EmailDocumentReader().ReadDocument(eml).Document.Attachments,
            attachment => string.Equals(attachment.ContentType, "text/calendar",
                StringComparison.OrdinalIgnoreCase));
        ContentLineComponent todo = Assert.Single(IcsDocument.Load(
            Assert.IsType<byte[]>(calendar.Content)).GetComponents("VTODO"));

        Assert.DoesNotContain(imported.Report.Diagnostics, diagnostic => diagnostic.LossKind == OfficeConversionLossKind.Failure);
        Assert.False(recurrence.StateDecoded);
        Assert.Null(recurrence.RawState);
        Assert.Equal("FREQ=WEEKLY;BYDAY=MO;COUNT=4;WKST=MO",
            todo.GetFirstProperty("RRULE")!.Value);
        Assert.Equal("20260713T090000", todo.GetFirstProperty("EXDATE")!.Value);
    }

    [Fact]
    public void EmlAnalysisRejectsUnrepresentableTypedTaskRecurrenceWithoutRecurringFlag() {
        var recurrence = new OutlookRecurrence {
            Frequency = OutlookRecurrenceFrequency.Daily,
            PatternKind = OutlookRecurrencePatternKind.Week,
            Start = new DateTime(2026, 7, 6, 9, 0, 0),
            Duration = TimeSpan.FromHours(1),
            DaysOfWeek = OutlookRecurrenceDays.Monday
        };
        var source = EmailDocument.Create()
            .OutlookItemKind(OutlookItemKind.Task)
            .Subject("Invalid recurring task")
            .Task(new OutlookTask { Recurrence = recurrence });

        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            source, EmailFileFormat.Eml);

        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_ICALENDAR_OPAQUE_TASK_RECURRENCE");
    }

    [Fact]
    public void EmlAnalysisRejectsFailedTypedAppointmentDecodeWithoutParentRawState() {
        byte[] valid = FromHex(MicrosoftWeeklyWithException);
        var malformed = new byte[valid.Length + 1];
        Buffer.BlockCopy(valid, 0, malformed, 0, valid.Length);
        malformed[malformed.Length - 1] = 0xFF;
        OutlookRecurrence recurrence = OutlookRecurrenceBinary.DecodeAppointment(malformed);
        var source = EmailDocument.Create()
            .OutlookItemKind(OutlookItemKind.Appointment)
            .Subject("Opaque recurring appointment")
            .Appointment(new OutlookAppointment {
                Start = new DateTimeOffset(2007, 3, 26, 10, 0, 0, TimeSpan.Zero),
                End = new DateTimeOffset(2007, 3, 26, 10, 30, 0, TimeSpan.Zero),
                Recurrence = recurrence
            });

        OutlookRecurrenceIcsExportResult typedProjection = recurrence.ToIcs();
        EmailConversionReport report = new EmailDocumentWriter().AnalyzeConversion(
            source, EmailFileFormat.Eml);

        Assert.False(recurrence.StateDecoded);
        Assert.Equal(malformed, recurrence.RawState);
        Assert.False(typedProjection.Report.HasLoss);
        Assert.False(report.CanWrite);
        Assert.Contains(report.Diagnostics, diagnostic =>
            diagnostic.Code == "EMAIL_ICALENDAR_OPAQUE_RECURRENCE");
    }

    private static byte[] FromHex(string value) {
        var bytes = new byte[value.Length / 2];
        for (int index = 0; index < bytes.Length; index++)
            bytes[index] = Convert.ToByte(value.Substring(index * 2, 2), 16);
        return bytes;
    }
}
