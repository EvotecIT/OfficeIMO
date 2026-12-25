using System.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>The Outlook items read from a calendar and what was found on the way.</summary>
public sealed class EmailPortableContentImportResult {
    internal EmailPortableContentImportResult(IReadOnlyList<EmailDocument> documents, IReadOnlyList<EmailDiagnostic> diagnostics, TimeSpan elapsed) {
        Documents = documents;
        Diagnostics = diagnostics;
        Report = new OfficeConversionReport("iCalendar", "Email", itemsWritten: documents.Count, elapsed: elapsed,
            diagnostics: EmailConversionReport.Project(diagnostics));
    }

    /// <summary>One appointment, meeting message or task per event or task, in the order of the calendar.</summary>
    public IReadOnlyList<EmailDocument> Documents { get; }
    /// <summary>Values that could not be read as written, and components that Outlook items cannot hold.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    /// <summary>What was imported and what was left out.</summary>
    public OfficeConversionReport Report { get; }
}

/// <summary>Turns standalone calendars into Outlook items that can be saved as MSG or added to a PST.</summary>
public static class EmailPortableContentImport {
    /// <summary>
    /// Creates one item per event or task. A series and its changed occurrences become one item. The method of the calendar
    /// decides whether an event becomes an appointment, or a meeting request, cancellation or response.
    /// </summary>
    /// <remarks>
    /// Each item keeps the calendar text it was read from. Saving it to an Outlook format reports what that format cannot hold,
    /// and <see cref="EmailPortableContentExport.ToCalendar"/> returns the text while the item is unchanged.
    /// </remarks>
    /// <param name="calendar">The calendar to read.</param>
    /// <param name="maxItems">The most items to create, up to 10,000.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    public static EmailPortableContentImportResult FromCalendar(IcsDocument calendar, int maxItems = 1000,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(calendar);
        if (maxItems <= 0 || maxItems > 10000) throw new ArgumentOutOfRangeException(nameof(maxItems));
        var timer = Stopwatch.StartNew();
        var documents = new List<EmailDocument>();
        var diagnostics = new List<EmailDiagnostic>();
        foreach (KeyValuePair<OutlookItemKind, Func<string>> item in IcsCalendarItems.Split(calendar)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (documents.Count == maxItems) throw EmailLimit.Exceeded(nameof(maxItems), documents.Count + 1, maxItems);
            string text = item.Value();
            var document = new EmailDocument();
            var found = new List<EmailDiagnostic>();
            IcsCalendarCodec.TryProject(text, document, found, "calendar");
            IcsCalendarItems.AddSource(document, text, "text/calendar");
            document.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
            string location = "items/" + documents.Count.ToString(CultureInfo.InvariantCulture) + "/";
            diagnostics.AddRange(found.Select(diagnostic => new EmailDiagnostic(diagnostic.Code, diagnostic.Message,
                diagnostic.Severity, location + diagnostic.Location, diagnostic.LossKind)));
            documents.Add(document);
        }
        foreach (string name in calendar.Calendars.SelectMany(root => root.Components)
                     .Where(component => !IcsCalendarItems.IsItem(component)).Select(component => component.Name.ToUpperInvariant())
                     .Where(name => name != "VTIMEZONE").Distinct()) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_COMPONENT_NOT_IMPORTED",
                string.Concat("The calendar has ", name, " components, which were not imported. Only events and tasks become Outlook items."),
                OfficeDiagnosticSeverity.Warning, "calendar/" + name, OfficeConversionLossKind.Omission));
        }
        return new EmailPortableContentImportResult(documents.AsReadOnly(), diagnostics.AsReadOnly(), timer.Elapsed);
    }
}
