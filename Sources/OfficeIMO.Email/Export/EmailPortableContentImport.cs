using System.Diagnostics;

namespace OfficeIMO.Email;

/// <summary>Turns standalone calendars into Outlook items that can be saved as MSG or added to a PST.</summary>
public static class EmailPortableContentImport {
    /// <summary>
    /// Creates one item per event or task. A series and its changed occurrences become one item. The method of the calendar
    /// decides whether an event becomes an appointment, or a meeting request, cancellation or response.
    /// </summary>
    /// <remarks>
    /// Each item keeps the calendar text it was read from. Saving it to an Outlook format reports what that format cannot hold,
    /// and <see cref="EmailPortableContentExport.ToCalendar"/> returns the text while the item is unchanged. The report names the
    /// values that could not be read as written, those the item has no field for, and components that are not items.
    /// </remarks>
    /// <param name="calendar">The calendar to read.</param>
    /// <param name="maxItems">The most items to create, up to 10,000.</param>
    /// <param name="cancellationToken">Cancels the import.</param>
    public static OfficeConversionResult<IReadOnlyList<EmailDocument>> FromCalendar(IcsDocument calendar, int maxItems = 1000,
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
            if (!IcsCalendarCodec.TryProject(text, document, found, "calendar")) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_ITEM_NOT_IMPORTED",
                    string.Concat("An entry of the calendar could not be read again and was not imported. ",
                        string.Join(" ", found.Select(diagnostic => diagnostic.Message))).TrimEnd(),
                    OfficeDiagnosticSeverity.Warning, "calendar", OfficeConversionLossKind.Omission));
                continue;
            }
            IcsCalendarItems.AddSource(document, text, "text/calendar");
            document.MimeSemanticSourceModelFingerprint = EmailDocumentStateFingerprint.TryCompute(document);
            string location = "items/" + documents.Count.ToString(CultureInfo.InvariantCulture) + "/";
            diagnostics.AddRange(found.Select(diagnostic => new EmailDiagnostic(diagnostic.Code, diagnostic.Message,
                diagnostic.Severity, location + diagnostic.Location, diagnostic.LossKind)));
            if (document.MimeSemanticProjectionIsIncomplete) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_PROPERTIES_NOT_PROJECTED",
                    document.MimeSemanticProjectionLosses is { Count: > 0 } losses
                        ? string.Concat("The Outlook item has no place for these details of the calendar entry: ", string.Join(", ", losses), ". The source text keeps them.")
                        : "The Outlook item has no place for some details of the calendar entry. The source text keeps them.",
                    OfficeDiagnosticSeverity.Warning, location + "calendar", OfficeConversionLossKind.Omission));
            }
            documents.Add(document);
        }
        foreach (string name in calendar.Calendars.SelectMany(root => root.Components)
                     .Where(component => !IcsCalendarItems.IsItem(component)).Select(component => component.Name.ToUpperInvariant())
                     .Where(name => name != "VTIMEZONE").Distinct()) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_COMPONENT_NOT_IMPORTED",
                string.Concat("The calendar has ", name, " components, which were not imported. Only events and tasks become Outlook items."),
                OfficeDiagnosticSeverity.Warning, "calendar/" + name, OfficeConversionLossKind.Omission));
        }
        return new OfficeConversionResult<IReadOnlyList<EmailDocument>>(documents.AsReadOnly(), new OfficeConversionReport("iCalendar", "Email",
            itemsWritten: documents.Count, elapsed: timer.Elapsed, diagnostics: EmailConversionReport.Project(diagnostics)));
    }
}
