namespace OfficeIMO.Email;

/// <summary>Splits calendar files into the items an Outlook store holds, and keeps the calendar each item came from.</summary>
internal static class IcsCalendarItems {
    /// <summary>
    /// Splits a calendar file into its event and task series. Each text is written only when it is asked for, with the time
    /// zones the series names, so a file with many zones and events does not multiply in memory.
    /// </summary>
    internal static IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> Split(IcsDocument document) {
        var result = new List<KeyValuePair<OutlookItemKind, Func<string>>>();
        foreach (ContentLineComponent calendar in document.Calendars) {
            var zones = new Dictionary<string, ContentLineComponent>(StringComparer.OrdinalIgnoreCase);
            foreach (ContentLineComponent zone in calendar.GetComponents("VTIMEZONE")) {
                if (IcsCalendarZones.GetId(zone) is { } id && !zones.ContainsKey(id)) zones.Add(id, zone);
            }
            var series = new Dictionary<string, List<ContentLineComponent>>(StringComparer.Ordinal);
            var order = new List<List<ContentLineComponent>>();
            foreach (ContentLineComponent component in calendar.Components.Where(IsItem)) {
                string? uid = component.GetFirstProperty("UID")?.Value;
                List<ContentLineComponent>? group = null;
                if (uid == null || !series.TryGetValue(component.Name.ToUpperInvariant() + ":" + uid, out group)) {
                    group = new List<ContentLineComponent>();
                    order.Add(group);
                    if (uid != null) series.Add(component.Name.ToUpperInvariant() + ":" + uid, group);
                }
                group.Add(component);
            }
            foreach (List<ContentLineComponent> group in order) {
                OutlookItemKind kind = string.Equals(group[0].Name, "VEVENT", StringComparison.OrdinalIgnoreCase)
                    ? OutlookItemKind.Appointment : OutlookItemKind.Task;
                result.Add(new KeyValuePair<OutlookItemKind, Func<string>>(kind, () => Write(group, calendar, zones)));
            }
        }
        return result;
    }

    private static string Write(List<ContentLineComponent> series, ContentLineComponent source, Dictionary<string, ContentLineComponent> zones) {
        IcsDocument document = IcsDocument.Create();
        ContentLineComponent calendar = document.Calendars[0];
        foreach (ContentLineProperty property in source.Properties) {
            if (!string.Equals(property.Name, "PRODID", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(property.Name, "VERSION", StringComparison.OrdinalIgnoreCase)) calendar.Properties.Add(property);
        }
        foreach (string id in series.SelectMany(GetComponents).SelectMany(static component => component.Properties)
                     .SelectMany(static property => property.GetParameter("TZID")?.Values ?? Array.Empty<string>())
                     .Distinct(StringComparer.OrdinalIgnoreCase)) {
            if (zones.TryGetValue(id, out ContentLineComponent? zone)) calendar.Components.Add(zone);
        }
        foreach (ContentLineComponent component in series.OrderBy(static component =>
                     component.GetFirstProperty("RECURRENCE-ID") == null ? 0 : 1)) calendar.Components.Add(component);
        // The calendar is in memory already, so its size was accepted when it was read or built.
        return document.ToIcs(new ContentLineSaveOptions { MaxOutputBytes = int.MaxValue });
    }

    private static IEnumerable<ContentLineComponent> GetComponents(ContentLineComponent component) =>
        new[] { component }.Concat(component.Components.SelectMany(GetComponents));

    internal static bool IsItem(ContentLineComponent component) =>
        string.Equals(component.Name, "VEVENT", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(component.Name, "VTODO", StringComparison.OrdinalIgnoreCase);

    /// <summary>Keeps the text an item was read from, so an export of the unchanged item is the same.</summary>
    internal static void AddSource(EmailDocument document, string text, string contentType) {
        byte[] content = new UTF8Encoding(false).GetBytes(text);
        var source = new EmailAttachment {
            ContentType = contentType, Content = content, Length = content.LongLength, IsProjectedSemanticContent = true, IsMimeBodyPart = true
        };
        source.ContentTypeParameters["charset"] = "utf-8";
        document.AttachmentList.Add(source);
    }
}
