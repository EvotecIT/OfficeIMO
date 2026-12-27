namespace OfficeIMO.Email;

/// <summary>Splits calendar files into the items an Outlook store holds, and keeps the calendar each item came from.</summary>
internal static class IcsCalendarItems {
    /// <summary>
    /// Splits a calendar file into its event and task series. Each text is written only when it is asked for, with the time
    /// zones the series names, so a file with many zones and events does not multiply in memory.
    /// </summary>
    internal static IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> Split(IcsDocument document) =>
        Series(document, null).Select(item => new KeyValuePair<OutlookItemKind, Func<string>>(item.Kind, item.Text)).ToArray();

    // Project with just the shared fields needed by Outlook. Materialize a large original header only
    // when an item succeeds, so a sequence of rejected entries cannot repeatedly copy the header.
    internal static IEnumerable<(OutlookItemKind Kind, Func<string> Text, Func<string, string> RetainSource)> Series(
        IcsDocument document, Action? reducedMetadata) {
        foreach (ContentLineComponent calendar in document.Calendars) {
            var zones = new Dictionary<string, ContentLineComponent>(StringComparer.OrdinalIgnoreCase);
            foreach (ContentLineComponent zone in calendar.GetComponents("VTIMEZONE")) {
                if (IcsCalendarZones.GetId(zone) is { } id && !zones.ContainsKey(id)) zones.Add(id, zone);
            }
            var series = new Dictionary<string, List<ContentLineComponent>>(StringComparer.Ordinal);
            var order = new List<List<ContentLineComponent>>();
            foreach (ContentLineComponent component in calendar.Components.Where(IsItem)) {
                string? uid = component.GetFirstProperty("UID")?.Value;
                if (string.IsNullOrWhiteSpace(uid)) uid = null; // Nothing says that two of these belong together.
                List<ContentLineComponent>? group = null;
                if (uid == null || !series.TryGetValue(component.Name.ToUpperInvariant() + ":" + uid, out group)) {
                    group = new List<ContentLineComponent>();
                    order.Add(group);
                    if (uid != null) series.Add(component.Name.ToUpperInvariant() + ":" + uid, group);
                }
                group.Add(component);
            }
            // Calendar-level extensions belong to the calendar, not each meeting. Keep one full
            // copy when duplicating the header would dwarf the meetings themselves.
            var header = calendar.Properties.Where(p => !p.Name.Equals("PRODID", StringComparison.OrdinalIgnoreCase)
                && !p.Name.Equals("VERSION", StringComparison.OrdinalIgnoreCase)).ToArray();
            var repeated = header;
            bool retained = false;
            bool warned = false;
            if (reducedMetadata != null && order.Count > 4) {
                long shared = Size(header);
                long items = order.Sum(group => group.Sum(component => component.EnumerateAll().Sum(child => Size(child.Properties))));
                if (shared * (order.Count - 1L) > 4L * (shared + items) + 2048L * order.Count) {
                    repeated = header.Where(p => p.Name.Equals("METHOD", StringComparison.OrdinalIgnoreCase)
                        || p.Name.Equals("CALSCALE", StringComparison.OrdinalIgnoreCase)).ToArray();
                }
            }
            foreach (List<ContentLineComponent> group in order) {
                OutlookItemKind kind = string.Equals(group[0].Name, "VEVENT", StringComparison.OrdinalIgnoreCase)
                    ? OutlookItemKind.Appointment : OutlookItemKind.Task;
                yield return (kind, () => Write(group, repeated, zones), RetainSource);

                string RetainSource(string text) {
                    if (ReferenceEquals(header, repeated)) return text;
                    if (!retained) {
                        retained = true;
                        return Write(group, header, zones);
                    }
                    if (!warned) {
                        reducedMetadata?.Invoke();
                        warned = true;
                    }
                    return text;
                }
            }
        }
    }

    private static long Size(IEnumerable<ContentLineProperty> properties) =>
        properties.Sum(p => 1L + p.Name.Length + p.Value.Length + (p.Group?.Length ?? 0)
            + p.Parameters.Sum(parameter => 1L + parameter.Name.Length + parameter.Values.Sum(value => 1L + value.Length)));

    private static string Write(List<ContentLineComponent> series, IEnumerable<ContentLineProperty> properties, Dictionary<string, ContentLineComponent> zones) {
        IcsDocument document = IcsDocument.Create();
        ContentLineComponent calendar = document.Calendars[0];
        foreach (ContentLineProperty property in properties) calendar.Properties.Add(property);
        foreach (string id in series.SelectMany(static component => component.EnumerateAll()).SelectMany(static component => component.Properties)
                     .SelectMany(static property => property.GetParameter("TZID")?.Values ?? Array.Empty<string>())
                     .Distinct(StringComparer.OrdinalIgnoreCase)) {
            if (zones.TryGetValue(id, out ContentLineComponent? zone)) calendar.Components.Add(zone);
        }
        foreach (ContentLineComponent component in series.OrderBy(static component =>
                     component.GetFirstProperty("RECURRENCE-ID") == null ? 0 : 1)) calendar.Components.Add(component);
        // The calendar is in memory already, so its size was accepted when it was read or built.
        return document.ToIcs(new ContentLineSaveOptions { MaxOutputBytes = int.MaxValue });
    }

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
