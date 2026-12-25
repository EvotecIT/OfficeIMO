using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Turns Zimbra appointments and tasks into one iCalendar object that the shared calendar projection reads.</summary>
internal static class ZimbraCalendarProjection {
    private static readonly Dictionary<string, string> Statuses = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["TENT"] = "TENTATIVE", ["CONF"] = "CONFIRMED", ["CANC"] = "CANCELLED",
        ["NEED"] = "NEEDS-ACTION", ["COMP"] = "COMPLETED", ["INPR"] = "IN-PROCESS"
    };
    private static readonly Dictionary<string, string> Participation = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["TE"] = "TENTATIVE", ["NE"] = "NEEDS-ACTION", ["DG"] = "DELEGATED", ["DE"] = "DECLINED",
        ["CO"] = "COMPLETED", ["AC"] = "ACCEPTED", ["IN"] = "IN-PROCESS"
    };
    private static readonly Dictionary<string, string> Roles = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["NON"] = "NON-PARTICIPANT", ["OPT"] = "OPT-PARTICIPANT", ["REQ"] = "REQ-PARTICIPANT", ["CHA"] = "CHAIR"
    };
    private static readonly Dictionary<string, string> AttendeeTypes = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["IND"] = "INDIVIDUAL", ["GRO"] = "GROUP", ["RES"] = "RESOURCE", ["ROO"] = "ROOM"
    };
    private static readonly Dictionary<string, string> BusyStatuses = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["B"] = "BUSY", ["F"] = "FREE", ["T"] = "TENTATIVE", ["O"] = "OOF"
    };

    /// <summary>
    /// Joins the calendars of a series and its changed occurrences. The series comes first because the projection takes
    /// the first component as the master.
    /// </summary>
    internal static string? Combine(IReadOnlyList<string> calendars, out int masterIndex) {
        masterIndex = 0;
        var parsed = new List<IcsDocument>(calendars.Count);
        foreach (string calendar in calendars) {
            try { parsed.Add(IcsDocument.Parse(calendar.TrimStart('\uFEFF'))); }
            catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) { return null; }
        }
        for (int index = 0; index < parsed.Count; index++) {
            if (!Components(parsed[index]).Any(static component => component.GetFirstProperty("RECURRENCE-ID") == null)) continue;
            masterIndex = index;
            break;
        }
        if (parsed.Count == 0 || parsed[masterIndex].Calendars.Count == 0) return null;
        var masterCalendar = parsed[masterIndex].Calendars[0];
        for (int index = 0; index < parsed.Count; index++) {
            if (index == masterIndex) continue;
            foreach (ContentLineComponent zone in parsed[index].GetComponents("VTIMEZONE").ToArray()) {
                string? id = zone.GetFirstProperty("TZID")?.Value;
                if (!masterCalendar.GetComponents("VTIMEZONE").Any(existing => string.Equals(
                        existing.GetFirstProperty("TZID")?.Value, id, StringComparison.OrdinalIgnoreCase))) masterCalendar.Components.Insert(0, zone);
            }
            foreach (ContentLineComponent component in Components(parsed[index]).ToArray()) masterCalendar.Components.Add(component);
        }
        return TryWrite(parsed[masterIndex]);
    }

    /// <summary>
    /// Splits a calendar file into its event and task series. Each text is written only when it is asked for, with the time
    /// zones the series names, so a file with many zones and events does not multiply in memory.
    /// </summary>
    internal static IReadOnlyList<KeyValuePair<OutlookItemKind, Func<string>>> Split(IcsDocument document) {
        var result = new List<KeyValuePair<OutlookItemKind, Func<string>>>();
        foreach (ContentLineComponent calendar in document.Calendars) {
            var zones = new Dictionary<string, ContentLineComponent>(StringComparer.OrdinalIgnoreCase);
            foreach (ContentLineComponent zone in calendar.GetComponents("VTIMEZONE")) {
                if (zone.GetFirstProperty("TZID")?.Value is { } id && !zones.ContainsKey(id)) zones.Add(id, zone);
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
        foreach (string id in series.SelectMany(static component => component.Properties)
                     .SelectMany(static property => property.GetParameter("TZID")?.Values ?? Array.Empty<string>())
                     .Distinct(StringComparer.OrdinalIgnoreCase)) {
            if (zones.TryGetValue(id, out ContentLineComponent? zone)) calendar.Components.Add(zone);
        }
        foreach (ContentLineComponent component in series.OrderBy(static component =>
                     component.GetFirstProperty("RECURRENCE-ID") == null ? 0 : 1)) calendar.Components.Add(component);
        return document.ToIcs();
    }

    private static string? TryWrite(IcsDocument document) {
        try { return document.ToIcs(); }
        catch (InvalidDataException) { return null; }
    }

    /// <summary>
    /// Builds the calendar from item metadata, for items exported without their calendar message. It is incomplete when the
    /// description holds something that the calendar leaves out.
    /// </summary>
    internal static string? FromMetadata(ZimbraEncodedValue metadata, bool isTask, out bool incomplete) {
        incomplete = false;
        ZimbraEncodedValue[] invites = metadata.Numbered("nc", "inv").ToArray();
        if (invites.Length == 0) return null;
        IcsDocument document = IcsDocument.Create();
        ContentLineComponent calendar = document.Calendars[0];
        foreach (KeyValuePair<string, ZimbraEncodedValue> zone in metadata["tzm"].Members.OrderBy(static zone => zone.Key, StringComparer.Ordinal)) {
            if (zone.Value.IsMap) AddTimeZone(calendar, zone.Value);
        }
        foreach (ZimbraEncodedValue invite in invites.OrderBy(static invite => invite.Has("rid") ? 1 : 0)) {
            ContentLineComponent component = calendar.AddComponent(isTask ? "VTODO" : "VEVENT");
            AddText(component, "UID", invite["u"].Text ?? metadata["u"].Text);
            AddInvite(component, invite, isTask);
            incomplete |= LeavesOut(invite);
        }
        return TryWrite(document);
    }

    /// <summary>
    /// A description without its full text holds only the first words of it. A period names both ends of an added
    /// occurrence in a nested form that is not read.
    /// </summary>
    private static bool LeavesOut(ZimbraEncodedValue invite) =>
        invite["desc"].Text == null && !string.IsNullOrWhiteSpace(invite["frag"].Text) ||
        invite["numCmt"].Number > 0 || invite["numContacts"].Number > 0 || invite["geo"].IsMap || !string.IsNullOrEmpty(invite["url"].Text) ||
        invite["recurrence"]["add"].Numbered("nr", "r").Any(static rule => rule["rexd"]["vt"].Text == "p");

    private static void AddInvite(ContentLineComponent component, ZimbraEncodedValue invite, bool isTask) {
        AddText(component, "SUMMARY", invite["n"].Text);
        AddText(component, "LOCATION", invite["l"].Text);
        AddText(component, "DESCRIPTION", invite["desc"].Text ?? invite["frag"].Text);
        AddTemporal(component, "DTSTART", invite["st"].Text);
        AddTemporal(component, isTask ? "DUE" : "DTEND", invite["et"].Text);
        AddTemporal(component, "RECURRENCE-ID", invite["rid"]["dt"].Text);
        if (component.GetFirstProperty("DTEND") == null && component.GetFirstProperty("DUE") == null) {
            AddDuration(component, "DURATION", invite["duration"].Text);
        }
        AddTime(component, "DTSTAMP", invite["dts"].Number);
        AddTime(component, "LAST-MODIFIED", invite["lastMod"].Number);
        AddTime(component, "COMPLETED", invite["completed"].Number);
        AddNumber(component, "SEQUENCE", invite["seq"].Number);
        AddNumber(component, "PRIORITY", invite["prio"].Number);
        if (isTask) AddNumber(component, "PERCENT-COMPLETE", invite["pctcompl"].Number);
        AddMapped(component, "STATUS", invite["status"].Text, Statuses);
        if (!isTask) {
            AddMapped(component, "X-MICROSOFT-CDO-BUSYSTATUS", invite["fb"].Text, BusyStatuses);
            if (invite["tr"].Text == "T") component.AddProperty("TRANSP", "TRANSPARENT");
        }
        string? classification = invite["cl"].Text;
        if (classification is "PRI" or "CON") component.AddProperty("CLASS", classification == "PRI" ? "PRIVATE" : "CONFIDENTIAL");
        AddPerson(component, "ORGANIZER", invite["org"]);
        foreach (ZimbraEncodedValue attendee in invite.Numbered("numAt", "at")) AddPerson(component, "ATTENDEE", attendee);
        foreach (ZimbraEncodedValue category in invite.Numbered("numCat", "cat")) AddText(component, "CATEGORIES", category.Text);
        AddRules(component, invite["recurrence"]["add"], isExclusion: false);
        AddRules(component, invite["recurrence"]["sub"], isExclusion: true);
        foreach (ZimbraEncodedValue alarm in invite.Numbered("numAl", "al")) AddAlarm(component, alarm, invite["n"].Text);
    }

    private static void AddRules(ContentLineComponent component, ZimbraEncodedValue rules, bool isExclusion) {
        foreach (ZimbraEncodedValue rule in rules.Numbered("nr", "r")) {
            string? recurrence = rule["recur"].Text;
            if (!string.IsNullOrWhiteSpace(recurrence)) component.AddProperty(isExclusion ? "EXRULE" : "RRULE", OneLine(recurrence!));
            ZimbraEncodedValue dates = rule["rexd"];
            string? type = dates["vt"].Text;
            if (!dates.IsMap || type == "p") continue;
            string values = string.Join(",", dates.Numbered("numV", "v").Select(static value => value.Text)
                .Where(static value => !string.IsNullOrWhiteSpace(value)).Select(static value => OneLine(value!)));
            if (values.Length == 0) continue;
            ContentLineProperty property = component.AddProperty(isExclusion ? "EXDATE" : "RDATE", values);
            if (type == "d") property.SetParameter("VALUE", "DATE");
            else if (!string.IsNullOrWhiteSpace(dates["tzid"].Text) && !values.EndsWith("Z", StringComparison.Ordinal)) {
                property.SetParameter("TZID", OneLine(dates["tzid"].Text!));
            }
        }
    }

    private static void AddAlarm(ContentLineComponent component, ZimbraEncodedValue value, string? summary) {
        string? trigger = value["tt"].Text == "a" ? value["ta"].Text : value["tr"].Text;
        if (string.IsNullOrWhiteSpace(trigger)) return;
        ContentLineComponent alarm = component.AddComponent("VALARM");
        alarm.AddProperty("ACTION", "DISPLAY");
        ContentLineProperty property = alarm.AddProperty("TRIGGER", OneLine(trigger!));
        if (value["tt"].Text == "a") property.SetParameter("VALUE", "DATE-TIME");
        else if (value["trd"].Text == "e") property.SetParameter("RELATED", "END");
        AddText(alarm, "DESCRIPTION", value["ds"].Text ?? summary ?? "Reminder");
    }

    private static void AddPerson(ContentLineComponent component, string name, ZimbraEncodedValue person) {
        string? address = person["a"].Text;
        if (string.IsNullOrWhiteSpace(address)) return;
        ContentLineProperty property = component.AddProperty(name, "mailto:" + OneLine(address!));
        if (!string.IsNullOrWhiteSpace(person["cn"].Text)) property.SetParameter("CN", OneLine(person["cn"].Text!));
        if (name != "ATTENDEE") return;
        SetMapped(property, "CUTYPE", person["cut"].Text, AttendeeTypes);
        SetMapped(property, "ROLE", person["r"].Text, Roles);
        SetMapped(property, "PARTSTAT", person["ptst"].Text, Participation);
        if (person["v"].IsTrue) property.SetParameter("RSVP", "TRUE");
    }

    private static void AddTimeZone(ContentLineComponent calendar, ZimbraEncodedValue zone) {
        // Well-known zones carry only their name; the rules of others are stored as offsets in milliseconds.
        if (zone["so"].Number is not { } standard || string.IsNullOrWhiteSpace(zone["tzid"].Text)) return;
        long daylight = zone["do"].Number ?? standard;
        ContentLineComponent component = calendar.AddComponent("VTIMEZONE");
        component.AddProperty("TZID", OneLine(zone["tzid"].Text!));
        AddObservance(component, "STANDARD", daylight, standard, zone["d2ss"].Text, zone["d2sr"].Text);
        if (daylight != standard) AddObservance(component, "DAYLIGHT", standard, daylight, zone["s2ds"].Text, zone["s2dr"].Text);
    }

    private static void AddObservance(ContentLineComponent zone, string name, long from, long to, string? start, string? rule) {
        ContentLineComponent observance = zone.AddComponent(name);
        observance.AddProperty("DTSTART", string.IsNullOrWhiteSpace(start) ? "19710101T000000" : OneLine(start!));
        observance.AddProperty("TZOFFSETFROM", Offset(from));
        observance.AddProperty("TZOFFSETTO", Offset(to));
        if (from != to && !string.IsNullOrWhiteSpace(rule)) observance.AddProperty("RRULE", OneLine(rule!));
    }

    private static string Offset(long milliseconds) {
        long minutes = Math.Abs(milliseconds / 60000 % 1440);
        return string.Concat(milliseconds < 0 ? "-" : "+", (minutes / 60).ToString("00", CultureInfo.InvariantCulture),
            (minutes % 60).ToString("00", CultureInfo.InvariantCulture));
    }

    /// <summary>Zimbra writes the property parameters in front of the value: <c>TZID=name:20240101T090000</c>.</summary>
    private static void AddTemporal(ContentLineComponent component, string name, string? value) {
        if (string.IsNullOrWhiteSpace(value)) return;
        int colon = value!.LastIndexOf(':');
        ContentLineProperty property = component.AddProperty(name, OneLine(value.Substring(colon + 1)));
        if (colon < 0) return;
        foreach (string parameter in value.Substring(0, colon).Split(';')) {
            int equals = parameter.IndexOf('=');
            if (equals <= 0) continue;
            string key = parameter.Substring(0, equals);
            if (key is "TZID" or "VALUE") property.SetParameter(key, OneLine(parameter.Substring(equals + 1).Trim('"')));
        }
    }

    private static void AddTime(ContentLineComponent component, string name, long? milliseconds) {
        if (milliseconds is > 0 and <= 253402300799999) {
            component.AddProperty(name, DateTimeOffset.FromUnixTimeMilliseconds(milliseconds.Value)
                .ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture));
        }
    }

    private static void AddNumber(ContentLineComponent component, string name, long? value) {
        if (value is > 0 and <= int.MaxValue) component.AddProperty(name, value.Value.ToString(CultureInfo.InvariantCulture));
    }

    private static void AddDuration(ContentLineComponent component, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value) && value!.All(static character => "+-PWDTHMS0123456789".IndexOf(character) >= 0)) {
            component.AddProperty(name, value!);
        }
    }

    private static void AddMapped(ContentLineComponent component, string name, string? value, Dictionary<string, string> names) {
        if (value != null && names.TryGetValue(value, out string? full)) component.AddProperty(name, full);
    }

    private static void SetMapped(ContentLineProperty property, string name, string? value, Dictionary<string, string> names) {
        if (value != null && names.TryGetValue(value, out string? full)) property.SetParameter(name, full);
    }

    private static void AddText(ContentLineComponent component, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) component.AddProperty(name, RemoveControls(IcsCalendarCodec.EscapeText(value!)));
    }

    private static string OneLine(string value) => RemoveControls(value.Replace("\r", string.Empty).Replace("\n", string.Empty));

    /// <summary>JSON descriptions can hold control characters that a calendar file cannot.</summary>
    private static string RemoveControls(string value) => value.Any(IsForbidden)
        ? string.Concat(value.Where(static character => !IsForbidden(character))) : value;

    private static bool IsForbidden(char character) => character < ' ' && character != '\t' || character == '\u007F';

    private static IEnumerable<ContentLineComponent> Components(IcsDocument document) =>
        document.Calendars.SelectMany(static calendar => calendar.Components).Where(IsItem);

    private static bool IsItem(ContentLineComponent component) =>
        string.Equals(component.Name, "VEVENT", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(component.Name, "VTODO", StringComparison.OrdinalIgnoreCase);
}
