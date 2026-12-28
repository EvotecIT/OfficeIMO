using System.Text.RegularExpressions;
using OfficeIMO.Email.Store;

namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private const string OfChangedOccurrence = " of a changed occurrence";
    private const string NotComparable = "a calendar that could not be compared with its Outlook item";

    /// <summary>A calendar that was read into a document and still has to be compared with what Outlook keeps of it.</summary>
    internal sealed class CalendarSource {
        internal CalendarSource(IcsDocument calendar, CalendarItem item, string method, bool hasOtherMethod, IcsCalendarZones zones) {
            Calendar = calendar;
            Item = item;
            Method = method;
            HasOtherMethod = hasOtherMethod;
            Zones = zones;
        }

        internal IcsDocument Calendar { get; }
        internal CalendarItem Item { get; }
        internal string Method { get; }
        /// <summary>Whether the message part names another method than the calendar.</summary>
        internal bool HasOtherMethod { get; }
        internal IcsCalendarZones Zones { get; }
        internal List<string> Causes { get; } = new List<string>();
    }

    /// <summary>
    /// Finds out what an Outlook format does not keep of the calendar the document was read from. It writes the calendar again
    /// from the properties an MSG or PST file would hold and compares what both say. Every difference is recorded, except those
    /// that are known to change nothing. Call it once the whole message is read, because its text and people take part.
    /// </summary>
    internal static void CompleteProjection(EmailDocument document) {
        if (!(document.CalendarSource is CalendarSource source)) return;
        document.CalendarSource = null;
        ProjectHtmlDescription(source.Item, document);
        RememberMeeting(document);
        try {
            EmailDocument stored = CreateStoredCopy(document);
            byte[] content = Create(stored, repeatsSeriesText: false);
            IcsDocument written = IcsDocument.Parse(Encoding.UTF8.GetString(content), ContentLineLoadOptions.ForOwnOutput(content));
            new CalendarComparison(document, source, stored, written).Run();
        } catch (Exception exception) when (exception is InvalidDataException or InvalidOperationException or NotSupportedException or
            FormatException or ArgumentException or OverflowException or OfficeLimitExceededException or RegexMatchTimeoutException) {
            Lose(document, NotComparable);
        }
    }

    /// <summary>Passes a document through the properties of an Outlook message, as saving and reading it would.</summary>
    private static EmailDocument CreateStoredCopy(EmailDocument document) {
        var diagnostics = new List<EmailDiagnostic>();
        var stored = new EmailDocument { Format = EmailFileFormat.OutlookMsg };
        foreach (MapiProperty property in MsgWriter.CreateMessageProperties(document, diagnostics, "calendar").Properties) {
            // The time format of Outlook begins in 1601.
            if (property.Value is DateTimeOffset time && time.UtcDateTime.Year < 1601) continue;
            stored.MapiPropertyList.Add(property);
        }
        int index = 0;
        foreach (EmailRecipient recipient in document.Recipients.Where(recipient => recipient.Kind != EmailRecipientKind.ReplyTo))
            stored.RecipientList.Add(MsgReader.CreateRecipient(MsgWriter.CreateRecipientProperties(recipient, index++).Properties.ToList()));
        EmailMapiProjection.Apply(stored, new MsgParserState(EmailLoadOptions.Defaults, diagnostics, CancellationToken.None),
            MapiStringEncodingContext.FromCodePage(document.OutlookCodePage ?? 65001).PrimaryCodePage, "calendar", includePropertyValues: false);
        return stored;
    }

    /// <summary>A calendar without a message around it can have its text as HTML too, which is the body of the item.</summary>
    private static void ProjectHtmlDescription(CalendarItem item, EmailDocument document) {
        if (document.MimeHasMessageBody || document.Body.Html != null || document.Body.Rtf != null) return;
        string? html = GetHtmlDescription(item.Properties);
        if (html != null) document.Body.Html = html;
    }

    private static string? GetHtmlDescription(IReadOnlyList<IcsProperty> properties) {
        IcsProperty? property = GetProperty(properties, "X-ALT-DESC");
        return property != null && property.Parameters.TryGetValue("FMTTYPE", out string? type) &&
            type.Trim().Equals("text/html", StringComparison.OrdinalIgnoreCase) ? UnescapeOrNull(property.Value) : null;
    }

    /// <summary>One thing a calendar component says, in a form in which two ways to say it are equal.</summary>
    private readonly struct CalendarFact {
        internal CalendarFact(string value, string name, string? parent) {
            Value = value;
            Name = name;
            Parent = parent;
        }

        internal string Value { get; }
        /// <summary>What a report calls it.</summary>
        internal string Name { get; }
        /// <summary>The person this is about, who can be missing altogether.</summary>
        internal string? Parent { get; }
    }

    private sealed partial class CalendarComparison {
        private static readonly HashSet<string> ComparedAsTimes = new HashSet<string>(StringComparer.Ordinal) {
            "DTSTART", "DTEND", "DUE", "DURATION", "RRULE", "RDATE", "EXDATE", "EXRULE"
        };

        /// <summary>Properties of which a component has only one.</summary>
        private static readonly HashSet<string> SingleProperties = new HashSet<string>(StringComparer.Ordinal) {
            "CLASS", "COMPLETED", "DESCRIPTION", "DTEND", "DTSTART", "DUE", "DURATION", "LOCATION", "ORGANIZER", "PERCENT-COMPLETE",
            "PRIORITY", "RECURRENCE-ID", "SEQUENCE", "STATUS", "SUMMARY", "TRANSP", "UID"
        };

        /// <summary>
        /// Properties a changed occurrence does not repeat, or for which its calendar program has no other value than the series.
        /// </summary>
        private static readonly HashSet<string> SeriesProperties = new HashSet<string>(StringComparer.Ordinal) {
            "RECURRENCE-ID", "SEQUENCE", "UID", "X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE", "X-MICROSOFT-CDO-INTENDEDSTATUS",
            "X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE", "X-MICROSOFT-CDO-REPLYTIME", "X-OFFICEIMO-REMINDER-SIGNAL-TIME", "X-OFFICEIMO-REMINDER-TIME"
        };

        /// <summary>Properties that say one thing together, so an occurrence that has one of them has its own value.</summary>
        private static readonly string[][] SharedMeanings = {
            new[] { "X-MICROSOFT-CDO-BUSYSTATUS", "TRANSP", "STATUS" }, new[] { "PRIORITY", "X-MICROSOFT-CDO-IMPORTANCE" }
        };

        private readonly EmailDocument _document;
        private readonly CalendarSource _source;
        private readonly EmailDocument _stored;
        private readonly IcsDocument _writtenCalendar;
        private readonly CalendarItem _written;
        private readonly string _writtenMethod;
        private readonly IcsCalendarZones _writtenZones;
        /// <summary>The changed occurrences without those that a later revision replaces.</summary>
        private readonly ContentLineComponent[] _overrides;
        // Every changed occurrence has the texts of its series as well, which can be long. They are read once.
        private readonly Dictionary<IcsProperty, string> _texts = new Dictionary<IcsProperty, string>();
        private readonly Dictionary<IcsProperty, HtmlDescription> _htmlDescriptions = new Dictionary<IcsProperty, HtmlDescription>();
        // It usually repeats the people of the series too, each on an equal line.
        private readonly Dictionary<IcsProperty, PersonFacts> _people = new Dictionary<IcsProperty, PersonFacts>(SamePerson.Instance);
        private readonly HashSet<string> _comparedKeys = new HashSet<string>(StringComparer.Ordinal);

        internal CalendarComparison(EmailDocument document, CalendarSource source, EmailDocument stored, IcsDocument written) {
            _document = document;
            _source = source;
            _stored = stored;
            _writtenCalendar = written;
            _written = CalendarItem.Find(written) ?? throw new InvalidDataException("The written calendar has no item.");
            _writtenMethod = written.Calendars[0].GetFirstProperty("METHOD")?.Value.Trim().ToUpperInvariant() ?? string.Empty;
            _writtenZones = new IcsCalendarZones(written);
            _overrides = FindEffectiveOverrides(source.Item, source.Zones);
        }

        private CalendarItem Item => _source.Item;
        private bool IsResponse => IcsCalendarCodec.IsResponse(_source.Method);

        internal void Run() {
            CompareCalendars();
            if (!string.Equals(Item.Component.Name, _written.Component.Name, StringComparison.OrdinalIgnoreCase)) {
                Lose(Item.Component.Name.ToUpperInvariant());
                return;
            }
            Dictionary<string, CalendarFact> source = ReadFacts(Item.Properties, Item, isSource: true, isOccurrence: false);
            Dictionary<string, CalendarFact> written = ReadFacts(_written.Properties, _written, isSource: false, isOccurrence: false);
            CompareSeries(source, written);
            foreach (KeyValuePair<ContentLineComponent, ContentLineComponent?> pair in PairOverrides()) CompareOverride(pair.Key, pair.Value, source, written);
            CompareTimes();
        }

        private void Lose(string name) => IcsCalendarCodec.Lose(_document, name);

        /// <summary>Compares what the file has around the item. Its other properties describe the file and not the item.</summary>
        private void CompareCalendars() {
            if (_source.Calendar.Calendars.Count != 1) Lose("another VCALENDAR");
            ContentLineProperty[] versions = Item.Root.GetProperties("VERSION").ToArray();
            if (versions.Length != 1 || versions[0].Value.Trim() != "2.0") Lose("VERSION");
            string? scale = Item.Root.GetFirstProperty("CALSCALE")?.Value.Trim();
            if (scale != null && !scale.Equals("GREGORIAN", StringComparison.OrdinalIgnoreCase)) Lose("CALSCALE");
            if (_source.HasOtherMethod) Lose("METHOD");
            if (Normalize(_source.Method) != Normalize(_writtenMethod))
                Lose((Item.IsEvent ? IsStoreProjectableMethod(_source.Method) : IsStoreProjectableTaskMethod(_source.Method)) ? "METHOD" : "METHOD:" + _source.Method);
            foreach (ContentLineComponent component in _source.Calendar.Calendars.SelectMany(root => root.Components)) {
                string name = component.Name.ToUpperInvariant();
                if (ReferenceEquals(component, Item.Component) || name == "VTIMEZONE" || Item.Overrides.Contains(component)) continue;
                Lose(name == Item.Component.Name.ToUpperInvariant() ? "another " + name : name);
            }
            foreach (ContentLineComponent component in new[] { Item.Component }.Concat(_overrides).SelectMany(component => component.Components)) {
                if (!string.Equals(component.Name, "VALARM", StringComparison.OrdinalIgnoreCase)) Lose(component.Name.ToUpperInvariant());
            }

            static string Normalize(string method) => method.Length == 0 ? "PUBLISH" : method;
        }

        private void CompareSeries(Dictionary<string, CalendarFact> source, Dictionary<string, CalendarFact> written) {
            foreach (KeyValuePair<string, CalendarFact> pair in source) {
                if (IsSame(source, written, pair.Key)) continue;
                CalendarFact fact = pair.Value;
                if (fact.Parent != null && !IsSame(source, written, fact.Parent)) continue; // The person is reported.
                if (pair.Key == "DESCRIPTION" && written.TryGetValue("DESCRIPTION", out CalendarFact text) &&
                    (ContainsText(text.Value, fact.Value) || IsMarkupHeld(fact.Value, text.Value))) {
                    if (CollapseWhitespace(text.Value) != CollapseWhitespace(fact.Value)) _document.CalendarAdjustments |= CalendarAdjustments.Description;
                    continue;
                }
                Lose(fact.Name);
            }
            foreach (KeyValuePair<string, CalendarFact> pair in written) {
                if (source.ContainsKey(pair.Key)) continue;
                CalendarFact fact = pair.Value;
                if (fact.Parent != null && !source.ContainsKey(fact.Parent) || IsHarmlessAddition(pair.Key, fact)) continue;
                if (pair.Key == "SUMMARY") _document.CalendarAdjustments |= CalendarAdjustments.Summary;
                else if (pair.Key == "DESCRIPTION") _document.CalendarAdjustments |= CalendarAdjustments.Description;
                else if (pair.Key == "ORGANIZER") Lose("a meeting without ORGANIZER");
                else if (fact.Name == "ATTENDEE") Lose(IsResponse ? "a response without ATTENDEE" : "a recipient who is not an ATTENDEE");
                else Lose(fact.Name.Split('=')[0]);
            }
        }

        /// <summary>
        /// Values the calendar left open and the message, or Outlook's own form of the item, fills in without contradicting it.
        /// </summary>
        private bool IsHarmlessAddition(string key, CalendarFact fact) => key is "UID" or "CLASS" or "PRIORITY" ||
            key == "ORGANIZER" && IsResponse || // Exchange leaves out to whom its answer goes.
            key.StartsWith("X-", StringComparison.Ordinal) || key.StartsWith("CATEGORIES:", StringComparison.Ordinal) ||
            fact.Name.EndsWith(";CN", StringComparison.Ordinal) ||
            fact.Name == "ORGANIZER;SENT-BY" && string.Equals(fact.Value, GetMailbox(_document.Sender?.Address), StringComparison.Ordinal);

        /// <summary>
        /// Compares a changed occurrence. What it has in common with its series is only compared for being in common again, since
        /// the series was compared already.
        /// </summary>
        private void CompareOverride(ContentLineComponent component, ContentLineComponent? writtenComponent,
            Dictionary<string, CalendarFact> series, Dictionary<string, CalendarFact> writtenSeries) {
            Dictionary<string, CalendarFact> source = ReadFacts(Inherit(ToProperties(component), Item.Properties), Item, isSource: true, isOccurrence: true);
            Dictionary<string, CalendarFact> written = writtenComponent == null ? writtenSeries
                : ReadFacts(Inherit(ToProperties(writtenComponent), _written.Properties), _written, isSource: false, isOccurrence: true);
            _comparedKeys.Clear();
            foreach (string key in source.Keys.Concat(series.Keys).Concat(written.Keys).Concat(writtenSeries.Keys)) {
                if (!_comparedKeys.Add(key) || SeriesProperties.Contains(key)) continue;
                bool isHeld = IsSame(source, series, key) ? IsSame(written, writtenSeries, key) : IsSame(source, written, key);
                if (isHeld) continue;
                CalendarFact fact = source.TryGetValue(key, out CalendarFact own) || series.TryGetValue(key, out own) || written.TryGetValue(key, out own)
                    ? own : writtenSeries[key];
                if (fact.Parent != null && source.ContainsKey(fact.Parent) != written.ContainsKey(fact.Parent)) continue;
                Lose((source.ContainsKey(key) ? fact.Name : fact.Name.Split('=')[0]) + OfChangedOccurrence);
            }
        }

        /// <summary>An occurrence says what is different. Everything else is as in the series.</summary>
        private static List<IcsProperty> Inherit(List<IcsProperty> own, IReadOnlyList<IcsProperty> series) {
            var names = new HashSet<string>(StringComparer.Ordinal);
            foreach (IcsProperty property in own) names.Add(property.Name);
            foreach (string[] shared in SharedMeanings) {
                if (shared.Any(names.Contains)) names.UnionWith(shared);
            }
            foreach (IcsProperty property in series) {
                if (!names.Contains(property.Name)) own.Add(property);
            }
            return own;
        }

        private static bool IsSame(Dictionary<string, CalendarFact> left, Dictionary<string, CalendarFact> right, string key) =>
            left.TryGetValue(key, out CalendarFact first) ? right.TryGetValue(key, out CalendarFact second) && first.Value == second.Value : !right.ContainsKey(key);

        /// <summary>Reads what a component says besides its times and alarms. A value that means the same as none is left out.</summary>
        private Dictionary<string, CalendarFact> ReadFacts(IReadOnlyList<IcsProperty> properties, CalendarItem item, bool isSource, bool isOccurrence) {
            // Most properties give one fact or two.
            var facts = new Dictionary<string, CalendarFact>(properties.Count * 2, StringComparer.Ordinal);
            string method = isSource ? _source.Method : _writtenMethod;
            IcsCalendarZones zones = isSource ? _source.Zones : _writtenZones;
            string? organizer = GetProperty(properties, "ORGANIZER") is IcsProperty owner ? GetMailbox(owner.Value) : null;
            foreach (IGrouping<string, IcsProperty> group in properties.GroupBy(property => property.Name)) {
                string name = group.Key;
                if (IsBookkeeping(name)) continue;
                if (group.Skip(1).Any() && SingleProperties.Contains(name)) Add("another " + name, string.Empty, "another " + name);
                foreach (IcsProperty property in group) {
                    if (name == "ATTENDEE") AddAttendee(property);
                    else if (ReadProperty(name, property) && name != "ORGANIZER") AddParameters(property);
                    if (SingleProperties.Contains(name)) break;
                }
            }
            if (item.IsEvent) AddBusyStatus();
            AddImportance();
            return facts;

            void Add(string key, string value, string factName, string? parent = null) => facts[key] = new CalendarFact(value, factName, parent);

            // Returns false for a property that says nothing, so its parameters do not either.
            bool ReadProperty(string name, IcsProperty property) {
                if (name is "SUMMARY" or "LOCATION" or "DESCRIPTION") {
                    string text = ReadText(property);
                    if (string.IsNullOrWhiteSpace(text)) return false;
                    Add(name, text, name);
                    return true;
                }
                if (name == "X-ALT-DESC") {
                    if (!isSource || IsHtmlHeld(property, properties)) return false;
                    Add(name, property.Value, name);
                    return true;
                }
                string value = property.Value.Trim();
                string upper = value.ToUpperInvariant();
                switch (name) {
                    case "CATEGORIES":
                        foreach (string category in ContentLineText.Split(property.Value, ',').Where(category => !string.IsNullOrWhiteSpace(category)))
                            Add("CATEGORIES:" + category.Trim().ToUpperInvariant(), string.Empty, name);
                        return true;
                    case "CONTACT":
                        if (!string.IsNullOrWhiteSpace(ContentLineText.Unescape(value))) Add("CONTACT:" + NormalizeText(ContentLineText.Unescape(value)), string.Empty, name);
                        return true;
                    case "CLASS":
                        if (upper != "PUBLIC") Add(name, upper, name);
                        return true;
                    case "STATUS":
                        AddStatus(upper);
                        return true;
                    case "SEQUENCE":
                        if (ParseInt(value) != 0) Add(name, ParseInt(value)?.ToString(CultureInfo.InvariantCulture) ?? value, name);
                        return true;
                    case "PERCENT-COMPLETE":
                        if (value != "0") Add(name, value, name);
                        return true;
                    case "UID":
                        string uid = ContentLineText.Unescape(value).Trim();
                        if (uid.Length > 0) Add(name, uid, name);
                        return true;
                    case "ORGANIZER":
                        AddOrganizer(property);
                        return true;
                    case "COMPLETED":
                        Add(name, DescribeTime(property), IsDateOnly(property) ? name + ";VALUE=DATE" : name);
                        return true;
                    case "RECURRENCE-ID":
                        if (!isOccurrence) Add(name, DescribeTime(property), name);
                        return true;
                    case "PRIORITY":
                    case "TRANSP":
                    case "X-MICROSOFT-CDO-IMPORTANCE":
                    case "X-OFFICEIMO-REMINDER-SET": // Compared with the alarms.
                        return true;
                    case "X-MICROSOFT-CDO-BUSYSTATUS":
                        if (!item.IsEvent || !ParseBusyStatus(value).HasValue) Add(name + ":" + upper, string.Empty, name);
                        return true;
                    case "X-MICROSOFT-DISALLOW-COUNTER":
                        if (upper != "FALSE") Add(name, upper, name);
                        return true;
                    case "X-MICROSOFT-ISRESPONSEREQUESTED":
                        // The flag of the item is written as RSVP of its attendees.
                        if (isSource && !IsResponse && ParseBoolean(value) != _stored.Mapi.GetNullableValue(ResponseRequested)) Add(name, upper, name);
                        return true;
                    case "X-MICROSOFT-CDO-INTENDEDSTATUS":
                    case "X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE":
                    case "X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE":
                    case "X-MICROSOFT-CDO-REPLYTIME":
                        // They describe one message about a meeting and say nothing in a calendar. The year 1601 is Outlook's "never".
                        if (!IsMeetingMessage(_stored) || value.StartsWith("16010101", StringComparison.Ordinal)) return false;
                        Add(name, name.EndsWith("INTENDEDSTATUS", StringComparison.Ordinal) ? upper : DescribeTime(property), name);
                        return true;
                }
                if (ComparedAsTimes.Contains(name)) return true;
                if (name.StartsWith("X-OFFICEIMO-", StringComparison.Ordinal) || name.StartsWith("X-MS-OLK-ORIGINAL", StringComparison.Ordinal)) {
                    string described = IsCalendarDateProperty(name) || name.StartsWith("X-MS-OLK-ORIGINAL", StringComparison.Ordinal) ? DescribeTime(property) :
                        name.EndsWith("-EFFORT", StringComparison.Ordinal) && IcsDurationCodec.Parse(value) is TimeSpan effort
                            ? effort.Ticks.ToString(CultureInfo.InvariantCulture) : NormalizeText(ContentLineText.Unescape(value));
                    if (described.Length > 0) Add(name == "X-OFFICEIMO-COMPANY" ? name + ":" + described : name, described, name);
                } else if (IsRepeatedElsewhere(property, properties, item) ? AreTextLinksHeld(value) : IsRepeatedLink(property, properties)) {
                    if (isSource && name == "X-APPLE-STRUCTURED-LOCATION" && upper.IndexOf("GEO:", StringComparison.Ordinal) >= 0)
                        _document.CalendarAdjustments |= CalendarAdjustments.Coordinates;
                    return false;
                } else {
                    Add(name + ":" + value, string.Empty, name);
                }
                return true;
            }

            string DescribeTime(IcsProperty property) {
                if (IsDateOnly(property)) return property.Value.Trim();
                property.Parameters.TryGetValue("TZID", out string? id);
                return IcsTemporalValue.TryParseValue(property.Value.Trim(), "DATE-TIME", id, out IcsTemporalValue time) && zones.FindClock(time) is IcsClock clock
                    ? clock.Resolve(time.Value).UtcTicks.ToString(CultureInfo.InvariantCulture) : "local " + property.Value.Trim();
            }

            void AddParameters(IcsProperty property) {
                foreach (KeyValuePair<string, string> pair in property.Parameters) {
                    string parameter = pair.Key.ToUpperInvariant();
                    if (parameter == "VALUE" || parameter == "TZID" && IsTime(property.Name) || parameter == "FMTTYPE" && property.Name == "X-ALT-DESC" ||
                        parameter == "RANGE" && property.Name == "RECURRENCE-ID" || IsBookkeepingParameter(parameter, pair.Value.Trim())) continue;
                    Add(property.Name + ";" + parameter, pair.Value, property.Name + ";" + parameter);
                }
            }

            static bool IsTime(string name) => ComparedAsTimes.Contains(name) || IsCalendarDateProperty(name);

            void AddStatus(string status) {
                if (!item.IsEvent) {
                    int? parsed = ParseTaskStatus(status);
                    if (parsed != 0) Add("STATUS", parsed?.ToString(CultureInfo.InvariantCulture) ?? status, "STATUS");
                } else if (status is not ("CONFIRMED" or "TENTATIVE") && (status != "CANCELLED" || method != "CANCEL")) {
                    // A cancellation is one with or without its status.
                    Add("STATUS", status, "STATUS");
                }
            }

            // Tentative is a state of the meeting and also a kind of busy time. Outlook has the second.
            void AddBusyStatus() {
                int busy = ReadBusyStatus(properties) ?? BusyBusyStatus;
                string? transparency = GetValue(properties, "TRANSP")?.Trim().ToUpperInvariant();
                if (busy != BusyBusyStatus) {
                    Add("X-MICROSOFT-CDO-BUSYSTATUS", FormatBusyStatus(busy), GetProperty(properties, "X-MICROSOFT-CDO-BUSYSTATUS") != null
                        ? "X-MICROSOFT-CDO-BUSYSTATUS" : transparency != null && busy != TentativeBusyStatus ? "TRANSP" : "STATUS");
                }
                transparency ??= busy == 0 ? "TRANSPARENT" : "OPAQUE";
                if (busy == WorkingElsewhereBusyStatus && ParseTransparency(transparency).HasValue) return; // It can be either.
                if (transparency != "OPAQUE") Add("TRANSP", transparency, "TRANSP");
                else if (busy == 0) Add("TRANSP", "OPAQUE", "TRANSP");
                if (busy == TentativeBusyStatus || GetValue(properties, "STATUS")?.Trim().Equals("TENTATIVE", StringComparison.OrdinalIgnoreCase) == true) {
                    if (!facts.ContainsKey("STATUS")) Add("STATUS", "TENTATIVE", "STATUS");
                }
            }

            // Outlook has three levels, written as 1, 5 and 9. 0 says that there is none.
            void AddImportance() {
                EmailMessageImportance level = ParseImportance(properties) ?? EmailMessageImportance.Normal;
                string? priority = GetValue(properties, "PRIORITY")?.Trim();
                if (priority is null or "0") priority = level == EmailMessageImportance.High ? "1" : level == EmailMessageImportance.Low ? "9" : "5";
                if (priority != "5" || level != EmailMessageImportance.Normal) Add("PRIORITY", priority + " " + level, "PRIORITY");
            }

            void AddOrganizer(IcsProperty property) {
                if (organizer == null) {
                    Add("ORGANIZER", property.Value, "ORGANIZER");
                    return;
                }
                Add("ORGANIZER", organizer, "ORGANIZER");
                foreach (KeyValuePair<string, CalendarFact> fact in ReadPersonParameters(property, "ORGANIZER", organizer, organizer)) facts[fact.Key] = fact.Value;
            }

            void AddAttendee(IcsProperty property) {
                PersonFacts person = ReadAttendee(property, organizer);
                if (facts.ContainsKey(person.Key)) {
                    Add("another " + person.Key, string.Empty, "another ATTENDEE with the same address");
                    return;
                }
                Add(person.Key, string.Empty, "ATTENDEE");
                foreach (KeyValuePair<string, CalendarFact> fact in person.Parameters) facts[fact.Key] = fact.Value;
            }
        }

        /// <summary>What a calendar says about one attendee.</summary>
        private sealed class PersonFacts {
            internal PersonFacts(string key, string? organizer, List<KeyValuePair<string, CalendarFact>> parameters) {
                Key = key;
                Organizer = organizer;
                Parameters = parameters;
            }

            internal string Key { get; }
            /// <summary>The organizer of the component, which decides what the role of the attendee says.</summary>
            internal string? Organizer { get; }
            internal List<KeyValuePair<string, CalendarFact>> Parameters { get; }
        }

        /// <summary>Finds properties that say the same in the same words.</summary>
        private sealed class SamePerson : IEqualityComparer<IcsProperty> {
            internal static readonly SamePerson Instance = new SamePerson();

            public bool Equals(IcsProperty? left, IcsProperty? right) => left!.IsSame(right!);
            public int GetHashCode(IcsProperty property) => property.GetSameHashCode();
        }

        private PersonFacts ReadAttendee(IcsProperty property, string? organizer) {
            if (_people.TryGetValue(property, out PersonFacts? known) && known.Organizer == organizer) return known;
            string? mailbox = GetMailbox(property.Value);
            string key = "ATTENDEE:" + (mailbox ?? property.Value.Trim());
            return _people[property] = new PersonFacts(key, organizer, mailbox == null ? new List<KeyValuePair<string, CalendarFact>>()
                : ReadPersonParameters(property, key, mailbox, organizer));
        }

        private List<KeyValuePair<string, CalendarFact>> ReadPersonParameters(IcsProperty property, string key, string mailbox, string? organizer) {
            var facts = new List<KeyValuePair<string, CalendarFact>>(property.Parameters.Count);
            string kind = property.Name;
            string? status = property.Parameters.TryGetValue("PARTSTAT", out string? partstat) ? partstat.Trim() : null;
            foreach (KeyValuePair<string, string> pair in property.Parameters) {
                string parameter = pair.Key.ToUpperInvariant();
                string value = pair.Value.Trim();
                string upper = value.ToUpperInvariant();
                if (IsBookkeepingParameter(parameter, value)) continue;
                string factName = kind + ";" + parameter;
                if (parameter == "CN") {
                    value = MsgAddressProjection.Unquote(value);
                    // An address in place of a name is no name.
                    if (string.Equals(value, StripMailTo(property.Value), StringComparison.OrdinalIgnoreCase)) continue;
                    value = NormalizeText(value);
                } else if (parameter == "EMAIL") {
                    if (string.Equals(value, StripMailTo(property.Value), StringComparison.OrdinalIgnoreCase)) continue;
                } else if (parameter == "SENT-BY" && kind == "ORGANIZER") {
                    value = GetMailbox(value) ?? value;
                    if (value == mailbox) continue;
                } else if (kind == "ATTENDEE") {
                    switch (parameter) {
                        // An answer says how the attendee decided. What the attendee is, the invitation said.
                        case "CUTYPE":
                            if (upper is "INDIVIDUAL" or "UNKNOWN" || IsResponse && upper is "ROOM" or "RESOURCE") continue;
                            value = upper;
                            factName += "=" + upper;
                            break;
                        case "ROLE":
                            // A room is there and does not take part, whether its role says so or is left out. The organizer is the chair anyway.
                            if (IsResponse || upper == "REQ-PARTICIPANT" || upper == "NON-PARTICIPANT" && IsPlace(property) ||
                                upper == "CHAIR" && mailbox == organizer) continue;
                            value = upper;
                            factName += "=" + upper;
                            break;
                        case "PARTSTAT":
                            if (upper == "NEEDS-ACTION" && !IsResponse) continue;
                            value = upper;
                            factName += "=" + upper;
                            break;
                        case "RSVP":
                            if (IsResponse || ParseBoolean(value) == false) continue;
                            value = upper;
                            break;
                        case "X-MS-OLK-RESPTIME":
                            if (IsResponse || !ParseParticipation(status).HasValue) continue;
                            value = ParseUtc(value) is DateTimeOffset time ? time.UtcTicks.ToString(CultureInfo.InvariantCulture) : value;
                            break;
                    }
                }
                Add(key + ";" + parameter, value, factName, key);
            }
            if (kind == "ATTENDEE" && IsResponse && status == null) Add(key + ";PARTSTAT", "NEEDS-ACTION", "ATTENDEE;PARTSTAT=NEEDS-ACTION", key);
            return facts;

            void Add(string factKey, string value, string factName, string parent) =>
                facts.Add(new KeyValuePair<string, CalendarFact>(factKey, new CalendarFact(value, factName, parent)));
        }

        /// <summary>Reads a text, which is the same instance each time so that comparing it with itself takes no time.</summary>
        private string ReadText(IcsProperty property) {
            if (!_texts.TryGetValue(property, out string? text)) _texts.Add(property, text = NormalizeText(ContentLineText.Unescape(property.Value)));
            return text;
        }

        private sealed class HtmlDescription {
            internal HtmlDescription(string html, bool isInItem) {
                Html = html;
                IsInItem = isInItem;
            }

            internal string Html { get; }
            internal bool IsInItem { get; }
            internal string? Text { get; set; }
            /// <summary>The plain description that was compared last, and whether it or the item has the text.</summary>
            internal IcsProperty? Description { get; set; }
            internal bool? IsTextHeld { get; set; }
            internal bool? AreLinksHeld { get; set; }
        }

        /// <summary>Tells whether the text and links of an HTML description are in the item or in the plain description.</summary>
        private bool IsHtmlHeld(IcsProperty property, IReadOnlyList<IcsProperty> properties) {
            if (!_htmlDescriptions.TryGetValue(property, out HtmlDescription? known)) {
                string html = ContentLineText.Unescape(property.Value);
                known = new HtmlDescription(html, string.IsNullOrWhiteSpace(html) || string.Equals(html, _stored.Body.Html, StringComparison.Ordinal));
                _htmlDescriptions.Add(property, known);
            }
            if (known.IsInItem) return true;
            IcsProperty? description = GetProperty(properties, "DESCRIPTION");
            if (!known.IsTextHeld.HasValue || !ReferenceEquals(known.Description, description)) {
                string text = known.Text ??= RemoveWhitespace(EmailStoreSearchText.HtmlToText(known.Html, int.MaxValue));
                known.IsTextHeld = new[] { ContentLineText.Unescape(description?.Value), _stored.Body.Text, _stored.Body.Html == null ? null : EmailStoreSearchText.HtmlToText(_stored.Body.Html, int.MaxValue) }
                    .Any(other => other != null && RemoveWhitespace(other).IndexOf(text, StringComparison.Ordinal) >= 0);
                known.Description = description;
            }
            return known.IsTextHeld.Value && (known.AreLinksHeld ??= AreMarkupLinksHeld(known.Html));

            static string RemoveWhitespace(string value) => new string(value.Where(character => !char.IsWhiteSpace(character)).ToArray());
        }

        internal static string NormalizeText(string value) => value.Replace("\r\n", "\n").Replace('\r', '\n').Trim();

        private static string? GetMailbox(string? value) {
            if (string.IsNullOrWhiteSpace(value)) return null;
            string? address = value!.IndexOf(':') >= 0 ? StripMailTo(value) : value.Trim();
            return address == null ? null : (EmailSmtpAddress.NormalizeValue(address) ?? address).ToUpperInvariant();
        }
    }
}
