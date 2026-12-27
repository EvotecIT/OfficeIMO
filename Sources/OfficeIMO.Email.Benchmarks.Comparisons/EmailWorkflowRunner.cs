using System.Globalization;
using System.Text;
using OfficeIMO.Benchmarks;
using OfficeIMO.Email.AddressBook;
using OfficeIMO.Email.AddressBook.Tests;

namespace OfficeIMO.Email.Benchmarks.Comparisons;

/// <summary>
/// Compares opening and complete reading of small, normal and large EML and MSG files, and measures OfficeIMO workflows
/// that the other libraries don't have. Every lane must return the expected content before it is timed; a comparison
/// library that doesn't is listed and not timed. Runs on .NET 10 and .NET Framework.
/// </summary>
internal static class EmailWorkflowRunner {
    internal static int Run(string[] args) {
        string? only = ReadOption(args, "--case");
        string? output = ReadOption(args, "--output");
        var rows = new StringBuilder("| Workflow | Input | Library | us | Allocated KB |\n| --- | --- | --- | ---: | ---: |\n");
        var notes = new List<string>();
        foreach (string scaleName in EmailMimeComparisonCorpus.WorkflowScaleNames) {
            EmailMimeBenchmarkScale scale = EmailMimeComparisonCorpus.Get(scaleName);
            using MimeKit.MimeMessage message = EmailMimeComparisonCorpus.CreateMimeMessage(scale);
            byte[] eml = EmailMimeComparisonCorpus.WriteMimeKit(message);
            Compare("eml-open", scaleName, eml, EmailWorkflowLanes.OpenMime, complete: false);
            Compare("eml-read", scaleName, eml, EmailWorkflowLanes.ReadMime, complete: true);
#if NET10_0_OR_GREATER
            byte[] msg = EmailOutlookComparison.WriteMeziantouMsg(EmailOutlookComparison.CreateMeziantouMapi(scale));
#else
            byte[] msg = EmailMimeComparisonCorpus.CreateOfficeDocument(scale).ToBytes(new EmailSaveOptions { Format = EmailFileFormat.OutlookMsg });
#endif
            Compare("msg-open", scaleName, msg, EmailWorkflowLanes.OpenMsg, complete: false);
            Compare("msg-read", scaleName, msg, EmailWorkflowLanes.ReadMsg, complete: true);

            void Compare(string workflow, string input, byte[] data, IReadOnlyList<EmailWorkflowLane> lanes, bool complete) {
                if (!IsSelected(workflow)) return;
                string expected = Expected(scale).Describe(complete);
                EmailWorkflowLane[] valid = lanes.Where(lane => IsValid(lane, workflow, input, data, expected, complete)).ToArray();
                Measure(workflow, input + " (" + data.Length.ToString("N0", CultureInfo.InvariantCulture) + " bytes)",
                    valid.Select(lane => new KeyValuePair<string, Action>(lane.Library, () => lane.Read(data))).ToArray(),
                    data.Length < 1024 * 1024 ? 100 : 2);
            }
        }
        foreach ((string name, string input, Func<Action> prepare) in OfficeWorkflows()) {
            if (IsSelected(name)) Measure(name, input, new[] { new KeyValuePair<string, Action>("OfficeIMO", prepare()) }, 1);
        }
        if (notes.Count > 0) rows.Append("\nNot timed, because the content differs:\n\n").Append(string.Concat(notes.Select(static note => "- " + note + "\n")));
        Console.Write(rows);
        if (output != null) File.WriteAllText(Path.GetFullPath(output), rows.ToString());
        return 0;

        bool IsSelected(string workflow) => only == null || workflow.StartsWith(only, StringComparison.OrdinalIgnoreCase);

        void Measure(string workflow, string input, KeyValuePair<string, Action>[] lanes, int repeat) {
            LaneTimer.Measurement[] measured = LaneTimer.Measure(lanes.Select(static lane => lane.Value).ToArray(), rounds: 15, repeat, warmupMilliseconds: 600);
            for (int index = 0; index < lanes.Length; index++) {
                rows.Append(string.Format(CultureInfo.InvariantCulture, "| {0} | {1} | {2} | {3:N1} | {4:N1} |\n", workflow, input, lanes[index].Key,
                    measured[index].Milliseconds * 1000, measured[index].AllocatedBytes / 1024D));
            }
            Console.Error.WriteLine("timed " + workflow + " " + input);
        }

        bool IsValid(EmailWorkflowLane lane, string workflow, string input, byte[] data, string expected, bool complete) {
            string problem;
            try {
                if (lane.Read(data).Describe(complete) == expected) return true;
                problem = "returned other content";
            } catch (Exception exception) when (lane.Library != "OfficeIMO") {
                problem = exception.GetType().Name + ": " + exception.Message;
            }
            if (lane.Library == "OfficeIMO") throw new InvalidDataException($"OfficeIMO {workflow} {input}: {problem}.");
            notes.Add($"{lane.Library}, {workflow}, {input}: {problem}.");
            return false;
        }
    }

    private static EmailWorkflowResult Expected(EmailMimeBenchmarkScale scale) {
        EmailDocument source = EmailMimeComparisonCorpus.CreateOfficeDocument(scale);
        var result = new EmailWorkflowResult { Subject = source.Subject, From = source.From!.Address, Text = source.Body.Text, Html = source.Body.Html };
        foreach (EmailAttachment attachment in source.Attachments) result.Attachments.Add(new(attachment.FileName!, attachment.Content!));
        return result;
    }

    private static IEnumerable<(string Name, string Input, Func<Action> Prepare)> OfficeWorkflows() {
        yield return ("calendar-series", "2,000 changed occurrences, 400 KB text", static () => {
            byte[] message = Encoding.UTF8.GetBytes(CreateSeries(occurrences: 1, changes: 2000, attendees: 0, textCharacters: 400 * 1024));
            return () => Require(EmailDocument.Load(message).Appointment != null);
        });
        yield return ("calendar-attendees", "20 attendees, 3,000 dates", static () => {
            byte[] message = Encoding.UTF8.GetBytes(CreateSeries(occurrences: 3000, changes: 0, attendees: 20, textCharacters: 200));
            return () => Require(EmailDocument.Load(message).Appointment != null);
        });
        yield return ("calendar-changes", "20 attendees, 3,000 changed occurrences", static () => {
            byte[] message = Encoding.UTF8.GetBytes(CreateSeries(occurrences: 1, changes: 3000, attendees: 20, textCharacters: 2000));
            return () => Require(EmailDocument.Load(message).Appointment != null);
        });
        yield return ("address-book-search", "20,000 people, one name", static () => {
            OfflineAddressBook book = OpenAddressBook(20_000);
            return () => Require(book.Search(new OfflineAddressBookSearchQuery { Terms = { "person 19999" } }).Results.Count == 1);
        });
        yield return ("address-book-index", "20,000 people", static () => {
            OfflineAddressBook book = OpenAddressBook(20_000);
            return () => Require(book.BuildIdentityIndex().Resolve("person19999@example.test").Candidates.Count > 0);
        });
        yield return ("address-book-lookup", "20,000 people, 1,000 lookups", static () => {
            OfflineAddressBookIdentityIndex index = OpenAddressBook(20_000).BuildIdentityIndex();
            string[] addresses = Enumerable.Range(0, 1000).Select(static value => $"person{value * 17}@example.test").ToArray();
            return () => {
                foreach (string address in addresses) Require(index.Resolve(address).Candidates.Count > 0);
            };
        });
    }

    private static OfflineAddressBook OpenAddressBook(int people) {
        var fixture = new OabV4Fixture();
        for (int index = 0; index < people; index++)
            fixture.AddPerson("Person " + index, $"person{index}@example.test", "person" + index, "Person", "Number" + index, "Department " + index % 40);
        return OfflineAddressBook.Open(new MemoryStream(fixture.Build(), writable: false), new OfflineAddressBookReaderOptions { SourceName = "synthetic.oab" });
    }

    private static string CreateSeries(int occurrences, int changes, int attendees, int textCharacters) {
        var start = new DateTime(2026, 1, 5, 9, 0, 0);
        var calendar = new StringBuilder("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//Example//EN\r\nMETHOD:REQUEST\r\n");
        AppendEvent(null, start);
        for (int index = 1; index <= changes; index++) AppendEvent(start.AddDays(index), start.AddDays(index).AddHours(1));
        calendar.Append("END:VCALENDAR\r\n");
        return "From: sender@example.test\r\nTo: reader@example.test\r\nSubject: Series\r\nMIME-Version: 1.0\r\n" +
            "Content-Type: text/calendar; charset=utf-8; method=REQUEST\r\n\r\n" + calendar;

        void AppendEvent(DateTime? replaced, DateTime begins) {
            calendar.Append("BEGIN:VEVENT\r\nUID:series@example.test\r\nDTSTAMP:20260101T000000Z\r\nSUMMARY:Series\r\n");
            if (replaced is { } original) calendar.Append("RECURRENCE-ID:").Append(Format(original)).Append("\r\n");
            else if (changes > 0) calendar.Append("RRULE:FREQ=DAILY;COUNT=").Append(changes + 10).Append("\r\n");
            else for (int index = 1; index < occurrences; index++) calendar.Append("RDATE:").Append(Format(begins.AddDays(index))).Append("\r\n");
            calendar.Append("DTSTART:").Append(Format(begins)).Append("\r\nDTEND:").Append(Format(begins.AddHours(1))).Append("\r\nORGANIZER;CN=Sender:mailto:sender@example.test\r\n");
            for (int index = 0; index < attendees; index++)
                calendar.Append("ATTENDEE;CN=Person ").Append(index).Append(":mailto:person").Append(index).Append("@example.test\r\n");
            if (replaced == null) calendar.Append("DESCRIPTION:").Append(CreateText(textCharacters)).Append("\r\n");
            calendar.Append("END:VEVENT\r\n");
        }
    }

    private static string CreateText(int characters) {
        var text = new StringBuilder(characters + 64);
        while (text.Length < characters) text.Append("The agenda has several points and every one of them takes time. ");
        return text.ToString(0, characters);
    }

    private static string Format(DateTime value) => value.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture);

    private static void Require(bool condition) {
        if (!condition) throw new InvalidDataException("The workflow did not return its expected result.");
    }

    private static string? ReadOption(string[] args, string name) {
        int index = Array.FindIndex(args, value => string.Equals(value, name, StringComparison.OrdinalIgnoreCase));
        return index >= 0 && index + 1 < args.Length ? args[index + 1] : null;
    }
}
