using System.Text;
using static OfficeIMO.Email.Tests.NsfTestDatabase;

namespace OfficeIMO.Email.Tests;

/// <summary>Generated databases that the tests and the fuzz target share.</summary>
internal static class NsfSampleDatabases {
    // New York: UTC-5, and UTC-4 from the second Sunday in March to the first one in November.
    internal const string Eastern = "Z=5$DO=1$DL=3 2 1 11 1 1$ZX=25$ZN=Eastern";
    internal static readonly byte[] Photo = { 0xFF, 0xD8, 0xFF, 0xE0, 1, 2, 3, 4 };

    /// <summary>
    /// Mondays at 10:00 in New York. Daylight saving time starts on 8 March. 16 March is missing, and 23 March was moved.
    /// </summary>
    internal static NsfTestDatabase CreateRepeatingMeeting() {
        DateTime[] kept = { Utc(2026, 3, 2, 15), Utc(2026, 3, 9, 14), Utc(2026, 3, 30, 14) };
        Item[] common = {
            Text("Form", "Appointment"), Text("AppointmentType", "3"), Text("Subject", "Planning"), Text("ApptUNID", "5A1B"), Text("Repeats", "1"),
            Text("StartTimeZone", Eastern), Text("Location", "Room 1"), Text("Chair", "CN=Jane Doe/O=Example"),
            Text("From", "CN=Jane Doe/O=Example"), Text("INetFrom", "jane@example.com"), Number("SequenceNum", 2),
            TextList("RequiredAttendees", "CN=John Roe/O=Example", "ada@example.com"), TextList("INetRequiredNames", "john@example.com", "."),
            TextList("OptionalAttendees", "bob@example.com"), Text("Room", "Blue@example.com")
        };
        var builder = new NsfTestDatabase();
        builder.AddNote(common.Append(Times("RepeatDates", kept)));
        builder.AddNote(common.Concat(Shown(kept, 60)).Append(Times("RepeatInstanceDates", kept)).Append(Body("Agenda"))
            .Append(Number("$Alarm", 1)).Append(Number("$AlarmOffset", -15)));
        builder.AddNote(common.Where(item => item.Name != "Location").Append(Text("Location", "Room 2")).Concat(Shown(new[] { Utc(2026, 3, 24, 18) }, 30))
            .Append(Times("RepeatInstanceDates", Utc(2026, 3, 23, 14))).Append(Body("New agenda")));
        return builder;
    }

    internal static NsfTestDatabase CreateAddressBook() {
        var builder = new NsfTestDatabase();
        Item photo = builder.AddFile("ContactPhoto", Photo, Photo.Length);
        builder.AddNote(new[] {
            Text("Form", "Person"), Text("Title", "Dr."), Text("FirstName", "Jane"), Text("MiddleInitial", "Q."), Text("LastName", "Doe"),
            TextList("FullName", "CN=Jane Doe/O=Example", "Jane Doe"), Text("CompanyName", "Example Ltd"), Text("JobTitle", "Engineer"),
            Text("OfficeStreetAddress", "1 Main St"), Text("OfficeCity", "Springfield"), Text("StreetAddress", "2 Side St"),
            Text("OfficePhoneNumber", "555-0100"), Text("PhoneNumber", "555-0101"), Text("CellPhoneNumber", "555-0102"), Text("OfficeFAXPhoneNumber", "555-0103"),
            Text("MailAddress", "CN=Jane Doe/O=Example at Example"), Text("InternetAddress", "jane@example.com"), Text("email_1", "JANE@example.com"),
            Text("mobileEmail", "jane@home.example"), Date("Birthday", new DateTime(1980, 2, 29)), Text("Categories", "Friends"),
            RichText("Comment", Paragraph, TextRun(Encoding.ASCII.GetBytes("Met in Oslo"))), photo
        });
        foreach (string address in new[] { "john@example.com", "john@other.example" })
            builder.AddNote(new[] { Text("Form", "Person"), Text("FirstName", "John"), Text("LastName", "Roe"), Text("FullName", "CN=John Roe/O=Example"), Text("InternetAddress", address) });
        builder.AddNote(new[] { Text("Form", "Group"), Text("ListName", "Team"), Text("ListDescription", "Everyone"),
            TextList("Members", "CN=Jane Doe/O=Example", "ada@example.com", "CN=John Roe/O=Example", "CN=Unknown/O=Example") });
        builder.AddNote(new[] { Text("Form", "Connection"), Text("Source", "CN=Mail/O=Example") });
        return builder;
    }

    internal static IEnumerable<Item> Shown(DateTime[] starts, int minutes) => new[] {
        Times("CalendarDateTime", starts), Times("StartDateTime", starts), Times("EndDateTime", starts.Select(start => start.AddMinutes(minutes)).ToArray())
    };

    internal static Item Body(string text) => RichText(Paragraph, TextRun(Encoding.ASCII.GetBytes(text)));

    private static DateTime Utc(int year, int month, int day, int hour) => new(year, month, day, hour, 0, 0, DateTimeKind.Utc);
}
