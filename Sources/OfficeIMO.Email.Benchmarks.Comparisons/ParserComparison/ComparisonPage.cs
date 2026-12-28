using System.Collections.Concurrent;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>Writes the results as the page in Docs. It names no message of the Enron collection, whose mail is real.</summary>
internal static class ComparisonPage {
    private const string EnronSentence = "Enron is ";
    private const string EarlierRun = " Its numbers are from an earlier run, before the last changes to the reader.";

    internal static string Write(ConcurrentDictionary<string, int> messages, IReadOnlyCollection<MailDifference> differences,
        ILookup<DifferenceCause?, MailDifference> byCause, int step, string pythonVersion, string[] earlier) {
        // A run without the Enron archive keeps the numbers that the page has for it.
        bool keepsEnron = !messages.ContainsKey("Enron") && earlier.Any(line => line.StartsWith(EnronSentence, StringComparison.Ordinal));
        string[] collections = messages.Keys.Concat(keepsEnron ? ["Enron"] : []).Order(StringComparer.Ordinal).ToArray();
        Dictionary<string, string> enronCauses = keepsEnron ? ReadEnronCauses(earlier) : [];
        int CauseCount(DifferenceCause cause, string collection) => keepsEnron && collection == "Enron"
            ? int.Parse(enronCauses.GetValueOrDefault(cause.Title, "0"), NumberStyles.AllowThousands, CultureInfo.InvariantCulture)
            : ParserComparisonRunner.CountMessages(byCause[cause], collection);
        var page = new StringBuilder();
        void Line(string text = "") => page.Append(text).Append('\n');
        string Number(int value) => value.ToString("N0", CultureInfo.InvariantCulture);

        Line("# How OfficeIMO.Email reads mail compared with other parsers");
        Line();
        Line("<!-- Written by Build/Email/Compare-EmailParsers.ps1. Change the texts in DifferenceCauses.cs and ComparisonPage.cs. -->");
        Line();
        Line($"The same messages were read with OfficeIMO.Email, MimeKit {System.Diagnostics.FileVersionInfo.GetVersionInfo(typeof(MimeKit.MimeMessage).Assembly.Location).ProductVersion!.Split('+')[0]} and the email package of Python {pythonVersion}. Compared were the header names, subject, message identifier, date and zone, addresses and names, plain text and HTML after decoding, and the type, name, size and SHA-256 of every part, also inside attached messages.");
        Line();
        Line("Agreement is no proof: three parsers can share a mistake. A difference is not a mistake either, so each cause below was judged by the standard and by what the sender meant.");
        Line();
        Line("## Results");
        Line();
        Line("| Collection | Messages | Read the same by all three | OfficeIMO differs from both others, which agree | Others closer to the standard |");
        Line("| --- | ---: | ---: | ---: | ---: |");
        foreach (string collection in collections) {
            if (keepsEnron && collection == "Enron") {
                Line(earlier.First(line => line.StartsWith("| Enron | ", StringComparison.Ordinal)));
                continue;
            }
            MailDifference[] own = differences.Where(value => value.Collection == collection).ToArray();
            Line($"| {collection} | {Number(messages[collection])} | {Number(messages[collection] - ParserComparisonRunner.CountMessages(own, collection))} | " +
                $"{Number(ParserComparisonRunner.CountMessages(own.Where(value => value.Agreement == Agreement.OfficeIMOAlone), collection))} | " +
                $"{Number(ParserComparisonRunner.CountMessages(own.Where(value => DifferenceCauses.Find(value)!.Verdict == Verdict.Others), collection))} |");
        }
        Line();
        if (messages.ContainsKey("Enron"))
            Line(EnronSentence + (step == 1 ? "the complete collection of 7 May 2015." : $"every {step}th message of the collection of 7 May 2015."));
        else if (keepsEnron)
            Line(earlier.First(line => line.StartsWith(EnronSentence, StringComparison.Ordinal)).Replace(EarlierRun, "", StringComparison.Ordinal) + EarlierRun);
        Line("The other collections are the EML and mbox samples of the MimeKit and MSGReader projects at the revisions in [the catalog](../Sources/OfficeIMO.Email.Tests/Corpora/producer-corpora.json). Many of them were made or collected because they are damaged, so their share of differences says nothing about ordinary mail. MSG and TNEF files have their own [checks](../Build/Email/README.md), as neither MimeKit nor Python reads MSG.");
        foreach ((Verdict verdict, string title, string text) in new[] {
            (Verdict.Others, "Where the others are closer to the standard", "OfficeIMO departs from the standard on purpose here."),
            (Verdict.Open, "Where the right reading is open", "The standard allows more than one reading, or says something other than what the sender meant."),
            (Verdict.OfficeIMO, "Where OfficeIMO reads more or better", "At least one of the others loses or changes something here.")
        }) {
            var causes = DifferenceCauses.All.Where(cause => cause.Verdict == verdict && collections.Any(name => CauseCount(cause, name) > 0)).ToArray();
            if (causes.Length == 0) continue;
            Line();
            Line("## " + title);
            Line();
            Line(text + " The numbers are messages.");
            Line();
            Line("| Cause | " + string.Join(" | ", collections) + " | What happens |");
            Line("| --- | " + string.Concat(collections.Select(_ => "---: | ")) + "--- |");
            foreach (DifferenceCause cause in causes) {
                Line($"| {cause.Title} | " + string.Join(" | ", collections.Select(name => Number(CauseCount(cause, name)))) + $" | {cause.Reason} |");
            }
        }
        Line();
        Line("## Run it again");
        Line();
        Line("[Build/Email](../Build/Email/README.md#compare-with-other-parsers) describes the collections and the command. A difference that no known cause explains fails the run.");
        return page.ToString();
    }

    /// <summary>Reads the number of Enron messages of every cause from the column with that name.</summary>
    private static Dictionary<string, string> ReadEnronCauses(string[] page) {
        var counts = new Dictionary<string, string>();
        int column = -1;
        foreach (string line in page) {
            string[] cells = line.Split(" | ");
            if (cells[0] == "| Cause") column = Array.IndexOf(cells, "Enron");
            else if (!line.StartsWith("| ", StringComparison.Ordinal)) column = -1;
            else if (column > 0 && !line.StartsWith("| ---", StringComparison.Ordinal)) counts[cells[0][2..]] = cells[column];
        }
        return counts;
    }
}
