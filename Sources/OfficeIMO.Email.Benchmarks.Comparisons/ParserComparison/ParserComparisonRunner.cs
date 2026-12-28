using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;

namespace OfficeIMO.Email.Benchmarks.Comparisons.ParserComparison;

/// <summary>Reads collections with OfficeIMO.Email, MimeKit and Python's email package and reports where they differ.</summary>
internal static class ParserComparisonRunner {
    internal static int Run(string[] args) {
        var directories = new List<(string Name, string Path)>();
        string? enron = null, output = null, script = null, page = null, python = "python";
        int step = 250;
        for (int index = 0; index + 1 < args.Length; index += 2) {
            string value = args[index + 1];
            switch (args[index]) {
                case "--directory": directories.Add((value[..value.IndexOf('=')], value[(value.IndexOf('=') + 1)..])); break;
                case "--enron": enron = value; break;
                case "--enron-step": step = int.Parse(value); break;
                case "--script": script = value; break;
                case "--python": python = value; break;
                case "--output": output = value; break;
                case "--page": page = value; break;
                default: throw new ArgumentException("Unknown option: " + args[index]);
            }
        }
        if (script == null || output == null) throw new ArgumentException("--script and --output are required.");
        Directory.CreateDirectory(output);

        IEnumerable<MailItem> items = directories.SelectMany(directory => MailSources.ReadDirectory(directory.Name, directory.Path));
        if (enron != null) items = items.Concat(MailSources.ReadTarGz("Enron", enron, step));

        // MimeKit's documentation asks applications to do this. Without it MimeKit misreads most older charsets.
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        var clock = Stopwatch.StartNew();
        var differences = new ConcurrentBag<MailDifference>();
        var counts = new ConcurrentDictionary<(string Collection, string Field, Agreement Agreement), int>();
        var messages = new ConcurrentDictionary<string, int>();
        using var queue = new BlockingCollection<MailItem>(256);
        Exception? failure = null;
        Thread[] workers = Enumerable.Range(0, Math.Clamp(Environment.ProcessorCount / 2, 1, 8)).Select(_ => new Thread(() => {
            try {
                using var reader = new PythonMailObserver(python, script);
                foreach (MailItem item in queue.GetConsumingEnumerable()) {
                    MailObservation office = OfficeMailObserver.Observe(item.Data);
                    MailObservation mimeKit = MimeKitMailObserver.Observe(item.Data);
                    MailObservation other = reader.Observe(item.Data);
                    messages.AddOrUpdate(item.Collection, 1, (_, count) => count + 1);
                    if (office.Error != null || mimeKit.Error != null || other.Error != null) {
                        differences.Add(new MailDifference(item.Collection, item.Name, "", "read", Agreement.NoneAgree,
                            office.Error ?? "", mimeKit.Error ?? "", other.Error ?? ""));
                        continue;
                    }
                    foreach (var group in MailComparer.Compare(office, mimeKit, other).GroupBy(value => value.Field)) {
                        // The counts are messages, so one with several differences counts once. Every difference gets a cause.
                        var first = group.FirstOrDefault(value => value.Agreement != Agreement.All, group.First());
                        counts.AddOrUpdate((item.Collection, first.Field, first.Agreement), 1, (_, count) => count + 1);
                        foreach (var value in group.Where(value => value.Agreement != Agreement.All)) {
                            differences.Add(new MailDifference(item.Collection, item.Name, value.Embedded, value.Field, value.Agreement,
                                value.OfficeIMO, value.MimeKit, value.Python));
                        }
                    }
                }
            } catch (Exception exception) {
                failure = exception;
                foreach (MailItem _ in queue.GetConsumingEnumerable()) { }
            }
        }, 16 * 1024 * 1024)).ToArray();
        foreach (Thread worker in workers) worker.Start();
        foreach (MailItem item in items) queue.Add(item);
        queue.CompleteAdding();
        foreach (Thread worker in workers) worker.Join();
        if (failure != null) throw new InvalidOperationException("The comparison stopped.", failure);

        var jsonOptions = new JsonSerializerOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
        File.WriteAllLines(Path.Combine(output, "differences.jsonl"), differences
            .OrderBy(value => value.Collection).ThenBy(value => value.Item, StringComparer.Ordinal)
            .ThenBy(value => value.Embedded, StringComparer.Ordinal).ThenBy(value => value.Field)
            .Select(value => JsonSerializer.Serialize(new { Cause = DifferenceCauses.Find(value)?.Id, Difference = Shorten(value) }, jsonOptions)));
        foreach (var collection in messages.OrderBy(value => value.Key)) {
            Console.WriteLine($"{collection.Key}: {collection.Value} messages");
            foreach (string field in MailComparer.Fields) {
                Console.WriteLine($"  {field,-20}" + string.Join(" ", Enum.GetValues<Agreement>()
                    .Select(agreement => $"{agreement}={counts.GetValueOrDefault((collection.Key, field, agreement))}")));
            }
        }
        ILookup<DifferenceCause?, MailDifference> byCause = differences.ToLookup(DifferenceCauses.Find);
        foreach (var cause in byCause.Where(group => group.Key != null)) {
            Console.WriteLine($"{cause.Key!.Id,-28}" + string.Join(" ", messages.Keys.Order().Select(name => name + "=" + CountMessages(cause, name))));
        }
        Console.WriteLine($"{clock.Elapsed.TotalSeconds:F1} s");
        MailDifference[] unexplained = byCause[null].ToArray();
        foreach (var group in unexplained.GroupBy(value => (value.Collection, value.Field, value.Agreement)))
            Console.WriteLine($"UNEXPLAINED {group.Key.Collection} {group.Key.Field} {group.Key.Agreement}: {group.Count()}, first {group.Min(value => value.Item + value.Embedded)}");
        if (unexplained.Length > 0) return 1;
        if (page != null) File.WriteAllText(page, ComparisonPage.Write(messages, differences, byCause, step, PythonMailObserver.ReadVersion(python, script), File.Exists(page) ? File.ReadAllLines(page) : []));
        return 0;
    }

    internal static int CountMessages(IEnumerable<MailDifference> differences, string collection) =>
        differences.Where(value => value.Collection == collection).Select(value => value.Item).Distinct().Count();

    /// <summary>Keeps the part of long values around the first character that is not the same everywhere.</summary>
    private static MailDifference Shorten(MailDifference value) {
        string[] all = [value.OfficeIMO, value.MimeKit, value.Python];
        int same = 0;
        while (all.All(text => same < text.Length) && all[0][same] == all[1][same] && all[0][same] == all[2][same]) same++;
        int start = Math.Max(0, same - 60);
        string Cut(string text) => text.Length <= 400 ? text : (start > 0 ? "…" : "") + text[Math.Min(start, text.Length)..Math.Min(start + 400, text.Length)];
        return value with { OfficeIMO = Cut(value.OfficeIMO), MimeKit = Cut(value.MimeKit), Python = Cut(value.Python) };
    }
}
