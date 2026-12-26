using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Email.Tests;

namespace OfficeIMO.Email.Store.Tests.Olm;

/// <summary>One record with too many attributes is refused alone, whatever valid XML it is made of.</summary>
public sealed class OlmAttributeLimitTests {
    private const string Location = "Local/Contacts/Contacts.xml";

    [Theory]
    [InlineData("<contact a='1' b='2' xmlns:x='urn:x'><x:p/></contact>")]
    [InlineData("<contact x:a='' b='' xmlns:x='urn:x'/>")]
    [InlineData("<x:contact a='1' b='2' xmlns:x='urn:x'><x:p></x:p></x:contact >")]
    [InlineData("<contact><x:p a='1' b='2' xmlns:x='urn:x'><x:q x:c=''/></x:p></contact>")]
    [InlineData("<contact a='1' b='2' xmlns='urn:d'><contact/></contact>")]
    public void ADeclarationBehindTheLimitDoesNotCostTheOtherRecords(string record) => Check(record, 1);

    [Fact]
    public void AnInheritedPrefixDoesNotCountAsAField() {
        Check("<contact r:a=''><r:p r:b=''>1</r:p></contact>", 3);
        // The declaration of the record can take the default namespace, which the prefix of the root keeps free.
        Check("<r:contact a='' xmlns='urn:d'/>", 2);
    }

    /// <summary>A normal read counts a declaration that repeats the root's. Repair leaves it out, so it can keep the record.</summary>
    [Fact]
    public void RepairKeepsARecordThatIsOverTheLimitOnlyByARepeatedDeclaration() =>
        Check("<contact xmlns:r='urn:r'><OPFContactCopyDisplayName>X</OPFContactCopyDisplayName></contact>", 1, isKeptByRepair: true);

    [Fact]
    public void GeneratedRecordsOverTheLimitAreRefusedAlone() {
        var random = new Random(20261226);
        for (int run = 0; run < 25; run++) {
            var generator = new RecordGenerator(random);
            string record = generator.Create();
            for (int limit = 1; limit <= generator.MostAttributes + 1; limit++) Check(record, limit);
        }
    }

    private static void Check(string record, int limit, bool isKeptByRepair = false) {
        // The small records have one field, so they fit every limit.
        static string Contact(string name) => "<contact><OPFContactCopyDisplayName>" + name + "</OPFContactCopyDisplayName></contact>";
        string contacts = "<contacts xmlns:r='urn:r'>" + Contact("One") + record + Contact("Two") + "</contacts>";
        XElement parsed = XDocument.Parse(contacts).Root!.Elements().ElementAt(1);
        bool refused = parsed.Descendants().Count() + parsed.DescendantsAndSelf().Attributes().Count() > limit;
        string context = "limit " + limit + ": " + record;
        var options = new EmailStoreReaderOptions { MaxPropertiesPerItem = limit };

        using (var archive = new ZipArchive(new MemoryStream(Archive(contacts)))) {
            var reader = new OlmStoreReader(options, isolateItemFailures: true);
            string[] ids = reader.ReadArchive(archive, "archive.olm", 0, CancellationToken.None).Store.Folders
                .SelectMany(folder => folder.Items).Select(item => item.Id + " " + item.Document.Subject).ToArray();

            Assert.True(ids.First() == "olm:item:" + Location + "#0 One" && ids.Last() == "olm:item:" + Location + "#2 Two", context);
            Assert.True(ids.Length == (refused ? 2 : 3), context);
            Assert.True(reader.IsolatedFailures.Select(failure => failure.Code + " " + failure.Location)
                .SequenceEqual(refused ? new[] { "EMAIL_STORE_OLM_ITEM_UNREADABLE " + Location + "#1" } : Array.Empty<string>()), context);
        }

        // Text behind the root makes the entry need repair.
        foreach (string damage in new[] { "", "x" }) {
            DbxStoreReaderTests.WithDestination(destination => {
                using var input = new MemoryStream(Archive(contacts + damage), writable: false);
                EmailStoreSalvageReport report = StoreConversion.Salvage(input, "archive.olm", destination,
                    new EmailStoreSalvageOptions { ReaderOptions = options });

                Assert.True(report.Entries.Select(entry => entry.SourceLocation)
                    .SequenceEqual(Enumerable.Range(0, 3).Select(index => Location + "#" + index)), context);
                Assert.True(report.Entries.Select(entry => entry.Status == EmailStoreSalvageStatus.NotRecovered)
                    .SequenceEqual(new[] { false, refused && !(isKeptByRepair && damage.Length > 0), false }), context);
                Assert.True(report.Entries[0].Subject == "One" && report.Entries[2].Subject == "Two", context);
            });
        }
    }

    private static byte[] Archive(string contacts) {
        using var builder = new OlmTestArchiveBuilder();
        return builder.AddText(Location, contacts).Build();
    }

    /// <summary>Writes a random valid record with prefixes that are declared on it, on a parent, or on the root.</summary>
    private sealed class RecordGenerator {
        private static readonly string[] Values = { "", "1", ">", "/>", "=", "a='b", "&lt;/contact>", "&amp;", "-->", "]]>" };
        private readonly Random _random;
        internal RecordGenerator(Random random) => _random = random;
        internal int MostAttributes { get; private set; }

        internal string Create() => Element("contact", new[] { "r" }, depth: 0);

        private string Element(string name, string[] inherited, int depth) {
            string[] declared = new[] { "x", "y", "r" }.Where(_ => _random.Next(3) == 0).ToArray();
            string[] prefixes = inherited.Union(declared).ToArray();
            var attributes = declared.Select(prefix => "xmlns:" + prefix + "=" + Quote("urn:" + prefix + depth)).ToList();
            if (_random.Next(4) == 0) attributes.Add("xmlns=" + Quote("urn:default" + depth));
            for (int index = _random.Next(5); index > 0; index--) attributes.Add(Prefix() + "a" + index + Space() + "=" + Space() + Quote(Values[_random.Next(Values.Length)]));
            // The declaration of a prefix can come after its use.
            attributes = attributes.OrderBy(_ => _random.Next()).ToList();
            MostAttributes = Math.Max(MostAttributes, attributes.Count);
            string qualified = Prefix() + name;
            string start = "<" + qualified + string.Concat(attributes.Select(attribute => " " + Space() + attribute)) + Space();
            if (_random.Next(4) == 0) return start + "/>";
            string content = string.Empty;
            for (int index = depth == 3 ? 0 : _random.Next(4); index > 0; index--) {
                content += _random.Next(5) switch {
                    0 => "text > 'quoted\"",
                    1 => "<!-- </" + qualified + "> <b c='1' d='2'> -->",
                    2 => "<![CDATA[</" + qualified + "><b c='1' d='2'>]]>",
                    3 => "<?pi </" + qualified + "> a='1' ?>",
                    _ => Element(_random.Next(3) == 0 ? "contact" : "p" + index, prefixes, depth + 1)
                };
            }
            return start + ">" + content + "</" + qualified + Space() + ">";

            string Prefix() => _random.Next(2) == 0 ? string.Empty : prefixes[_random.Next(prefixes.Length)] + ":";
        }

        private string Space() => _random.Next(4) switch { 0 => " ", 1 => "\n", _ => string.Empty };

        private string Quote(string value) => value.IndexOf('\'') >= 0 || _random.Next(2) == 0 ? "\"" + value + "\"" : "'" + value + "'";
    }
}
