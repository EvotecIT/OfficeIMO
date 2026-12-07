namespace OfficeIMO.Opml.Tests;

public sealed class OpmlEditedFidelityTests {
    [Fact]
    public void EditedSavePreservesCharacterReferencesInUnchangedAttributes() {
        const string input = """
            <opml version="2.0" xmlns:p="urn:producer"><head><title>Before</title></head><body>
              <outline text="First&#xA;Second&#x9;Third" p:notes="Before&#xD;After"/>
            </body></opml>
            """;
        using var source = new MemoryStream(Encoding.UTF8.GetBytes(input));
        OpmlDocument document = OpmlDocument.Load(source);
        document.Head.Title = "After";

        using var output = new MemoryStream();
        document.Save(output);
        OpmlDocument reopened = OpmlDocument.Load(output);

        Assert.Equal("After", reopened.Head.Title);
        OpmlOutline outline = Assert.Single(reopened.Outlines);
        Assert.Equal("First\nSecond\tThird", outline.Text);
        Assert.Equal("Before\rAfter", outline.GetAttribute(XName.Get("notes", "urn:producer")));
    }

    // Head returns a new view on every read, so its configure method must still write through to the document.
    [Fact]
    public void HeadConfigurationWritesThroughToTheDocument() {
        OpmlDocument document = OpmlDocument.Create();
        document.Head(head => head.Title("Feeds").OwnerName("Editor"))
            .AddOutline("News").XmlUrl("https://example.com/feed.xml").Type("rss");

        OpmlDocument reopened = OpmlDocument.Parse(document.ToOpml());

        Assert.Equal(("Feeds", "Editor"), (reopened.Head.Title, reopened.Head.OwnerName));
        OpmlOutline outline = Assert.Single(reopened.Outlines);
        Assert.Equal(("News", "rss", "https://example.com/feed.xml"), (outline.Text, outline.Type, outline.XmlUrl));
    }

    [Fact]
    public void EditingAHeadScalarPreservesNestedProducerMarkupInPlace() {
        const string input = """
            <opml version="2.0" xmlns:p="urn:producer"><head>
              <title p:source="desktop">Before<!--anchor--><p:state>Producer detail</p:state></title><p:next />
            </head><body><outline text="One"/></body></opml>
            """;
        OpmlDocument document = OpmlDocument.Parse(input);
        document.Head.Title = "After";

        OpmlDocument reopened = OpmlDocument.Parse(document.ToOpml());

        Assert.Equal("After", reopened.Head.Title);
        XElement head = reopened.Xml.Root!.Element("head")!;
        Assert.Equal(new[] { "title", "next" }, head.Elements().Select(element => element.Name.LocalName));
        XElement title = head.Element("title")!;
        Assert.Equal("desktop", (string?)title.Attribute(XName.Get("source", "urn:producer")));
        Assert.Collection(title.Nodes(),
            node => Assert.Equal("After", Assert.IsType<XText>(node).Value),
            node => Assert.Equal("anchor", Assert.IsType<XComment>(node).Value),
            node => Assert.Equal("Producer detail", Assert.IsType<XElement>(node).Value));
    }

    [Theory]
    [InlineData("Before<p:state/>After", "Replacement")]
    [InlineData("Before<p:state/>", null)]
    [InlineData("<p:state/>", null)]
    public void HeadEditsRejectAmbiguousTextReplacementOrRemovalWithoutMutatingSource(string titleXml, string? replacement) {
        string input = $"<opml version=\"2.0\" xmlns:p=\"urn:producer\"><head><title>{titleXml}</title></head><body><outline text=\"One\"/></body></opml>";
        OpmlDocument document = OpmlDocument.Parse(input);

        Assert.Throws<InvalidOperationException>(() => document.Head.Title = replacement);

        Assert.Equal(input, document.ToOpml());
    }

    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 3)]
    public void ReverseConversionBoundsTotalEmittedOutlinesIncludingFlatBlocksAndLinks(bool includeStructure, int expectedCount) {
        var model = new OfficeDocumentModel {
            Structure = includeStructure
                ? new[] { new OfficeDocumentModelNode { Kind = "outline", Text = "Root" } }
                : Array.Empty<OfficeDocumentModelNode>(),
            Blocks = new[] { new OfficeDocumentModelBlock { Id = "block", Text = "Supplementary block" } },
            Links = new[] { new OfficeDocumentModelLink { Id = "link", Kind = "subscription", Uri = "https://example.test/feed.xml" } }
        };

        OpmlDocument atLimit = OpmlDocument.FromOfficeDocumentModel(model, null,
            new OpmlConversionOptions { MaxStructureNodes = expectedCount }).Value;
        Assert.Equal(expectedCount, atLimit.Outlines.Count);
        Assert.Equal("https://example.test/feed.xml", atLimit.Outlines.Last().XmlUrl);

        InvalidDataException failure = Assert.Throws<InvalidDataException>(() => OpmlDocument.FromOfficeDocumentModel(
            model, null, new OpmlConversionOptions { MaxStructureNodes = expectedCount - 1 }));
        Assert.Contains(nameof(OpmlConversionOptions.MaxStructureNodes), failure.Message);
    }

    [Fact]
    public void ReverseConversionStopsReadingFlatBlocksWhenTheOutlineLimitIsExceeded() {
        var blocks = new CountedFlatBlocks();
        var model = new OfficeDocumentModel { Blocks = blocks };

        Assert.Throws<InvalidDataException>(() => OpmlDocument.FromOfficeDocumentModel(
            model, null, new OpmlConversionOptions { MaxStructureNodes = 1 }));

        Assert.Equal(2, blocks.ItemsRead);
    }

    [Theory]
    [InlineData(false, true, 3)]
    [InlineData(true, true, 3)]
    [InlineData(false, false, 1)]
    public void ConflictingStructuredTextDoesNotBufferUnrelatedFlatBlocksBeforeTheOutlineLimit(
        bool repeatNode, bool includeProjection, int expectedReads) {
        var node = new OfficeDocumentModelNode {
            Id = "outline-0", Kind = "outline", Text = "Original", Level = 1,
            Attributes = new Dictionary<string, string> { ["text"] = "Edited" }
        };
        var blocks = new CountedFlatBlocks(includeProjection
            ? new OfficeDocumentModelBlock { Id = node.Id, Kind = "OUTLINE", Text = node.Text, Level = node.Level }
            : null);
        OfficeDocumentModelNode[] roots = repeatNode ? new[] { node, node } : new[] { node };
        var model = new OfficeDocumentModel { Structure = roots, Blocks = blocks };

        Assert.Throws<InvalidDataException>(() => OpmlDocument.FromOfficeDocumentModel(
            model, null, new OpmlConversionOptions { MaxStructureNodes = roots.Length }));

        Assert.Equal(expectedReads, blocks.ItemsRead);
    }

    [Fact]
    public void CanEditAnIndependentArgoticSubscriptionList() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "ArgoticSubscriptions.opml");
        OpmlDocument document = OpmlDocument.Load(path);

        Assert.Equal(File.ReadAllBytes(path), document.ToBytes());
        Assert.Equal("Independent subscription list", document.Head.Title);
        document.Head.Title = "Selected subscriptions";

        using var output = new MemoryStream();
        document.Save(output);
        OpmlDocument reopened = OpmlDocument.Load(output);

        Assert.Equal("Selected subscriptions", reopened.Head.Title);
        Assert.Equal("Tue, 02 Jan 2024 03:04:05 GMT", reopened.Head.DateCreated);
        Assert.True(reopened.Validate(new OpmlValidationOptions { ValidateWebAddressesAndFlags = true }).IsValid);
        Assert.Collection(reopened.Outlines,
            folder => {
                Assert.Equal("Engineering", folder.Text);
                OpmlOutline feed = Assert.Single(folder.Children);
                Assert.Equal("Build Toolkit", feed.Text);
                Assert.Equal("https://example.test/engineering/rss.xml", feed.XmlUrl);
            },
            feed => {
                Assert.Equal("Policy Notes", feed.Text);
                Assert.Equal("https://example.test/policy/atom.xml", feed.XmlUrl);
            });
    }

    [Fact]
    public void WebAddressAndOutlineFlagChecksAreOptInAndPreserveSourceValues() {
        const string input = """
            <opml version="2.0"><head><docs>local-help.html</docs></head><body>
              <outline text="Feed" type="RSS" xmlUrl="relative-feed.xml" htmlUrl="https://example.test/" isComment="maybe" isBreakpoint="false"/>
              <outline text="Include" type="include" url="another.opml" isComment="true"/>
            </body></opml>
            """;
        OpmlDocument document = OpmlDocument.Parse(input);

        Assert.True(document.Validate().IsValid);
        OpmlValidationResult strict = document.Validate(new OpmlValidationOptions { ValidateWebAddressesAndFlags = true });

        Assert.False(strict.IsValid);
        Assert.Equal(new[] {
            ("OPML015", "/opml/head/docs"),
            ("OPML015", "/opml/body//outline[1]/@xmlUrl"),
            ("OPML016", "/opml/body//outline[1]/@isComment"),
            ("OPML015", "/opml/body//outline[2]/@url")
        }, strict.Diagnostics.Select(diagnostic => (diagnostic.Code, diagnostic.Path!)));
        Assert.Equal(input, document.ToOpml());
    }

    private sealed class CountedFlatBlocks(OfficeDocumentModelBlock? first = null) : IReadOnlyList<OfficeDocumentModelBlock> {
        public int Count => 4;
        public int ItemsRead { get; private set; }

        public OfficeDocumentModelBlock this[int index] {
            get {
                ItemsRead++;
                return index == 0 && first != null
                    ? first
                    : new OfficeDocumentModelBlock { Id = "block-" + index, Text = "Flat block " + index };
            }
        }

        public IEnumerator<OfficeDocumentModelBlock> GetEnumerator() =>
            Enumerable.Range(0, Count).Select(index => this[index]).GetEnumerator();

        System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
