using OfficeIMO.Html;
using OfficeIMO.Html.Dom;
using OfficeIMO.Html.Providers;
using OfficeIMO.Markdown.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlFoundationProviderContractTests {
    [Theory]
    [InlineData("", "text")]
    [InlineData("text", "text")]
    [InlineData("checkbox", "checkbox")]
    [InlineData("number", "number")]
    public void ExportedInputControlsRetainInitializedTypesAndValuesWhenCloned(string inputType, string expectedType) {
        var original = HtmlConversionDocument.Parse("<input value='7' type='" + inputType + "'>");
        var edited = original.Edit(document => document.Body!.SetAttribute("data-edited", "true"));
        var native = NativeDomBridge.GetNativeDocument(edited.Document);
        var clone = native.Clone(true);
        var input = Assert.IsAssignableFrom<AngleSharp.Html.Dom.IHtmlInputElement>(((AngleSharp.Dom.IDocument)clone).QuerySelector("input"));
        Assert.Equal(expectedType, input.Type);
        Assert.Equal("7", input.Value);
        Assert.Equal("7", edited.Document.QuerySelector("input")!.GetAttribute("value"));
    }

    [Theory]
    [InlineData("\u00a0")]
    [InlineData("\u2003")]
    [InlineData("\u202f")]
    public void ParserRecoveredUnicodeAttributeNamesSurviveOwnedEditingAndCallbackSnapshots(string name) {
        string source = "<p " + name + "='kept'>Text</p>";
        HtmlDocument parsed = AngleSharpHtmlParser.Instance.ParseDocument(source, new HtmlParseOptions());
        Assert.Equal("kept", parsed.QuerySelector("p")!.GetAttribute(name));
        HtmlConversionDocument conversion = HtmlConversionDocument.Parse(source);
        Assert.Equal("kept", conversion.Document.QuerySelector("p")!.GetAttribute(name));
        HtmlConversionDocument edited = conversion.Edit(document => document.QuerySelector("p")!.SetAttribute(name, "edited"));
        Assert.Equal("edited", edited.Document.QuerySelector("p")!.GetAttribute(name));
        Assert.Equal("kept", conversion.Document.QuerySelector("p")!.GetAttribute(name));
        Assert.Contains("Text", edited.ToMarkdown().ToMarkdown());
        var native = NativeDomBridge.GetNativeDocument(edited.Document);
        try { Assert.Equal("edited", NativeDomBridge.Wrap(native.QuerySelector("p")!).GetAttribute(name)); }
        finally { NativeDomBridge.ReleaseCallbackSnapshot(native); }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RootlessDocumentsNormalizeAndConvertWithCommentPolicy(bool includeNonElementNodes) {
        var document = new HtmlDocument(AngleSharpDomServices.Instance, "authored");
        if (includeNonElementNodes) {
            document.AppendChild(document.CreateDocumentType("html"));
            document.AppendChild(document.CreateComment("retained"));
        }
        foreach (bool bodyOnly in new[] { false, true }) {
            Assert.Equal(string.Empty, HtmlNormalizer.Normalize(document, new HtmlNormalizationOptions { UseBodyContentsOnly = bodyOnly, PreserveComments = false }));
            Assert.Equal(includeNonElementNodes ? "<!--retained-->" : string.Empty,
                HtmlNormalizer.Normalize(document, new HtmlNormalizationOptions { UseBodyContentsOnly = bodyOnly, PreserveComments = true }));
        }
        HtmlConversionDocument conversion = HtmlConversionDocument.FromDocument(document);
        Assert.Null(conversion.Document.DocumentElement);
        Assert.Empty((conversion.ToMarkdown()).ToMarkdown().Trim());
        Assert.NotNull(conversion.SemanticDocument);
        Assert.Empty(conversion.CreateDocumentForConversion().Body!.TextContent);
    }

    [Fact]
    public void RemovingTheDocumentElementProducesAnEmptyConversionWithoutChangingTheSource() {
        HtmlConversionDocument original = HtmlConversionDocument.Parse("<!doctype html><!--retained--><p>Before</p>");
        HtmlConversionDocument edited = original.Edit(document => document.DocumentElement!.Remove());
        Assert.Null(edited.Document.DocumentElement);
        Assert.Empty((edited.ToMarkdown()).ToMarkdown().Trim());
        Assert.NotNull(edited.SemanticDocument);
        Assert.Empty(edited.CreateDocumentForConversion().Body!.TextContent);
        Assert.Contains("Before", original.ToMarkdown().ToMarkdown());
    }

    [Theory]
    [InlineData(HtmlElement.HtmlNamespace)]
    [InlineData("http://www.w3.org/2000/svg")]
    public void ReflectedIdentityIgnoresNamespacedAttributesWhileQualifiedAccessRetainsThem(string elementNamespace) {
        var document = new HtmlDocument(AngleSharpDomServices.Instance, "authored");
        HtmlElement element = document.CreateElement("g", elementNamespace);
        document.AppendChild(element);
        element.SetAttribute("id", "foreign-id", "urn:test");
        element.SetAttribute("class", "foreign-class", "urn:test");
        element.SetAttribute("id", "ordinary-id");
        element.SetAttribute("class", "ordinary-class");
        Assert.Equal("ordinary-id", element.Id);
        Assert.Equal("ordinary-class", element.ClassName);
        Assert.Equal(new[] { "ordinary-class" }, element.ClassList);
        Assert.Equal("foreign-id", element.GetAttribute("id"));
        Assert.Equal("foreign-class", element.GetAttribute("class"));
        Assert.Same(element, document.QuerySelector("#ordinary-id"));
        Assert.Same(element, document.QuerySelector(".ordinary-class"));
        Assert.Null(document.QuerySelector("#foreign-id"));
        element.RemoveAttribute("id");
        Assert.Null(element.GetAttribute("urn:test", "id"));
        Assert.Equal("ordinary-id", element.Id);
        element.RemoveAttribute(string.Empty, "class");
        Assert.True(element.HasAttribute("class"));
        Assert.Empty(element.ClassName);
        Assert.Empty(element.ClassList);
        Assert.Null(document.QuerySelector(".foreign-class"));
    }

    [Theory]
    [InlineData("<div><span>x</span></div>", 4, null)]
    [InlineData("<div><span>x</span></div>", null, 3)]
    [InlineData("<template><span>x</span></template>", 5, null)]
    public void AlternateParserReportsTheSameSharedNodeAndDepthFailures(string html, int? nodes, int? depth) {
        var options = new HtmlConversionDocumentOptions { Limits = new HtmlConversionLimits { MaxHtmlNodes = nodes, MaxHtmlDepth = depth } };
        OfficeLimitExceededException expected = Assert.Throws<OfficeLimitExceededException>(() => HtmlConversionDocument.Parse(html, options));
        options.ParserProvider = new ForwardingParser();
        OfficeLimitExceededException actual = Assert.Throws<OfficeLimitExceededException>(() => HtmlConversionDocument.Parse(html, options));
        Assert.Equal(expected.Code, actual.Code);
        Assert.Equal(expected.LimitName, actual.LimitName);
        Assert.Equal(expected.Limit, actual.Limit);
        Assert.IsType<HtmlLimitExceededException>(actual.InnerException);
    }

    [Fact]
    public void ProviderInputFailuresRetainDetailsAndUnknownBudgetsRemainProviderSpecific() {
        var failure = HtmlParseLimit.Exceeded(nameof(HtmlParseOptions.MaxInputCharacters), 12, 10);
        var options = new HtmlConversionDocumentOptions { ParserProvider = new FailingParser(failure) };
        OfficeLimitExceededException translated = Assert.Throws<OfficeLimitExceededException>(() => HtmlConversionDocument.Parse("x", options));
        Assert.Equal(HtmlRenderDiagnosticCodes.InputCharacterLimitExceeded, translated.Code);
        Assert.Equal("MaxInputCharacters", translated.LimitName);
        Assert.Equal(12, translated.Actual);
        Assert.Equal(10, translated.Limit);
        Assert.Same(failure, translated.InnerException);
        var custom = HtmlParseLimit.Exceeded("ProviderWorkUnits", 12, 10);
        options.ParserProvider = new FailingParser(custom);
        OfficeLimitExceededException converted = Assert.Throws<OfficeLimitExceededException>(() => HtmlConversionDocument.Parse("x", options));
        Assert.Equal((OfficeLimitOwners.HtmlParser, "ProviderWorkUnits", 10L, 12L), (converted.Owner, converted.LimitName, converted.Limit, converted.Actual));
        Assert.Same(custom, converted.InnerException);
    }

    [Fact]
    public async Task ConcurrentFirstProjectionPublishesOneCompleteStatePerSnapshot() {
        HtmlDocument[] documents = Enumerable.Range(0, 8).Select(index => {
            HtmlDocument document = AngleSharpHtmlParser.Instance.ParseDocument("<p>Attached</p>", new HtmlParseOptions()).Clone();
            document.QuerySelector("p")!.SetAttribute("id", "document-" + index);
            for (int child = 0; child < 100; child++) document.Body!.AppendChild(document.CreateElement("span")).TextContent = "item";
            return document.Freeze();
        }).ToArray();
        using var start = new ManualResetEventSlim();
        Task<NativeDomBridge.NativeState>[] workers = Enumerable.Range(0, 24).Select(index => Task.Run(() => {
            start.Wait();
            return NativeDomBridge.GetState(documents[index % documents.Length]);
        })).ToArray();
        start.Set();
        NativeDomBridge.NativeState[] results = await Task.WhenAll(workers);
        for (int index = 0; index < results.Length; index++) {
            HtmlDocument document = documents[index % documents.Length];
            Assert.Same(results[index % documents.Length], results[index]);
            Assert.Equal("document-" + index % documents.Length, results[index].Native.QuerySelector("p")!.Id);
            Assert.Equal(results[index].ToNative.Count, results[index].ToOwned.Count);
            Assert.Same(document, results[index].ToOwned[results[index].Native]);
            foreach (var pair in results[index].ToNative) Assert.Same(document.GetNode(pair.Key), results[index].ToOwned[pair.Value]);
        }
    }

    [Fact]
    public void NativeProjectionLeasePreservesIdentityWithoutMakingTheProviderGraphPermanent() {
        var lease = CreateProjectionLease();
        CollectReleasedGraphs();

        Assert.False(lease.State.TryGetTarget(out _));
        Assert.Same(lease.Native, NativeDomBridge.GetNativeDocument(lease.Owned));
        Assert.Equal("leased", lease.Native.QuerySelector("p")!.TextContent);
        GC.KeepAlive(lease.Native);

        HtmlDocument retainedOwned = AngleSharpHtmlParser.Instance.ParseDocument("<p>collectible</p>", new HtmlParseOptions()).Freeze();
        WeakReference native = CreateUnleasedProjection(retainedOwned);
        CollectReleasedGraphs();

        Assert.False(native.IsAlive);
        Assert.Equal("collectible", retainedOwned.QuerySelector("p")!.TextContent);
        GC.KeepAlive(retainedOwned);
    }

    [Fact]
    public void RetainedDetachedNodeKeepsItsProjectionIdentityAcrossCollection() {
        var lease = CreateDetachedProjectionLease();
        CollectReleasedGraphs();

        Assert.Same(lease.Native, NativeDomBridge.GetNative(lease.OwnedNode));
        Assert.Same(lease.Native.Owner, NativeDomBridge.GetNativeDocument(lease.OwnedNode.Document));
        GC.KeepAlive(lease.Native);
    }

    [Fact]
    public void ReleasedDetachedNodeDoesNotPermanentlyRetainItsProviderGraph() {
        var lease = CreateReleasedDetachedProjection();
        CollectReleasedGraphs();

        Assert.False(lease.State.TryGetTarget(out _));
        Assert.Equal("Detached child", lease.OwnedNode.TextContent);
        GC.KeepAlive(lease.OwnedNode);
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static (HtmlElement OwnedNode, AngleSharp.Dom.INode Native, WeakReference<NativeDomBridge.NativeState> State) CreateDetachedProjectionLease() {
        HtmlDocument document = AngleSharpHtmlParser.Instance.ParseDocument("<p>Attached</p>", new HtmlParseOptions()).Clone();
        HtmlElement root = document.CreateElement("div");
        HtmlElement child = document.CreateElement("span");
        child.TextContent = "Detached child";
        root.AppendChild(child);
        document.Freeze();
        NativeDomBridge.NativeState state = NativeDomBridge.GetState(child);
        return (child, NativeDomBridge.GetNative(child), new WeakReference<NativeDomBridge.NativeState>(state));
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static (HtmlElement OwnedNode, WeakReference<NativeDomBridge.NativeState> State) CreateReleasedDetachedProjection() {
        var lease = CreateDetachedProjectionLease();
        return (lease.OwnedNode, lease.State);
    }

    [Fact]
    public async Task ConcurrentDetachedProjectionAndCallbackSnapshotsRetainNodeIdentity() {
        HtmlDocument document = AngleSharpHtmlParser.Instance.ParseDocument("<p>Attached</p>", new HtmlParseOptions()).Clone();
        HtmlElement[] detached = Enumerable.Range(0, 12).Select(index => {
            HtmlElement root = document.CreateElement("div");
            root.TextContent = "Detached " + index;
            return root;
        }).ToArray();
        document.Freeze();
        var projected = await Task.WhenAll(Enumerable.Range(0, 48).Select(index => Task.Run(() => NativeDomBridge.GetNative(detached[index % detached.Length]))));
        for (int index = 0; index < projected.Length; index++) Assert.Same(projected[index % detached.Length], projected[index]);
        var native = NativeDomBridge.GetNativeDocument(document);
        var paragraph = native.QuerySelector("p")!;
        try {
            HtmlElement[] callbacks = await Task.WhenAll(Enumerable.Range(0, 24).Select(_ => Task.Run(() => NativeDomBridge.Wrap(paragraph))));
            foreach (HtmlElement callback in callbacks) {
                Assert.Same(callbacks[0], callback);
                Assert.Same(paragraph, NativeDomBridge.GetCallbackNative(callback, callback.Document));
            }
            NativeDomBridge.ReleaseCallbackSnapshot(native);
            Assert.NotSame(callbacks[0].Document, NativeDomBridge.Wrap(paragraph).Document);
            Assert.Same(paragraph, NativeDomBridge.GetCallbackNative(callbacks[0], callbacks[0].Document));
        } finally { NativeDomBridge.ReleaseCallbackSnapshot(native); }
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static (HtmlDocument Owned, AngleSharp.Html.Dom.IHtmlDocument Native, WeakReference<NativeDomBridge.NativeState> State) CreateProjectionLease() {
        HtmlDocument owned = AngleSharpHtmlParser.Instance.ParseDocument("<p>leased</p>", new HtmlParseOptions()).Freeze();
        NativeDomBridge.NativeState state = NativeDomBridge.GetState(owned);
        return (owned, state.Native, new WeakReference<NativeDomBridge.NativeState>(state));
    }

    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
    private static WeakReference CreateUnleasedProjection(HtmlDocument owned) => new WeakReference(NativeDomBridge.GetNativeDocument(owned));

    private static void CollectReleasedGraphs() {
        for (int index = 0; index < 3; index++) {
            GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
            GC.WaitForPendingFinalizers();
        }
    }

    private sealed class ForwardingParser : IHtmlParserProvider {
        public string Id => "forwarding";
        public HtmlDocument ParseDocument(string source, HtmlParseOptions options, CancellationToken cancellationToken = default) => AngleSharpHtmlParser.Instance.ParseDocument(source, options, cancellationToken);
        public HtmlDocumentFragment ParseFragment(string source, HtmlElement contextElement, HtmlParseOptions options, CancellationToken cancellationToken = default) =>
            AngleSharpHtmlParser.Instance.ParseFragment(source, contextElement, options, cancellationToken);
    }
    private sealed class FailingParser : IHtmlParserProvider {
        private readonly HtmlLimitExceededException _failure;
        public FailingParser(HtmlLimitExceededException failure) => _failure = failure;
        public string Id => "failing";
        public HtmlDocument ParseDocument(string source, HtmlParseOptions options, CancellationToken cancellationToken = default) => throw _failure;
        public HtmlDocumentFragment ParseFragment(string source, HtmlElement contextElement, HtmlParseOptions options, CancellationToken cancellationToken = default) => throw _failure;
    }
}
