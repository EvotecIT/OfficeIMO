namespace OfficeIMO.AsciiDoc.Tests;

public sealed class AsciiDocAttributeSubstitutionTests {
    [Fact]
    public void AResultCanBeUsedAgainWithoutReachingTheExpansionLimit() {
        AsciiDocDocument document = AsciiDocDocument.Parse(":a: " + new string('x', 100_000) + "\n" + string.Concat(Enumerable.Repeat(":b: {a}\n", 400)));
        IEnumerable<AsciiDocBlockContext> contexts = document.GetBlockContexts();

        Assert.Equal(contexts.Count(), contexts.Count());

        AsciiDocDocumentAttributes attributes = contexts.Last().Attributes;
        for (int pass = 0; pass < 700; pass++) Assert.Equal(100_000, AsciiDocAttributeSubstitutor.Substitute("{a}", attributes).Value.Length);
    }

    [Fact]
    public void AnEscapedSpaceDoesNotTurnTextIntoAnAttributeReference() {
        var inlines = AsciiDocDocument.Parse("Text {a\\ *bold*}\n").BlocksOfType<AsciiDocParagraph>().Single().Inlines.Items;

        Assert.Contains(inlines, inline => inline is AsciiDocFormattedInline);
        Assert.DoesNotContain(inlines, inline => inline is AsciiDocAttributeReferenceInline);
    }

    [Fact]
    public void ACyclicAttributeInAHeadingKeepsItsReferenceInsteadOfExpandingAgain() {
        AsciiDocDocument document = AsciiDocDocument.Parse(":a: {a}{a}\n\n== Title {a}\n");

        AsciiDocReferenceCatalog catalog = AsciiDocReferenceCatalog.Create(document);

        Assert.StartsWith("_title", Assert.Single(catalog.Targets).Value.Id);
    }

    [Fact]
    public void ShortSourceThatRepeatsALongAttributeStopsAtTheOutputLimit() {
        string source = ":a: " + new string('x', 100_000) + "\n" + string.Concat(Enumerable.Repeat(":b: {a}\n", 1_000));

        Assert.Equal("MaxOutputLength", Assert.Throws<OfficeLimitExceededException>(() => AsciiDocProcessor.Process(source)).LimitName);
        Assert.Empty(AsciiDocProcessor.Process(source, new AsciiDocProcessorOptions { MaxOutputLength = 128 * 1024 * 1024 }).Diagnostics);
    }

    [Fact]
    public void DocumentAttributes_RespectSourceOrderSetAndUnset() {
        const string source = ":product: OfficeIMO\n:edition: {product} Pro\n:product!:\n";
        AsciiDocDocumentAttributes attributes = AsciiDocDocument.Parse(source).GetAttributes(
            new Dictionary<string, string> { ["initial"] = "yes" });

        Assert.False(attributes.Contains("product"));
        Assert.Equal("{product} Pro", attributes.GetValueOrDefault("edition"));
        Assert.Equal("yes", attributes.GetValueOrDefault("INITIAL"));
    }

    [Fact]
    public void ManyAttributeSnapshotsRetainEarlierValuesAfterLaterUpdatesAndUnsets() {
        var source = new System.Text.StringBuilder();
        for (int index = 0; index < 512; index++)
            source.Append(":key").Append(index).Append(": value").Append(index).Append('\n');
        source.Append(":KEY0: updated\n:key1!:\n");

        AsciiDocBlockContext[] contexts = AsciiDocDocument.Parse(source.ToString())
            .GetBlockContexts().ToArray();
        Assert.Equal(514, contexts.Length);
        Assert.Equal("value0", contexts[0].Attributes.GetValueOrDefault("KEY0"));
        Assert.False(contexts[0].Attributes.Contains("key511"));
        Assert.Equal("value0", contexts[511].Attributes.GetValueOrDefault("key0"));
        Assert.Equal(512, contexts[511].Attributes.Count);
        Assert.Equal("updated", contexts[512].Attributes.GetValueOrDefault("key0"));
        Assert.Equal(511, contexts[513].Attributes.Count);
        Assert.False(contexts[513].Attributes.Contains("KEY1"));
        Assert.Equal(511, contexts[513].Attributes.Values.Count);
    }

    [Fact]
    public void Substitution_IsRecursiveCaseInsensitiveAndBounded() {
        AsciiDocDocumentAttributes attributes = AsciiDocDocument.Parse(
            ":product: OfficeIMO\n:edition: {PRODUCT} Pro\n").GetAttributes();

        AsciiDocAttributeSubstitutionResult result = AsciiDocAttributeSubstitutor.Substitute("Use {edition}.", attributes);

        Assert.Equal("Use OfficeIMO Pro.", result.Value);
        Assert.Empty(result.Diagnostics);
    }

    [Fact]
    public void UndefinedAndCyclicReferences_AreDiagnosedWithoutDataLoss() {
        AsciiDocDocumentAttributes attributes = AsciiDocDocument.Parse(":a: {b}\n:b: {a}\n").GetAttributes();

        AsciiDocAttributeSubstitutionResult result = AsciiDocAttributeSubstitutor.Substitute("{a} {missing}", attributes);

        Assert.Equal("{a} {missing}", result.Value);
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "ADOCEVAL001");
        Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "ADOCEVAL002");
    }

    [Fact]
    public void ValuesThatRepeatEachOther_AreExpandedOnce() {
        // Each value names the next one twice, so expanding every reference by itself would double the work per level.
        const int levels = 30;
        Dictionary<string, string> values = Enumerable.Range(0, levels)
            .ToDictionary(level => "v" + level, level => "{v" + (level + 1) + "}{v" + (level + 1) + "}");
        values["v" + levels] = string.Empty;

        AsciiDocAttributeSubstitutionResult result = AsciiDocAttributeSubstitutor.Substitute("a{v0}b",
            AsciiDocDocumentAttributes.Create(values));

        Assert.Equal("ab", result.Value);
        Assert.Empty(result.Diagnostics);
    }

    [Fact]
    public void ValueCutOffAtMaxDepth_IsNotReusedInsideAnotherValue() {
        AsciiDocDocumentAttributes attributes = AsciiDocDocumentAttributes.Create(new Dictionary<string, string> {
            ["r"] = "{b}{a}", ["b"] = "{x}", ["a"] = "{x}", ["x"] = "{a}"
        });

        AsciiDocAttributeSubstitutionResult result = AsciiDocAttributeSubstitutor.Substitute("{r}", attributes,
            new AsciiDocAttributeSubstitutionOptions { MaxDepth = 3 });

        Assert.Equal("{x}{a}", result.Value);
        Assert.Equal(new[] { "ADOCEVAL003", "ADOCEVAL002" }, result.Diagnostics.Select(diagnostic => diagnostic.Code));
    }

    [Fact]
    public void EscapedReference_RemainsLiteralWithoutDiagnostic() {
        AsciiDocDocumentAttributes attributes = AsciiDocDocument.Parse(":name: value\n").GetAttributes();

        AsciiDocAttributeSubstitutionResult result = AsciiDocAttributeSubstitutor.Substitute("\\{name} {name}", attributes);

        Assert.Equal("{name} value", result.Value);
        Assert.Empty(result.Diagnostics);
    }
}
