using OfficeIMO.OpenDocument;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class WordOdtListLevelTests {
    [Fact]
    public void BodyAndCellListsShareTheWordMarkerLimit() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        // 1,024 labels of 4,096 characters exactly fill the document allowance.
        list.SetNumbering(OdtNumberFormat.Decimal, new string('x', 4091));
        list.AddItem("First").StartValue = 1000;
        for (int i = 1; i < 1024; i++) list.AddItem("Next");
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        using var fits = document.ConvertToWordWithEvidence(strict).Value;
        Assert.EndsWith("2023.", fits.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Last().ListMarker);

        var cell = document.AddTable(1, 1).Cell(0, 0).Element;
        var text = OdfNamespaces.Text;
        cell.ReplaceNodes(new System.Xml.Linq.XElement(text + "list",
            new System.Xml.Linq.XElement(text + "list-item", new System.Xml.Linq.XElement(text + "p", "Cell text"))));
        document.Package.MarkXmlDirty("content.xml");
        var conversion = document.ConvertToWordWithEvidence();
        using var word = conversion.Value;
        var table = word.Inspect().Sections.Single().Elements.OfType<WordTableInfo>().Single();
        var paragraph = table.Rows.Single().Cells.Single().Paragraphs.Single(p => p.Text == "Cell text");
        Assert.False(paragraph.IsListItem);
        Assert.Contains(conversion.Report.Mappings, m => m.Feature == "list-numbering" && m.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
    }

    [Fact]
    public void RomanLabelsIncludeAffixesInTheWordMarkerLimit() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.SetNumbering(OdtNumberFormat.UpperRoman, "(", ")");
        list.AddItem("Fits").StartValue = 4094000;
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        using var fits = document.ConvertToWordWithEvidence(strict).Value;
        Assert.Equal("(" + new string('M', 4094) + ")", fits.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);

        list.AddItem("Too long");
        var conversion = document.ConvertToWordWithEvidence();
        using var word = conversion.Value;
        var labels = word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().ToArray();
        Assert.Equal(4094001, labels.Last().ListIndex);
        Assert.Equal("4094001.", labels.Last().ListMarker);
        Assert.Contains(conversion.Report.Mappings, m => m.Feature == "list-numbering" && m.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
    }

    [Fact]
    public void CounterOverflowRestartsBeforeWordInspectionWouldFail() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.AddItem("Last supported").StartValue = int.MaxValue;
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        using var last = document.ConvertToWordWithEvidence(strict).Value;
        Assert.Equal(int.MaxValue, last.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListIndex);

        list.AddItem("Overflow");
        list.AddItem("Following");
        var conversion = document.ConvertToWordWithEvidence();
        using var word = conversion.Value;
        Assert.Equal(new int?[] { int.MaxValue, 1, 2 }, word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Select(p => p.ListIndex));
        Assert.Contains(conversion.Report.Mappings, m => m.Feature == "list-numbering" && m.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
    }

    [Theory]
    [InlineData(false, 1)]
    [InlineData(true, 5)]
    public void ImplicitContinuationChecksOnlyThePrecedingList(bool sameStyle, int expected) {
        var document = OdtDocument.Create();
        var first = document.AddList(true);
        first.AddItem("First").StartValue = 4;
        if (!sameStyle) {
            var intervening = document.AddList(true);
            intervening.SetNumbering(OdtNumberFormat.UpperRoman);
            intervening.AddItem("Intervening").StartValue = 20;
        }
        var last = document.AddList(true);
        last.ContinueFrom(first);
        last.AddItem("Last");
        var text = OdfNamespaces.Text;
        var element = document.Package.GetXml("content.xml").Descendants(text + "list").Last();
        element.SetAttributeValue(text + "continue-list", null);
        element.SetAttributeValue(text + "continue-numbering", "true");
        document.Package.MarkXmlDirty("content.xml");

        using var word = document.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        Assert.Equal(expected, word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Last().ListIndex);
    }

    [Fact]
    public void SingleDisplayedLevelAcceptsXmlIntegerSyntax() {
        var document = OdtDocument.Create();
        document.AddList(true).AddItem("First");
        var level = document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list-level-style-number").Single();
        var attribute = OdfNamespaces.Text + "display-levels";
        level.SetAttributeValue(attribute, " +01 ");
        document.Package.MarkXmlDirty("content.xml");
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        using var word = document.ConvertToWordWithEvidence(strict).Value;
        Assert.Equal("1.", word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);
        level.SetAttributeValue(attribute, "2");
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
        level.SetAttributeValue(attribute, "one");
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
    }

    [Fact]
    public void EmptyWordPatternUsesTheDisplayedCounterAndPeriod() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.SetNumbering(OdtNumberFormat.UpperRoman);
        list.AddItem("First");
        using var word = document.ConvertToWordWithEvidence().Value;
        word.Lists.Single().Numbering.Levels.First().LevelText = string.Empty;
        Assert.Equal("I.", word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);
        var exported = word.ConvertToOpenDocumentWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        Assert.Equal(OdtNumberFormat.UpperRoman, exported.Lists.Single().NumberFormat);
        Assert.Equal(".", exported.Lists.Single().Suffix);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void UnsupportedItemNumberingIsReportedBeforeStrictConversionSucceeds(bool overrideStyle) {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.AddItem("First");
        var item = list.AddItem("Restart");
        item.StartValue = 9;
        var text = OdfNamespaces.Text;
        var content = document.Package.GetXml("content.xml");
        var restart = content.Descendants(text + "list-item").Last();
        if (overrideStyle) {
            var roman = document.AddList(true);
            roman.SetNumbering(OdtNumberFormat.UpperRoman);
            roman.AddItem("Roman");
            restart.SetAttributeValue(text + "style-override", (string?)content.Descendants(text + "list").Last().Attribute(text + "style-name"));
        } else {
            restart.Element(text + "p")!.Remove();
            item.AddList(true).AddItem("Nested");
            var branch = document.AddList(true);
            branch.ContinueFrom(list);
            branch.AddItem("Continued");
        }
        document.Package.MarkXmlDirty("content.xml");

        var conversion = document.ConvertToWordWithEvidence();
        using var word = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, m => m.Feature == "list-numbering" && m.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }));
    }

    [Fact]
    public void RomanLabelAndRestartReachWordNumbering() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.AddItem("First").StartValue = 4;
        var level = document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list-level-style-number").Single();
        level.SetAttributeValue(OdfNamespaces.Style + "num-format", "I");
        level.SetAttributeValue(OdfNamespaces.Style + "num-prefix", "(");
        level.SetAttributeValue(OdfNamespaces.Style + "num-suffix", ")");
        document.Package.MarkXmlDirty("content.xml");

        using var word = document.ConvertToWordWithEvidence().Value;
        var target = word.Lists.Single().Numbering.Levels.First();
        Assert.Equal(WordNumberFormat.UpperRoman, target.NumberFormat);
        Assert.Equal("(%1)", target.LevelText);
        Assert.Equal(4, target.StartNumberingValue);
    }

    [Fact]
    public void BranchesResumeAtTheEndOfTheReferencedList() {
        var document = OdtDocument.Create();
        var first = document.AddList(true);
        first.AddItem("First").StartValue = 4;
        first.AddItem("Second");
        foreach (string text in new[] { "Branch A", "Branch B" }) {
            var branch = document.AddList(true);
            branch.ContinueFrom(first);
            branch.AddItem(text);
        }

        using var word = document.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        Assert.Equal(new int?[] { 4, 5, 6, 6 }, word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Select(p => p.ListIndex));
    }

    [Fact]
    public void LegalRomanLabelsExportAsDecimal() {
        var document = OdtDocument.Create();
        var list = document.AddList(true);
        list.SetNumbering(OdtNumberFormat.UpperRoman);
        list.AddItem("First");
        using var word = document.ConvertToWordWithEvidence().Value;
        word.Lists.Single().Numbering.Levels.First().LegalNumbering = true;
        Assert.Equal("1.", word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);

        var exported = word.ConvertToOpenDocumentWithEvidence().Value;
        Assert.Equal(OdtNumberFormat.Decimal, exported.Lists.Single().NumberFormat);
    }

    [Fact]
    public void CellListStartsAtItsOwnFirstLevelInsideAListItem() {
        var document = OdtDocument.Create();
        document.AddList(true).AddItem("Outer");
        var inner = document.AddList(true);
        inner.SetNumbering(OdtNumberFormat.LowerRoman);
        inner.AddItem("Cell");
        var cell = document.AddTable(1, 1).Cell(0, 0).Element;
        var content = document.Package.GetXml("content.xml");
        var lists = content.Descendants(OdfNamespaces.Text + "list").ToArray();
        lists[1].Remove();
        cell.ReplaceNodes(lists[1]);
        var table = content.Descendants(OdfNamespaces.Table + "table").Single();
        table.Remove();
        lists[0].Element(OdfNamespaces.Text + "list-item")!.Add(table);
        document.Package.MarkXmlDirty("content.xml");

        using var word = document.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        Assert.Contains(word.Lists, list => list.Numbering.Levels.First().NumberFormat == WordNumberFormat.LowerRoman);
    }

    [Fact]
    public void UnstyledNestedListInheritsTheNearestDefinedLevel() {
        var document = OdtDocument.Create();
        var outer = document.AddList(true);
        outer.SetNumbering(OdtNumberFormat.UpperRoman);
        var nested = outer.AddItem("Outer").AddList();
        nested.AddItem("Nested");
        document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list").Last()
            .SetAttributeValue(OdfNamespaces.Text + "style-name", null);
        document.Package.MarkXmlDirty("content.xml");

        Assert.Equal(OdtNumberFormat.UpperRoman, nested.NumberFormat);
        using var word = document.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        Assert.Equal("I.", word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Last().ListMarker);
    }

    [Fact]
    public void SignedStartAcceptsXmlWhitespaceButRejectsNegativeValues() {
        var document = OdtDocument.Create();
        document.AddList(true).AddItem("First");
        var item = document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list-item").Single();
        item.SetAttributeValue(OdfNamespaces.Text + "start-value", " +4 ");
        document.Package.MarkXmlDirty("content.xml");
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        using var word = document.ConvertToWordWithEvidence(strict).Value;
        Assert.Equal(4, word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListIndex);
        item.SetAttributeValue(OdfNamespaces.Text + "start-value", "-4");
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(strict));
    }

    [Fact]
    public void LiteralPercentSurvivesButCompoundReferencesReportLoss() {
        var document = OdtDocument.Create();
        document.AddList(true).AddItem("First");
        using var word = document.ConvertToWordWithEvidence().Value;
        var level = word.Lists.Single().Numbering.Levels.First();
        level.LevelText = "%1%";
        var strict = new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss };
        var exported = word.ConvertToOpenDocumentWithEvidence(strict).Value;
        Assert.Equal("%", exported.Lists.Single().Suffix);
        using var roundTrip = exported.ConvertToWordWithEvidence(strict).Value;
        Assert.Equal("1%", roundTrip.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);
        level.LevelText = "%01.";
        Assert.Equal("1.", word.Inspect().Sections.Single().Elements.OfType<WordParagraphInfo>().Single().ListMarker);
        var padded = word.ConvertToOpenDocumentWithEvidence(strict).Value;
        Assert.Equal(".", padded.Lists.Single().Suffix);
        level.LevelText = "%1.%2";
        Assert.Throws<OdfConversionLossException>(() => word.ConvertToOpenDocumentWithEvidence(strict));
    }

#if NET10_0_OR_GREATER
    [Fact]
    public void RenderNumberedLabelsInBothFormats() {
        string? executable = Environment.GetEnvironmentVariable("OFFICEIMO_TEST_SOFFICE");
        if (string.IsNullOrWhiteSpace(executable)) return;
        var folder = Directory.CreateTempSubdirectory();
        try {
            var document = NumberedDocument();
            document.Save(Path.Combine(folder.FullName, "native.odt"));
            using (var converted = document.ConvertToWordWithEvidence().Value)
                converted.Save(Path.Combine(folder.FullName, "converted.docx"));
            Run(executable, "-env:UserInstallation=" + new Uri(Path.Combine(folder.FullName, "profile")).AbsoluteUri,
                "--headless", "--convert-to", "pdf", "native.odt", "converted.docx");
            foreach (string name in new[] { "native", "converted" }) {
                Run("pdftotext", "-layout", name + ".pdf", name + ".txt");
                string text = File.ReadAllText(Path.Combine(folder.FullName, name + ".txt"));
                Assert.Matches(@"\(IV\)\s+First\s+Between\s+\(V\)\s+Second\s+\(IX\)\s+Restart", text);
            }
        } finally { folder.Delete(true); }

        void Run(string program, params string[] arguments) {
            var start = new System.Diagnostics.ProcessStartInfo(program) { WorkingDirectory = folder.FullName, UseShellExecute = false };
            foreach (string value in arguments) start.ArgumentList.Add(value);
            using var process = System.Diagnostics.Process.Start(start)!;
            if (!process.WaitForExit(60000)) {
                process.Kill(true);
                throw new TimeoutException();
            }
            Assert.Equal(0, process.ExitCode);
        }
    }
#endif

    private static OdtDocument NumberedDocument() {
        var document = OdtDocument.Create();
        var first = document.AddList(true);
        first.SetNumbering(OdtNumberFormat.UpperRoman, "(", ")", OdtLabelSpacing.Space);
        first.AddItem("First").StartValue = 4;
        document.AddParagraph("Between");
        var second = document.AddList(true);
        second.ContinueFrom(first);
        second.AddItem("Second");
        second.AddItem("Restart").StartValue = 9;
        return document;
    }

    [Fact]
    public void LabelSpacingAndCountersSurviveContinuationAndRestart() {
        var document = NumberedDocument();
        var reopened = OdtDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.NotNull(reopened.Lists[1].ContinuedListId);
        Assert.Equal(OdtLabelSpacing.Space, reopened.Lists[1].LabelSpacing);
        using var word = reopened.ConvertToWordWithEvidence(new WordOpenDocumentConversionOptions {
            LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss
        }).Value;
        var back = word.ConvertToOpenDocumentWithEvidence().Value;
        Assert.Equal(OdtNumberFormat.UpperRoman, back.Lists[0].NumberFormat);
        Assert.Equal("(", back.Lists[0].Prefix);
        Assert.Equal(")", back.Lists[0].Suffix);
        Assert.Equal(OdtLabelSpacing.Space, back.Lists[0].LabelSpacing);
        Assert.Equal(new long?[] { 4, 5, 9 }, back.Lists.SelectMany(list => list.Items).Select(item => item.StartValue));
    }

    [Fact]
    public void UnsupportedNumberingIsReportedBeforeStrictConversionReturns() {
        var document = OdtDocument.Create();
        document.AddList(true).AddItem("Alpha");
        var level = document.Package.GetXml("content.xml").Descendants(OdfNamespaces.Text + "list-level-style-number").Single();
        level.SetAttributeValue(OdfNamespaces.Style + "num-format", "unsupported");
        document.Package.MarkXmlDirty("content.xml");
        var conversion = document.ConvertToWordWithEvidence();
        using var word = conversion.Value;
        Assert.Contains(conversion.Report.Mappings, m => m.Feature == "list-numbering" && m.Status == OdfConversionMappingStatus.Approximated);
        Assert.Throws<OdfConversionLossException>(() => document.ConvertToWordWithEvidence(
            new WordOpenDocumentConversionOptions { LossPolicy = OdfConversionLossPolicy.ThrowOnAnyLoss }));
    }
}
