using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    /// <summary>
    /// Word asks a question each time it opens a file with a field marked for update, so only fields that would otherwise
    /// keep a placeholder are marked.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AddField_MarksOnlyFieldsWordDoesNotRefreshItself(bool advanced) {
        using WordDocument document = WordDocument.Create();
        WordParagraph footer = document.Sections[0].PageSetup.Footer.AddParagraph("Page ");
        footer.AddField(WordFieldType.Page, advanced: advanced);
        footer.AddField(WordFieldType.NumPages, advanced: advanced);
        footer.AddField(WordFieldType.Title, advanced: advanced);
        document.Sections[0].PageSetup.Header.AddPageNumber(new WordPageNumberOptions { IncludeTotalPages = true });
        document.AddParagraph().AddField(WordFieldType.Date, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.MergeField, advanced: advanced, parameters: ["\"First name\""]);
        document.AddParagraph().AddField(WordFieldType.Page, advanced: advanced);

        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        IReadOnlyList<WordFieldInfo> fields = saved.InspectFields();
        Assert.Equal(8, fields.Count);
        Assert.Equal(new WordFieldType?[] { WordFieldType.Page, WordFieldType.Title },
            fields.Where(field => field.IsDirty).Select(field => field.FieldType).OrderBy(type => type));
        Assert.Equal("«First name»", saved.Fields.Single(field => field.FieldType == WordFieldType.MergeField).Text);
    }

    /// <summary>A calculated result needs no update in Word. A page count from page breaks alone is an estimate and still does.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void UpdateFields_ClearsTheMarkOfCalculatedResults(bool advanced) {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "Report";
        document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.NumPages, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.UserName, advanced: advanced);

        document.UpdateFields();

        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { false, true, true }, saved.InspectFields().Select(field => field.IsDirty));
    }

    /// <summary>One run can hold markers of several fields. Only the calculated field loses its mark.</summary>
    [Fact]
    public void UpdateFields_KeepsTheMarkOfAnotherFieldInTheSameRun() {
        const string fields =
            "<w:r><w:fldChar w:fldCharType=\"begin\" w:dirty=\"true\"/><w:instrText xml:space=\"preserve\"> USERNAME </w:instrText>" +
            "<w:fldChar w:fldCharType=\"separate\"/><w:fldChar w:fldCharType=\"begin\" w:dirty=\"true\"/>" +
            "<w:instrText xml:space=\"preserve\"> QUOTE \"new\" </w:instrText><w:fldChar w:fldCharType=\"separate\"/></w:r>" +
            "<w:r><w:t>old</w:t></w:r><w:r><w:fldChar w:fldCharType=\"end\"/><w:fldChar w:fldCharType=\"end\"/></w:r>";

        using WordDocument document = LoadWithRuns(fields);
        document.UpdateFields();

        Assert.Equal(new[] { (WordFieldType.UserName, true), (WordFieldType.Quote, false) },
            document.InspectFields().Select(field => (field.FieldType!.Value, field.IsDirty)));
    }

    /// <summary>A result based on an estimated page count is an estimate too.</summary>
    [Theory]
    [InlineData("= ", " + 1 ", true)]
    [InlineData("IF ", " > 0 \"yes\" \"no\" ", true)]
    [InlineData("= ", " + 1 ", false)]
    [InlineData("IF ", " > 0 \"yes\" \"no\" ", false)]
    public void UpdateFields_KeepsTheMarkOfAResultBasedOnAnEstimatedPageCount(string before, string after, bool estimated) {
        using WordDocument document = LoadWithRuns(Marker("begin") + Code(before) +
            Marker("begin") + Code(estimated ? " NUMPAGES " : " QUOTE \"1\" ") + Marker("separate") + Result("7") + Marker("end") +
            Code(after) + Marker("separate") + Result("old") + Marker("end"));

        Assert.All(document.UpdateFields().Results, result => Assert.Equal(WordFieldUpdateStatus.Updated, result.Status));

        Assert.Equal(new[] { estimated, estimated }, document.InspectFields().Select(field => field.IsDirty));
    }

    /// <summary>Word still has to calculate the nested field, so the field that shows its text has to follow.</summary>
    [Fact]
    public void UpdateFields_KeepsTheMarkOfAFieldAroundOneItCannotCalculate() {
        using WordDocument document = LoadWithRuns(Marker("begin") + Code("IF ") +
            Marker("begin") + Code(" USERNAME ") + Marker("separate") + Result("a") + Marker("end") +
            Code(" = \"a\" \"yes\" \"no\" ") + Marker("separate") + Result("old") + Marker("end"));

        document.UpdateFields();

        Assert.Equal(new[] { true, true }, document.InspectFields().Select(field => field.IsDirty));
    }

    [Theory]
    [InlineData("=SUM(LEFT)")]
    [InlineData("=A1+1")]
    [InlineData("=SUM(R1C1:R1C1)")]
    public void UpdateFields_KeepsTheMarkOfAFormulaThatReadsAnEstimatedPageCountFromItsTable(string formula) {
        using WordDocument document = WordDocument.Create();
        WordTable table = document.AddTable(2, 2);
        table.Rows[0].Cells[0].Paragraphs[0].AddField(WordFieldType.NumPages).UpdateField = true;
        table.Rows[1].Cells[0].Paragraphs[0].Text = "3";
        AddFormula(0, formula);
        AddFormula(1, "=A2+1");

        document.UpdateFields();

        Assert.Equal(new[] { true, true, false }, document.InspectFields().Select(field => field.IsDirty));

        void AddFormula(int row, string code) => table.Rows[row].Cells[1].Paragraphs[0].Edit(paragraph => {
            var field = BuildSimpleField(code, "old");
            field.Dirty = true;
            paragraph.Append(field);
        });
    }

    /// <summary>Numbers counted on from an estimated reset value keep their mark until the sequence is reset again.</summary>
    [Fact]
    public void UpdateFields_KeepsTheMarksOfASequenceResetToAnEstimatedPageCount() {
        string Field(string code) => Marker("begin") + Code(code) + Marker("separate") + Result("old") + Marker("end");
        using WordDocument document = LoadWithRuns(
            Marker("begin") + Code(" SEQ Figure \\r ") + Field(" NUMPAGES ") + Marker("separate") + Result("old") + Marker("end") +
            Field(" SEQ Figure ") + Field(" SEQ Figure \\c ") + Field(" SEQ Table ") + 
            Marker("begin") + Code("= ") + Field(" SEQ Figure \\c ") + Code(" + 1 ") + Marker("separate") + Result("old") + Marker("end") +
            Field(" SEQ Figure \\r 5 ") + Field(" SEQ Figure "));

        Assert.All(document.UpdateFields().Results, result => Assert.Equal(WordFieldUpdateStatus.Updated, result.Status));

        Assert.Equal(new[] { true, true, true, true, false, true, true, false, false }, document.InspectFields().Select(field => field.IsDirty));
    }

    private static string Marker(string type) => $"<w:r><w:fldChar w:fldCharType=\"{type}\" w:dirty=\"true\"/></w:r>";
    private static string Code(string text) => $"<w:r><w:instrText xml:space=\"preserve\">{System.Security.SecurityElement.Escape(text)}</w:instrText></w:r>";
    private static string Result(string text) => $"<w:r><w:t>{text}</w:t></w:r>";

    private static WordDocument LoadWithRuns(string runs) {
        using WordDocument source = WordDocument.Create();
        source.AddParagraph("FIELDS");
        using var package = new MemoryStream();
        byte[] bytes = source.ToBytes();
        package.Write(bytes, 0, bytes.Length);
        using (var zip = new System.IO.Compression.ZipArchive(package, System.IO.Compression.ZipArchiveMode.Update, leaveOpen: true)) {
            var entry = zip.GetEntry("word/document.xml")!;
            string xml;
            using (var reader = new StreamReader(entry.Open())) xml = reader.ReadToEnd();
            entry.Delete();
            using var writer = new StreamWriter(zip.CreateEntry("word/document.xml").Open());
            writer.Write(System.Text.RegularExpressions.Regex.Replace(xml, "<w:r>(?:(?!<w:r>).)*FIELDS</w:t></w:r>", runs.Replace("$", "$$")));
        }

        return WordDocument.Load(new MemoryStream(package.ToArray()));
    }

    [Theory]
    [InlineData("A/B", null, "«A/B»")]
    [InlineData("Amount", "\\# \"0.00\"", "«Amount»")]
    [InlineData("\"First name\"", "\\b \"Dear \"", "«First name»")]
    [InlineData(null, null, "[Document MergeField]")]
    public void MergeField_ShowsItsWholeName(string? name, string? format, string expected) {
        using WordDocument document = WordDocument.Create();
        WordField field = document.AddParagraph().AddField(WordFieldType.MergeField, parameters: new[] { name, format }.OfType<string>().ToList());
        Assert.Equal(expected, field.Text);
        Assert.Equal(name == null, field.UpdateField);

        if (name == null || format != null) return;
        WordMailMerge.Execute(document, new Dictionary<string, string> { [name] = "filled" });
        Assert.Equal("filled", document.Paragraphs[0].Text);
    }

    /// <summary>A name with letters outside ASCII is read whole, both for the shown name and when merging.</summary>
    [Fact]
    public void MergeField_ReadsAnUnquotedNameWithAccents() {
        using WordDocument document = WordDocument.Create();
        WordField field = document.AddParagraph().AddField(WordFieldType.MergeField, parameters: ["Prénom"]);
        Assert.Equal("«Prénom»", field.Text);
        Assert.False(field.UpdateField);

        WordMailMerge.Execute(document, new Dictionary<string, string> { ["Prénom"] = "Zoé" });
        Assert.Equal("Zoé", document.Paragraphs[0].Text);
    }

    /// <summary>Saving fills in the property fields added to the document, also when the property is set after the field.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Save_WritesDocumentPropertiesIntoTheirFields(bool advanced) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        document.Sections[0].PageSetup.Footer.AddParagraph().AddField(WordFieldType.DocProperty, advanced: advanced, parameters: ["\"Client\""]);
        document.AddParagraph().AddField(WordFieldType.Subject, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.Author, advanced: advanced).Text = "Own text";
        WordField asked = document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        asked.UpdateField = true;
        document.Properties.Title = "First";
        document.Properties.Author = "Someone";
        document.CustomProperties.Set("Client", new OfficeCustomProperty("Contoso"));

        AssertSaved("First");
        document.Properties.Title = "Second";
        AssertSaved("Second");

        void AssertSaved(string title) {
            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(new[] {
                (title, false), ("[Document Subject]", true), ("Own text", true), ("[Document Title]", true), ("Contoso", false)
            }, saved.InspectFields().OrderBy(field => field.LocationKind == WordFieldLocationKind.Footer)
                .Select(field => (field.ResultText, field.IsDirty)));
        }
    }

    /// <summary>Word shows a cleared title as blank and an error for a removed custom property, so only the latter asks.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Save_FollowsChangedAndRemovedPropertiesInEveryField(bool advanced) {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.DocProperty, advanced: advanced, parameters: ["\"Client\""]);
        document.Sections[0].PageSetup.Footer.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        document.Sections[0].PageSetup.Footer.AddParagraph().AddField(WordFieldType.DocProperty, advanced: advanced, parameters: ["\"Client\""]);

        Save("First", "Contoso", ("First", false), ("Contoso", false));
        Save("Second", "Fabrikam", ("Second", false), ("Fabrikam", false));
        Save(null, null, ("", false), ("[Document DocProperty]", true));
        Save("Third", "Contoso", ("Third", false), ("Contoso", false));

        void Save(string? title, string? client, (string, bool) titleField, (string, bool) clientField) {
            document.Properties.Title = title;
            if (client == null) document.CustomProperties.Remove("Client");
            else document.CustomProperties.Set("Client", new OfficeCustomProperty(client));
            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(new[] { titleField, clientField, titleField, clientField },
                saved.InspectFields().Select(field => (field.ResultText, field.IsDirty)));
        }
    }

    /// <summary>A field from the file or with the caller's own text keeps it, even when it matches the property.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Save_LeavesFieldsItDidNotFillAlone(bool advanced) {
        using WordDocument source = WordDocument.Create();
        source.Properties.Title = "First";
        source.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        source.AddParagraph().AddField(WordFieldType.Subject, advanced: advanced);
        using WordDocument document = WordDocument.Load(new MemoryStream(source.ToBytes()));
        WordField own = document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        own.Text = "First";
        own.UpdateField = false;
        document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);

        AssertSaved("First");
        document.Properties.Title = "Second";
        document.Properties.Subject = "Set later";
        AssertSaved("Second");
        document.Properties.Title = "Third";
        AssertSaved("Third");

        void AssertSaved(string added) {
            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(new[] { ("First", false), ("[Document Subject]", true), ("First", false), (added, false) },
                saved.InspectFields().Select(field => (field.ResultText, field.IsDirty)));
        }
    }

    /// <summary>
    /// Word shows a property that is there and empty as blank, and an error for one that is missing. A field follows its
    /// property again after a lock, after <c>UpdateFields</c>, and in content added from outside the document.
    /// </summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Save_FollowsEachFieldItFilled(bool advanced) {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "First";
        var detached = new WordParagraph();
        detached.AddField(WordFieldType.Title, advanced: advanced);
        document.AddParagraph(detached);
        WordField locked = document.AddParagraph().AddField(WordFieldType.Title, advanced: advanced);
        document.AddParagraph().AddField(WordFieldType.DocProperty, advanced: advanced, parameters: ["\"Title\""]);

        document.UpdateFields();
        locked.LockField = true;
        document.Properties.Title = "Second";
        AssertSaved(("Second", false), ("First", false), ("Second", false));
        locked.LockField = false;
        AssertSaved(("Second", false), ("Second", false), ("Second", false));
        document.Properties.Title = "";
        AssertSaved(("", false), ("", false), ("", false));
        document.Properties.Title = null;
        AssertSaved(("", false), ("", false), ("[Document DocProperty]", true));

        void AssertSaved(params (string, bool)[] fields) {
            using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
            Assert.Equal(fields, saved.InspectFields().Select(field => (field.ResultText, field.IsDirty)));
        }
    }

    [Fact]
    public void Save_ShowsAnEmptyPropertyAsBlankTheFirstTime() {
        using WordDocument document = WordDocument.Create();
        document.CustomProperties.Set("Client", new OfficeCustomProperty(""));
        document.Properties.Subject = "";
        document.SetDocumentVariable("Region", "");
        document.AddParagraph().AddField(WordFieldType.DocProperty, parameters: ["\"Client\""]);
        document.AddParagraph().AddField(WordFieldType.DocProperty, parameters: ["\"Missing\""]);
        document.AddParagraph().AddField(WordFieldType.Title);
        document.AddParagraph().AddField(WordFieldType.Subject);
        document.AddParagraph().AddField(WordFieldType.DocVariable, parameters: ["\"Region\""]);
        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { ("", false), ("[Document DocProperty]", true), ("[Document Title]", true), ("", false), ("", false) },
            saved.InspectFields().Select(field => (field.ResultText, field.IsDirty)));
    }

    /// <summary>Recording the removal of a simple field rewrites it as a complex one.</summary>
    [Fact]
    public void Save_FollowsAFieldWhoseRemovalWasRejected() {
        using WordDocument document = WordDocument.Create();
        document.Properties.Title = "First";
        document.AddParagraph("Title: ").AddField(WordFieldType.Title);
        document.ToBytes();
        document.TrackChanges = true;
        document.Paragraphs.Single(item => item.Field != null).Remove();
        document.TrackChanges = false;
        document.RejectRevisions();
        document.Properties.Title = "Second";
        using WordDocument saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        WordFieldInfo field = Assert.Single(saved.InspectFields());
        Assert.Equal((WordFieldRepresentation.Complex, "Second", false), (field.Representation, field.ResultText, field.IsDirty));
    }

    /// <summary>The generated table of contents repeats the text of a heading, property fields included.</summary>
    [Fact]
    public void Save_ShowsPropertyValuesOfHeadingsInTheTableOfContents() {
        using WordDocument document = WordDocument.Create();
        document.AddTableOfContents();
        WordParagraph heading = document.AddParagraph("About ");
        heading.Style = WordParagraphStyle.Heading1;
        heading.AddField(WordFieldType.Title);
        heading.AddField(WordFieldType.DocProperty, parameters: ["\"Client\""]);

        Assert.Contains("About FirstContoso", Contents("First", "Contoso"));
        Assert.Contains("About SecondFabrikam", Contents("Second", "Fabrikam"));

        string Contents(string title, string client) {
            document.Properties.Title = title;
            document.CustomProperties.Set("Client", new OfficeCustomProperty(client));
            using var saved = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(new MemoryStream(document.ToBytes()), false);
            return saved.MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.SdtBlock>().First().InnerText;
        }
    }

    [Fact]
    public void SplitBySection_FillsPropertyFields() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph().AddField(WordFieldType.Title);
        document.Properties.Title = "First";
        using WordDocument piece = Assert.Single(document.SplitBySection());
        WordFieldInfo field = Assert.Single(piece.InspectFields());
        Assert.Equal(("First", false), (field.ResultText, field.IsDirty));
    }

    /// <summary>Word reads cover page controls from their stored data, without updating fields.</summary>
    [Fact]
    public void CoverPageProperties_DoNotAskWordToUpdateFields() {
        using WordDocument document = WordDocument.Create();
        document.AddCoverPage(WordCoverPageTemplate.IonDark);
        document.CoverPageProperties.CompanyAddress = "1 Example Street";
        Assert.False(document.Settings.UpdateFieldsOnOpen);
    }
}
