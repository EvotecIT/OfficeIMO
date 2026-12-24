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

    /// <summary>Word reads cover page controls from their stored data, without updating fields.</summary>
    [Fact]
    public void CoverPageProperties_DoNotAskWordToUpdateFields() {
        using WordDocument document = WordDocument.Create();
        document.AddCoverPage(WordCoverPageTemplate.IonDark);
        document.CoverPageProperties.CompanyAddress = "1 Example Street";
        Assert.False(document.Settings.UpdateFieldsOnOpen);
    }
}
