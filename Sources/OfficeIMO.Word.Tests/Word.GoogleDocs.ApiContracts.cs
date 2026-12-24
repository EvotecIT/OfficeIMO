using System.Reflection;
using OfficeIMO.Word;
using OfficeIMO.Word.GoogleDocs;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void GoogleDocsPlanningApisUseBuildVocabulary() {
        string[] names = typeof(WordGoogleDocsExtensions)
            .GetMethods(BindingFlags.Public | BindingFlags.Static | BindingFlags.DeclaredOnly)
            .Select(static method => method.Name)
            .ToArray();

        Assert.Contains("BuildGoogleDocsPlan", names);
        Assert.Contains("BuildGoogleDocsBatch", names);
        Assert.DoesNotContain("CreateGoogleDocsTranslationPlan", names);
        Assert.DoesNotContain("CreateGoogleDocsBatch", names);
    }

    /// <summary>The request and the checkpoint of an unsaved document match those of its saved file.</summary>
    [Fact]
    public void GoogleDocsRequestShowsPropertyFieldsBeforeTheFirstSave() {
        using var document = WordDocument.Create();
        document.Properties.Title = "Quarterly";
        document.AddParagraph("Title: ").AddField(WordFieldType.Title, advanced: true);

        string text = string.Concat(document.BuildGoogleDocsBatch().Requests.OfType<GoogleDocsInsertParagraphRequest>()
            .SelectMany(request => request.Paragraph.Runs).Select(run => run.Text));
        GoogleDocsSyncCheckpoint checkpoint = GoogleDocsDiffPlanner.CreateCheckpoint(document);

        Assert.Equal("Title: Quarterly", text);
        Assert.Equal("[Document Title]", Assert.Single(document.Fields).Text);
        using var saved = WordDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(GoogleDocsDiffPlanner.CreateCheckpoint(saved).ContentHashes, checkpoint.ContentHashes);
    }

    [Fact]
    public void GoogleDocsTextStylesKeepValidFormattingWhenRunColorIsUnparseable() {
        string path = Path.Combine(_directoryWithFiles, "GoogleDocsInvalidRunColor.docx");
        string imagePath = Path.Combine(_directoryWithImages, "Kulek.jpg");
        try {
            using var document = BuildGoogleDocsSampleDocument(path, imagePath);
            GoogleDocsBatch batch = document.BuildGoogleDocsBatch();
            GoogleDocsParagraphRun boldRun = batch.Requests
                .OfType<GoogleDocsInsertParagraphRequest>()
                .First()
                .Paragraph.Runs
                .Single(run => run.Bold);
            boldRun.ForegroundColorHex = "auto";

            GoogleDocsApiBatchUpdatePayload payload = GoogleDocsApiPayloadBuilder.BuildInitialBatchUpdatePayload(batch);
            GoogleDocsApiUpdateTextStyleRequestPayload style = Assert.Single(
                payload.Requests,
                request => request.UpdateTextStyle?.TextStyle.Bold == true).UpdateTextStyle!;

            Assert.Null(style.TextStyle.ForegroundColor);
            Assert.Contains("bold", style.Fields.Split(','));
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }
}
