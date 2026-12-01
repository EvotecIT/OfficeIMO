using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointSlideSyncCopyTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ImportAndDuplicatePreserveSlideSyncData(bool duplicate) {
        const string relationshipId = "rIdSlideSync";
        byte[] syncXml = Encoding.UTF8.GetBytes("""
            <p:sldSyncPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                serverSldId="42" serverSldModifiedTime="2026-01-02T03:04:05Z" clientInsertedTime="2026-01-02T03:05:06Z"/>
            """);
        using var authored = PowerPointDocument.Create();
        authored.AddSlide();
        using var fixture = new MemoryStream();
        authored.Save(fixture);
        fixture.Position = 0;
        using (var package = PresentationDocument.Open(fixture, true)) {
            SlideSyncDataPart sync = package.PresentationPart!.SlideParts.Single()
                .AddNewPart<SlideSyncDataPart>(relationshipId);
            using var content = new MemoryStream(syncXml, writable: false);
            sync.FeedData(content);
        }

        fixture.Position = 0;
        using var source = PowerPointDocument.Load(fixture);
        using var destination = PowerPointDocument.Create();
        if (duplicate) source.DuplicateSlide(0);
        else destination.ImportSlide(source, 0);

        byte[] saved = (duplicate ? source : destination).ToBytes();
        using var reopened = PresentationDocument.Open(new MemoryStream(saved, writable: false), false);
        var presentation = reopened.PresentationPart!;
        var slideIds = presentation.Presentation.SlideIdList!.Elements<DocumentFormat.OpenXml.Presentation.SlideId>().ToArray();
        Assert.Equal(duplicate ? 2 : 1, slideIds.Length);
        var copiedSlide = Assert.IsType<SlidePart>(presentation.GetPartById(slideIds[slideIds.Length - 1].RelationshipId!));
        var copiedSync = Assert.IsType<SlideSyncDataPart>(copiedSlide.GetPartById(relationshipId));
        using Stream payload = copiedSync.GetStream(FileMode.Open, FileAccess.Read);
        using var copiedXml = new MemoryStream();
        payload.CopyTo(copiedXml);
        Assert.Equal(syncXml, copiedXml.ToArray());
        if (duplicate) {
            var originalSlide = Assert.IsType<SlidePart>(presentation.GetPartById(slideIds[0].RelationshipId!));
            Assert.NotEqual(originalSlide.GetPartById(relationshipId).Uri, copiedSync.Uri);
        }
    }
}
