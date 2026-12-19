using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfDocumentReadResultTests {
    [Fact]
    public void Load_ExposesDocumentNavigationObjects() {
        PdfDocumentInfo logicalInfo = PdfDocument.Load(BuildNavigationPdf()).Inspect();

        Assert.Equal("FullScreen", logicalInfo.CatalogPageMode);
        Assert.Equal("TwoColumnLeft", logicalInfo.CatalogPageLayout);
        Assert.Equal("1.7", logicalInfo.CatalogVersion);
        Assert.Equal("en-US", logicalInfo.CatalogLanguage);

        Assert.True(logicalInfo.HasBookmarks);
        PdfBookmarkItem outline = Assert.Single(logicalInfo.Bookmarks);
        Assert.Equal("Logical outline", outline.Title);
        Assert.Equal(1, outline.PageNumber);

        Assert.True(logicalInfo.HasReadablePageLabels);
        PdfPageLabel label = Assert.Single(logicalInfo.PageLabels);
        Assert.Equal(0, label.StartPageIndex);
        Assert.Equal("D", label.Style);
        Assert.Equal("A-", label.Prefix);
        Assert.Equal(3, label.StartNumber);

        Assert.True(logicalInfo.HasNamedDestinations);
        PdfNamedDestination destination = Assert.Single(logicalInfo.NamedDestinations);
        Assert.Equal("Chapter1", destination.Name);
        Assert.Equal(1, destination.PageNumber);

        Assert.True(logicalInfo.HasReadableOpenAction);
        Assert.NotNull(logicalInfo.OpenAction);
        Assert.Equal("Destination", logicalInfo.OpenAction!.ActionType);
        Assert.Equal(1, logicalInfo.OpenAction.PageNumber);

        Assert.True(logicalInfo.HasReadableViewerPreferences);
        Assert.NotNull(logicalInfo.ViewerPreferences);
        Assert.True(logicalInfo.ViewerPreferences!.GetBoolean("HideToolbar"));
        Assert.True(logicalInfo.ViewerPreferences.GetBoolean("DisplayDocTitle"));
    }

    [Fact]
    public void Reader_ExposesDocumentNavigationHelpers() {
        PdfDocument document = PdfDocument.Load(BuildNavigationPdf());

        Assert.Equal("FullScreen", document.Reader.CatalogPageMode());
        Assert.Equal("TwoColumnLeft", document.Reader.CatalogPageLayout());
        Assert.Equal("1.7", document.Reader.CatalogVersion());
        Assert.Equal("en-US", document.Reader.CatalogLanguage());

        PdfBookmarkItem outline = Assert.Single(document.Reader.Bookmarks());
        Assert.Equal("Logical outline", outline.Title);
        Assert.Equal(1, outline.PageNumber);

        PdfPageLabel label = Assert.Single(document.Reader.PageLabels());
        Assert.Equal(1, label.StartPageNumber);
        Assert.Equal("A-", label.Prefix);

        PdfNamedDestination destination = Assert.Single(document.Reader.NamedDestinations());
        Assert.Equal("Chapter1", destination.Name);
        Assert.Equal(1, destination.PageNumber);

        PdfDocumentOpenAction? openAction = document.Reader.OpenAction();
        Assert.NotNull(openAction);
        Assert.Equal("Destination", openAction!.ActionType);
        Assert.Equal(1, openAction.PageNumber);

        PdfViewerPreferences? preferences = document.Reader.ViewerPreferences();
        Assert.NotNull(preferences);
        Assert.True(preferences!.GetBoolean("HideToolbar"));
        Assert.True(preferences.GetBoolean("DisplayDocTitle"));

        PdfOperationResult<IReadOnlyList<PdfBookmarkItem>> safeOutlines = document.Reader.OutlinesResult();
        Assert.True(safeOutlines.Succeeded);
        Assert.Equal("Logical outline", Assert.Single(safeOutlines.RequireValue()).Title);

        PdfOperationResult<IReadOnlyList<PdfPageLabel>> safeLabels = document.Reader.PageLabelsResult();
        Assert.True(safeLabels.Succeeded);
        Assert.Equal("A-", Assert.Single(safeLabels.RequireValue()).Prefix);

        PdfOperationResult<IReadOnlyList<PdfNamedDestination>> safeDestinations = document.Reader.NamedDestinationsResult();
        Assert.True(safeDestinations.Succeeded);
        Assert.Equal("Chapter1", Assert.Single(safeDestinations.RequireValue()).Name);
    }

    [Fact]
    public void Load_ExposesLinkAnnotationsAsLogicalElements() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Linked heading", linkUri: "https://evotec.xyz/logical-link", linkContents: "Logical link metadata")
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });
        PdfLogicalPage page = Assert.Single(logical.Pages);

        PdfLogicalLinkAnnotation link = Assert.Single(page.Links);
        Assert.Equal(1, link.PageNumber);
        Assert.True(link.IsUriLink);
        Assert.False(link.IsNamedDestinationLink);
        Assert.Equal("https://evotec.xyz/logical-link", link.Uri);
        Assert.Equal("Logical link metadata", link.Contents);
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
        Assert.Equal(1, link.SourceLink.PageNumber);
        Assert.True(logical.HasLinks);
        Assert.Same(link, Assert.Single(logical.Links));
        Assert.Same(link, Assert.Single(logical.LinksByUri["https://evotec.xyz/logical-link"]));
        Assert.Same(link, Assert.Single(logical.GetLinksByUri("https://evotec.xyz/logical-link")));
        Assert.Empty(logical.GetLinksByUri("https://evotec.xyz/missing"));
        Assert.Empty(logical.GetLinksByDestinationName("Missing"));
        Assert.Contains(page.Elements, element => element.Kind == PdfLogicalElementKind.LinkAnnotation);
        Assert.Contains(logical.Elements, element => element.Kind == PdfLogicalElementKind.LinkAnnotation);
    }

    [Fact]
    public void Reader_ExposesLinkHelpersAndDiagnostics() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .H1("Linked heading", linkUri: "https://evotec.xyz/logical-link", linkContents: "Logical link metadata")
            .ToBytes();
        PdfDocument document = PdfDocument.Load(pdf);

        PdfLogicalLinkAnnotation link = Assert.Single(document.Reader.Links(new PdfLoadOptions()));
        Assert.Equal(1, link.PageNumber);
        Assert.True(link.IsUriLink);
        Assert.Equal("https://evotec.xyz/logical-link", link.Uri);
        Assert.Equal("Logical link metadata", link.Contents);
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);

        Assert.Equal("https://evotec.xyz/logical-link", Assert.Single(document.Reader.LinksByUri("https://evotec.xyz/logical-link")).Uri);
        Assert.Empty(document.Reader.LinksByUri("https://evotec.xyz/missing"));

        PdfOperationResult<IReadOnlyList<PdfLogicalLinkAnnotation>> safeLinks = document.Reader.LinksResult();
        Assert.True(safeLinks.Succeeded);
        Assert.Equal("https://evotec.xyz/logical-link", Assert.Single(safeLinks.RequireValue()).Uri);

        PdfOperationResult<IReadOnlyList<PdfLogicalLinkAnnotation>> safeUriLinks = document.Reader.LinksByUriResult("https://evotec.xyz/logical-link");
        Assert.True(safeUriLinks.Succeeded);
        Assert.Equal("https://evotec.xyz/logical-link", Assert.Single(safeUriLinks.RequireValue()).Uri);

        PdfDocument directDestinationDocument = PdfDocument.Load(BuildDirectDestinationLinkPdf());
        Assert.Equal(1, Assert.Single(directDestinationDocument.Reader.LinksByDestinationPageNumber(1)).DestinationPageNumber);
        Assert.Equal(1, Assert.Single(directDestinationDocument.Reader.LinksByDestinationPageNumberResult(1).RequireValue()).DestinationPageNumber);

        PdfDocument namedActionDocument = PdfDocument.Load(BuildNamedActionLinkPdf());
        Assert.Equal("NextPage", Assert.Single(namedActionDocument.Reader.LinksByNamedAction("NextPage")).NamedAction);
        Assert.Equal("NextPage", Assert.Single(namedActionDocument.Reader.LinksByNamedActionResult("NextPage").RequireValue()).NamedAction);

        PdfDocument remoteDocument = PdfDocument.Load(BuildRemoteGoToLinkPdf());
        Assert.Equal("remote-report.pdf", Assert.Single(remoteDocument.Reader.LinksByRemoteFile("remote-report.pdf")).RemoteFile);
        Assert.Equal("remote-report.pdf", Assert.Single(remoteDocument.Reader.LinksByRemoteFileResult("remote-report.pdf").RequireValue()).RemoteFile);

        PdfDocument locked = PdfDocument.LoadOwned(PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Locked")).ToBytes(new PdfSaveOptions { Encryption = new PdfStandardEncryptionOptions("open-me") }));
        PdfOperationResult<IReadOnlyList<PdfLogicalLinkAnnotation>> blockedLinks = locked.Reader.LinksResult();
        Assert.False(blockedLinks.CanAttempt);
        Assert.NotEmpty(blockedLinks.Diagnostics);

        PdfOperationResult<IReadOnlyList<PdfBookmarkItem>> blockedOutlines = locked.Reader.OutlinesResult();
        Assert.False(blockedOutlines.CanAttempt);
        Assert.NotEmpty(blockedOutlines.Diagnostics);
    }

    [Fact]
    public void Load_ExposesHeadingBookmarkLinksAsLogicalElements() {
        byte[] pdf = PdfDocument.Create(pdf => pdf.Content(content => content
                .H1("Jump to details", linkDestinationName: "Details", linkContents: "Heading jump metadata")
                .Element(element => element.Content(nested => nested.H2(
                    "Nested jump to details",
                    OfficeAlignment.Left,
                    linkContents: "Nested heading jump metadata",
                    linkDestinationName: "Details")))
                .Spacer(global::OfficeIMO.OfficeLength.Points(18))
                .Bookmark("Details")
                .H2("Details")), new PdfCreateOptions {
                // Built-in heading metrics keep this reading fixture independent of the document theme.
                DefaultHeadingStyles = new PdfHeadingStyles(),
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });
        PdfDocumentInfo logicalInfo = PdfDocument.Load(pdf).Inspect();

        Assert.Contains(logical.Headings, heading => heading.Text == "Jump to details");
        Assert.Contains(logicalInfo.NamedDestinations, destination => destination.Name == "Details");
        PdfLogicalLinkAnnotation[] links = logical.GetLinksByDestinationName("Details").ToArray();
        Assert.Equal(2, links.Length);
        PdfLogicalLinkAnnotation link = links[0];
        Assert.False(link.IsUriLink);
        Assert.True(link.IsNamedDestinationLink);
        Assert.Null(link.Uri);
        Assert.Equal("Details", link.DestinationName);
        Assert.Equal("Heading jump metadata", link.Contents);
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
        Assert.Equal("Nested heading jump metadata", links[1].Contents);
    }

    [Fact]
    public void Load_ExposesDirectDestinationLinkCoordinatesAsLogicalElements() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildDirectDestinationLinkPdf());

        PdfLogicalLinkAnnotation link = Assert.Single(logical.Links);
        PdfLinkAnnotation pageLink = Assert.Single(Assert.Single(logical.Pages).LinkAnnotations);
        Assert.True(link.IsInternalDestinationLink);
        Assert.False(link.IsUriLink);
        Assert.False(link.IsNamedDestinationLink);
        Assert.Equal(1, link.PageNumber);
        Assert.Equal(1, link.DestinationPageNumber);
        Assert.Equal(1, pageLink.DestinationPageNumber);
        Assert.Equal(PdfOpenActionDestinationMode.FitRectangle, link.DestinationMode);
        Assert.Equal(10D, link.DestinationLeft);
        Assert.Equal(20D, link.DestinationBottom);
        Assert.Equal(90D, link.DestinationRight);
        Assert.Equal(144D, link.DestinationTop);
        Assert.Equal("Direct destination link", link.Contents);
        Assert.Same(link, Assert.Single(logical.LinksByDestinationPageNumber[1]));
        Assert.Same(link, Assert.Single(logical.GetLinksByDestinationPageNumber(1)));
        Assert.Empty(logical.GetLinksByDestinationPageNumber(2));
        Assert.Throws<ArgumentOutOfRangeException>(() => logical.GetLinksByDestinationPageNumber(0));
    }

    [Fact]
    public void Load_ExposesNamedActionLinksAsLogicalElements() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildNamedActionLinkPdf());

        PdfLogicalLinkAnnotation link = Assert.Single(logical.Links);
        Assert.True(link.IsNamedActionLink);
        Assert.False(link.IsUriLink);
        Assert.False(link.IsNamedDestinationLink);
        Assert.False(link.IsInternalDestinationLink);
        Assert.Equal(1, link.PageNumber);
        Assert.Null(link.Uri);
        Assert.Null(link.DestinationName);
        Assert.Null(link.DestinationPageNumber);
        Assert.Equal("NextPage", link.NamedAction);
        Assert.Equal("Next page action", link.Contents);
        Assert.Same(link, Assert.Single(logical.LinksByNamedAction["NextPage"]));
        Assert.Same(link, Assert.Single(logical.GetLinksByNamedAction("NextPage")));
        Assert.Empty(logical.GetLinksByNamedAction("PrevPage"));
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
    }

    [Fact]
    public void Load_ExposesRemoteGoToLinksAsLogicalElements() {
        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(BuildRemoteGoToLinkPdf());

        PdfLogicalLinkAnnotation link = Assert.Single(logical.Links);
        Assert.True(link.IsRemoteGoToLink);
        Assert.False(link.IsUriLink);
        Assert.False(link.IsNamedDestinationLink);
        Assert.False(link.IsInternalDestinationLink);
        Assert.False(link.IsNamedActionLink);
        Assert.Equal(1, link.PageNumber);
        Assert.Null(link.Uri);
        Assert.Null(link.DestinationName);
        Assert.Null(link.DestinationPageNumber);
        Assert.Null(link.NamedAction);
        Assert.Equal("remote-report.pdf", link.RemoteFile);
        Assert.Null(link.RemoteDestinationName);
        Assert.Equal(2, link.RemoteDestinationPageNumber);
        Assert.Equal(PdfOpenActionDestinationMode.FitHorizontal, link.RemoteDestinationMode);
        Assert.Equal(144D, link.RemoteDestinationTop);
        Assert.Equal("Remote report link", link.Contents);
        Assert.Same(link, Assert.Single(logical.LinksByRemoteFile["remote-report.pdf"]));
        Assert.Same(link, Assert.Single(logical.GetLinksByRemoteFile("remote-report.pdf")));
        Assert.Empty(logical.GetLinksByRemoteFile("missing.pdf"));
        Assert.True(link.Width > 0);
        Assert.True(link.Height > 0);
    }

    [Fact]
    public void Load_ExposesTableCellNamedDestinationLinksAsLogicalElements() {
        byte[] pdf = PdfDocument.Create(new PdfCreateOptions {
                PageSetup = {
                    Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(360), global::OfficeIMO.OfficeLength.Points(240)),
                    Margins = { Left = global::OfficeIMO.OfficeLength.Points(36), Right = global::OfficeIMO.OfficeLength.Points(36), Top = global::OfficeIMO.OfficeLength.Points(36), Bottom = global::OfficeIMO.OfficeLength.Points(36) }
                }
            })
            .Table(new[] {
                new[] {
                    PdfTableCell.TextCell("Jump to target", linkDestinationName: "TargetCell", linkContents: "Table cell jump"),
                    PdfTableCell.TextCell("Target cell", namedDestinationName: "TargetCell")
                }
            })
            .ToBytes();

        PdfDocumentReadResult logical = PdfDocumentReadResult.Load(pdf, new PdfTextLayoutOptions {
            ForceSingleColumn = true
        });
        PdfDocumentInfo logicalInfo = PdfDocument.Load(pdf).Inspect();

        PdfNamedDestination destination = Assert.Single(logicalInfo.NamedDestinations);
        Assert.Equal("TargetCell", destination.Name);
        PdfLogicalLinkAnnotation link = Assert.Single(logical.GetLinksByDestinationName("TargetCell"));
        Assert.True(link.IsNamedDestinationLink);
        Assert.Equal("Table cell jump", link.Contents);
        Assert.Equal("TargetCell", link.DestinationName);
    }
}
