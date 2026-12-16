using OfficeIMO.GoogleWorkspace;
using OfficeIMO.GoogleWorkspace.Drive;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.GoogleSlides;
using Xunit;

namespace OfficeIMO.Tests {
    public sealed class GoogleSlidesLiveTests {
        [GoogleWorkspaceLiveFact]
        [Trait("Category", "GoogleWorkspaceLive")]
        public async Task CreateReadExportAndDelete() {
            string token = Environment.GetEnvironmentVariable("GOOGLE_WORKSPACE_ACCESS_TOKEN")!;
            string folderId = Environment.GetEnvironmentVariable("GOOGLE_WORKSPACE_FOLDER_ID")!;
            string? driveId = Environment.GetEnvironmentVariable("GOOGLE_WORKSPACE_DRIVE_ID");
            var session = new GoogleWorkspaceSession(new StaticAccessTokenCredentialSource(token), new GoogleWorkspaceSessionOptions {
                ApplicationName = "OfficeIMO.Tests", DefaultFolderId = folderId, DefaultDriveId = driveId,
            });
            string? id = null;
            try {
                using (PowerPointDocument source = PowerPointDocument.Create()) {
                    PowerPointSlide slide = source.AddSlide();
                    slide.AddTextBox("OfficeIMO Google Slides live round trip",global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(500),global::OfficeIMO.OfficeLength.Points(80));
                    slide.AddTable(1, 1, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(30), Top = global::OfficeIMO.OfficeLength.Points(150), Width = global::OfficeIMO.OfficeLength.Points(300), Height = global::OfficeIMO.OfficeLength.Points(100) }).Rows[0].Cells[0].Text = "Native table";
                    slide.Notes.Text = "Live speaker notes";
                    GooglePresentationReference created = await source.ExportToGoogleSlidesAsync(session, new GoogleSlidesSaveOptions {
                        Title = "OfficeIMO disposable Slides test " + Guid.NewGuid().ToString("N"),
                        Location = new GoogleDriveFileLocation { FolderId = folderId, DriveId = driveId, SharedDriveAware = true },
                    });
                    id = created.PresentationId;
                }
                GoogleSlidesImportResult native = await new GoogleSlidesImporter().ImportAsync(id!, session, new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.Native });
                using (native.Document) Assert.Contains(native.Document.Slides[0].TextBoxes, box => box.Text.Contains("OfficeIMO Google Slides", StringComparison.Ordinal));
                GoogleSlidesImportResult broad = await new GoogleSlidesImporter().ImportAsync(id!, session, new GoogleSlidesImportOptions { Mode = GoogleWorkspaceImportMode.DriveExport });
                using (broad.Document) Assert.NotEmpty(broad.Document.Slides);
            } finally {
                if (!string.IsNullOrWhiteSpace(id)) { using var drive = new GoogleDriveClient(session); await drive.DeleteFileAsync(id!); }
            }
        }
    }
}
