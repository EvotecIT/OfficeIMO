using System.Text;
using OfficeIMO.Studio.Features.Reader;
using OfficeIMO.Studio.Features.Workspace;

namespace OfficeIMO.Studio.Tests;

/// <summary>Long and large PDFs that people open from their own storage.</summary>
public sealed class PdfDocumentSizeTests {
    [Fact]
    public async Task OpensAndRendersAPdfWithThousandsOfPages() {
        string path = TempPdf();
        try {
            WritePdf(path, pages: 1_500, contentBytesPerPage: 0);
            using var workspace = await PdfWorkspace.OpenAsync(path, default);
            PdfDocumentSession session = PdfDocumentSession.FromWorkspace(workspace);
            Assert.Equal(1_500, session.Pages.Count);
            PdfRenderedPage last = await session.RenderPageAsync(1_500, 1D, default);
            Assert.Equal(595, last.PixelWidth);
        } finally { File.Delete(path); }
    }

    // A 110 MB, 7,000-page text PDF, the size reported in the issue. It writes the file to temporary storage, so it
    // runs with the measurement tests rather than in CI.
    [Fact, Trait("Category", "Performance")]
    public async Task OpensAndRendersA110MegabytePdfWith7000Pages() {
        string path = TempPdf();
        try {
            WritePdf(path, pages: 7_000, contentBytesPerPage: 15_500);
            Assert.True(new FileInfo(path).Length > 100L * 1024 * 1024);
            using var workspace = await PdfWorkspace.OpenAsync(path, default);
            PdfDocumentSession session = PdfDocumentSession.FromWorkspace(workspace);
            Assert.Equal(7_000, session.Pages.Count);
            Assert.Equal(595, (await session.RenderPageAsync(7_000, 1D, default)).PixelWidth);
        } finally { File.Delete(path); }
    }

    // Studio opens PDFs larger than the undo budget, so a single snapshot can exceed it on its own.
    [Fact]
    public async Task APdfLargerThanTheUndoBudgetCanStillUndoAndRedoItsLastEdit() {
        string path = TempPdf();
        string recovery = Path.Combine(Path.GetTempPath(), $"officeimo-undo-budget-{Guid.NewGuid():N}");
        try {
            WritePdf(path, pages: 2, contentBytesPerPage: 2_000);
            using var workspace = await PdfWorkspace.OpenAsync(path, default, new PdfWorkspaceRecoveryStore(recovery));
            byte[] original = workspace.CopyBytes();
            workspace.MaximumHistoryBytes = original.Length / 2;

            await workspace.ApplyWatermarkAsync("draft", default);
            byte[] edited = workspace.CopyBytes();
            Assert.True(workspace.CanUndo);

            await workspace.UndoAsync(default);
            Assert.Equal(original, workspace.CopyBytes());
            Assert.True(workspace.CanRedo);

            await workspace.RedoAsync(default);
            Assert.Equal(edited, workspace.CopyBytes());
        } finally {
            File.Delete(path);
            if (Directory.Exists(recovery)) Directory.Delete(recovery, recursive: true);
        }
    }

    private static string TempPdf() => Path.Combine(Path.GetTempPath(), $"officeimo-long-{Guid.NewGuid():N}.pdf");

    // Each page has its own text content stream, so the object count and file size grow with the pages.
    private static void WritePdf(string path, int pages, int contentBytesPerPage) {
        using var output = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None, 1 << 16);
        var offsets = new long[2 + pages * 2];
        void Write(string text) => output.Write(Encoding.ASCII.GetBytes(text));
        void Begin(int number) { offsets[number - 1] = output.Position; Write($"{number} 0 obj\n"); }
        Write("%PDF-1.7\n");
        Begin(1);
        Write("<< /Type /Catalog /Pages 2 0 R >>\nendobj\n");
        var kids = new StringBuilder();
        for (int page = 0; page < pages; page++) {
            int pageObject = 3 + page * 2;
            kids.Append(pageObject).Append(" 0 R ");
            var content = new StringBuilder("BT /F1 9 Tf 36 800 Td 11 TL\n");
            for (int line = 0; content.Length < contentBytesPerPage; line++) {
                content.Append("(Page ").Append(page + 1).Append(", line ").Append(line).Append(": the quick brown fox jumps over the lazy dog) '\n");
                if (line % 70 == 69) content.Append("0 770 Td\n");
            }
            content.Append("ET");
            Begin(pageObject);
            Write($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> >> >> /Contents {pageObject + 1} 0 R >>\nendobj\n");
            Begin(pageObject + 1);
            Write($"<< /Length {content.Length} >>\nstream\n{content}\nendstream\nendobj\n");
        }
        Begin(2);
        Write($"<< /Type /Pages /Count {pages} /Kids [{kids}] >>\nendobj\n");
        long xref = output.Position;
        Write($"xref\n0 {offsets.Length + 1}\n0000000000 65535 f \n");
        foreach (long offset in offsets) Write($"{offset:D10} 00000 n \n");
        Write($"trailer << /Root 1 0 R /Size {offsets.Length + 1} >>\nstartxref\n{xref}\n%%EOF\n");
    }
}
