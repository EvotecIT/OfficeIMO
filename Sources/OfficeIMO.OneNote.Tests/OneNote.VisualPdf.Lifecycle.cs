using System.Reflection;
using OfficeIMO.OneNote.Pdf;
using OfficeIMO.Pdf;

namespace OfficeIMO.OneNote.Tests;

public sealed class OneNoteVisualPdfLifecycleTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task CancelledVisualOperationsStopBeforeInvalidRenderingConfiguration(bool notebookSource) {
        object source = notebookSource ? new OneNoteNotebook() : OneNoteSection.Create();
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        using var stream = new MemoryStream();
        var options = new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages, PageRendering = new OneNotePageRenderingOptions { MaxImageBytes = 0 } };

        foreach (MethodInfo method in new[] { typeof(OneNoteSectionPdfConverterExtensions), typeof(OneNoteNotebookPdfConverterExtensions) }
            .SelectMany(type => type.GetMethods(BindingFlags.Public | BindingFlags.Static))
            .Where(method => method.GetParameters()[0].ParameterType == source.GetType())) {
            object?[] arguments = method.GetParameters().Select(parameter =>
                parameter.ParameterType == source.GetType() ? source :
                parameter.ParameterType == typeof(Stream) ? stream :
                parameter.ParameterType == typeof(string) ? string.Empty :
                parameter.ParameterType == typeof(OneNotePdfExportOptions) ? options :
                parameter.ParameterType == typeof(CancellationToken) ? (object)cancellation.Token : null).ToArray();
            await Assert.ThrowsAnyAsync<OperationCanceledException>(async () => {
                object? result;
                try { result = method.Invoke(null, arguments); }
                catch (TargetInvocationException exception) when (exception.InnerException != null) {
                    System.Runtime.ExceptionServices.ExceptionDispatchInfo.Capture(exception.InnerException).Throw();
                    throw;
                }
                if (result is Task task) await task;
            });
        }
        Assert.Equal(0, stream.Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task VisualSavesRejectInvalidRenderingSettingsAndRetainDestination(bool notebookSource) {
        var section = OneNoteSection.Create();
        var notebook = new OneNoteNotebook();
        var options = new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages, PageRendering = new OneNotePageRenderingOptions { MaxImageBytes = 0 } };
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        using var stream = new MemoryStream();
        Assert.Throws<ArgumentOutOfRangeException>(() => notebookSource
            ? notebook.SaveAsPdf(path, options)
            : section.SaveAsPdf(path, options));
        await Assert.ThrowsAsync<ArgumentOutOfRangeException>(() => notebookSource
            ? notebook.SaveAsPdfAsync(stream, options)
            : section.SaveAsPdfAsync(stream, options));
        Assert.False(File.Exists(path));
        Assert.Equal(0, stream.Length);
        Assert.Throws<ArgumentOutOfRangeException>(() => {
            if (notebookSource) notebook.SaveAsPdf(stream, options);
            else section.SaveAsPdf(stream, options);
        });
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void VisualByteOutputProducesReadablePdf(bool notebookSource) {
        var section = new OneNoteSection { Name = "Visual lifecycle" };
        section.Pages.Add(new OneNotePage { Title = "A", PageSize = OneNotePageSize.IndexCard });
        var notebook = new OneNoteNotebook();
        notebook.Sections.Add(section);
        var options = new OneNotePdfExportOptions { Mode = OneNotePdfProjectionMode.VisualPages };
        using PdfDocument converted = notebookSource ? notebook.ToPdf(options) : section.ToPdf(options);
        byte[] bytes = converted.ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var stream = new MemoryStream(bytes);
        PdfDocument document = PdfDocument.Load(stream);
        Assert.True(document.Analyze().Preflight.CanRead);
        Assert.Equal(1, document.Inspect().PageCount);
    }
}
