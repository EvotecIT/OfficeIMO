using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;
using System.Text;

namespace OfficeIMO.Workflows;

public static partial class OfficeWorkflow {
    private sealed partial class PairRoute {
        private static async Task<OfficeConversionReport> ConvertWebArticlesAsync(Stream input, Stream output,
            OfficeConversionOptions conversion, OfficeWorkflowRouteOptions settings, CancellationToken token) {
            const int maximumListCharacters = 128 * 1024;
            string list = await OfficeTextReader.ReadAllTextAsync(input, maximumListCharacters, new UTF8Encoding(true, true),
                token).ConfigureAwait(false);
            using var lines = new StringReader(list);
            var sources = new List<WebArticleSource>();
            while (lines.ReadLine() is string line) {
                token.ThrowIfCancellationRequested();
                line = line.Trim();
                if (line.Length == 0) continue;
                if (!Uri.TryCreate(line, UriKind.Absolute, out Uri? uri) || sources.Count >= WebArticleEpubCapture.MaximumArticles)
                    throw new InvalidDataException("A web article list must contain at most 32 absolute HTTP(S) URLs, one per line.");
                sources.Add(new WebArticleSource(uri));
            }
            WebArticleEpubResult capture = await WebArticleEpubCapture.CaptureAsync(sources,
                settings.WebArticleEpub ?? new WebArticleEpubOptions(), validatePackage: false, token).ConfigureAwait(false);
            using EpubPublication publication = capture.Publication;
            if (conversion.LossPolicy == OfficeLossPolicy.Fail) capture.Report.ThrowIfLoss();
            EpubWriteReport written = null!;
            OfficeConversionFailures.Run(capture.Report, () => written = publication.WriteStaged(output,
                new EpubSaveOptions { MaxOutputBytes = conversion.MaxOutputBytes }, token));
            return new OfficeConversionReport(conversion.SourceName!, conversion.TargetName!, itemsWritten: 1,
                diagnostics: capture.Report.Diagnostics.Concat(written.Diagnostics));
        }
    }
}
