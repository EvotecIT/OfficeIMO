using System.Globalization;

namespace OfficeIMO.Pdf;

internal static class PdfOptimizationFileAssembler {
    private const string OutputLimitMessage = "The optimized PDF exceeded the configured output limit while it was being serialized.";

    internal static byte[] Assemble(IReadOnlyList<byte[]> bodies, int catalogId, int infoId, PdfFileVersion fileVersion, PdfOptimizationOptions options, string trailerIdEntry) {
        using var output = new MemoryStream();
        using (var boundedOutput = new PdfBoundedWriteStream(output, options.MaxOutputBytes, OutputLimitMessage))
        using (var objects = new PdfObjectStore()) {
            for (int i = 0; i < bodies.Count; i++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                objects.AddSegments(
                    PdfEncoding.Latin1GetBytes((i + 1).ToString(CultureInfo.InvariantCulture) + " 0 obj\n"),
                    bodies[i],
                    PdfObjectBytes.CreateIndirectObjectSuffix(bodies[i]));
            }
            PdfFileAssembler.Assemble(
                boundedOutput,
                objects,
                catalogId,
                infoId,
                fileVersion,
                trailerIdEntry: trailerIdEntry,
                cancellationToken: options.CancellationToken,
                form: options.UseObjectStreams ? PdfFileForm.ObjectStreams
                    : options.XrefFormat == PdfOptimizationXrefFormat.ClassicTable ? PdfFileForm.ClassicTable
                    : PdfFileForm.CrossReferenceStream);
        }
        options.CancellationToken.ThrowIfCancellationRequested();
        return output.ToArray();
    }
}
