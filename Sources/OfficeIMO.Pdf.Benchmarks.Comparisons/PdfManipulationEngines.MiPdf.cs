#if !NETFRAMEWORK
using MiPdfDocument = MiPdf.PdfDocument;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

/// <summary>miPDFlib implementations of the shared merge, split and page-selection contracts, with default save options.</summary>
internal static partial class PdfManipulationEngines {
    internal static byte[][] SplitWithMiPdf(byte[] source, int pagesPerDocument) {
        using MiPdfDocument input = MiPdfDocument.Open(source);
        var parts = input.Split(pagesPerDocument).ToList();
        try {
            var outputs = new byte[parts.Count][];
            for (int index = 0; index < parts.Count; index++) outputs[index] = parts[index].ToArray();
            return outputs;
        } finally {
            foreach (MiPdfDocument part in parts) part.Dispose();
        }
    }

    internal static byte[] MergeWithMiPdf(byte[][] sources) {
        var documents = new List<MiPdfDocument>(sources.Length);
        try {
            foreach (byte[] source in sources) documents.Add(MiPdfDocument.Open(source));
            using MiPdfDocument merged = MiPdfDocument.Merge(documents);
            return merged.ToArray();
        } finally {
            foreach (MiPdfDocument document in documents) document.Dispose();
        }
    }

    internal static byte[] SelectWithMiPdf(byte[] source, int[] pageNumbers) {
        using MiPdfDocument input = MiPdfDocument.Open(source);
        using MiPdfDocument output = input.ExtractPages(pageNumbers);
        return output.ToArray();
    }
}
#endif
