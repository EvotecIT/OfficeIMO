using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests {
    internal sealed class WordPdfCorpusFactAttribute : FactAttribute {
        public WordPdfCorpusFactAttribute() {
            if (!Directory.Exists(Environment.GetEnvironmentVariable("OFFICEIMO_WORD_PDF_CORPUS"))) {
                Skip = "Set OFFICEIMO_WORD_PDF_CORPUS to a folder of .docx files to convert each one to PDF.";
            }
        }
    }

    public partial class Word {
        /// <summary>
        /// Every document of an external corpus that loads either converts or is refused with a
        /// conversion error; layout, geometry and parsing problems never escape as other exceptions.
        /// </summary>
        [WordPdfCorpusFact]
        public void SaveAsPdf_CorpusDocumentsConvertOrRefuseWithAConversionError() {
            string root = Environment.GetEnvironmentVariable("OFFICEIMO_WORD_PDF_CORPUS")!;
            var unexpected = new List<string>();
            int converted = 0, refused = 0;
            foreach (string path in Directory.EnumerateFiles(root, "*.docx", SearchOption.AllDirectories).OrderBy(path => path, StringComparer.Ordinal)) {
                WordDocument document;
                try {
                    document = WordDocument.Load(path);
                } catch (Exception) {
                    continue;
                }
                using (document) {
                    try {
                        using var output = new MemoryStream();
                        document.SaveAsPdf(output);
                        converted++;
                    } catch (OfficeConversionException) {
                        refused++;
                    } catch (Exception exception) {
                        unexpected.Add(Path.GetFileName(path) + ": " + exception.GetType().Name + ": " + exception.Message);
                    }
                }
            }

            Assert.True(converted + refused > 0, "The corpus folder holds no loadable .docx files.");
            Assert.True(unexpected.Count == 0, string.Join(Environment.NewLine, unexpected));
        }
    }
}
