using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests {
    /// <summary>
    /// Contains tests for removing specific headers and footers.
    /// </summary>
    public partial class Word {
        [Fact]
        public void Test_Remove_Default_HeaderFooter() {
            string filePath = Path.Combine(_directoryWithFiles, "RemoveDefaultHeaderFooter.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;

                RequireHeader(document, HeaderFooterValues.Default).AddParagraph().Text("Default Header");
                RequireFooter(document, HeaderFooterValues.Default).AddParagraph().Text("Default Footer");
                RequireHeader(document, HeaderFooterValues.Even).AddParagraph().Text("Even Header");
                RequireFooter(document, HeaderFooterValues.Even).AddParagraph().Text("Even Footer");
                RequireHeader(document, HeaderFooterValues.First).AddParagraph().Text("First Header");
                RequireFooter(document, HeaderFooterValues.First).AddParagraph().Text("First Footer");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.Default);
                WordFooter.RemoveFooters(document, OfficeHeaderFooterKind.Default);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Null(document.PageSetup.GetHeader(OfficeHeaderFooterKind.Default));
                Assert.Null(document.PageSetup.GetFooter(OfficeHeaderFooterKind.Default));
                RequireHeader(document, HeaderFooterValues.First);
                RequireFooter(document, HeaderFooterValues.First);
                RequireHeader(document, HeaderFooterValues.Even);
                RequireFooter(document, HeaderFooterValues.Even);
            }
        }

        [Fact]
        public void Test_Remove_Even_HeaderFooter() {
            string filePath = Path.Combine(_directoryWithFiles, "RemoveEvenHeaderFooter.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;

                RequireHeader(document, HeaderFooterValues.Default).AddParagraph().Text("Default Header");
                RequireFooter(document, HeaderFooterValues.Default).AddParagraph().Text("Default Footer");
                RequireHeader(document, HeaderFooterValues.Even).AddParagraph().Text("Even Header");
                RequireFooter(document, HeaderFooterValues.Even).AddParagraph().Text("Even Footer");
                RequireHeader(document, HeaderFooterValues.First).AddParagraph().Text("First Header");
                RequireFooter(document, HeaderFooterValues.First).AddParagraph().Text("First Footer");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.Even);
                WordFooter.RemoveFooters(document, OfficeHeaderFooterKind.Even);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Null(document.PageSetup.GetHeader(OfficeHeaderFooterKind.Even));
                Assert.Null(document.PageSetup.GetFooter(OfficeHeaderFooterKind.Even));
                RequireHeader(document, HeaderFooterValues.First);
                RequireFooter(document, HeaderFooterValues.First);
                RequireHeader(document, HeaderFooterValues.Default);
                RequireFooter(document, HeaderFooterValues.Default);
            }
        }

        [Fact]
        public void Test_Remove_First_HeaderFooter() {
            string filePath = Path.Combine(_directoryWithFiles, "RemoveFirstHeaderFooter.docx");
            using (WordDocument document = WordDocument.Create(filePath)) {
                _ = document.PageSetup.Header;

                RequireHeader(document, HeaderFooterValues.Default).AddParagraph().Text("Default Header");
                RequireFooter(document, HeaderFooterValues.Default).AddParagraph().Text("Default Footer");
                RequireHeader(document, HeaderFooterValues.Even).AddParagraph().Text("Even Header");
                RequireFooter(document, HeaderFooterValues.Even).AddParagraph().Text("Even Footer");
                RequireHeader(document, HeaderFooterValues.First).AddParagraph().Text("First Header");
                RequireFooter(document, HeaderFooterValues.First).AddParagraph().Text("First Footer");

                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                WordHeader.RemoveHeaders(document, OfficeHeaderFooterKind.First);
                WordFooter.RemoveFooters(document, OfficeHeaderFooterKind.First);
                document.Save();
            }

            using (WordDocument document = WordDocument.Load(filePath)) {
                Assert.Null(document.PageSetup.GetHeader(OfficeHeaderFooterKind.First));
                Assert.Null(document.PageSetup.GetFooter(OfficeHeaderFooterKind.First));
                RequireHeader(document, HeaderFooterValues.Even);
                RequireFooter(document, HeaderFooterValues.Even);
                RequireHeader(document, HeaderFooterValues.Default);
                RequireFooter(document, HeaderFooterValues.Default);
            }
        }

        private static WordHeader RequireHeader(WordDocument document, HeaderFooterValues type) {
            if (type == HeaderFooterValues.First) {
                document.PageSetup.DifferentFirstPage = true;
            } else if (type == HeaderFooterValues.Even) {
                document.PageSetup.DifferentOddAndEvenPages = true;
            } else if (type != HeaderFooterValues.Default) {
                throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported header type.");
            }

            var headers = document.PageSetup;
            WordHeader? header = type == HeaderFooterValues.Default
                ? headers.GetHeader(OfficeHeaderFooterKind.Default)
                : type == HeaderFooterValues.First
                    ? headers.GetHeader(OfficeHeaderFooterKind.First)
                    : type == HeaderFooterValues.Even
                        ? headers.GetHeader(OfficeHeaderFooterKind.Even)
                        : throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported header type.");

            Assert.NotNull(header);
            return header!;
        }

        private static WordFooter RequireFooter(WordDocument document, HeaderFooterValues type) {
            if (type == HeaderFooterValues.First) {
                document.PageSetup.DifferentFirstPage = true;
            } else if (type == HeaderFooterValues.Even) {
                document.PageSetup.DifferentOddAndEvenPages = true;
            } else if (type != HeaderFooterValues.Default) {
                throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported footer type.");
            }

            var footers = document.PageSetup;
            WordFooter? footer = type == HeaderFooterValues.Default
                ? footers.GetFooter(OfficeHeaderFooterKind.Default)
                : type == HeaderFooterValues.First
                    ? footers.GetFooter(OfficeHeaderFooterKind.First)
                    : type == HeaderFooterValues.Even
                        ? footers.GetFooter(OfficeHeaderFooterKind.Even)
                        : throw new ArgumentOutOfRangeException(nameof(type), type, "Unsupported footer type.");

            Assert.NotNull(footer);
            return footer!;
        }
    }
}
