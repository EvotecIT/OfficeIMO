using System.Collections;
using System.Reflection;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf {
    public partial class RichParagraphWrappingTests {
        public static IEnumerable<object[]> SingleLineRuns() {
            yield return new object[] { new PdfTextRun("Account"), false };
            yield return new object[] { new PdfTextRun("ACC-001-01"), true };
            yield return new object[] { new PdfTextRun("Owner 02 review", bold: true), true };
            yield return new object[] { new PdfTextRun("Open item", underline: true, fontSize: global::OfficeIMO.OfficeLength.Points(14D)), false };
            yield return new object[] { new PdfTextRun("Raised note", baseline: OfficeTextBaseline.Superscript), true };
            // Wraps, so the plain-run path declines and the general wrapper lays it out.
            yield return new object[] { new PdfTextRun("This sentence is far too long to fit on one narrow line of text"), true };
        }

        [Theory]
        [MemberData(nameof(SingleLineRuns))]
        public void WrapRichRuns_PlainSingleLineMatchesGeneralWrapper(PdfTextRun run, bool embedded) {
            var options = new PdfCreateOptions();
            if (embedded) {
                byte[] font = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Typography", "Carlito-Regular.ttf"));
                options.RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("Carlito", font));
            }
            AssertSingleLineMatchesGeneralWrapper(run, options);
        }

        [Fact]
        public void WrapRichRuns_PlainSingleLineMatchesGeneralWrapperWhenSpacingBringsTheLineToZero() {
            // At 12 pt, -8 pt per glyph makes "W O" add up to exactly zero, with both words still positive. The general
            // wrapper then puts no separator before the last word, and the single-line path must do the same.
            var options = new PdfCreateOptions();
            PdfTextRun run = new PdfTextRun("W O W", fontSize: global::OfficeIMO.OfficeLength.Points(12D))
                .WithCharacterSpacing(global::OfficeIMO.OfficeLength.Points(-8D));
            IList segments = GeneralSegments(run, options);
            Assert.Equal(3, segments.Count);
            Assert.Equal(0D, Measured(segments[0]!) + Leading(segments[1]!) + Measured(segments[1]!));
            Assert.Equal(0D, Leading(segments[2]!));

            AssertSingleLineMatchesGeneralWrapper(run, options);
        }

        private static IList GeneralSegments(PdfTextRun run, PdfCreateOptions options) {
            object general = InvokePrivateFontMethod<object>("WrapRichRunsGeneral", WrapArguments(run, options));
            var lines = (IList)general.GetType().GetField("Item1")!.GetValue(general)!;
            Assert.Single(lines);
            return (IList)lines[0]!;
        }

        private static double Measured(object segment) => (double)segment.GetType().GetProperty("MeasuredWidth")!.GetValue(segment)!;

        private static double Leading(object segment) => (double)segment.GetType().GetProperty("LeadingAdvance")!.GetValue(segment)!;

        private static object[] WrapArguments(PdfTextRun run, PdfCreateOptions options) =>
            new object[] { new[] { run }, 120D, 9D, PdfStandardFont.Helvetica, 11.25D, null!, null!, 36D, options };

        private static void AssertSingleLineMatchesGeneralWrapper(PdfTextRun run, PdfCreateOptions options) {
            object[] arguments = WrapArguments(run, options);
            object single = InvokePrivateFontMethod<object>("WrapRichRunsCoreWithFirstLineOrigin", arguments);
            object general = InvokePrivateFontMethod<object>("WrapRichRunsGeneral", arguments);

            var expectedLines = (IList)general.GetType().GetField("Item1")!.GetValue(general)!;
            var actualLines = (IList)single.GetType().GetField("Item1")!.GetValue(single)!;
            Assert.Equal(expectedLines.Count, actualLines.Count);
            for (int line = 0; line < expectedLines.Count; line++) {
                AssertSameProperties(expectedLines[line]!, actualLines[line]!);
                var expectedSegments = (IList)expectedLines[line]!;
                var actualSegments = (IList)actualLines[line]!;
                for (int segment = 0; segment < expectedSegments.Count; segment++) {
                    AssertSameProperties(expectedSegments[segment]!, actualSegments[segment]!);
                }
            }
            Assert.Equal((List<double>)general.GetType().GetField("Item2")!.GetValue(general)!,
                (List<double>)single.GetType().GetField("Item2")!.GetValue(single)!);
        }

        private static void AssertSameProperties(object expected, object actual) {
            Assert.Equal(expected.GetType(), actual.GetType());
            foreach (PropertyInfo property in expected.GetType().GetProperties(BindingFlags.Instance | BindingFlags.Public | BindingFlags.NonPublic)) {
                if (property.GetIndexParameters().Length > 0 || property.Name == "Capacity") continue;
                object? expectedValue = property.GetValue(expected);
                object? actualValue = property.GetValue(actual);
                Assert.True(Equals(expectedValue, actualValue), $"{expected.GetType().Name}.{property.Name}: expected {expectedValue}, actual {actualValue}");
            }
        }
    }
}
