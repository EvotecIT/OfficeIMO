using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Html {
        [Fact]
        public void HtmlToWord_MaxHtmlNodes_StopsConversionWithStructuredException() {
            var options = new HtmlWordExportOptions { Limits = { MaxHtmlNodes = 1 } };

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse("<p>One</p><p>Two</p>").ToWord(options));

            Assert.Equal("HtmlNodeLimitExceeded", exception.Code);
            Assert.Equal("MaxHtmlNodes", exception.LimitSource);
            Assert.Equal(1, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_MaxHtmlDepth_StopsConversionWithStructuredException() {
            var options = new HtmlWordExportOptions { Limits = { MaxHtmlDepth = 2 } };

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse("<div><div><p>Deep</p></div></div>").ToWord(options));

            Assert.Equal("HtmlDepthLimitExceeded", exception.Code);
            Assert.Equal("MaxHtmlDepth", exception.LimitSource);
            Assert.Equal(2, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_MaxCssBytes_StopsConversionBeforeParsingStylesheet() {
            var options = new HtmlWordExportOptions { Limits = { MaxCssBytes = 8 } };
            string html = "<style>.a { color: red; }</style><p class=\"a\">Text</p>";

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options));

            Assert.Equal("css-size-limit-exceeded", exception.Code);
            Assert.Equal(8, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_MaxTableCells_StopsConversionBeforeAllocatingTable() {
            var options = new HtmlWordExportOptions { MaxTableCells = 3 };
            string html = "<table><tr><td>A</td><td>B</td></tr><tr><td>C</td><td>D</td></tr></table>";

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options));

            Assert.Equal("table-size-limit-exceeded", exception.Code);
            Assert.Equal("MaxTableCells", exception.LimitSource);
            Assert.Equal(3, exception.Limit);
            Assert.Equal(4, exception.Actual);
        }

        [Fact]
        public void HtmlToWord_MaxTableCells_StopsConversionWhileExpandingLargeSpans() {
            var options = new HtmlWordExportOptions { MaxTableCells = 10 };
            string html = "<table><tr><td colspan=\"1000000\">Wide</td></tr></table>";

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options));

            Assert.Equal("table-size-limit-exceeded", exception.Code);
            Assert.Equal("MaxTableCells", exception.LimitSource);
            Assert.Equal(10, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_DefaultMaxTableCells_StopsHostileColumnSpan() {
            var options = new HtmlWordExportOptions();
            string html = "<table><tr><td colspan=\"50001\">Wide</td></tr></table>";

            var exception = Assert.Throws<HtmlConversionLimitException>(() => OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options));

            Assert.Equal("table-size-limit-exceeded", exception.Code);
            Assert.Equal("MaxTableCells", exception.LimitSource);
            Assert.Equal(50000, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_DefaultMaxTableCells_StopsSaturatedColumnSpanAfterEarlierCell() {
            var options = new HtmlWordExportOptions();
            string html = "<table><tr><td>First</td><td colspan=\"999999999999\">Wide</td></tr></table>";

            var exception = Assert.Throws<HtmlConversionLimitException>(() =>
                OfficeIMO.Html.HtmlConversionDocument.Parse(html).ToWord(options));

            Assert.Equal("table-size-limit-exceeded", exception.Code);
            Assert.Equal("MaxTableCells", exception.LimitSource);
            Assert.Equal(50000, exception.Limit);
            Assert.True(exception.Actual > exception.Limit);
        }

        [Fact]
        public void HtmlToWord_ColumnGroupSpan_DoesNotExpandBeyondResolvedColumns() {
            var options = new HtmlWordExportOptions();
            string html = "<table><colgroup><col span=\"1000000\" style=\"width:10px\"></colgroup><tr><td>Cell</td></tr></table>";

            HtmlToWordResult conversion = OfficeIMO.Html.HtmlConversionDocument.Parse(html).ConvertToWordWithEvidence(options);
            using var document = conversion.Value;

            Assert.Single(document.Tables);
            Assert.Empty(conversion.Report.Diagnostics);
        }
    }
}
