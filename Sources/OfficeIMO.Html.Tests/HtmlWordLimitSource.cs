using OfficeIMO.Html;
using OfficeIMO.Word.Html;
using Xunit;

namespace OfficeIMO.Tests;

internal static class HtmlWordLimitSource {
    /// <summary>The part of the document that reached the limit, after checking that the limit itself is named after an option.</summary>
    internal static string Of(OfficeLimitExceededException error) {
        Assert.True(typeof(WordHtmlExportOptions).GetProperty(error.LimitName) != null || typeof(HtmlConversionLimits).GetProperty(error.LimitName) != null,
            error.LimitName + " is not an option.");
        const string marker = "; Source=";
        int start = error.Detail!.IndexOf(marker, StringComparison.Ordinal);
        return start < 0 ? error.LimitName : error.Detail.Substring(start + marker.Length);
    }
}
