using OfficeIMO.Html;

namespace OfficeIMO.Word.Html {
    /// <summary>Creates the failure of a Word and HTML conversion that reaches one of its limits.</summary>
    internal static class HtmlWordLimit {
        /// <summary>The limit a code stands for, named after its option. <paramref name="source"/>, such as an image name, goes into the detail.</summary>
        internal static OfficeLimitExceededException Exceeded(string code, string message, string source, long? actual, long? limit, string detail) {
            string? option = code switch {
                "word-image-size-limit-exceeded" => nameof(WordHtmlExportOptions.MaxEmbeddedImageBytes),
                "word-image-total-size-limit-exceeded" => nameof(WordHtmlExportOptions.MaxTotalEmbeddedImageBytes),
                "word-html-output-limit-exceeded" => nameof(WordHtmlExportOptions.MaxOutputCharacters),
                "word-element-limit-exceeded" => nameof(WordHtmlExportOptions.MaxDocumentElements),
                "word-equation-depth-limit-exceeded" => nameof(WordHtmlExportOptions.MaxEquationNestingDepth),
                "css-size-limit-exceeded" => nameof(HtmlConversionLimits.MaxCssBytes),
                "css-total-size-limit-exceeded" => nameof(HtmlConversionLimits.MaxTotalCssBytes),
                _ => null
            };
            return new(OfficeLimitOwners.HtmlWord, option ?? source, limit, actual, message, code: code,
                detail: option == null || option == source ? detail : detail + "; Source=" + source);
        }
    }
}
