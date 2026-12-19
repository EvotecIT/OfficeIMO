namespace OfficeIMO.Core.Internal;

/// <summary>Tells limits on interpreting or rendering content apart from limits on reading a file.</summary>
internal static class OfficeContentLimit {
    /// <summary>
    /// Whether the failure is a limit on rendering, HTML, CSS, RTF, TOML, YAML or report content. The exception derives from
    /// <see cref="IOException"/>, but these are not I/O failures, so commands and error codes report them separately.
    /// </summary>
    public static bool Is(Exception? exception) => exception is OfficeLimitExceededException {
        Owner: OfficeLimitOwners.ImageExport or OfficeLimitOwners.ImageExportBatch or OfficeLimitOwners.ScanProcessing
            or OfficeLimitOwners.CssMath or OfficeLimitOwners.CssSelector or OfficeLimitOwners.CssSyntax or OfficeLimitOwners.CssTokens
            or OfficeLimitOwners.Html or OfficeLimitOwners.HtmlParser or OfficeLimitOwners.HtmlRenderArchive or OfficeLimitOwners.HtmlRtf
            or OfficeLimitOwners.HtmlWord or OfficeLimitOwners.RtfRead or OfficeLimitOwners.RtfWrite
            or OfficeLimitOwners.Toml or OfficeLimitOwners.Yaml or "reporting"
    };
}
