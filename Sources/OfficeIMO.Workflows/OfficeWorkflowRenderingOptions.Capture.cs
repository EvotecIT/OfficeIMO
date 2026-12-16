namespace OfficeIMO.Workflows;

internal sealed partial class OfficeWorkflowRenderingOptions {
    internal static OfficeWorkflowRenderingOptions Capture(OfficeConversionOptions options) {
        OfficeConversionOptions source = options.Snapshot();
        OfficeWorkflowRenderingOptions copy = (source.RouteOptions as OfficeWorkflowRouteOptions ?? new()).Capture(OfficeLossPolicy.Report);
        copy.SourcePassword = source.SourcePassword;
        copy.Word = source.WordPdf; copy.Excel = source.ExcelPdf; copy.PowerPoint = source.PowerPointPdf;
        copy.Html = source.HtmlPdf ?? copy.Html; copy.Markdown = source.MarkdownPdf; copy.PlainText = source.PlainTextPdf;
        copy.JupyterPdf = source.JupyterPdf;
        copy.JupyterHtml = source.JupyterHtml;
        copy.JupyterWord = source.JupyterWord;
        copy.JupyterMarkdown = source.JupyterMarkdown;
        copy.LossPolicy = source.LossPolicy;
        copy.CompressPdfOutput = source.CompressPdfOutput;
        copy.LegacyDocLossPolicy = source.WordLoad?.LossPolicy == OfficeLossPolicy.Fail ? OfficeConversionLossPolicy.Block : OfficeConversionLossPolicy.Allow;
        copy.PageRanges = source.PdfLoad?.PageSelector?.ToString();
        copy.WordMode = source.PdfWord?.Mode; copy.PowerPointMode = source.PdfPowerPoint?.Mode;
        copy.RasterDpi = (source.PdfWord?.PageImages.Scale ?? source.PdfPowerPoint?.PageImages.Scale) * 96D;
        copy.WorksheetLayout = source.ExcelPdf?.WorksheetLayout; copy.HtmlProfile = source.PdfHtml?.Profile;
        return copy;
    }
}
