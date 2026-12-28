#pragma warning disable RS0026 // The string overload parses its HTML with the defaults and is otherwise the same.
using OfficeIMO.Core.Internal;
using OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

public static partial class HtmlPdfConverterExtensions {
    /// <summary>Adds HTML to the flow of a PDF document. It takes the width of its place and continues on the next pages.</summary>
    /// <param name="content">Content of the document, a page, a column, a container or an element.</param>
    /// <param name="html">HTML text, a fragment or a whole document.</param>
    /// <param name="options">Options as in <see cref="ToPdf(HtmlConversionDocument, HtmlPdfExportOptions?, CancellationToken)"/>; see the remarks for those that don't apply.</param>
    /// <remarks>
    /// <para>
    /// The page belongs to the PDF document. <c>@page</c> rules, body margins, fixed elements and running page headers of the HTML
    /// don't apply, and these options are ignored: page size, margins, orientation, <c>HonorCssPageRules</c>,
    /// <c>Profile</c>, <c>PageSet</c>, <see cref="HtmlPdfExportOptions.AutoFitWidePrintContent"/>,
    /// <see cref="HtmlPdfExportOptions.PrintLayoutWidthCssPixels"/>, <see cref="HtmlPdfExportOptions.CheckAccessibility"/> and the
    /// output options for files and size. Media queries see the width of the place.
    /// </para>
    /// <para>
    /// From <see cref="HtmlPdfExportOptions.PdfOptions"/> only the resource policy and the text fallbacks are used. The resource policy of the PDF document
    /// doesn't apply to the HTML. Tags, text shaping and
    /// fonts registered by name come from the PDF document. Headings join the outline when the document creates one from its headings.
    /// </para>
    /// <para>
    /// <c>OnReport</c> gets what the HTML cannot keep at the full width of the page. The report of each save has what it could not keep in
    /// its place, such as a box wider than its column. With
    /// <c>LossPolicy</c> set to <c>Fail</c> this method throws
    /// <see cref="HtmlConversionException"/> after it called <c>OnReport</c>, and a loss in the actual place counts for the loss policy of the save.
    /// </para>
    /// <para>
    /// Form fields keep their names. A name that the document uses already gets a number, for example <c>customer-2</c>.
    /// </para>
    /// </remarks>
    public static PdfContentBuilder Html(this PdfContentBuilder content, string html, HtmlPdfExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(html);
        return content.Html(HtmlConversionDocument.Parse(html), options);
    }

    /// <summary>Adds parsed HTML to the flow of a PDF document. It takes the width of its place and continues on the next pages.</summary>
    /// <param name="content">Content of the document, a page, a column, a container or an element.</param>
    /// <param name="html">Parsed HTML, for example with a base address for relative links and images.</param>
    /// <param name="options">Options as in <see cref="Html(PdfContentBuilder, string, HtmlPdfExportOptions?)"/>.</param>
    public static PdfContentBuilder Html(this PdfContentBuilder content, HtmlConversionDocument html, HtmlPdfExportOptions? options = null) {
        ArgumentNullException.ThrowIfNull(content);
        ArgumentNullException.ThrowIfNull(html);
        HtmlPdfPagedFlow flow = OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            var placed = new HtmlPdfPagedFlow(html, options, content.CompositionOptions, content.NextPagedFlowNumber());
            report = PdfConversionEvidence.CreateReport("Html", placed.Report.Warnings, elapsed: timer.Elapsed);
            return placed;
        });
        return content.PagedFlow(flow);
    }
}
