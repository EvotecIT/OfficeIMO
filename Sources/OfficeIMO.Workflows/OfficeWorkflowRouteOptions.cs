using OfficeIMO.Chm;
using OfficeIMO.DjVu.Pdf;
using OfficeIMO.Html.Pdf;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Pdf;
using OfficeIMO.Publisher;
using OfficeIMO.Rtf.Pdf;
using OfficeIMO.Visio.Pdf;
using OfficeIMO.Xps;

namespace OfficeIMO.Workflows;

/// <summary>Options for the additional format routes registered by <see cref="OfficeWorkflow.RegisterConversions"/>.</summary>
public sealed partial class OfficeWorkflowRouteOptions : IOfficeConversionRouteOptions {
    /// <summary>Target generation for strict Project XML to MPP conversion. Defaults to MPP14. Accepts Mpp8, Mpp9, Mpp12 or Mpp14.</summary>
    public OfficeIMO.Project.ProjectFileFormat? ProjectFormat { get; set; }

    /// <summary>Three-letter currency code for Project XML export when the source provides only a symbol.</summary>
    public string? ProjectCurrencyCode { get; set; }
    /// <summary>RTF projection and PDF settings.</summary>
    public RtfPdfExportOptions? Rtf { get; set; }
    /// <summary>OpenDocument drawing projection and PDF settings.</summary>
    public OdgPdfExportOptions? Draw { get; set; }
    /// <summary>Visio drawing projection and PDF settings.</summary>
    public VisioPdfExportOptions? Visio { get; set; }
    /// <summary>Publisher decoding limits.</summary>
    public PublisherLoadOptions? PublisherRead { get; set; }
    /// <summary>Publisher PDF output settings.</summary>
    public PdfCreateOptions? PublisherPdf { get; set; }
    /// <summary>XPS reading and PDF settings.</summary>
    public XpsPdfExportOptions? Xps { get; set; }
    /// <summary>DjVu page and PDF settings.</summary>
    public DjVuPdfExportOptions? DjVu { get; set; }
    /// <summary>CHM topic selection and aggregate conversion limits.</summary>
    public ChmConversionOptions? Chm { get; set; }
    /// <summary>HTML rendering settings for CHM topics.</summary>
    public HtmlPdfExportOptions? ChmHtml { get; set; }

    internal OfficeWorkflowRenderingOptions Capture(OfficeLossPolicy lossPolicy) => new OfficeWorkflowRenderingOptions {
        Rtf = Rtf, Draw = Draw, Visio = Visio, PublisherRead = PublisherRead, PublisherPdf = PublisherPdf,
        Xps = Xps, DjVu = DjVu, Chm = Chm, Html = ChmHtml, LossPolicy = lossPolicy
    }.Clone();

    /// <inheritdoc />
    public IOfficeConversionRouteOptions Snapshot() {
        var copy = (OfficeWorkflowRouteOptions)Clone();
        copy.EpubManuscript = EpubManuscript?.Snapshot();
        copy.WebArticleEpub = WebArticleEpub?.Snapshot();
        copy.MarkdownPowerPoint = MarkdownPowerPoint == null ? null : MarkdownPowerPointExportOptions.CreateEffective(MarkdownPowerPoint);
        return copy;
    }

    /// <inheritdoc />
    public IOfficeConversionRouteOptions Clone() {
        OfficeWorkflowRenderingOptions copy = Capture(OfficeLossPolicy.Report);
        return CopyPairSettingsTo(new OfficeWorkflowRouteOptions { ProjectFormat = ProjectFormat, ProjectCurrencyCode = ProjectCurrencyCode, Rtf = copy.Rtf, Draw = copy.Draw, Visio = copy.Visio,
            PublisherRead = copy.PublisherRead, PublisherPdf = copy.PublisherPdf, Xps = copy.Xps,
            DjVu = copy.DjVu, Chm = copy.Chm, ChmHtml = copy.Html });
    }
}
