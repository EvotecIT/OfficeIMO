using OfficeIMO.Drawing;

namespace OfficeIMO.Word {
    /// <summary>
    /// Options controlling dependency-free Word document image export. <see cref="OfficeImageExportOptions.PageSelector"/>
    /// selects pages by position in the laid-out document.
    /// </summary>
    [PowerForge.Fluent.Fluent]
    public sealed class WordImageExportOptions : OfficeImageExportOptions {
        private Pdf.WordPdfExportOptions _layoutOptions = new Pdf.WordPdfExportOptions();

        /// <inheritdoc />
        protected override double LogicalUnitsPerInch => 72D;

        /// <summary>
        /// Gets or sets the shared Word page-layout settings used by both PDF and image export. Loss handling and chart
        /// rendering belong to these image options (<see cref="OfficeOutputOptions.LossPolicy"/> and
        /// <see cref="OfficeImageExportOptions.ChartRendering"/>), so validation rejects layout options that set them.
        /// <see cref="OfficeImageExportOptions.Fonts"/> and the text shaping settings are laid over the layout's own font
        /// configuration before pagination.
        /// </summary>
        public Pdf.WordPdfExportOptions LayoutOptions {
            get => _layoutOptions;
            set => _layoutOptions = value ?? throw new ArgumentNullException(nameof(value));
        }

        /// <summary>Creates an independent options snapshot.</summary>
        public new WordImageExportOptions Clone() => (WordImageExportOptions)CloneCore();

        /// <inheritdoc />
        protected override OfficeOutputOptions CloneCore() {
            WordImageExportOptions clone = CopyImageExportOptionsTo(new WordImageExportOptions());
            clone.LayoutOptions = LayoutOptions.Clone();
            return clone;
        }

        /// <inheritdoc />
        protected override void ValidateCore() {
            base.ValidateCore();
            if (LayoutOptions.LossPolicy != OfficeLossPolicy.Report) {
                throw new ArgumentException("Image export reads loss handling from LossPolicy; leave LayoutOptions.LossPolicy at Report.",
                    nameof(LayoutOptions));
            }
            if (LayoutOptions.ChartRendering.Fidelity != OfficeChartFidelity.Strict) {
                throw new ArgumentException("Image export reads chart rendering from ChartRendering; leave LayoutOptions.ChartRendering at its default.",
                    nameof(LayoutOptions));
            }
        }

        internal OfficeIMO.Pdf.PdfImageExportOptions ToPdfImageOptions(OfficeImageExportFormat format, OfficePageSelector? selector) {
            OfficeIMO.Pdf.PdfImageExportOptions pdf = CopyImageExportOptionsTo(new OfficeIMO.Pdf.PdfImageExportOptions());
            pdf.Format = format;
            pdf.PageSelector = selector;
            // The Word operation reports progress for the whole export; the inner page engine stays quiet.
            pdf.Progress = null;
            return pdf;
        }
    }
}
