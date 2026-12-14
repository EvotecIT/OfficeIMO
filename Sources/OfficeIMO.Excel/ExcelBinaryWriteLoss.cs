namespace OfficeIMO.Excel {
    /// <summary>
    /// The loss of one native binary save (.xls or .xlsb), active on the writing thread until disposed. Every site that meets
    /// content the target format can't hold leaves it out and records it here, so a refusal lists all of it.
    /// <see cref="Complete"/> then refuses the save under the default policy, or adds each kind of loss once per worksheet to
    /// the save report. Nothing has reached the destination when <see cref="Complete"/> runs.
    /// </summary>
    internal sealed class ExcelBinaryWriteLoss : IDisposable {
        internal const string XlsFormat = "OfficeIMO.Excel.LegacyXls.Writer";
        internal const string XlsbFormat = "OfficeIMO.Excel.Xlsb.Writer";

        [ThreadStatic] private static ExcelBinaryWriteLoss? _current;

        private readonly ExcelDocument _document;
        private readonly ExcelSaveOptions? _options;
        private readonly ExcelBinaryWriteLoss? _outer;
        private readonly string _format;
        private readonly string _extension;
        private readonly List<OfficeDiagnostic> _findings = new();
        private readonly HashSet<(string Code, string? Sheet)> _omitted = new();

        private ExcelBinaryWriteLoss(ExcelDocument document, ExcelSaveOptions? options, string format, string extension) {
            _document = document;
            _options = options;
            _format = format;
            _extension = extension;
            _outer = _current;
            _current = this;
        }

        /// <summary>The save collecting loss on this thread, or null when the writer only probes what it can encode.</summary>
        internal static ExcelBinaryWriteLoss? Current => _current;

        internal static ExcelBinaryWriteLoss BeginXls(ExcelDocument document, ExcelSaveOptions? options) =>
            new ExcelBinaryWriteLoss(document ?? throw new ArgumentNullException(nameof(document)), options, XlsFormat, ".xls");

        internal static ExcelBinaryWriteLoss BeginXlsb(ExcelDocument document, ExcelSaveOptions? options) =>
            new ExcelBinaryWriteLoss(document ?? throw new ArgumentNullException(nameof(document)), options, XlsbFormat, ".xlsb");

        internal bool HasFindings => _findings.Count != 0;

        internal IReadOnlyList<OfficeDiagnostic> Findings => _findings;

        internal bool Omits(string code, ExcelSheet? sheet) => _omitted.Contains((code, sheet?.Name));

        internal void Omit(string code, ExcelSheet? sheet, string message) {
            if (!_omitted.Add((code, sheet?.Name))) return;
            _findings.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message,
                sheet == null ? null : "sheet:" + sheet.Name, _format, OfficeConversionLossKind.Omission));
        }

        /// <summary>Refuses the save under the default policy when anything was left out; otherwise reports what was.</summary>
        internal void Complete() => _document.AcceptBinaryWriteLoss(_findings, _options, _extension);

        public void Dispose() => _current = _outer;
    }

    public partial class ExcelDocument {
        /// <summary>
        /// Refuses a native binary save that left content out, listing all of it, unless the options accept the loss; then the
        /// save reports it. Nothing has reached the destination when this runs.
        /// </summary>
        internal void AcceptBinaryWriteLoss(IReadOnlyList<OfficeDiagnostic> loss, ExcelSaveOptions? options, string extension) {
            if (loss.Count == 0) return;
            using SaveReportScope saving = BeginSaveReport(CancellationToken.None);
            saving.Report.Add(loss);
            if (options?.LossPolicy == OfficeLossPolicy.Report) return;
            string details = string.Join(" ", loss.Take(8).Select(static finding => finding.Message));
            string more = loss.Count > 8 ? $" The report lists {loss.Count - 8} more." : string.Empty;
            throw saving.Report.Refused($"Saving is blocked because the workbook has content an {extension} file can't hold. "
                + details + more + " Save as .xlsx, or set ExcelSaveOptions.LossPolicy to Report to leave that content out.");
        }
    }
}
