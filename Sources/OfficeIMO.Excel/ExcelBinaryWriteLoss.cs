using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;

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
        private readonly bool _probe;
        private readonly List<Finding> _findings = new();
        private readonly Dictionary<(string Code, string? Sheet), Finding> _omitted = new();

        private ExcelBinaryWriteLoss(ExcelDocument document, ExcelSaveOptions? options, string format, string extension, bool probe = false) {
            _document = document;
            _probe = probe;
            _options = options;
            _format = format;
            _extension = extension;
            if (!probe) document._binaryWriteLeftContentOut = false;
            _outer = _current;
            _current = this;
        }

        /// <summary>The save collecting loss on this thread, or null when the writer only probes what it can encode.</summary>
        internal static ExcelBinaryWriteLoss? Current => _current;

        /// <summary>
        /// The RGB value of a color in the workbook being saved, with its tint. Outside a save, theme colors are those of Office.
        /// </summary>
        internal static string? ResolveColor(OfficeXmlNode color) => _markupColorScheme is { } scheme
            ? Utilities.ExcelThemeColorResolver.Resolve(color, () => scheme, default)
            : _current is { } save ? Utilities.ExcelThemeColorResolver.Resolve(color, save.ColorScheme, save.Palette())
            : Utilities.ExcelThemeColorResolver.Resolve(color, static () => default, default);

        /// <summary>Runs <paramref name="write"/> for a generated stylesheet that belongs to no open workbook, with the colors of a theme or those of Office.</summary>
        internal static T WithTheme<T>(string? themeXml, Func<T> write) {
            OfficeXmlNode? outer = _markupColorScheme;
            _markupColorScheme = default(OfficeXmlNode);
            if (themeXml != null) {
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(themeXml);
                OfficeXmlTree theme = OfficeXmlTree.Parse(bytes, bytes.Length, new OfficeXmlNamespaces.Table());
                _markupColorScheme = Utilities.ExcelThemeColorResolver.FindColorScheme(new OfficeXmlNode(theme, theme.Root));
            }
            try { return write(); } finally { _markupColorScheme = outer; }
        }

        [ThreadStatic] private static OfficeXmlNode? _markupColorScheme;
        private OfficeXmlNode? _colorScheme, _palette;

        private OfficeXmlNode ColorScheme() => _colorScheme ??= Utilities.ExcelThemeColorResolver.FindColorScheme(ExcelPartRef.Workbook(_document).Theme.Root);

        private OfficeXmlNode Palette() => _palette ??= ExcelStylesheet.StyleCollection(
            ExcelStylesheet.StyleCollection(ExcelDocument.ReadWorkbookStyles(ExcelPartRef.Workbook(_document)), "colors"), "indexedColors");

        internal static ExcelBinaryWriteLoss BeginXls(ExcelDocument document, ExcelSaveOptions? options) =>
            new ExcelBinaryWriteLoss(document ?? throw new ArgumentNullException(nameof(document)), options, XlsFormat, ".xls");

        internal static ExcelBinaryWriteLoss BeginXlsb(ExcelDocument document, ExcelSaveOptions? options) =>
            new ExcelBinaryWriteLoss(document ?? throw new ArgumentNullException(nameof(document)), options, XlsbFormat, ".xlsb");

        /// <summary>
        /// Collects what a native write of <paramref name="document"/> would leave out without saving anything: a conversion
        /// uses it to decide whether the editable binary output is possible before it writes.
        /// </summary>
        internal static ExcelBinaryWriteLoss BeginProbe(ExcelDocument document, bool xlsb) =>
            new ExcelBinaryWriteLoss(document ?? throw new ArgumentNullException(nameof(document)), null,
                xlsb ? XlsbFormat : XlsFormat, xlsb ? ".xlsb" : ".xls", probe: true);

        internal bool HasFindings => _findings.Count != 0;

        /// <summary>One diagnostic per kind of loss and worksheet; cell-level loss lists every cell it affects.</summary>
        internal IReadOnlyList<OfficeDiagnostic> Findings => _findings.Select(finding => finding.ToDiagnostic(_format)).ToArray();

        internal bool Omits(string code, ExcelSheet? sheet) => _omitted.ContainsKey((code, sheet?.Name));

        /// <param name="code">Stable code of the kind of content left out.</param>
        /// <param name="sheet">The worksheet it belongs to, or null for workbook content.</param>
        /// <param name="message">What can't be written, in a sentence. Distinct sentences for the same kind and worksheet, such as
        /// one per workbook property, are all kept, except those that name <paramref name="cell"/>: the first is the example.</param>
        /// <param name="cell">The cell or range left out, such as B2, for cell-level loss.</param>
        internal void Omit(string code, ExcelSheet? sheet, string message, string? cell = null) {
            if (!_omitted.TryGetValue((code, sheet?.Name), out Finding? finding)) {
                finding = new Finding(code, sheet?.Name);
                finding.AddMessage(message);
                _omitted.Add((code, sheet?.Name), finding);
                _findings.Add(finding);
            } else if (cell == null || !NamesCell(sheet == null ? message : message.Replace("'" + sheet.Name + "'", string.Empty), cell)) {
                // A sentence that names its cell stays the only example; otherwise the report would repeat it for every cell.
                // The name of the sheet doesn't count, because it can look like a cell.
                finding.AddMessage(message);
            }
            if (cell != null && finding.Seen.Add(cell)) finding.Cells.Add(cell);
        }

        /// <summary>Whether the sentence has the cell as a reference of its own, not as a part of a word such as BIFF8.</summary>
        private static bool NamesCell(string message, string cell) {
            for (int at = message.IndexOf(cell, StringComparison.OrdinalIgnoreCase); at >= 0; at = message.IndexOf(cell, at + 1, StringComparison.OrdinalIgnoreCase)) {
                int end = at + cell.Length;
                if ((at == 0 || !char.IsLetterOrDigit(message[at - 1])) && (end == message.Length || !char.IsLetterOrDigit(message[end]))) return true;
            }
            return false;
        }

        /// <summary>
        /// Records content the target format holds only in a simpler form, such as a table that becomes plain cells. The
        /// content is written, so <see cref="Omits"/> doesn't count it.
        /// </summary>
        internal void Approximate(string code, ExcelSheet? sheet, string message) {
            Finding? finding = _findings.Find(item => item.Approximated && item.Code == code && item.Sheet == sheet?.Name);
            if (finding == null) _findings.Add(finding = new Finding(code, sheet?.Name, approximated: true));
            finding.AddMessage(message);
        }

        private sealed class Finding {
            internal Finding(string code, string? sheet, bool approximated = false) {
                Code = code;
                Sheet = sheet;
                Approximated = approximated;
            }

            internal bool Approximated { get; }

            internal string Code { get; }
            internal string? Sheet { get; }
            internal string Message => string.Join(" ", _messages);
            private readonly List<string> _messages = new();

            internal void AddMessage(string message) {
                if (!_messages.Contains(message, StringComparer.Ordinal)) _messages.Add(message);
            }
            internal List<string> Cells { get; } = new();
            internal HashSet<string> Seen { get; } = new(StringComparer.OrdinalIgnoreCase);

            internal OfficeDiagnostic ToDiagnostic(string format) {
                string message = Message;
                Dictionary<string, string>? details = null;
                if (Cells.Count != 0) {
                    string cells = string.Join(", ", Cells);
                    message += Cells.Count == 1 ? $" Cell left out: {cells}." : $" {Cells.Count} cells left out: {cells}.";
                    details = new Dictionary<string, string>(StringComparer.Ordinal) { ["cells"] = cells };
                }
                return new OfficeDiagnostic(Code, OfficeDiagnosticSeverity.Warning, message,
                    Sheet == null ? null : "sheet:" + Sheet, format,
                    Approximated ? OfficeConversionLossKind.Approximation : OfficeConversionLossKind.Omission, details);
            }
        }

        /// <summary>Refuses the save under the default policy when anything was left out; otherwise reports what was.</summary>
        internal void Complete() {
            if (!_probe) _document.AcceptBinaryWriteLoss(Findings, _options, _extension);
        }

        public void Dispose() => _current = _outer;
    }

    public partial class ExcelDocument {
        /// <summary>
        /// Whether the last native binary save left content out. That save's bytes then don't match the workbook, so the
        /// document keeps its earlier baseline and the omitted edits stay pending for the next save.
        /// </summary>
        internal bool _binaryWriteLeftContentOut;

        /// <summary>
        /// Refuses a native binary save that left content out, listing all of it, unless the options accept the loss; then the
        /// save reports it. Nothing has reached the destination when this runs.
        /// </summary>
        internal void AcceptBinaryWriteLoss(IReadOnlyList<OfficeDiagnostic> loss, ExcelSaveOptions? options, string extension) {
            if (loss.Count == 0) return;
            _binaryWriteLeftContentOut = true;
            using SaveReportScope saving = BeginSaveReport(CancellationToken.None);
            saving.Report.Add(loss);
            if (options?.LossPolicy == OfficeLossPolicy.Report) return;
            string details = string.Join(" ", loss.Take(8).Select(static finding => finding.Message));
            string more = loss.Count > 8 ? $" The report lists {loss.Count - 8} more." : string.Empty;
            throw saving.Report.Refused($"Saving is blocked because the workbook has content an {extension} file can't hold. "
                + details + more + " Save as .xlsx, or set ExcelSaveOptions.LossPolicy to Report to "
                + (loss.Any(static finding => finding.LossKind == OfficeConversionLossKind.Approximation)
                    ? "simplify that content or leave it out." : "leave that content out."));
        }
    }
}
