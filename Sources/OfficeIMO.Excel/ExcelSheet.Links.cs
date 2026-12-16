using OfficeIMO.Excel.OpenXml;
using System.Text.RegularExpressions;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Parses an A1 range and returns 1-based bounds (r1, c1, r2, c2).
        /// </summary>
        /// <param name="a1">A1 range without a sheet prefix (e.g., "A2:D20").</param>
        /// <returns>Tuple of (r1, c1, r2, c2) with normalized bounds.</returns>
        /// <exception cref="ArgumentException">Thrown when the input is not a valid A1 range.</exception>
        internal (int r1, int c1, int r2, int c2) GetRangeBounds(string a1) {
            return ExcelA1.ParseRange(a1);
        }
        /// <example>
        /// var bounds = sheet.GetRangeBounds("A2:D20");
        /// // bounds.r1=2, bounds.c1=1, bounds.r2=20, bounds.c2=4
        /// </example>

        /// <summary>
        /// Iterates over row indices inside an A1 range and invokes <paramref name="action"/> for each row.
        /// </summary>
        /// <param name="a1">A1 range without a sheet prefix.</param>
        /// <param name="action">Callback receiving a 1-based row index.</param>
        internal void ForEachRow(string a1, Action<int> action) {
            var (r1, _, r2, _) = ExcelA1.ParseRange(a1);
            for (int r = r1; r <= r2; r++) action(r);
        }
        /// <example>
        /// sheet.ForEachRow("A2:A10", r => sheet.SetInternalLink(r, 1, "'Summary'!A1", "Back"));
        /// </example>

        /// <summary>
        /// Iterates over column indices inside an A1 range and invokes <paramref name="action"/> for each column.
        /// </summary>
        /// <param name="a1">A1 range without a sheet prefix.</param>
        /// <param name="action">Callback receiving a 1-based column index.</param>
        internal void ForEachColumn(string a1, Action<int> action) {
            var (_, c1, _, c2) = ExcelA1.ParseRange(a1);
            for (int c = c1; c <= c2; c++) action(c);
        }
        /// <example>
        /// sheet.ForEachColumn("A1:E1", c => sheet.CellBold(1, c, true));
        /// </example>

        /// <summary>
        /// Turns each non-empty cell of a range into a link to a worksheet or URL built from the cell text.
        /// </summary>
        /// <param name="range">A1 range whose cells are linked.</param>
        /// <param name="target">Where each cell points: <see cref="ExcelLinkTarget.Sheet"/> or <see cref="ExcelLinkTarget.Url"/>.</param>
        /// <param name="display">Maps the cell text to the link text. Without it, sheet links keep the cell text and URL
        /// links show an RFC label (such as "RFC 7208") or the URL host.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        /// <returns>The number of cells linked. Cells whose target maps to blank text are left as they are.</returns>
        /// <example>
        /// // Column A of a summary holds sheet names; link each name to its sheet.
        /// sheet.LinkCells("A2:A51", ExcelLinkTarget.Sheet());
        /// </example>
        public int LinkCells(string range, ExcelLinkTarget target, Func<string, string>? display = null, bool style = true) {
            if (string.IsNullOrWhiteSpace(range)) throw new ArgumentNullException(nameof(range));
            ArgumentNullException.ThrowIfNull(target);
            if (!ExcelA1.TryParseRange(range, out int r1, out int c1, out int r2, out int c2)) {
                throw new ArgumentException($"Range '{range}' is not a valid A1 range.", nameof(range));
            }

            int linked = 0;
            for (int r = r1; r <= r2; r++) {
                for (int c = c1; c <= c2; c++) {
                    if (!TryGetCellText(r, c, out var text) || string.IsNullOrWhiteSpace(text)) continue;
                    if (LinkCell(r, c, text, target, display, style)) linked++;
                }
            }
            return linked;
        }

        private bool LinkCell(int row, int column, string text, ExcelLinkTarget target, Func<string, string>? display, bool style) {
            string destination = (target.Map ?? (cellText => cellText))(text);
            if (string.IsNullOrWhiteSpace(destination)) return false;
            if (target.IsUrl) {
                if (display != null) SetHyperlink(row, column, destination, display(text), style);
                else SetHyperlinkSmart(row, column, destination, null, style);
            } else {
                string location = ResolveInternalSheetLinkLocation(destination, target.TargetCell);
                SetInternalLink(row, column, location, display?.Invoke(text) ?? text, style);
            }
            return true;
        }

        /// <summary>
        /// Creates an external hyperlink using a smart display strategy: prefer <paramref name="title"/>,
        /// then an RFC label (e.g., "RFC 7208") when detected, otherwise the URL host.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="title">Optional preferred display text.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetHyperlinkSmart(int row, int column, string url, string? title = null, bool style = true) {
            string display = !string.IsNullOrWhiteSpace(title) ? title! : GuessLinkDisplay(url);
            SetHyperlink(row, column, url, display, style);
        }
        /// <example>
        /// sheet.SetHyperlinkSmart(5, 1, "https://datatracker.ietf.org/doc/html/rfc7208"); // displays "RFC 7208"
        /// sheet.SetHyperlinkSmart(6, 1, "https://example.org/path", title: "Spec");    // displays "Spec"
        /// </example>

        /// <summary>
        /// Creates an external hyperlink showing only the host (e.g., example.org) as display text.
        /// </summary>
        /// <param name="row">1-based row index.</param>
        /// <param name="column">1-based column index.</param>
        /// <param name="url">Target URL.</param>
        /// <param name="style">When true, applies hyperlink styling (blue + underline).</param>
        internal void SetHyperlinkHost(int row, int column, string url, bool style = true) {
            string display = TryGetHost(url, out var host) ? host! : url;
            SetHyperlink(row, column, url, display, style);
        }
        /// <example>
        /// sheet.SetHyperlinkHost(7, 1, "https://learn.microsoft.com/office/open-xml/"); // displays "learn.microsoft.com"
        /// </example>

        private static string GuessLinkDisplay(string url) {
            // RFC pattern: https://datatracker.ietf.org/doc/html/rfc7208
            var r = Regex.Match(url ?? string.Empty, @"rfc(\d{3,5})", RegexOptions.IgnoreCase);
            if (r.Success) return "RFC " + r.Groups[1].Value;
            if (TryGetHost(url, out var host)) return host!;
            return url ?? string.Empty;
        }

        private static bool TryGetHost(string? url, out string? host) {
            host = null;
            if (string.IsNullOrWhiteSpace(url)) return false;
            if (Uri.TryCreate(url, UriKind.Absolute, out var uri)) {
                host = uri.Host;
                return !string.IsNullOrEmpty(host);
            }
            return false;
        }

        private string ResolveInternalSheetLinkLocation(string requestedSheetName, string targetA1) {
            return SheetNameLookup.BuildInternalLocation(_excelDocument.Sheets, requestedSheetName, targetA1);
        }

        /// <summary>
        /// Turns each non-empty cell under a header into a link to a worksheet or URL built from the cell text.
        /// </summary>
        /// <param name="header">Header text of the column to link (case-insensitive).</param>
        /// <param name="target">Where each cell points: <see cref="ExcelLinkTarget.Sheet"/> or <see cref="ExcelLinkTarget.Url"/>.</param>
        /// <param name="options">Optional range or table scope, row bounds, display text and styling.</param>
        /// <returns>The linked column and count, the skipped cells, or why nothing was linked.</returns>
        /// <example>
        /// sheet.LinkByHeader("Domain", ExcelLinkTarget.Sheet());
        /// sheet.LinkByHeader("RFC", ExcelLinkTarget.Url(rfc => $"https://datatracker.ietf.org/doc/html/{rfc}"),
        ///     new ExcelLinkByHeaderOptions { Table = "Summary" });
        /// </example>
        public ExcelLinkByHeaderResult LinkByHeader(string header, ExcelLinkTarget target, ExcelLinkByHeaderOptions? options = null) {
            if (string.IsNullOrWhiteSpace(header)) throw new ArgumentNullException(nameof(header));
            ArgumentNullException.ThrowIfNull(target);
            var opts = options ?? new ExcelLinkByHeaderOptions();
            if (!string.IsNullOrWhiteSpace(opts.Range) && !string.IsNullOrWhiteSpace(opts.Table)) {
                throw new ArgumentException("Set either Range or Table, not both.", nameof(options));
            }

            int column;
            int firstRow;
            int lastRow;
            if (!string.IsNullOrWhiteSpace(opts.Table)) {
                string tableName = opts.Table!;
                OfficeXmlNode table = default;
                foreach (ExcelPartRef part in ExcelPartRef.WorksheetForMetadata(this).PartsOfKind(ExcelPartKind.Table)) {
                    OfficeXmlNode candidate = part.Root;
                    if (string.Equals(candidate.Attribute("name"), tableName, StringComparison.OrdinalIgnoreCase)) {
                        table = candidate;
                        break;
                    }
                }
                if (table.IsNone || !ExcelA1.TryParseRange(table.Attribute("ref") ?? string.Empty, out int r1, out int c1, out int r2, out _)) {
                    return ExcelLinkByHeaderResult.Failed($"Table '{tableName}' was not found on sheet '{Name}'.");
                }

                int offset = 0;
                bool found = false;
                foreach (OfficeXmlNode definition in TableColumnsOf(table)) {
                    if (string.Equals(Utilities.ExcelSanitizer.DecodeXString(definition.Attribute("name") ?? string.Empty), header, StringComparison.OrdinalIgnoreCase)) {
                        found = true;
                        break;
                    }
                    offset++;
                }
                if (!found) return ExcelLinkByHeaderResult.Failed($"Header '{header}' was not found in table '{tableName}'.");
                column = c1 + offset;
                firstRow = r1 + (int)(ReadLayoutUInt32(table, "headerRowCount") ?? 1U);
                lastRow = r2 - (ReadLayoutBoolean(table, "totalsRowShown") ? 1 : 0);
            } else if (!string.IsNullOrWhiteSpace(opts.Range)) {
                if (!ExcelA1.TryParseRange(opts.Range!, out int r1, out int c1, out int r2, out int c2)) {
                    throw new ArgumentException($"Range '{opts.Range}' is not a valid A1 range.", nameof(options));
                }

                column = -1;
                for (int c = c1; c <= c2; c++) {
                    if (TryGetCellText(r1, c, out var text) && !string.IsNullOrWhiteSpace(text) && string.Equals(text, header, StringComparison.OrdinalIgnoreCase)) {
                        column = c;
                        break;
                    }
                }

                if (column < 0) return ExcelLinkByHeaderResult.Failed($"Header '{header}' was not found in range '{opts.Range}'.");
                firstRow = r1 + 1;
                lastRow = r2;
            } else {
                if (!TryGetColumnIndexByHeader(header, out column)) {
                    return ExcelLinkByHeaderResult.Failed($"Header '{header}' was not found on sheet '{Name}'.");
                }

                firstRow = opts.FirstRow;
                if (opts.LastRow is int requestedLastRow && requestedLastRow > 0) {
                    lastRow = requestedLastRow;
                } else {
                    var (usedFirstRow, _, usedLastRow, _) = ExcelA1.ParseRange(GetUsedRangeA1());
                    lastRow = usedLastRow;
                    if (firstRow < usedFirstRow) firstRow = usedFirstRow + 1;
                }
            }

            int linked = 0;
            List<string>? skipped = null;
            for (int row = firstRow; row <= lastRow; row++) {
                if (!TryGetCellText(row, column, out var text) || string.IsNullOrWhiteSpace(text)) continue;
                if (LinkCell(row, column, text, target, opts.Display, opts.Styled)) linked++;
                else (skipped ??= new List<string>()).Add(ExcelA1.CellReference(row, column));
            }

            return new ExcelLinkByHeaderResult(null, column, linked, (IReadOnlyList<string>?)skipped ?? Array.Empty<string>());
        }
    }
}
