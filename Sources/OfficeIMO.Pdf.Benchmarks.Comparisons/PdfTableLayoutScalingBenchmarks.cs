using System.Globalization;
using BenchmarkDotNet.Attributes;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Benchmarks.Comparisons;

public enum PdfTableLayoutCellMode {
    Plain,
    ExplicitRich
}

/// <summary>
/// Measures worksheet-like table layout, pagination, and serialization across
/// adjacent and larger row counts. Plain and explicit-rich cells render with
/// equivalent font size and header emphasis so their costs remain comparable.
/// </summary>
[MemoryDiagnoser]
[RankColumn]
public class PdfTableLayoutScalingBenchmarks {
    private const double CellFontSize = 11D;
    private IReadOnlyList<PdfTableCell[]> _rows = null!;
    private PdfTableStyle _style = null!;
    private byte[]? _result;

    [Params(5, 6, 30, 120)]
    public int RecordCount { get; set; }

    [Params(PdfTableLayoutCellMode.Plain, PdfTableLayoutCellMode.ExplicitRich)]
    public PdfTableLayoutCellMode CellMode { get; set; }

    [GlobalSetup]
    public void Setup() {
        BenchmarkAffinityGuard.Validate();
        _rows = CreateRows(RecordCount, CellMode);
        _style = PdfTableStyles.TableGrid();
        _style.HeaderRowCount = 1;
        _style.RepeatHeaderRowCount = 1;
        _style.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(54D), global::OfficeIMO.OfficeLength.Points(58D), global::OfficeIMO.OfficeLength.Points(72D), global::OfficeIMO.OfficeLength.Points(80D), global::OfficeIMO.OfficeLength.Points(72D), global::OfficeIMO.OfficeLength.Points(78D), global::OfficeIMO.OfficeLength.Points(54D) };
        _style.PreserveWidth = true;
        _style.ShrinkTextToFit = true;
        _style.MinimumShrinkFontSize = global::OfficeIMO.OfficeLength.Points(6D);
        _style.FontSize = global::OfficeIMO.OfficeLength.Points(CellFontSize);
        _style.HeaderBold = true;
        _style.LineHeight = 1.15D;
        _style.CellPaddingLeft = _style.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2D);
        _style.CellPaddingTop = _style.CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(1D);
    }

    [Benchmark]
    public byte[] ComposeTablePdf() {
        PdfDocument document = PdfDocument.Create(pdf => pdf.Content(content => content.Table(_rows, new PdfTableOptions { Style = _style })), new PdfCreateOptions {
            PageSetup = {
                Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(612D), global::OfficeIMO.OfficeLength.Points(792D)),
                Margins = { Left = global::OfficeIMO.OfficeLength.Points(54D), Right = global::OfficeIMO.OfficeLength.Points(54D), Top = global::OfficeIMO.OfficeLength.Points(54D), Bottom = global::OfficeIMO.OfficeLength.Points(54D) }
            },
            DefaultFontSize = global::OfficeIMO.OfficeLength.Points(CellFontSize),
            FileVersion = PdfFileVersion.Pdf17,
            ObjectSerializationMode = PdfObjectSerializationMode.ForwardOnly
        });
        return _result = document.ToBytes();
    }

    [GlobalCleanup]
    public void Validate() {
        if (_result == null) {
            throw new InvalidDataException($"Table/{RecordCount} did not return a PDF result.");
        }

        PdfReadObservation observation = PdfBenchmarkValidation.ReadWithPdfPig(_result);
        for (int index = 1; index <= RecordCount; index++) {
            string marker = PdfBenchmarkValidation.Normalize(CreateMarker(index));
            if (!observation.NormalizedText.Contains(marker, StringComparison.Ordinal)) {
                throw new InvalidDataException(
                    $"Table/{CellMode}/{RecordCount} did not preserve row marker {marker}.");
            }
        }

        Console.WriteLine(
            $"TABLE_LAYOUT_PDF_EVIDENCE mode={CellMode} records={RecordCount} pdfBytes={_result.Length} " +
            $"pages={observation.PageCount} textLength={observation.TextLength}");
    }

    private static IReadOnlyList<PdfTableCell[]> CreateRows(int recordCount, PdfTableLayoutCellMode cellMode) {
        var rows = new List<PdfTableCell[]>(recordCount + 1) {
            new[] {
                Cell("Record", cellMode, bold: true),
                Cell("Status", cellMode, bold: true),
                Cell("Owner", cellMode, bold: true),
                Cell("Service", cellMode, bold: true),
                Cell("Region", cellMode, bold: true),
                Cell("Evidence", cellMode, bold: true),
                Cell("Score", cellMode, bold: true)
            }
        };

        for (int index = 1; index <= recordCount; index++) {
            rows.Add(new[] {
                Cell(CreateMarker(index), cellMode),
                Cell(index % 3 == 0 ? "NeedsReview" : "Approved", cellMode),
                Cell(index % 2 == 0 ? "OperationsTeam" : "ComplianceTeam", cellMode),
                Cell("IdentityProvisioningService", cellMode),
                Cell(index % 2 == 0 ? "NorthRegion" : "SouthRegion", cellMode),
                Cell("/evidence/controls/2026/section-" + index.ToString("00", CultureInfo.InvariantCulture), cellMode),
                Cell((90 + index % 10).ToString(CultureInfo.InvariantCulture), cellMode)
            });
        }

        return rows;
    }

    private static PdfTableCell Cell(string text, PdfTableLayoutCellMode cellMode, bool bold = false) =>
        cellMode == PdfTableLayoutCellMode.Plain
            ? PdfTableCell.TextCell(text).WithNoWrap()
            : PdfTableCell.RichTextCell(new[] {
                new PdfTextRun(text, bold: bold, fontSize: global::OfficeIMO.OfficeLength.Points(CellFontSize))
            }).WithNoWrap();

    private static string CreateMarker(int index) =>
        "ROW-" + index.ToString("0000", CultureInfo.InvariantCulture);
}
