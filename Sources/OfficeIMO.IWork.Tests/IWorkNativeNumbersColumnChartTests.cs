using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Xml.Linq;
using OfficeIMO.Excel;
using OfficeIMO.IWork;
using OfficeIMO.IWork.Internal;

namespace OfficeIMO.IWork.Tests;

public sealed partial class IWorkBoundaryTests {
    private const string NativeChartSourceSha = "5a49dccce5f8e2b84c96c77a00d539bd3cd9321f14408c230dc9937b788ecfeb";

    [Fact]
    public void Numbers_16_linked_column_chart_retains_saved_formulas_caches_and_editable_data() {
        // Numbers Creator Studio 16.0 imported an independently generated linked Excel chart,
        // then saved the editable Numbers file and exported the separate Apple XLSX reference.
        // The corpus copy excludes unused stock images and generated previews. Its IWA payloads are unchanged.
        using var source = IWorkSourceDocument.Load(VerifyNativeChartFixture(".numbers", NativeChartSourceSha));
        var preliminary = source.ReadNumbers();
        Assert.True(preliminary.HasEditableContent, string.Join(" ", preliminary.Diagnostics.Select(item => item.ToString())));
        using var result = source.ConvertToExcel(new() { Mode = IWorkConversionMode.EditableOnly });
        result.Report.RequireCompleteEditableReconstruction();
        var projected = Assert.Single(Assert.Single(result.Projection.Sheets).Charts);
        Assert.Contains(result.Report.SourceUnits, item => item.Kind == IWorkSourceUnitKind.Chart
            && item.Disposition == IWorkSourceUnitDisposition.Reconstructed
            && item.Identity.RecordIdentifier == projected.SourceIdentity.RecordIdentifier);
        Assert.Contains(result.Report.Diagnostics, item => item.Code == "IWORK_NUMBERS_XLSX_CHART_APPEARANCE_APPROXIMATED"
            && item.LossKind == OfficeConversionLossKind.Approximation);

        using var saved = new MemoryStream();
        result.Value.Save(saved);
        saved.Position = 0;
        using var native = File.OpenRead(VerifyNativeChartFixture(".xlsx",
            "4ac54439f46a0b5c60709a946d026e89c5bee002fa41e81f4803f3a79fe89d6a"));
        XElement expectedXml = ReadSavedColumnChart(native);
        XElement savedXml = ReadSavedColumnChart(saved);
        XNamespace chart = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        var expectedSeries = expectedXml.Descendants(chart + "ser").ToArray();
        var actualSeries = savedXml.Descendants(chart + "ser").ToArray();
        Assert.Equal(2, expectedSeries.Length);
        Assert.Equal(expectedSeries.Length, actualSeries.Length);
        for (int index = 0; index < expectedSeries.Length; index++) {
            Assert.Equal(ChartReferences(expectedSeries[index], chart), ChartReferences(actualSeries[index], chart));
            Assert.Equal(new[] { "Pens", "Paper", "Binders" }, ChartCache(actualSeries[index], chart, "cat"));
            Assert.Equal(new[] { index == 0 ? "Units" : "Revenue" }, ChartCache(actualSeries[index], chart, "tx"));
            Assert.Equal(ChartCache(expectedSeries[index], chart, "val").Select(ParseChartNumber),
                ChartCache(actualSeries[index], chart, "val").Select(ParseChartNumber));
        }
        foreach (string feature in new[] { "barDir", "grouping", "legendPos", "tickLblPos" }) {
            Assert.Equal(expectedXml.Descendants(chart + feature).Select(element => (string?)element.Attribute("val")),
                savedXml.Descendants(chart + feature).Select(element => (string?)element.Attribute("val")));
        }

        saved.Position = 0;
        using var editable = ExcelDocument.Load(saved);
        var sheet = Assert.Single(editable.Sheets);
        var picture = Assert.Single(sheet.Charts);
        Assert.True(picture.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal("Inventory summary", snapshot.Title);
        Assert.Equal(OfficeChartType.ColumnClustered, snapshot.ChartType);
        // The shared snapshot is sized in whole pixels.
        Assert.Equal(projected.Geometry.WidthPoints, snapshot.Width.ToPoints(), 0.75);
        Assert.Equal(projected.Geometry.HeightPoints, snapshot.Height.ToPoints(), 0.75);

        sheet.Cell(3, 2).Formula("6+7");
        Assert.Equal(1, editable.Calculate());
        using var changed = new MemoryStream();
        editable.Save(changed);
        changed.Position = 0;
        using var reopened = ExcelDocument.Load(changed);
        var updated = Assert.Single(Assert.Single(reopened.Sheets).Charts);
        Assert.True(updated.TryGetOfficeSnapshot(out var updatedSnapshot));
        OfficeChartData data = updatedSnapshot.Data;
        Assert.Equal(new[] { 3d, 13d, 5d }, data.Series[0].Values);
        Assert.Equal(new[] { 19d, 34d, 52d }, data.Series[1].Values);
        IReadOnlyList<OfficeOpenXmlValidationError> validationErrors = reopened.ValidateDocument();
        Assert.True(validationErrors.Count == 0, string.Join("\n", validationErrors));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Numbers_16_unsupported_or_malformed_linked_chart_requires_partial_conversion_and_retains_its_table(bool malformedIndex) {
        using var source = IWorkSourceDocument.Load(VerifyNativeChartFixture(".numbers", NativeChartSourceSha));
        IWorkArchiveRecord chart = Assert.Single(source.Records, record => record.IsPrimary && record.MessageType == 5021);
        byte[] payload = chart.GetPayload();
        byte[] model = source.Index.Message(chart).GetBytes(10000)!;
        int offset;
        byte replacement;
        if (malformedIndex) {
            // Make the zero multidataset index a length-zero bytes field instead of a varint.
            offset = model.AsSpan().IndexOf(Convert.FromHexString("a80100b00100c00101"));
            Assert.True(offset >= 0);
            replacement = 0xaa;
        } else {
            // Change just the chart type from unstacked to stacked column.
            Assert.Equal(new byte[] { 8, 1 }, model.Take(2));
            offset = 1;
            replacement = 6;
        }
        IWorkPreservingWireEdit.ReplaceBytesRange(payload, new[] { (10000, -1) }, offset, new byte[] { replacement }, new(), default);
        byte[] bytes = IWorkPreservationPackageWriter.Write(source,
            new Dictionary<IWorkArchiveRecord, byte[]> { [chart] = payload },
            new IWorkNativeSaveOptions { LossPolicy = OfficeLossPolicy.Report }, default).Bytes;

        using var unsupported = IWorkSourceDocument.Load(bytes);
        Assert.Throws<InvalidDataException>(() => unsupported.ConvertToExcel(new() { Mode = IWorkConversionMode.EditableOnly }));
        using var partial = unsupported.ConvertToExcel(new() {
            Mode = IWorkConversionMode.EditableOnly, KeepPartialEditableContent = true
        });
        Assert.True(partial.Report.IsPartialEditableReconstruction);
        Assert.Contains(partial.Report.NativeDiagnostics, item => item.Code == "IWORK_NUMBERS_CHART_UNSUPPORTED"
            && item.LossKind == OfficeConversionLossKind.Omission && item.RecordIdentifier == chart.Identifier);
        IWorkSourceUnit omitted = Assert.Single(partial.Report.SourceUnits, item => item.Kind == IWorkSourceUnitKind.Chart);
        Assert.Equal(chart.Identifier, omitted.Identity.RecordIdentifier);
        Assert.Equal(IWorkSourceUnitDisposition.Omitted, omitted.Disposition);
        using var output = new MemoryStream();
        partial.Value.Save(output);
        output.Position = 0;
        using var reopened = ExcelDocument.Load(output);
        var sheet = Assert.Single(reopened.Sheets);
        Assert.Empty(sheet.Charts);
        Assert.Equal("Paper", sheet.Cell(3, 1).GetValue<string>());
        Assert.Equal(34d, sheet.Cell(3, 3).GetValue<double>());
    }

    private static XElement ReadSavedColumnChart(Stream stream) {
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
        using Stream types = archive.GetEntry("[Content_Types].xml")!.Open();
        XElement chartType = Assert.Single(XElement.Load(types).Elements(), item =>
            (string?)item.Attribute("ContentType") == "application/vnd.openxmlformats-officedocument.drawingml.chart+xml");
        string name = ((string)chartType.Attribute("PartName")!).TrimStart('/');
        using Stream xml = archive.GetEntry(name)!.Open();
        return XElement.Load(xml);
    }

    private static string[] ChartReferences(XElement series, XNamespace chart) => series.Descendants(chart + "f")
        .Select(element => element.Value.Replace("'", string.Empty)).ToArray();

    private static string[] ChartCache(XElement series, XNamespace chart, string item) => series.Element(chart + item)!
        .Descendants(chart + "pt").Select(point => point.Element(chart + "v")!.Value).ToArray();

    private static double ParseChartNumber(string value) => double.Parse(value, CultureInfo.InvariantCulture);

    private static string VerifyNativeChartFixture(string extension, string sha256) {
        string path = CorpusFixture("native-exports/numbers-linked-column-chart-v16" + extension);
        Assert.Equal(sha256, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))).ToLowerInvariant());
        return path;
    }
}
