using OfficeIMO.Archives;
using OfficeIMO.Excel;
using OfficeIMO.Reader.Csv;
using OfficeIMO.Reader.Excel;
using OfficeIMO.Reader.PowerPoint;
using OfficeIMO.Reader.Rtf;
using OfficeIMO.Rtf;
using OfficeIMO.Data;
using OfficeIMO.Workflows;
using System.Globalization;

namespace OfficeIMO.OptionsContract.Tests;

public sealed class FluentOptionContracts {
    [Fact]
    public void CultureValuesCanBeSetAndClearedToRestoreTheInheritedDefault() {
        var culture = CultureInfo.GetCultureInfo("pl-PL");
        var mapping = new RowMappingColumnOptions().Culture(culture);
        var report = new OfficeReportExportOptions().Culture(culture);
        Assert.Same(culture, mapping.Culture);
        Assert.Same(culture, report.Culture);
        Assert.Null(mapping.Culture(null).Culture);
        Assert.Null(report.Culture(null).Culture);
    }

    [Fact]
    public void ReaderAdaptersExposeNativeLoadSettingsUnderOneName() {
        var adapters = OptionsContractTests.ShippedTypes().Where(type =>
            type.Namespace?.StartsWith("OfficeIMO.Reader.", StringComparison.Ordinal) == true &&
            type.Name.StartsWith("Reader", StringComparison.Ordinal) && type.Name.EndsWith("Options", StringComparison.Ordinal));
        var settings = adapters.SelectMany(type => type.GetProperties())
            .Where(p => p.PropertyType.Name.EndsWith("LoadOptions", StringComparison.Ordinal)).ToArray();
        Assert.NotEmpty(settings);
        foreach (var adapter in settings.GroupBy(p => p.DeclaringType)) {
            // Adapters for several independent formats (such as mailboxes and messages)
            // must distinguish their native option types.
            if (adapter.Count() == 1) Assert.Equal("LoadOptions", adapter.Single().Name);
            else Assert.All(adapter, p => Assert.EndsWith("Options", p.Name));
        }
    }

    [Fact]
    public void ReaderOptionsUseConsistentCallsAndMutateTheReceiver() {
        var csv = new ReaderCsvOptions();
        Assert.Same(csv, csv.ChunkRows(100).HasHeaderRow(false));
        Assert.Equal(100, csv.ChunkRows);
        Assert.False(csv.HasHeaderRow);

        var excel = new ReaderExcelOptions().HasHeaderRow(false).ChunkRows(100);
        Assert.False(excel.HasHeaderRow);
        Assert.Equal(csv.ChunkRows, excel.ChunkRows);
        Assert.False(new ReaderPowerPointOptions().IncludeSpeakerNotes(false).IncludeSpeakerNotes);
        var load = new RtfLoadOptions();
        Assert.Same(load, new ReaderRtfOptions().LoadOptions(load).LoadOptions);
    }

    [Fact]
    public void SharedSettingsKeepConcreteFormatOptionsInTheChain() {
        var table = new ExcelTableOptions();
        Assert.Same(table, table.IncludeHeaderRow(false).AutoFit(false).Name("Data"));
        Assert.False(table.IncludeHeaderRow);
        Assert.False(table.AutoFit);
        Assert.Equal("Data", table.Name);

        var conversion = new OfficeConversionOptions();
        Assert.Same(conversion, conversion.MaxInputBytes(4096));
        Assert.Equal(4096L, conversion.MaxInputBytes);
        var limits = new ArchiveDecompressionOptions();
        Assert.Same(limits, limits.MaxInputBytes(4096));
        Assert.Equal(4096L, limits.MaxInputBytes);
    }
}
