using OfficeIMO.Csv;

namespace OfficeIMO.Tests;

public sealed class OfficeConverterCsvSaveTests {
    [Fact]
    public void CsvSave_FormatsCsvOutputOfDataRoutes() {
        using var input = new MemoryStream(Encoding.UTF8.GetBytes("[{\"Name\":\"Ada\",\"Year\":1843}]"));
        using var output = new MemoryStream();

        OfficeConverter.Convert(input, OfficeDocumentFormat.Json, output, OfficeDocumentFormat.Csv,
            new OfficeConversionOptions { CsvSave = new CsvSaveOptions { Delimiter = ';', NewLine = "\n" } });

        Assert.Equal("Name;Year\nAda;1843\n", Encoding.UTF8.GetString(output.ToArray()).TrimStart('﻿'));
    }
}
