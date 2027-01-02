using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>A save rewrites the worksheets an edit changed and keeps the stored bytes of the others.</summary>
public class ExcelUnchangedSheetSave {
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string SecondSheet = "xl/worksheets/sheet2.xml";

    [Theory]
    [InlineData("stream")]
    [InlineData("file")]
    [InlineData("async")]
    public async Task CellEdit_KeepsTheBytesOfOtherSheets(string route) {
        // Written as another program writes it: single quotes, its own spacing, and a view without a selection.
        byte[] source = WithForeignSecondSheet("<c r=\"A1\"><v>7</v></c>");
        string path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".xlsx");
        try {
            File.WriteAllBytes(path, source);
            byte[] saved;
            if (route == "stream") {
                using var document = ExcelDocument.Load(new MemoryStream(source));
                Assert.Equal(7, document["Second"].Cell(1, 1).GetValue<int>());
                document["First"].Cell(1, 1).Value("Changed");
                using var output = new MemoryStream();
                document.Save(output);
                saved = output.ToArray();
            } else if (route == "file") {
                using (var document = ExcelDocument.Load(path)) {
                    document["First"].Cell(1, 1).Value("Changed");
                    document.Save();
                }
                saved = File.ReadAllBytes(path);
            } else {
                await using (var document = await ExcelDocument.LoadAsync(path)) {
                    document["First"].Cell(1, 1).Value("Changed");
                    await document.SaveAsync();
                }
                saved = File.ReadAllBytes(path);
            }

            Assert.Equal(Read(source, SecondSheet), Read(saved, SecondSheet));
            using var reopened = ExcelDocument.Load(new MemoryStream(saved));
            Assert.Equal("Changed", reopened["First"].Cell(1, 1).GetValue<string>());
        } finally {
            File.Delete(path);
        }
    }

    [Fact]
    public void InsertedRows_StillSaveFormulasOnOtherSheets() {
        byte[] source = WithForeignSecondSheet("<c r=\"A1\"><f>First!A5</f><v>0</v></c>");
        using var document = ExcelDocument.Load(new MemoryStream(source));
        document["First"].InsertRows(2, 3);
        using var output = new MemoryStream();
        document.Save(output);

        Assert.Contains("First!A8", Read(output.ToArray(), SecondSheet));
    }

    [Fact]
    public void RenamedSheet_StillSavesFormulasOnOtherSheets() {
        byte[] source = WithForeignSecondSheet("<c r=\"A1\"><f>First!A5</f><v>0</v></c>");
        using var document = ExcelDocument.Load(new MemoryStream(source));
        document["First"].Name = "Renamed";
        using var output = new MemoryStream();
        document.Save(output);

        Assert.Matches("'?Renamed'?!A5", Read(output.ToArray(), SecondSheet));
    }

    [Fact]
    public void SecondSave_ComparesWithWhatTheFirstSaved() {
        using var document = ExcelDocument.Load(new MemoryStream(WithForeignSecondSheet("<c r=\"A1\"><v>7</v></c>")));
        document["Second"].Cell(1, 1).Value(8);
        using var first = new MemoryStream();
        document.Save(first);
        document["First"].Cell(1, 1).Value("Changed");
        document["Second"].Cell(1, 1).Value(7);
        using var second = new MemoryStream();
        document.Save(second);

        using var reopened = ExcelDocument.Load(new MemoryStream(second.ToArray()));
        Assert.Equal(7, reopened["Second"].Cell(1, 1).GetValue<int>());
    }

    private static byte[] WithForeignSecondSheet(string cell) {
        using var output = new MemoryStream();
        using (var document = ExcelDocument.Create(output)) {
            document.AddSheet("First").Cell(5, 1).Value("Start");
            document.AddSheet("Second").Cell(1, 1).Value(1);
            document.Save(output);
        }
        byte[] bytes = output.ToArray();
        using var package = new MemoryStream();
        package.Write(bytes, 0, bytes.Length);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true)) {
            archive.GetEntry(SecondSheet)!.Delete();
            using var writer = new StreamWriter(archive.CreateEntry(SecondSheet).Open(), new UTF8Encoding(false));
            writer.Write("<?xml version='1.0' encoding='UTF-8' standalone='yes'?>\r\n<worksheet xmlns='" + Main + "'>\r\n  <sheetViews><sheetView workbookViewId='0'>"
                + "<pane xSplit='0' ySplit='1' topLeftCell='A2' activePane='bottomLeft' state='frozen'/></sheetView></sheetViews>\r\n  <sheetData><row r='1'>"
                + cell + "</row></sheetData>\r\n</worksheet>");
        }
        return package.ToArray();
    }

    private static string Read(byte[] package, string part) {
        using var archive = new ZipArchive(new MemoryStream(package), ZipArchiveMode.Read);
        using var reader = new StreamReader(archive.GetEntry(part)!.Open());
        return reader.ReadToEnd();
    }
}
