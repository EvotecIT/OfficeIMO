using System.IO.Packaging;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelRefreshRollbackTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RefreshOnOpenRestoresUtf16ConnectionsAfterALaterPartWriteFails(bool typedFirstPart) {
        const string relationships = "urn:officeimo:refresh-recovery:";
        const string contentType = "application/vnd.officeimo.test.connections+xml";
        const string markup = "<?xml version='1.0' encoding='utf-16'?>"
            + "<connections xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'>"
            + "<connection id='1' name='Café' refreshOnLoad='0'/></connections>";
        byte[] original = Encoding.Unicode.GetPreamble().Concat(Encoding.Unicode.GetBytes(markup)).ToArray();
        using var backing = new MemoryStream();
        using var package = new FailOnePartWritePackage(Package.Open(backing, FileMode.Create, FileAccess.ReadWrite));
        using var document = ExcelDocument.Create();
        document._spreadSheetDocument.Dispose();
        // Create the fixture through this package so both OPC implementations register its parts and relationships.
        document._spreadSheetDocument = SpreadsheetDocument.Create(package, SpreadsheetDocumentType.Workbook, autoSave: false);
        WorkbookPart workbook = document.OpenXmlDocument.AddWorkbookPart();
        WorksheetPart worksheet = workbook.AddNewPart<WorksheetPart>();
        workbook.Workbook = new Workbook(new Sheets(new Sheet {
            Name = "Data", SheetId = 1U, Id = workbook.GetIdOfPart(worksheet)
        }));
        worksheet.Worksheet = new Worksheet(new SheetData(new Row(new Cell(new InlineString(new Text("Keep"))) {
            CellReference = "A1", DataType = CellValues.InlineString
        }) { RowIndex = 1U }));
        workbook.Workbook.Save();
        worksheet.Worksheet.Save();

        OpenXmlPart first = typedFirstPart
            ? workbook.AddNewPart<ConnectionsPart>()
            : workbook.AddExtendedPart(relationships + "first", contentType, ".xml");
        ExtendedPart second = workbook.AddExtendedPart(relationships + "second", contentType, ".xml");
        using var firstSource = new MemoryStream(original, writable: false);
        using var secondSource = new MemoryStream(original, writable: false);
        first.FeedData(firstSource);
        second.FeedData(secondSource);
        if (typedFirstPart) Assert.False(first.IsRootElementLoaded);

        var injected = new IOException("Injected connection part write failure.");
        package.FailLaterWrite(first.Uri, second.Uri, injected);
        IOException failure = Assert.Throws<IOException>(() => document.SetRefreshOnOpen(pivotTables: false));
        Assert.Same(injected, failure);
        Assert.True(package.FirstPartWrittenBeforeFailure);
        using var saved = new MemoryStream();
        document.Save(saved, new ExcelSaveOptions { DisableFastPackageWriter = true });
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        WorkbookPart reopenedWorkbook = reopened.OpenXmlDocument.WorkbookPart!;
        foreach (Uri uri in new[] { first.Uri, second.Uri }) {
            using Stream connection = reopenedWorkbook.Parts.Select(pair => pair.OpenXmlPart)
                .Single(part => part.Uri == uri).GetStream(FileMode.Open, FileAccess.Read);
            using var bytes = new MemoryStream();
            connection.CopyTo(bytes);
            Assert.Equal(original, bytes.ToArray());
            bytes.Position = 0;
            Assert.Equal("Café", (string?)XDocument.Load(bytes).Root!.Elements().Single().Attribute("name"));
        }
        Assert.Equal("Keep", reopened["Data"].Cell(1, 1).GetValue<string>());
    }

    private sealed class FailOnePartWritePackage(Package package) : Package(FileAccess.ReadWrite) {
        private Uri? _firstPart;
        private Uri? _failAt;
        private IOException? _failure;
        internal bool FirstPartWrittenBeforeFailure { get; private set; }

        internal void FailLaterWrite(Uri firstPart, Uri failAt, IOException failure) {
            _firstPart = firstPart;
            _failAt = failAt;
            _failure = failure;
        }

        protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption) =>
            Wrap(package.CreatePart(partUri, contentType, compressionOption));

        protected override void DeletePartCore(Uri partUri) => package.DeletePart(partUri);
        protected override PackagePart? GetPartCore(Uri partUri) =>
            package.PartExists(partUri) ? Wrap(package.GetPart(partUri)) : null;
        protected override PackagePart[] GetPartsCore() => package.GetParts().Select(Wrap).ToArray();
        protected override void FlushCore() => package.Flush();

        protected override void Dispose(bool disposing) {
            base.Dispose(disposing);
            if (disposing) package.Close();
        }

        private PackagePart Wrap(PackagePart part) => new DelegatingPart(this, part);

        private Stream Open(PackagePart part, FileMode mode, FileAccess access) {
            if (_failure is IOException failure && mode == FileMode.Create) {
                if (part.Uri == _failAt) {
                    _failure = null;
                    throw failure;
                }
                if (part.Uri == _firstPart) FirstPartWrittenBeforeFailure = true;
            }
            return part.GetStream(mode, access);
        }

        private sealed class DelegatingPart(FailOnePartWritePackage owner, PackagePart part)
            : PackagePart(owner, part.Uri, part.ContentType, part.CompressionOption) {
            protected override Stream GetStreamCore(FileMode mode, FileAccess access) => owner.Open(part, mode, access);
        }
    }
}
