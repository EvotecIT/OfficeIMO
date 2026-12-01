using System.IO.Packaging;
using System.Text;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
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
        Uri firstUri;
        Uri secondUri;
        using (var seed = ExcelDocument.Create()) {
            seed.AddSheet("Data").Cell(1, 1).SetValue("Keep");
            WorkbookPart workbook = seed.OpenXmlDocument.WorkbookPart!;
            OpenXmlPart first = typedFirstPart
                ? workbook.AddNewPart<ConnectionsPart>()
                : workbook.AddExtendedPart(relationships + "first", contentType, ".xml");
            ExtendedPart second = workbook.AddExtendedPart(relationships + "second", contentType, ".xml");
            firstUri = first.Uri;
            secondUri = second.Uri;
            using var firstSource = new MemoryStream(original, writable: false);
            using var secondSource = new MemoryStream(original, writable: false);
            first.FeedData(firstSource);
            second.FeedData(secondSource);
            seed.Save(backing, new ExcelSaveOptions { DisableFastPackageWriter = true });
        }
        backing.Position = 0;
        using var package = new FailOnePartWritePackage(Package.Open(backing, FileMode.Open, FileAccess.ReadWrite), firstUri, secondUri);
        package.GetParts();
        using var document = ExcelDocument.Create();
        document._spreadSheetDocument.Dispose();
        document._spreadSheetDocument = SpreadsheetDocument.Open(package, new OpenSettings { AutoSave = false });
        if (typedFirstPart) Assert.False(document.OpenXmlDocument.WorkbookPart!.ConnectionsPart!.IsRootElementLoaded);

        IOException failure = Assert.Throws<IOException>(() => document.SetRefreshOnOpen(pivotTables: false));
        Assert.Equal("Injected connection part write failure.", failure.Message);
        Assert.True(package.FirstPartWrittenBeforeFailure);
        using var saved = new MemoryStream();
        document.Save(saved, new ExcelSaveOptions { DisableFastPackageWriter = true });
        saved.Position = 0;
        using var reopened = ExcelDocument.Load(saved);
        using Stream connection = reopened.OpenXmlDocument.WorkbookPart!.Parts
            .Select(pair => pair.OpenXmlPart).Single(part => part.Uri == firstUri).GetStream(FileMode.Open, FileAccess.Read);
        using var bytes = new MemoryStream();
        connection.CopyTo(bytes);
        Assert.Equal(original, bytes.ToArray());
        bytes.Position = 0;
        Assert.Equal("Café", (string?)XDocument.Load(bytes).Root!.Elements().Single().Attribute("name"));
        Assert.Equal("Keep", reopened["Data"].Cell(1, 1).GetValue<string>());
    }

    private sealed class FailOnePartWritePackage(Package package, Uri firstPart, Uri failAt) : Package(FileAccess.ReadWrite) {
        private bool _armed = true;
        internal bool FirstPartWrittenBeforeFailure { get; private set; }

        protected override PackagePart CreatePartCore(Uri partUri, string contentType, CompressionOption compressionOption) =>
            Wrap(package.CreatePart(partUri, contentType, compressionOption));

        protected override void DeletePartCore(Uri partUri) => package.DeletePart(partUri);
        protected override PackagePart GetPartCore(Uri partUri) => Wrap(package.GetPart(partUri));
        protected override PackagePart[] GetPartsCore() => package.GetParts().Select(Wrap).ToArray();
        protected override void FlushCore() => package.Flush();

        protected override void Dispose(bool disposing) {
            base.Dispose(disposing);
            if (disposing) package.Close();
        }

        private PackagePart Wrap(PackagePart part) => new DelegatingPart(this, part);

        private Stream Open(PackagePart part, FileMode mode, FileAccess access) {
            if (_armed && mode == FileMode.Create) {
                if (part.Uri == failAt) {
                    _armed = false;
                    throw new IOException("Injected connection part write failure.");
                }
                if (part.Uri == firstPart) FirstPartWrittenBeforeFailure = true;
            }
            return part.GetStream(mode, access);
        }

        private sealed class DelegatingPart(FailOnePartWritePackage owner, PackagePart part)
            : PackagePart(owner, part.Uri, part.ContentType, part.CompressionOption) {
            protected override Stream GetStreamCore(FileMode mode, FileAccess access) => owner.Open(part, mode, access);
        }
    }
}
