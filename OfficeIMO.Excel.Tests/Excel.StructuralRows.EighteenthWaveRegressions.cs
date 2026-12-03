using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests {
    public partial class Excel {
        [Fact]
        public void Test_StructuralRows_MovesButDoesNotResizeOneCellCommentAnchors() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment(10, 2, "Move without sizing", author: "Tester");
            using var document = LoadWithCommentVmlPlacement(source, "1, 0, 3, 0, 4, 0, 6, 0", moveWithCells: true, sizeWithCells: false);
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(6);

            Assert.Equal("1, 0, 3, 0, 4, 0, 6, 0", ReadCommentVmlAnchorText(sheet));

            sheet.InsertRows(4);

            Assert.Equal("1, 0, 4, 0, 4, 0, 7, 0", ReadCommentVmlAnchorText(sheet));
            Assert.True(sheet.HasComment(12, 2));
        }

        [Fact]
        public void Test_StructuralRows_PreservesAbsoluteCommentAnchors() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment(5, 2, "Do not move or size", author: "Tester");
            using var document = LoadWithCommentVmlPlacement(source, "1, 0, 3, 0, 4, 0, 6, 0", moveWithCells: false, sizeWithCells: false);
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(1, 2);

            Assert.Equal("1, 0, 3, 0, 4, 0, 6, 0", ReadCommentVmlAnchorText(sheet));
            Assert.True(sheet.HasComment(7, 2));
        }

        [Fact]
        public void Test_StructuralRows_AllowsInsertionThroughOneCellCommentAnchorAtGridBoundary() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment(2, 2, "Tall note", author: "Tester");
            string anchor = $"1, 0, 2, 0, 4, 0, {ExcelA1.MaxRows}, 0";
            using var document = LoadWithCommentVmlPlacement(source, anchor, moveWithCells: true, sizeWithCells: false);
            ExcelSheet sheet = document["Data"];

            sheet.InsertRows(5);

            Assert.Equal(anchor, ReadCommentVmlAnchorText(sheet));
        }

        [Fact]
        public void Test_StructuralRows_RejectsOneCellCommentAnchorOverflowAtomically() {
            using var source = ExcelDocument.Create(new MemoryStream());
            source.AddSheet("Data").SetComment(2, 2, "Boundary note", author: "Tester");
            string anchor = $"1, 0, {ExcelA1.MaxRows - 2}, 0, 4, 0, {ExcelA1.MaxRows}, 0";
            using var document = LoadWithCommentVmlPlacement(source, anchor, moveWithCells: true, sizeWithCells: false);
            ExcelSheet sheet = document["Data"];

            InvalidOperationException exception = Assert.Throws<InvalidOperationException>(
                () => sheet.InsertRows(ExcelA1.MaxRows - 1));

            Assert.Contains("comment note anchor", exception.Message);
            Assert.Equal(anchor, ReadCommentVmlAnchorText(sheet));
            Assert.True(sheet.HasComment(2, 2));
        }

        private static ExcelDocument LoadWithCommentVmlPlacement(
            ExcelDocument source,
            string anchor,
            bool moveWithCells,
            bool sizeWithCells) =>
            SdkPackageSnapshot.EditAndLoad(source, package => SetCommentVmlPlacement(
                Assert.Single(package.WorkbookPart!.WorksheetParts.Single().VmlDrawingParts), anchor, moveWithCells, sizeWithCells));

        private static string ReadCommentVmlAnchorText(ExcelSheet sheet) {
            using var snapshot = SdkPackageSnapshot.Open(sheet.Document);
            return GetCommentVmlAnchor(Assert.Single(snapshot.Worksheet(sheet.Name).VmlDrawingParts));
        }

        private static void SetCommentVmlPlacement(
            VmlDrawingPart vmlPart,
            string anchor,
            bool moveWithCells,
            bool sizeWithCells) {
            XDocument vml;
            using (Stream stream = vmlPart.GetStream()) {
                vml = XDocument.Load(stream);
            }
            XNamespace excelNamespace = "urn:schemas-microsoft-com:office:excel";
            XElement clientData = Assert.Single(vml.Descendants(excelNamespace + "ClientData"));
            clientData.SetElementValue(excelNamespace + "Anchor", anchor);
            clientData.Elements(excelNamespace + "MoveWithCells").Remove();
            clientData.Elements(excelNamespace + "SizeWithCells").Remove();
            if (moveWithCells) {
                clientData.AddFirst(new XElement(excelNamespace + "MoveWithCells"));
            }
            if (sizeWithCells) {
                clientData.AddFirst(new XElement(excelNamespace + "SizeWithCells"));
            }
            using Stream output = vmlPart.GetStream(FileMode.Create, FileAccess.Write);
            vml.Save(output);
        }

        private static string GetCommentVmlAnchor(VmlDrawingPart vmlPart) {
            using Stream stream = vmlPart.GetStream(FileMode.Open, FileAccess.Read);
            XDocument vml = XDocument.Load(stream);
            XNamespace excelNamespace = "urn:schemas-microsoft-com:office:excel";
            return Assert.Single(vml.Descendants(excelNamespace + "Anchor")).Value;
        }
    }
}
