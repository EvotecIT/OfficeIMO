using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests {
    public partial class PowerPointImageExportTests {
        [Fact]
        public void PowerPointSlide_ExplicitNoFillCellShowsSlideBackgroundInsteadOfTableTheme() {
            using PowerPointDocument presentation = PowerPointDocument.Create();
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));
            var slide = presentation.AddSlide();
            slide.BackgroundColor = OfficeColor.Parse("FFFF00");
            const string styleId = "{6A0E6B20-52C9-4C93-9DA8-000000000103}";
            AddImageExportTableStyle(slide, styleId);
            var table = slide.AddTable(1, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(48) });
            table.StyleId = styleId;
            table.FirstRow = false; table.FirstColumn = false;
            table.BandedRows = false; table.BandedColumns = true;
            var cell = table.GetCell(0, 0);
            cell.NoFill = true;
            using var saved = new MemoryStream(); presentation.Save(saved); saved.Position = 0;
            using var reopened = PowerPointDocument.Load(saved);
            slide = reopened.Slides[0];
            Assert.True(Assert.Single(slide.Tables).GetCell(0, 0).NoFill);
            Assert.Empty(reopened.ValidateWithSchema());
            Assert.True(OfficePngReader.TryDecode(slide.ToImage().Bytes, out var image));
            Assert.Equal(OfficeColor.Yellow, image!.GetPixel(43, 43));
            Assert.Equal(OfficeColor.FromRgb(254, 215, 170), image.GetPixel(123, 43));
        }

        [Fact]
        public void PowerPointSlide_RendersTableStyleColumnsAndCorners() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(120));
            PowerPointSlide slide = presentation.AddSlide();
            const string styleId = "{6A0E6B20-52C9-4C93-9DA8-000000000101}";
            AddImageExportTableStyle(slide, styleId);

            PowerPointTable table = slide.AddTable(2, 3, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(60) });
            table.StyleId = styleId;
            table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40));
            table.RowHeights(global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30));
            table.FirstRow = true;
            table.FirstColumn = true;
            table.LastColumn = true;
            table.BandedRows = false;
            table.BandedColumns = false;
            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });

            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);

            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(252, 231, 243), image!.GetPixel(40, 40));
            Assert.Equal(OfficeColor.FromRgb(219, 234, 254), image.GetPixel(93, 40));
            Assert.Equal(OfficeColor.FromRgb(220, 252, 231), image.GetPixel(40, 87));
            Assert.Equal(OfficeColor.FromRgb(226, 232, 240), image.GetPixel(93, 87));
            Assert.Equal(OfficeColor.FromRgb(254, 243, 199), image.GetPixel(147, 87));

            string svgText = System.Text.Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("#FCE7F3", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#DBEAFE", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#DCFCE7", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#E2E8F0", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#FEF3C7", svgText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PowerPointSlide_RendersTableStyleBandedColumns() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));
            PowerPointSlide slide = presentation.AddSlide();
            const string styleId = "{6A0E6B20-52C9-4C93-9DA8-000000000103}";
            AddImageExportTableStyle(slide, styleId);

            PowerPointTable table = slide.AddTable(2, 4, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(48) });
            table.StyleId = styleId;
            table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30),global::OfficeIMO.OfficeLength.Points(30));
            table.RowHeights(global::OfficeIMO.OfficeLength.Points(24),global::OfficeIMO.OfficeLength.Points(24));
            table.FirstRow = false;
            table.FirstColumn = false;
            table.LastColumn = false;
            table.BandedRows = false;
            table.BandedColumns = true;

            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });

            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);

            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(199, 210, 254), image!.GetPixel(43, 43));
            Assert.Equal(OfficeColor.FromRgb(254, 215, 170), image.GetPixel(83, 43));
            Assert.Equal(OfficeColor.FromRgb(199, 210, 254), image.GetPixel(123, 75));
            Assert.Equal(OfficeColor.FromRgb(254, 215, 170), image.GetPixel(163, 75));

            string svgText = System.Text.Encoding.UTF8.GetString(svg.Bytes);
            Assert.Contains("#C7D2FE", svgText, StringComparison.OrdinalIgnoreCase);
            Assert.Contains("#FED7AA", svgText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public void PowerPointSlide_RendersMergedTableStyleOuterBorders() {
            using var stream = new MemoryStream();
            using PowerPointDocument presentation = PowerPointDocument.Create(stream);
            presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(140),OfficeIMO.OfficeLength.Points(90));
            PowerPointSlide slide = presentation.AddSlide();
            const string styleId = "{6A0E6B20-52C9-4C93-9DA8-000000000102}";
            AddImageExportMergedBorderTableStyle(slide, styleId);

            PowerPointTable table = slide.AddTable(1, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(80), Height = global::OfficeIMO.OfficeLength.Points(36) });
            table.StyleId = styleId;
            table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(40),global::OfficeIMO.OfficeLength.Points(40));
            table.RowHeights(global::OfficeIMO.OfficeLength.Points(36));
            table.GetCell(0, 0).Merge = (1, 2);

            OfficeImageExportResult png = slide.ToImage();
            OfficeImageExportResult svg = slide.ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });

            AssertNoUnexpectedDiagnostics(png.Diagnostics);
            AssertNoUnexpectedDiagnostics(svg.Diagnostics);

            OfficeRasterImage svgImage = ReadSvgOutput(svg);
            // The clipped table spans x=20..100. Sample inside its right border, not at the exclusive edge.
            Assert.Equal(OfficeColor.FromRgb(22, 163, 74), svgImage.GetPixel(132, 51));
            Assert.Equal(0, CountPixelsNear(svgImage, OfficeColor.FromRgb(250, 204, 21)));
            Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
            Assert.Equal(OfficeColor.FromRgb(22, 163, 74), image!.GetPixel(132, 51));
        }

        private static void AddImageExportTableStyle(PowerPointSlide slide, string styleId) =>
            ReplaceImageExportTableStyle(slide, CreateImageExportTableStyle(styleId).OuterXml);

        private static void AddImageExportMergedBorderTableStyle(PowerPointSlide slide, string styleId) {
            string xml =
                $@"<a:tblStyle xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" styleId=""{styleId}"" styleName=""Image Export Merged Border Style"">
  <a:wholeTbl>
    <a:tcStyle>
      <a:tcBdr>
        <a:left><a:ln w=""12700"" cmpd=""sng""><a:solidFill><a:srgbClr val=""DC2626"" /></a:solidFill></a:ln></a:left>
        <a:right><a:ln w=""50800"" cmpd=""sng""><a:solidFill><a:srgbClr val=""16A34A"" /></a:solidFill></a:ln></a:right>
        <a:top><a:ln w=""12700"" cmpd=""sng""><a:solidFill><a:srgbClr val=""64748B"" /></a:solidFill></a:ln></a:top>
        <a:bottom><a:ln w=""12700"" cmpd=""sng""><a:solidFill><a:srgbClr val=""64748B"" /></a:solidFill></a:ln></a:bottom>
        <a:insideV><a:ln w=""12700"" cmpd=""sng""><a:solidFill><a:srgbClr val=""FACC15"" /></a:solidFill></a:ln></a:insideV>
      </a:tcBdr>
      <a:fill><a:solidFill><a:srgbClr val=""F8FAFC"" /></a:solidFill></a:fill>
    </a:tcStyle>
  </a:wholeTbl>
</a:tblStyle>";
            ReplaceImageExportTableStyle(slide, xml);
        }

        private static void ReplaceImageExportTableStyle(PowerPointSlide slide, string xml) {
            var part = slide.OwnerDocument!.EnsureTableStylesPart();
            OfficeXmlNode list = part.Root;
            byte[] markup = Encoding.UTF8.GetBytes(xml);
            OfficeXmlTree style = OfficeXmlTree.Parse(markup, markup.Length, list.Tree!.Namespaces);
            list.RemoveChildren(OfficeXmlNamespaces.DrawingML, "tblStyle");
            list.Append(new OfficeXmlNode(style, style.Root));
            part.MarkEdited();
        }

        private static A.TableStyleEntry CreateImageExportTableStyle(string styleId) {
            var style = new A.TableStyleEntry {
                StyleId = styleId,
                StyleName = "Image Export Table Style"
            };

            foreach (var region in new DocumentFormat.OpenXml.OpenXmlElement[] {
                new A.WholeTable(CreateTableCellStyle("E2E8F0")),
                new A.LastColumn(CreateTableCellStyle("FEF3C7")),
                new A.FirstColumn(CreateTableCellStyle("DCFCE7")),
                new A.FirstRow(CreateTableCellStyle("DBEAFE")),
                new A.NorthwestCell(CreateTableCellStyle("FCE7F3")),
                new A.Band1Vertical(CreateTableCellStyle("C7D2FE")),
                new A.Band2Vertical(CreateTableCellStyle("FED7AA")) }) style.AddChild(region, true);
            return style;
        }

        private static A.TableCellStyle CreateTableCellStyle(string fillColor) =>
            new A.TableCellStyle(new A.FillProperties(new A.SolidFill(new A.RgbColorModelHex { Val = fillColor })));
    }
}
