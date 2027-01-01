using OfficeIMO.PowerPoint.Legacy;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.LegacyPpt;
using OfficeIMO.PowerPoint.LegacyPpt.Model;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.OpenXml.Internal;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeIMO.Tests {
    public class PowerPointLegacyPptTableWriteTests {
        [Fact]
        public void NativeWriter_RoundTripsExplicitNoFillTableCell() {
            using var source = PowerPointDocument.Create();
            source.SlideSize.Size(OfficeIMO.OfficeLength.Points(180),OfficeIMO.OfficeLength.Points(100));
            var slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
            slide.BackgroundColor = OfficeColor.Parse("FFFF00");
            var table = slide.AddTable(1, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(20), Top = global::OfficeIMO.OfficeLength.Points(20), Width = global::OfficeIMO.OfficeLength.Points(120), Height = global::OfficeIMO.OfficeLength.Points(48) });
            table.GetCell(0, 0).NoFill = true;
            table.GetCell(0, 1).FillColor = OfficeColor.Parse("FF0000");
            Assert.True(source.AnalyzeLegacyPptWrite().CanWrite);
            byte[] bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            var legacy = LegacyPptDocument.Load(bytes);
            var native = Assert.Single(Assert.Single(legacy.Slides).Shapes, shape => shape.Kind == LegacyPptShapeKind.Table).Table!;
            Assert.False(Assert.Single(native.Cells, cell => cell.Row == 0 && cell.Column == 0).SourceShape.Style.FillEnabled);
            using var input = new MemoryStream(bytes);
            using var reopened = PowerPointDocument.Load(input);
            var projected = Assert.Single(reopened.Slides[0].Tables);
            Assert.True(projected.GetCell(0, 0).NoFill);
            Assert.Equal(OfficeColor.Parse("FF0000"), projected.GetCell(0, 1).FillColor);
            Assert.True(OfficePngReader.TryDecode(reopened.Slides[0].ToImage().Bytes, out var image));
            Assert.Equal(OfficeColor.Yellow, image!.GetPixel(43, 43));
            Assert.Equal(OfficeColor.Red, image.GetPixel(123, 43));
            Assert.Empty(reopened.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_RoundTripsEditableTableCellsAndLinks() {
            byte[] bytes;
            using (PowerPointDocument source = PowerPointDocument.Create()) {
                PowerPointTable sourceTable = source
                    .AddSlide(PowerPointSlideLayoutType.Blank)
                    .AddTable(3, 3, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(24D), Top = global::OfficeIMO.OfficeLength.Points(36D), Width = global::OfficeIMO.OfficeLength.Points(300D), Height = global::OfficeIMO.OfficeLength.Points(144D) }).ApplyStyle(PowerPointTableStylePreset.Default);
                sourceTable.GetCell(0, 0).Text = "Region";
                sourceTable.GetCell(0, 1).Text = "Revenue";
                sourceTable.GetCell(0, 1).Paragraphs[0].Runs[0].Hyperlink(
                    "https://example.com/revenue");
                sourceTable.GetCell(0, 2).Text = "Plan";
                sourceTable.GetCell(1, 0).Text = "North";
                sourceTable.GetCell(1, 1).Text = "120";
                sourceTable.GetCell(1, 1).FillColor = OfficeColor.Parse("DBEAFE");
                sourceTable.GetCell(1, 2).Text = "110";
                sourceTable.GetCell(2, 0).Text = "Total";
                sourceTable.GetCell(2, 1).Text = "230";
                sourceTable.GetCell(2, 2).Text = "220";
                sourceTable.FirstRow = true;
                sourceTable.LastRow = true;
                sourceTable.FirstColumn = false;
                sourceTable.LastColumn = true;
                sourceTable.BandedRows = true;
                sourceTable.BandedColumns = false;
                sourceTable.CellBorders(PowerPointTableCellBorders.All,
                    OfficeColor.Parse("C1121F"), width: global::OfficeIMO.OfficeLength.Points(1.75D));

                PptWritePreflightReport preflight = source
                    .AnalyzeLegacyPptWrite();
                Assert.True(preflight.CanWrite);
                Assert.DoesNotContain(preflight.Findings, candidate =>
                    candidate.Code == "PPT-WRITE-TABLE-CONVERTED");
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            Assert.Empty(legacy.BlipStoreEntries);
            LegacyPptShape native = Assert.Single(
                Assert.Single(legacy.Slides).Shapes,
                shape => shape.Kind == LegacyPptShapeKind.Table);
            Assert.NotNull(native.Table);
            Assert.Equal(3, native.Table!.Rows);
            Assert.Equal(3, native.Table.Columns);
            Assert.Contains(native.Table.Cells,
                cell => cell.SourceShape.Text == "230");
            Assert.True(native.Table.FirstRow);
            Assert.True(native.Table.LastRow);
            Assert.False(native.Table.FirstColumn);
            Assert.True(native.Table.LastColumn);
            Assert.True(native.Table.BandedRows);
            Assert.False(native.Table.BandedColumns);
            LegacyPptTableCell nativeCell = Assert.Single(
                native.Table.Cells, cell => cell.Row == 1
                    && cell.Column == 1);
            Assert.Equal("C1121F", nativeCell.LeftBorder?.Color);
            Assert.Equal(1.75D,
                nativeCell.LeftBorder?.WidthPoints ?? 0D, 3);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected = PowerPointDocument.Load(
                input);
            PowerPointTable table = Assert.Single(projected.Slides[0].Tables);
            Assert.Equal("Region", table.GetCell(0, 0).Text);
            Assert.Equal("230", table.GetCell(2, 1).Text);
            Assert.Equal(OfficeColor.Parse("DBEAFE"), table.GetCell(1, 1).FillColor);
            Assert.Equal(new Uri("https://example.com/revenue"),
                table.GetCell(0, 1).Paragraphs[0].Runs[0].Hyperlink);
            Assert.True(table.FirstRow);
            Assert.True(table.LastRow);
            Assert.False(table.FirstColumn);
            Assert.True(table.LastColumn);
            Assert.True(table.BandedRows);
            Assert.False(table.BandedColumns);
            A.LeftBorderLineProperties? leftBorder = table.GetCell(1, 1)
                .ReadFixtureCell().TableCellProperties?.LeftBorderLineProperties;
            Assert.Equal(OfficeColor.Parse("C1121F"), table.GetCell(1, 1).BorderColor);
            Assert.Equal((int)Math.Round(1.75D * 12700D),
                leftBorder?.Width?.Value);
            Assert.Empty(projected.Slides[0].Images);
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void NativeWriter_RoundTripsMergedCells() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(3, 3);
            for (int row = 0; row < 3; row++) {
                for (int column = 0; column < 3; column++) table.GetCell(row, column).Text = $"{row}{column}";
            }
            table.CellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("2563EB"), OfficeLength.Points(1.25D));
            table.MergeCells(0, 0, 0, 1);
            table.MergeCells(1, 2, 2, 2);

            Assert.DoesNotContain(source.AnalyzeLegacyPptWrite().Findings, finding => finding.Code == "ppt-write-table");
            using PowerPointDocument saved = Reopen(source, OfficeLossPolicy.Fail);
            PowerPointTable copy = Assert.Single(saved.Slides[0].Tables);

            Assert.Equal((1, 2), (copy.GetCell(0, 0).RowSpan, copy.GetCell(0, 0).ColumnSpan));
            Assert.True(copy.GetCell(0, 1).IsMergedCell);
            Assert.Equal((2, 1), (copy.GetCell(1, 2).RowSpan, copy.GetCell(1, 2).ColumnSpan));
            Assert.Equal(new[] { "00", "02", "10", "11", "12", "20", "21" },
                copy.EnumerateAnchorCells().Select(item => item.Cell.Text));
            // The lines inside a merged cell are gone and those around it are kept.
            foreach ((int row, int column, PowerPointTableCell _) in copy.EnumerateAnchorCells()) {
                OfficeBorderBox borders = PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(copy, row, column);
                Assert.All(new[] { borders.Left, borders.Top, borders.Right, borders.Bottom }, side =>
                    Assert.Equal(new OfficeBorderSide(OfficeColor.Parse("2563EB"), OfficeLength.Points(1.25D)), side));
            }
            Assert.Empty(saved.ValidateWithSchema());

            // A column that every row merges away is still there.
            using PowerPointDocument hidden = PowerPointDocument.Create();
            PowerPointTable wide = hidden.AddSlide().AddTable(2, 2);
            wide.MergeCells(0, 0, 0, 1);
            wide.MergeCells(1, 0, 1, 1);
            using PowerPointDocument reopened = Reopen(hidden, OfficeLossPolicy.Fail);
            PowerPointTable wideCopy = Assert.Single(reopened.Slides[0].Tables);
            Assert.Equal((2, 2), (wideCopy.RowCount, wideCopy.ColumnCount));
            Assert.Equal((1, 2), wideCopy.GetCell(1, 0).Merge);
        }

        [Fact]
        public void NativeWriter_KeepsStyledTableWithItsHeadingTextMarginsAndAnchor() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(2, 2);
            table.GetCell(0, 0).Text = "Region";
            table.GetCell(1, 0).Text = "North";
            table.GetCell(1, 0).PaddingLeft = OfficeLength.Points(14D);
            table.GetCell(1, 0).VerticalAlignment = OfficeTextVerticalAlignment.Bottom;

            using PowerPointDocument saved = Reopen(source, OfficeLossPolicy.Fail);
            PowerPointTable copy = Assert.Single(saved.Slides[0].Tables);

            // The style of the table draws its heading white and bold with a thick line below, and its body in the text color.
            Assert.Equal(OfficeColor.White, copy.GetCell(0, 0).Color);
            Assert.True(copy.GetCell(0, 0).Bold);
            Assert.False(copy.GetCell(1, 0).Bold);
            Assert.Equal(3D, PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(copy, 1, 0).Top!.Value.Width.ToPoints(), 3);
            Assert.Equal(14D, copy.GetCell(1, 0).PaddingLeft!.Value.ToPoints(), 3);
            Assert.Equal(OfficeTextVerticalAlignment.Bottom, copy.GetCell(1, 0).VerticalAlignment);
            Assert.Equal(OfficeColor.White, Assert.Single(source.Slides[0].CreateVisualSnapshot().TextSpans, span => span.Text == "Region").Color);
        }

        [Fact]
        public void NativeWriter_KeepsTableEditableWhenItsBordersAndListStyleAreSimplified() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(1, 2);
            table.GetCell(0, 0).Text = "Left";
            table.GetCell(0, 0).Borders(PowerPointTableCellBorders.Right,
                OfficeColor.Parse("C1121F"), width: OfficeLength.Points(1.25D));
            table.GetCell(0, 1).Borders(PowerPointTableCellBorders.Left,
                OfficeColor.Parse("2563EB"), width: OfficeLength.Points(2D));
            // Another program can give the two lines of an edge different colors.
            table.GetCell(0, 0).Element.Child(OfficeXmlNamespaces.DrawingML, "tcPr").Child(OfficeXmlNamespaces.DrawingML, "lnR")
                .Child(OfficeXmlNamespaces.DrawingML, "solidFill").Child(OfficeXmlNamespaces.DrawingML, "srgbClr").SetAttribute("val", "C1121F");
            PptWriteFinding finding = Assert.Single(source.AnalyzeLegacyPptWrite().Findings,
                candidate => candidate.Code == "ppt-write-table");
            Assert.Equal(PptFeature.Tables, finding.Feature);
            Assert.Contains("shared vertical edge", finding.Description, StringComparison.Ordinal);

            // The format has no field of this kind and no title of a shape.
            PowerPointParagraph fields = table.GetCell(0, 1).AddParagraph();
            fields.AddField("custom", "shown");
            fields.AddText("link").Hyperlink = new Uri("https://example.org/");
            table.AltTextTitle = "Sales";
            table.AltText = "Sales by region";
            // Keynote states the text size and color of a cell in the list style of its text.
            OfficeXmlNode defaults = table.GetCell(0, 0).Element.Child(OfficeXmlNamespaces.DrawingML, "txBody")
                .Child(OfficeXmlNamespaces.DrawingML, "lstStyle").AppendNew(OfficeXmlNamespaces.DrawingML, "lvl1pPr")
                .AppendNew(OfficeXmlNamespaces.DrawingML, "defRPr");
            defaults.SetAttribute("sz", "3200");
            defaults.AppendNew(OfficeXmlNamespaces.DrawingML, "solidFill").AppendNew(OfficeXmlNamespaces.DrawingML, "srgbClr")
                .SetAttribute("val", "00FF00");
            Assert.Throws<OfficeConversionException>(() => source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));

            using PowerPointDocument saved = Reopen(source, OfficeLossPolicy.Report);
            PowerPointTable copy = Assert.Single(saved.Slides[0].Tables);
            Assert.Empty(saved.Slides[0].Images);
            Assert.Equal("Left", copy.GetCell(0, 0).Text);
            Assert.Contains("shownlink", copy.GetCell(0, 1).Text, StringComparison.Ordinal);
            Assert.Equal("link", Assert.Single(copy.GetCell(0, 1).Paragraphs.SelectMany(paragraph => paragraph.Runs), run => run.Hyperlink != null).Text);
            Assert.Equal("Sales by region", copy.AltText);
            Assert.Equal(32D, copy.GetCell(0, 0).FontSize!.Value.ToPoints(), 3);
            Assert.Equal(OfficeColor.Parse("00FF00"), copy.GetCell(0, 0).Color);
            Assert.Equal(new OfficeBorderSide(OfficeColor.Parse("2563EB"), OfficeLength.Points(2D)),
                PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(copy, 0, 0).Right);
        }

        [Fact]
        public void NativeWriter_KeepsTheDashesOfAStyleAndReportsTwoOnOneEdge() {
            using PowerPointDocument source = PowerPointDocument.Create();
            const string styleId = "{9A53DA13-207B-4877-931D-000000000241}";
            var styles = source.EnsureTableStylesPart();
            byte[] style = System.Text.Encoding.UTF8.GetBytes($@"<a:tblStyle xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" styleId=""{styleId}"" styleName=""Dashes"">
  <a:wholeTbl><a:tcStyle><a:tcBdr><a:insideV><a:ln w=""12700""><a:solidFill><a:srgbClr val=""000000"" /></a:solidFill><a:prstDash val=""lgDash"" /></a:ln></a:insideV></a:tcBdr></a:tcStyle></a:wholeTbl>
</a:tblStyle>");
            OfficeXmlTree markup = OfficeXmlTree.Parse(style, style.Length, styles.Root.Tree!.Namespaces);
            styles.Root.Append(new OfficeXmlNode(markup, markup.Root));
            styles.MarkEdited();
            PowerPointTable table = source.AddSlide().AddTable(1, 2);
            table.StyleId = styleId;

            using (PowerPointDocument saved = Reopen(source, OfficeLossPolicy.Fail)) {
                Assert.Equal("lgDash", Assert.Single(saved.Slides[0].Tables).GetCell(0, 0).Element.Child(OfficeXmlNamespaces.DrawingML, "tcPr")
                    .Child(OfficeXmlNamespaces.DrawingML, "lnR").Child(OfficeXmlNamespaces.DrawingML, "prstDash").Attribute("val"));
            }

            // Another program can give the two lines of an edge different dashes.
            table.GetCell(0, 0).SetBorders(PowerPointTableCellBorders.Right, OfficeColor.Black, OfficeLength.Points(1), OfficeStrokeDashStyle.Dash);
            table.GetCell(0, 1).Element.Child(OfficeXmlNamespaces.DrawingML, "tcPr").Child(OfficeXmlNamespaces.DrawingML, "lnL")
                .Child(OfficeXmlNamespaces.DrawingML, "prstDash").SetAttribute("val", "solid");
            Assert.Contains(source.AnalyzeLegacyPptWrite().Findings, finding => finding.Code == "ppt-write-table" && finding.Description.Contains("shared vertical edge"));
        }

        [Fact]
        public void NativeReader_GivesEveryCellTheLineThatRunsAlongItsRowOrColumn() {
            // PowerPoint draws one line for a whole row or column of borders that look the same.
            using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(AppContext.BaseDirectory,
                "Documents", "DesktopLegacyOracle", "Workshop.ppt"));
            PowerPointTable table = document.Slides.SelectMany(slide => slide.Tables).First();
            for (int column = 0; column < 2; column++) {
                Assert.Equal(3D, PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(table, 0, column).Bottom!.Value.Width.ToPoints(), 3);
                Assert.True(PowerPointSlideImageRenderer.ResolveTableCellBordersForBinary(table, 1, column).Right!.Value.IsVisible);
            }
        }

        [Fact]
        public void NativeReader_KeepsTheColorOfAPatternAndTheAutofitOfACell() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(1, 1);
            table.GetCell(0, 0).Text = "Cell";
            table.GetCell(0, 0).FillColor = OfficeColor.Parse("C1121F");
            byte[] bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            // The text flags and the kind of fill of the cell: no autofit, and a pattern without its picture.
            Replace(bytes, new byte[] { 0xBF, 0x00, 0x04, 0x00, 0x04, 0x00, 0x80, 0x01, 0x00 }, new byte[] { 0xBF, 0x00, 0x00, 0x40, 0x00, 0x00, 0x80, 0x01, 0x01 });

            using PowerPointDocument opened = PowerPointDocument.Load(new MemoryStream(bytes, writable: false));
            PowerPointTableCell cell = Assert.Single(opened.Slides[0].Tables).GetCell(0, 0);
            Assert.Equal(OfficeColor.Parse("C1121F"), cell.FillColor);
            Assert.Equal(PowerPointTextAutoFit.None, cell.TextAutoFit);

            static void Replace(byte[] file, byte[] pattern, byte[] replacement) {
                int offset = file.AsSpan().IndexOf(pattern);
                Assert.True(offset >= 0);
                replacement.CopyTo(file, offset);
            }
        }

        [Fact]
        public void TableText_TakesTheColorOfTheNearestPartOfItsStyle() {
            using PowerPointDocument source = PowerPointDocument.Create();
            const string styleId = "{9A53DA13-207B-4877-931D-000000000240}";
            var styles = source.EnsureTableStylesPart();
            byte[] style = System.Text.Encoding.UTF8.GetBytes($@"<a:tblStyle xmlns:a=""http://schemas.openxmlformats.org/drawingml/2006/main"" styleId=""{styleId}"" styleName=""Font reference"">
  <a:wholeTbl><a:tcTxStyle><a:font><a:latin typeface=""+mn-lt"" /></a:font><a:srgbClr val=""0000FF"" /></a:tcTxStyle></a:wholeTbl>
  <a:firstRow><a:tcTxStyle><a:fontRef idx=""minor""><a:srgbClr val=""008000"" /></a:fontRef></a:tcTxStyle></a:firstRow>
</a:tblStyle>");
            OfficeXmlTree markup = OfficeXmlTree.Parse(style, style.Length, styles.Root.Tree!.Namespaces);
            styles.Root.Append(new OfficeXmlNode(markup, markup.Root));
            styles.MarkEdited();
            PowerPointTable table = source.AddSlide().AddTable(2, 1);
            table.StyleId = styleId;
            table.GetCell(0, 0).Text = "Heading";
            table.GetCell(1, 0).Text = "Body";

            IReadOnlyList<PowerPointTextSpanInfo> spans = source.Slides[0].CreateVisualSnapshot().TextSpans;
            Assert.Equal(OfficeColor.Parse("008000"), Assert.Single(spans, span => span.Text == "Heading").Color);
            PowerPointTextSpanInfo body = Assert.Single(spans, span => span.Text == "Body");
            Assert.Equal(OfficeColor.Parse("0000FF"), body.Color);
            Assert.False(body.BaseFont!.StartsWith("+", StringComparison.Ordinal));
            using (PowerPointDocument saved = Reopen(source, OfficeLossPolicy.Fail)) {
                Assert.Equal(OfficeColor.Parse("008000"), Assert.Single(saved.Slides[0].Tables).GetCell(0, 0).Color);
            }

            // The format has no see-through letters, so that color is reported and saved without its transparency.
            styles.Root.Children().ToList().Last().Child(OfficeXmlNamespaces.DrawingML, "firstRow").Child(OfficeXmlNamespaces.DrawingML, "tcTxStyle")
                .Child(OfficeXmlNamespaces.DrawingML, "fontRef").Child(OfficeXmlNamespaces.DrawingML, "srgbClr")
                .AppendNew(OfficeXmlNamespaces.DrawingML, "alpha").SetAttribute("val", "50000");
            styles.MarkEdited();
            Assert.Contains(source.AnalyzeLegacyPptWrite().Findings, finding => finding.Code == "ppt-write-table");
            Assert.Throws<OfficeConversionException>(() => source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt }));
            using PowerPointDocument reduced = Reopen(source, OfficeLossPolicy.Report);
            Assert.Equal(OfficeColor.Parse("008000"), Assert.Single(reduced.Slides[0].Tables).GetCell(0, 0).Color);
        }

        private static PowerPointDocument Reopen(PowerPointDocument source, OfficeLossPolicy policy) =>
            PowerPointDocument.Load(new MemoryStream(source.ToBytes(new PowerPointSaveOptions {
                Format = PowerPointFileFormat.Ppt, LossPolicy = policy
            }), writable: false));

        [Fact]
        public void NativeWriter_RoundTripsExplicitInvisibleTableBorders() {
            byte[] bytes;
            using (PowerPointDocument source =
                   PowerPointDocument.Create()) {
                PowerPointTable table = source.AddSlide().AddTable(1,1);
                table.CellBorders(PowerPointTableCellBorders.All, OfficeColor.Parse("2563EB"), global::OfficeIMO.OfficeLength.Points(1.25D));
                PowerPointTableCell cell = table.GetCell(0, 0);
                A.TableCellProperties properties = cell.ReadFixtureCell().TableCellProperties!;
                properties.LeftBorderLineProperties =
                    new A.LeftBorderLineProperties(new A.NoFill());
                cell.SetFixtureCellProperties(properties);
                bytes = source.ToBytes(new PowerPointSaveOptions { Format = PowerPointFileFormat.Ppt });
            }

            LegacyPptDocument legacy = LegacyPptDocument.Load(bytes);
            LegacyPptTableCell nativeCell = Assert.Single(Assert.Single(
                legacy.Slides).Shapes, shape =>
                shape.Kind == LegacyPptShapeKind.Table).Table!.Cells.Single();
            Assert.True(nativeCell.LeftBorder.HasValue);
            Assert.False(nativeCell.LeftBorder.Value.IsVisible);
            Assert.True(nativeCell.TopBorder?.IsVisible);

            using var input = new MemoryStream(bytes, writable: false);
            using PowerPointDocument projected =
                PowerPointDocument.Load(input);
            A.TableCellProperties projectedProperties = Assert.Single(
                projected.Slides[0].Tables).GetCell(0, 0).ReadFixtureCell()
                .TableCellProperties!;
            Assert.NotNull(projectedProperties.LeftBorderLineProperties?
                .GetFirstChild<A.NoFill>());
            Assert.NotNull(projectedProperties.TopBorderLineProperties?
                .GetFirstChild<A.SolidFill>());
            Assert.Empty(projected.ValidateWithSchema());
        }

        [Fact]
        public void StaticTableRasterizationRejectsExcessiveRowCountBeforeMatrices() {
            using PowerPointDocument source = PowerPointDocument.Create();
            PowerPointTable table = source.AddSlide().AddTable(4097,1);

            bool rendered = PowerPointSlideImageRenderer.TryCreateTableDrawing(
                table, allowGaps: false, out _, out string? reason);

            Assert.False(rendered);
            Assert.Contains("limit", reason, StringComparison.OrdinalIgnoreCase);
        }
    }
}
