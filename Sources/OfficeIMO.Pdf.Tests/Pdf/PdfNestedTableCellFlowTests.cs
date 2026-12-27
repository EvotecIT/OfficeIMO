using OfficeIMO.Pdf;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfNestedTableCellFlowTests {
    [Fact]
    public void OrderedCellKeepsParagraphsAndNestedGridInSourceOrderAtItsActualWidth() {
        var nestedStyle = Style();
        nestedStyle.PreferredWidthFraction = nestedStyle.MaxWidthFraction = .5D;
        nestedStyle.PreserveWidth = true;
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("InnerLeft"), new PdfTableCell("InnerRight") } }, OfficeAlignment.Left, nestedStyle);
        PdfTableCell cell = Cell(Paragraph("BeforeGrid"), nested, Paragraph("AfterGrid"));
        var outer = Style();
        outer.MaxWidth = global::OfficeIMO.OfficeLength.Points(200D); outer.PreserveWidth = true;
        outer.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(200D) };
        var document = PdfDocument.Create(Options()).TaggedPdfCatalogMarkers().Table(new[] { new[] { cell } }, style: outer);

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToArray();
        var before = Assert.Single(words, word => word.Text == "BeforeGrid");
        var left = Assert.Single(words, word => word.Text == "InnerLeft");
        var right = Assert.Single(words, word => word.Text == "InnerRight");
        var after = Assert.Single(words, word => word.Text == "AfterGrid");
        Assert.True(before.BoundingBox.Bottom > left.BoundingBox.Top);
        Assert.True(left.BoundingBox.Bottom > after.BoundingBox.Top);
        double expectedInnerWidth = (200D - 2D * outer.EffectiveCellPaddingLeft) * .5D;
        Assert.Equal(expectedInnerWidth / 2D, right.BoundingBox.Left - left.BoundingBox.Left, 3);
        Assert.Contains(page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - expectedInnerWidth) < .001D && bounds.Value.Height > 0D);
        PdfTaggedContentInfo tagged = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(document.ToBytes()).TaggedContent);
        PdfStructureElementInfo documentElement = Assert.Single(tagged.StructureElements, element => element.StructureType == "Document");
        PdfStructureElementInfo outerTable = Assert.Single(tagged.StructureElements,
            element => element.StructureType == "Table" && element.ParentObjectNumber == documentElement.ObjectNumber);
        PdfStructureElementInfo outerRow = Assert.Single(tagged.StructureElements,
            element => element.StructureType == "TR" && element.ParentObjectNumber == outerTable.ObjectNumber);
        PdfStructureElementInfo outerCell = Assert.Single(tagged.StructureElements,
            element => element.StructureType == "TD" && element.ParentObjectNumber == outerRow.ObjectNumber);
        Assert.Single(tagged.StructureElements,
            element => element.StructureType == "Table" && element.ParentObjectNumber == outerCell.ObjectNumber);
        Assert.DoesNotContain(tagged.StructureElements, element => element.StructureType == "Note");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RelativeNestedTableWidthExcludesItsOwnFrameSpacingAfterScaling(bool preferredWidth) {
        var nestedStyle = Style();
        if (preferredWidth) nestedStyle.PreferredWidthFraction = .5D;
        else nestedStyle.MaxWidthFraction = .5D;
        nestedStyle.FrameWidthAdjustment = -1D;
        nestedStyle.ResolvedWidthAdjustment = -12D;
        nestedStyle.CellSpacing = global::OfficeIMO.OfficeLength.Points(6D);
        nestedStyle.PreserveWidth = nestedStyle.AllowWidthBeyondFrame = true;
        nestedStyle.BorderFrame = new PdfTableBorderFrame {
            Spacing = 6D, HorizontalInset = .5D,
            Border = new PdfCellBorder { Color = global::OfficeIMO.OfficeColor.Black, Width = global::OfficeIMO.OfficeLength.Points(1D) }
        };
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("Left"), new PdfTableCell("Right") } },
            OfficeAlignment.Left, nestedStyle);
        var outer = Style();
        outer.MaxWidth = global::OfficeIMO.OfficeLength.Points(216D); outer.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(9D); outer.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(9D); outer.PreserveWidth = true;
        outer.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(216D) };
        var document = PdfDocument.Create(Options()).Table(new[] { new[] { Cell(nested) } }, style: outer);

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var page = pdf.GetPage(1);
        var words = page.GetWords().ToArray();
        var left = Assert.Single(words, word => word.Text == "Left");
        var right = Assert.Single(words, word => word.Text == "Right");
        // The source half-width includes the perimeter's spacing: 98.5pt
        // centerline frame, 86.5pt grid, and equal cells separated by 6pt.
        Assert.Equal(46.25D, right.BoundingBox.Left - left.BoundingBox.Left, 3);
        Assert.Contains(page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - 98.5D) < .001D);
        Assert.DoesNotContain(page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - 110.5D) < .001D);
    }

    [Fact]
    public void CapturedRelativeCellWidthRetainsItsReferenceAndGridOffsetsAfterSourceStyleChanges() {
        var nestedStyle = Style();
        nestedStyle.MaxWidthFraction = .5D;
        nestedStyle.FrameWidthAdjustment = 12D;
        nestedStyle.ResolvedWidthAdjustment = -8D;
        nestedStyle.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(7D);
        nestedStyle.PreserveWidth = nestedStyle.AllowWidthBeyondFrame = true;
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("CapturedOffsets") } }, OfficeAlignment.Left, nestedStyle);
        PdfTableCell captured = Cell(nested).WithNamedDestination("CapturedOffsetCell").WithNoWrap(false);
        nestedStyle.MaxWidthFraction = .9D;
        nestedStyle.FrameWidthAdjustment = 100D;
        nestedStyle.ResolvedWidthAdjustment = 0D;
        nested.Style!.MaxWidthFraction = .75D;
        nested.Style.FrameWidthAdjustment = 50D;
        nested.Style.ResolvedWidthAdjustment = 5D;
        nested.Style.HorizontalOffset = global::OfficeIMO.OfficeLength.Points(30D);
        var outer = Style();
        outer.MaxWidth = global::OfficeIMO.OfficeLength.Points(216D); outer.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(9D); outer.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(9D); outer.PreserveWidth = true;
        outer.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(216D) };
        var document = PdfDocument.Create(Options()).Table(new[] { new[] { captured } }, style: outer);

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var page = pdf.GetPage(1);
        Assert.Single(page.GetWords(), word => word.Text == "CapturedOffsets");
        // The captured containing frame is 198pt; its retained source projection
        // yields 97pt at the retained 7pt placement offset.
        Assert.Contains(page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - 97D) < .001D &&
                Math.Abs(bounds.Value.Left - 36D) < .001D);
    }

    [Fact]
    public void RelativeFixedGridRetainsPhysicalColumnMinimumsAfterItsOwnSpacingIsRemoved() {
        const double spacing = 6D, fraction = .1D;
        var minimums = new List<double?> { 20D, 30D };
        double minimumGrid = minimums.Sum(width => width ?? 0D) + spacing;
        double expectedPerimeter = minimumGrid + 2D * spacing;
        var nestedStyle = Style();
        nestedStyle.MaxWidthFraction = fraction;
        nestedStyle.FrameWidthAdjustment = -1D;
        nestedStyle.ResolvedWidthAdjustment = -2D * spacing;
        nestedStyle.CellSpacing = global::OfficeIMO.OfficeLength.Points(spacing);
        nestedStyle.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(45D), global::OfficeIMO.OfficeLength.Points(105D) };
        nestedStyle.ColumnMinWidths = (minimums) is { } lengths7803 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths7803, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
        nestedStyle.CompressFixedColumnsAboveMinimums = true;
        nestedStyle.PreserveWidth = nestedStyle.AllowWidthBeyondFrame = true;
        nestedStyle.BorderFrame = new PdfTableBorderFrame {
            Spacing = spacing, HorizontalInset = .5D,
            Border = new PdfCellBorder { Color = global::OfficeIMO.OfficeColor.Black, Width = global::OfficeIMO.OfficeLength.Points(1D) }
        };
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("L"), new PdfTableCell("R") } },
            OfficeAlignment.Left, nestedStyle);
        var outer = Style();
        outer.MaxWidth = global::OfficeIMO.OfficeLength.Points(216D); outer.CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(9D); outer.CellPaddingRight = global::OfficeIMO.OfficeLength.Points(9D); outer.PreserveWidth = true;
        outer.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(216D) };
        var document = PdfDocument.Create(Options()).Table(new[] { new[] { Cell(nested) } }, style: outer);

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var page = Assert.Single(pdf.GetPages());
        Assert.Equal("LR", string.Concat(page.Letters.Select(letter => letter.Value)));
        var left = Assert.Single(page.Letters, letter => letter.Value == "L");
        var right = Assert.Single(page.Letters, letter => letter.Value == "R");
        // The parent content frame is198pt; its post-scale target is smaller
        // than the authored20+30pt physical floors plus the6pt grid gap.
        Assert.Equal(minimums[0]!.Value + spacing, right.StartBaseLine.X - left.StartBaseLine.X, 3);
        Assert.Contains(page.Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - expectedPerimeter) < .001D);
    }

    [Fact]
    public void ContinuedOuterRowResumesEachCellOnceAndKeepsFollowingParagraphBelowTheLastNestedRow() {
        var nested = new TableBlock(Enumerable.Range(0, 34).Select(index => new[] {
            new PdfTableCell("Nested" + index.ToString("00"))
        }), OfficeAlignment.Left, Style());
        var document = PdfDocument.Create(Options(190D)).Table(new[] { new[] {
            Cell(Paragraph("BeforeNested"), nested, Paragraph("AfterNested")), new PdfTableCell("ShortPeer")
        } }, style: Style());
        document.Content.Paragraph("FollowingBody", style: ParagraphStyle());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.True(pdf.NumberOfPages > 1);
        var all = pdf.GetPages().SelectMany(page => page.GetWords().Select(word => (Page: page.Number, Word: word))).ToArray();
        foreach (string token in Enumerable.Range(0, 34).Select(index => "Nested" + index.ToString("00"))
                     .Concat(new[] { "BeforeNested", "AfterNested", "ShortPeer", "FollowingBody" }))
            Assert.Single(all, item => item.Word.Text == token);
        var last = Assert.Single(all, item => item.Word.Text == "Nested33");
        var after = Assert.Single(all, item => item.Word.Text == "AfterNested");
        var following = Assert.Single(all, item => item.Word.Text == "FollowingBody");
        Assert.True(after.Page > last.Page || after.Page == last.Page && after.Word.BoundingBox.Top < last.Word.BoundingBox.Bottom);
        Assert.True(following.Page > after.Page || following.Page == after.Page && following.Word.BoundingBox.Top < after.Word.BoundingBox.Bottom);
        Assert.All(pdf.GetPages().SelectMany(page => page.Letters), letter => Assert.True(letter.BoundingBox.Bottom >= 19.99D));
    }

    [Fact]
    public void ContinuedSiblingCellsUseIndependentNestedTableCursors() {
        TableBlock Nested(string prefix, int count) => new TableBlock(Enumerable.Range(0, count)
            .Select(index => new[] { new PdfTableCell(prefix + index.ToString("00")) }), OfficeAlignment.Left, Style());
        var document = PdfDocument.Create(Options(190D)).Table(new[] { new[] {
            Cell(Nested("Left", 27)), Cell(Paragraph("RightBefore"), Nested("Right", 14), Paragraph("RightAfter"))
        } }, style: Style());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var all = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        foreach (string token in Enumerable.Range(0, 27).Select(index => "Left" + index.ToString("00"))
                     .Concat(Enumerable.Range(0, 14).Select(index => "Right" + index.ToString("00")))
                     .Concat(new[] { "RightBefore", "RightAfter" }))
            Assert.Single(all, word => word.Text == token);
        Assert.True(pdf.NumberOfPages > 1);
        Assert.All(pdf.GetPages(), page => Assert.Contains(page.GetWords(), word => word.Text.StartsWith("Left", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(false, 0D)]
    [InlineData(true, 0D)]
    [InlineData(true, 7D)]
    public void FloatingBookmarkFollowsTheFirstTableRowAfterAutomaticPageClearance(bool orderedCells, double spacingBefore) {
        var floating = Style();
        floating.ColumnWidths = new List<global::OfficeIMO.OfficeLength?> { global::OfficeIMO.OfficeLength.Points(280D) };
        floating.MinRowHeight = global::OfficeIMO.OfficeLength.Points(190D);
        floating.Position = new PdfTablePosition();
        var targetStyle = Style();
        targetStyle.SpacingBefore = global::OfficeIMO.OfficeLength.Points(spacingBefore);
        PdfTableCell target = orderedCells
            ? Cell(Paragraph("TargetFirstLine"), Paragraph("TargetSecondLine"))
            : new PdfTableCell("TargetFirstLine\nTargetSecondLine");
        var document = PdfDocument.Create(Options(240D))
            .Table(new[] { new[] { "FloatingTable" } }, style: floating)
            .Bookmark("ContainedTableStart")
            .Flow(flow => flow.Table(new[] { new[] {
                target
            } }, new PdfTableOptions { Style = targetStyle }), new PdfFlowOptions { KeepTogether = true });
        document.Content.Paragraph("FollowingBody", style: ParagraphStyle());

        byte[] bytes = document.ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "FloatingTable");
        var first = Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "TargetFirstLine");
        var following = Assert.Single(pdf.GetPage(2).GetWords(), word => word.Text == "FollowingBody");
        Assert.True(first.BoundingBox.Bottom > following.BoundingBox.Top);
        var destination = Assert.Single(PdfInspector.Inspect(bytes).NamedDestinations,
            item => item.Name == "ContainedTableStart");
        Assert.Equal(2, destination.PageNumber);
        Assert.Equal(220D - spacingBefore, destination.DestinationTop!.Value, 3);
        Assert.InRange(destination.DestinationTop.Value - first.BoundingBox.Top, 0D, 12D);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RepeatedHeadersKeepOneLinkPerTargetOnEachPageAndTheFirstNamedDestination(bool orderedCells) {
        const string cellUri = "https://example.com/header-cell", runUri = "https://example.com/header-run";
        var style = Style();
        style.HeaderRowCount = 1;
        style.RepeatHeaderRowCount = 1;
        PdfTableCell cellHeader = orderedCells
            ? new PdfTableCell(Array.Empty<PdfTextRun>(), null, linkUri: cellUri, linkContents: "HeaderCell",
                namedDestinationName: "FirstHeader", blocks: new[] { Paragraph("HeaderCell") })
            : new PdfTableCell("HeaderCell", linkUri: cellUri, namedDestinationName: "FirstHeader");
        var linkedRuns = new[] { PdfTextRun.Link("HeaderRun", runUri) };
        PdfTableCell runHeader = orderedCells
            ? Cell(new RichParagraphBlock(linkedRuns, OfficeAlignment.Left, null, ParagraphStyle()))
            : PdfTableCell.RichTextCell(linkedRuns);
        var rows = new List<PdfTableCell[]> { new[] { cellHeader, runHeader } };
        rows.AddRange(Enumerable.Range(0, 30).Select(index => new[] {
            new PdfTableCell("Body" + index.ToString("00")), new PdfTableCell("Peer" + index.ToString("00"))
        }));
        var document = PdfDocument.Create(Options(190D)).TaggedPdfCatalogMarkers().Table(rows, style: style);

        byte[] bytes = document.ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.NumberOfPages > 1);
        var inspection = PdfInspector.Inspect(bytes);
        foreach (var page in pdf.GetPages()) {
            Assert.Single(page.GetWords(), word => word.Text == "HeaderCell");
            Assert.Single(page.GetWords(), word => word.Text == "HeaderRun");
            Assert.Single(inspection.LinkAnnotations, link => link.PageNumber == page.Number && link.Uri == cellUri);
            Assert.Single(inspection.LinkAnnotations, link => link.PageNumber == page.Number && link.Uri == runUri);
        }
        Assert.Equal(2 * pdf.NumberOfPages, inspection.LinkAnnotations.Count);
        var destination = Assert.Single(inspection.NamedDestinations, item => item.Name == "FirstHeader");
        Assert.Equal(1, destination.PageNumber);
        Assert.Equal(170D, destination.DestinationTop!.Value, 3);
        foreach (string token in Enumerable.Range(0, 30).Select(index => "Body" + index.ToString("00")))
            Assert.Single(pdf.GetPages().SelectMany(page => page.GetWords()), word => word.Text == token);
    }

    // A check box or form field of a header cell exists once, as in a cell without ordered content.
    [Theory]
    [InlineData("ordered")]
    [InlineData("beside")]
    [InlineData("merged")]
    [InlineData("nested")]
    public void RepeatedOrderedHeaderKeepsOneCheckBoxAndFormFieldAndRepeatsItsPicture(string place) {
        var style = Style();
        style.RepeatHeaderRowCount = style.HeaderRowCount = place == "merged" ? 2 : 1;
        var picture = new[] { new PdfTableCellImage(PdfPngTestImages.CreateRgbPng(2, 2), OfficeLength.Points(8D), OfficeLength.Points(8D)) };
        var boxes = new[] { new PdfTableCellCheckBox("Box") };
        var fields = new[] { PdfTableCellFormField.TextField("Field", width: OfficeLength.Points(40D), height: OfficeLength.Points(10D)) };
        PdfTableCell Control(IPdfBlock[]? blocks, int rowSpan = 1) => new(Array.Empty<PdfTextRun>(), null, rowSpan: rowSpan,
            images: picture, checkBoxes: boxes, formFields: fields, blocks: blocks);
        PdfTableCell control = place switch {
            "beside" => Control(null),
            "nested" => Cell(new TableBlock(new[] { new[] { Control(null) } }, OfficeAlignment.Left, Style())),
            _ => Control(new IPdfBlock[] { Paragraph("CONTROL") }, place == "merged" ? 2 : 1)
        };
        var rows = new List<PdfTableCell[]> { new[] { control, Cell(Paragraph("HEAD")) } };
        if (place == "merged") rows.Add(new[] { Cell(Paragraph("SUB")) });
        rows.AddRange(Enumerable.Range(0, 30).Select(index => new[] { new PdfTableCell("L" + index), new PdfTableCell("R" + index) }));

        byte[] bytes = PdfDocument.Create(Options(190D)).Table(rows, style: style).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.True(pdf.NumberOfPages > 1);
        Assert.All(pdf.GetPages(), page => {
            Assert.Contains("HEAD", page.Text);
            Assert.Single(page.GetImages());
        });
        Assert.Equal(new[] { "Box", "Field" }, PdfInspector.Inspect(bytes).FormFields.Select(field => field.Name).OrderBy(name => name));
        Assert.Equal(2, pdf.GetPages().Sum(page => page.GetAnnotations().Count()));
    }

    // The header rows are 40 and 90 points tall in a text area of 150 points.
    [Theory]
    [InlineData(2, 0D, true, false, 0)]
    [InlineData(1, 0D, true, false, 0)]
    [InlineData(2, 12D, false, false, 0)]
    [InlineData(2, 0D, true, false, 1)]
    [InlineData(2, 0D, true, false, 2)]
    [InlineData(1, 0D, true, true, 1)]
    [InlineData(2, 0D, true, true, 2)]
    public void RepeatedHeaderShowsItsMergedCellsUnlessItsSpacingLeavesNoRoom(int repeatedRows, double cellSpacing, bool repeats,
        bool exactHeights, int orderedRows) {
        var style = Style();
        style.HeaderRowCount = 2;
        style.RepeatHeaderRowCount = repeatedRows;
        style.FitRowsToPage = true;
        style.CellSpacing = OfficeLength.Points(cellSpacing);
        var heights = new List<OfficeLength?> { OfficeLength.Points(40D), OfficeLength.Points(90D) };
        if (exactHeights) style.FixedRowHeights = heights;
        else style.RowMinHeights = heights;
        style.CellFills = new Dictionary<(int Row, int Column), OfficeColor> { [(0, 0)] = OfficeColor.Yellow };
        var rows = new List<PdfTableCell[]> {
            new[] { new PdfTableCell(Array.Empty<PdfTextRun>(), null, rowSpan: 2, blocks: new IPdfBlock[] { Paragraph("MERGED") }),
                orderedRows > 0 ? Cell(Paragraph("UPPER")) : new PdfTableCell("UPPER") },
            new[] { orderedRows > 1 ? Cell(Paragraph("LOWER")) : new PdfTableCell("LOWER") }
        };
        rows.AddRange(Enumerable.Range(0, 5).Select(index => new[] { Cell(Paragraph("BODY" + index)), new PdfTableCell("PEER") }));

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(190D)).Table(rows, style: style).ToBytes());
        Assert.InRange(pdf.NumberOfPages, 2, 6);
        foreach (var page in pdf.GetPages()) {
            int expected = page.Number == 1 || repeats ? 1 : 0;
            Assert.Equal(expected, page.GetWords().Count(word => word.Text == "MERGED"));
            Assert.Equal(expected, page.GetWords().Count(word => word.Text == "UPPER"));
            var fills = page.Paths.Where(path => path.IsFilled && path.FillColor!.ToRGBValues() is { r: 1, g: 1, b: 0 }).ToList();
            Assert.Equal(expected, fills.Count);
            double height = page.Number > 1 && repeatedRows == 1 ? 40D : 130D + cellSpacing;
            Assert.All(fills, fill => Assert.Equal(height, fill.GetBoundingRectangle()!.Value.Height, 1));
            Assert.All(page.Letters, letter => Assert.True(letter.BoundingBox.Bottom >= 19.99D));
        }
        Assert.Equal(5, pdf.GetPages().SelectMany(page => page.GetWords()).Count(word => word.Text.StartsWith("BODY", StringComparison.Ordinal)));
    }

    // The first row is too low for a line, so the merged cell's text starts on the next page.
    [Fact]
    public void MergedCellKeepsItsNamedDestinationWhereItStartsWithoutText() {
        var style = Style();
        style.FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(6D), null };
        style.RowPageBreakBefore = new List<bool> { false, true };
        var rows = new[] {
            new[] { new PdfTableCell(Array.Empty<PdfTextRun>(), null, rowSpan: 2, namedDestinationName: "MergedStart",
                blocks: new IPdfBlock[] { Paragraph("MERGED") }), Cell(Paragraph("UPPER")) },
            new[] { Cell(Paragraph("LOWER")) }
        };

        byte[] bytes = PdfDocument.Create(Options()).Table(rows, style: style).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "MERGED");
        var destination = Assert.Single(PdfInspector.Inspect(bytes).NamedDestinations, item => item.Name == "MergedStart");
        Assert.Equal(1, destination.PageNumber);
        Assert.Equal(380D, destination.DestinationTop!.Value, 3);
    }

    // The lines of eight points run beside a table that starts at the offset from the top of the cell, whichever line
    // it is anchored to, and also when the anchor is on a later page or stands below a padded panel.
    [Theory]
    [InlineData(20D, 5, 0D)]
    [InlineData(20D, 30, 0D)]
    [InlineData(200D, 45, 0D)]
    [InlineData(200D, 5, 0D)]
    [InlineData(60D, 5, 40D)]
    public void TablePlacedFromTheTopOfItsCellStaysBesideTheTextThere(double offset, int anchorLine, double panelPadding) {
        var floating = Style();
        floating.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(100D) };
        floating.FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(24D) };
        floating.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Margin, verticalAnchor: PdfTableAnchor.Margin,
            verticalOffset: OfficeLength.Points(offset));
        var lines = Enumerable.Range(0, 60).Select(index => (IPdfBlock)Paragraph("LINE" + index)).ToList();
        lines.Insert(anchorLine, new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, floating));
        if (panelPadding > 0D) {
            var panel = new ContainerBlock(lines.Take(3).ToArray(), new PdfPanelStyle {
                Padding = new OfficeInsets(OfficeLength.Zero, OfficeLength.Points(panelPadding), OfficeLength.Zero, OfficeLength.Zero),
                SpacingBefore = OfficeLength.Zero, SpacingAfter = OfficeLength.Zero });
            lines.RemoveRange(0, 3);
            lines.Insert(0, panel);
        }

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(190D)).Table(new[] { new[] { Cell(lines.ToArray()) } }, style: Style()).ToBytes());
        Assert.Equal(60, pdf.GetPages().SelectMany(page => page.GetWords()).Count(word => word.Text.StartsWith("LINE", StringComparison.Ordinal)));
        var page = Assert.Single(pdf.GetPages(), candidate => candidate.GetWords().Any(word => word.Text == "INNER"));
        var inner = Assert.Single(page.GetWords(), word => word.Text == "INNER");
        // Three lines stand beside the 24 points of the table, or four when it starts within one.
        var beside = page.GetWords().Where(word => word.Text != "INNER" && word.BoundingBox.Left > 100D).ToList();
        Assert.InRange(beside.Count, 3, 4);
        double top = beside.Max(word => word.Letters[0].StartBaseLine.Y);
        Assert.InRange(top - inner.Letters[0].StartBaseLine.Y, -8D, 8D);
        // The first page's content starts at 168 points; the text stands about eight below the top of its table.
        if (offset < 150D) Assert.InRange(168D - offset - inner.Letters[0].StartBaseLine.Y, 6D, 10D);
    }

    // The nested table fills the cell from its top on both pages, and the floating table stands beside the rows at its depth.
    [Theory]
    [InlineData(0D, 1, "ROW0")]
    [InlineData(196D, 2, "ROW16")]
    public void TablePlacedBesideANestedTableThatContinuesIsDrawnOnce(double offset, int place, string beside) {
        var floating = Style();
        floating.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60D) };
        floating.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Margin, verticalAnchor: PdfTableAnchor.Margin,
            horizontalOffset: OfficeLength.Points(200D), verticalOffset: OfficeLength.Points(offset));
        var nested = Style();
        nested.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(100D) };
        var rows = new TableBlock(Enumerable.Range(0, 20).Select(index => new[] { new PdfTableCell("ROW" + index) }), OfficeAlignment.Left, nested);
        var inner = new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, floating);

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(190D)).Table(new[] { new[] { Cell(rows, inner, Paragraph("END")) } }, style: Style()).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(place, Assert.Single(pdf.GetPages(), page => page.GetWords().Any(word => word.Text == "INNER")).Number);
        double Y(string text) => Assert.Single(pdf.GetPage(place).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;
        Assert.InRange(Y("INNER") - Y(beside), -12D, 12D);
    }

    // The row shows 20 points of its cell: a line and part of the picture, but neither the last line nor the box.
    [Fact]
    public void RowOfExactHeightCutsPicturesLinksAndFields() {
        var style = Style();
        style.FixedRowHeights = new List<OfficeLength?> { OfficeLength.Points(20D) };
        var linked = new RichParagraphBlock(new[] { PdfTextRun.Link("HIDDEN", "https://example.test/") }, OfficeAlignment.Left, null, ParagraphStyle());
        var picture = new PdfTableCellImage(PdfPngTestImages.CreateRgbPng(2, 2), OfficeLength.Points(60D), OfficeLength.Points(60D));
        var cells = new[] {
            new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: new IPdfBlock[] { Paragraph("ONE") }, images: new[] { picture }),
            new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: new IPdfBlock[] { Paragraph("TWO"), Paragraph("THREE"), Paragraph("FOUR"), linked },
                checkBoxes: new[] { new PdfTableCellCheckBox("Hidden") })
        };

        byte[] bytes = PdfDocument.Create(Options()).Table(new[] { cells }, style: style).ToBytes();
        Assert.Empty(PdfInspector.Inspect(bytes).LinkAnnotations);
        Assert.Empty(PdfInspector.Inspect(bytes).FormFields);
        using var pdf = PdfPigDocument.Open(bytes);
        int depth = 0, clipDepth = int.MaxValue;
        var clipped = new List<bool>();
        foreach (var operation in pdf.GetPage(1).Operations) {
            if (operation.Operator == "q") depth++;
            else if (operation.Operator == "Q" && --depth < clipDepth) clipDepth = int.MaxValue;
            else if (operation.Operator is "W" or "W*") clipDepth = Math.Min(clipDepth, depth);
            else if (operation.Operator == "Do") clipped.Add(clipDepth <= depth);
        }
        Assert.Equal(new[] { true }, clipped);
    }

    [Fact]
    public void LinkOfADrawingBesideACellIsNotCutAtTheCell() {
        var style = ParagraphStyle();
        style.AnchoredCanvas = new PdfCanvasBlock(new PdfPageCanvas().Image(PdfPngTestImages.CreateRgbPng(2, 2), OfficeLength.Points(150D), OfficeLength.Zero,
            OfficeLength.Points(40D), OfficeLength.Points(30D), linkUri: "https://example.test/").Items);
        var narrow = Style();
        narrow.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(100D) };
        var text = new RichParagraphBlock(new[] { PdfTextRun.Create("TEXT") }, OfficeAlignment.Left, null, style);

        byte[] bytes = PdfDocument.Create(Options()).Table(new[] { new[] { Cell(text) } }, style: narrow).ToBytes();
        var link = Assert.Single(PdfInspector.Inspect(bytes).LinkAnnotations);
        Assert.Equal((40D, 30D), (Math.Round(link.Width, 1), Math.Round(link.Height, 1)));
    }

    // The first header row is taller than the page, so the header rows no longer repeat and may break like other rows.
    [Fact]
    public void HeaderRowsTooTallToRepeatUseTheRoomLeftOnThePage() {
        var style = Style();
        style.HeaderRowCount = 2;
        style.RepeatHeaderRowCount = 2;
        style.FitRowsToPage = true;
        PdfTableCell Lines(string text, int count) => new(string.Join("\n", Enumerable.Range(0, count).Select(index => text + index)));

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(190D)).Table(
            new[] { new[] { Lines("FIRST", 25) }, new[] { Lines("SECOND", 12) }, new[] { new PdfTableCell("BODY") } }, style: style).ToBytes());
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "FIRST24");
        Assert.Contains(pdf.GetPage(2).GetWords(), word => word.Text == "SECOND0");
        Assert.Equal(38, pdf.GetPages().SelectMany(page => page.GetWords()).Count());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellThatDoesNotWrapKeepsItsLineBesideNestedContent(bool ordered) {
        string text = string.Join(" ", Enumerable.Repeat("WIDE", 12));
        PdfTableCell wide = (ordered ? Cell(Paragraph(text)) : new PdfTableCell(text)).WithNoWrap();
        var style = Style();
        style.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60D), OfficeLength.Points(60D) };

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { Cell(Paragraph("PEER")), wide } }, style: style).ToBytes());
        var words = pdf.GetPage(1).GetWords().Where(word => word.Text == "WIDE").ToList();
        Assert.NotEmpty(words);
        Assert.Single(words.Select(word => Math.Round(word.Letters[0].StartBaseLine.Y, 1)).Distinct());
    }

    // Neither cell has a line of text: one holds a check box, the other the hidden mark of an empty cell.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CellWithoutATextLineKeepsTheDrawingAndBorderOfItsParagraph(bool hiddenMark) {
        var canvas = new PdfCanvasBlock(new PdfPageCanvas().ForegroundImage(PdfPngTestImages.CreateRgbPng(2, 2), 150, 5, 12, 12).Items);
        var paragraph = new PdfTableCellParagraph(Array.Empty<PdfTextRun>()) {
            AnchoredCanvas = canvas, Frame = new PdfTableCellParagraphFrame { Bottom = new PdfTableCellParagraphRule(0D, new[] { 2D }, OfficeColor.Red) }
        };
        var cell = new PdfTableCell(Array.Empty<PdfTextRun>(), new[] { paragraph },
            checkBoxes: hiddenMark ? null : new[] { new PdfTableCellCheckBox("Box") }) { SuppressEmptyLine = hiddenMark };

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { Cell(Paragraph("PEER")), cell } }, style: Style()).ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
        Assert.Contains(pdf.GetPage(1).Paths, path => (path.IsFilled ? path.FillColor : path.StrokeColor)?.ToRGBValues() is { r: 1, g: 0, b: 0 });
    }

    [Fact]
    public void TableThatFloatsInACellIgnoresTheSpacingOfTheTextFlow() {
        (double Inner, double After) Render(double spacing) {
            var floating = Style();
            floating.SpacingBefore = floating.SpacingAfter = OfficeLength.Points(spacing);
            floating.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Flow);
            var nested = new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, floating);
            var document = PdfDocument.Create(Options()).Table(new[] { new[] { Cell(nested) } }, style: Style());
            document.Content.Paragraph("AFTER", style: ParagraphStyle());
            using var pdf = PdfPigDocument.Open(document.ToBytes());
            double Y(string text) => Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.Y;
            return (Y("INNER"), Y("AFTER"));
        }

        Assert.Equal(Render(0D), Render(10D));
    }

    [Fact]
    public void FloatingTableOfOrderedCellsChangesSidesWhereItContinuesOnAnEvenPage() {
        var style = Style();
        style.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(80D) };
        style.Position = new PdfTablePosition(mirrorHorizontalOnEvenPages: true);
        var rows = Enumerable.Range(0, 20).Select(index => new[] { Cell(Paragraph("ROW" + index)) }).ToArray();

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options(190D)).Table(rows, style: style).ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        // The text area is 280 points wide, which leaves 200 beside the table.
        Assert.All(pdf.GetPage(1).GetWords(), word => Assert.Equal(22D, word.Letters[0].StartBaseLine.X, 1));
        Assert.All(pdf.GetPage(2).GetWords(), word => Assert.Equal(222D, word.Letters[0].StartBaseLine.X, 1));
    }

    [Fact]
    public void PageNoteNestedTableContinuesThroughTheSameCellAndTableOwner() {
        var document = PdfDocument.Create(Options(190D));
        var nested = new TableBlock(Enumerable.Range(0, 26).Select(index => new[] {
            new PdfTableCell("NoteRow" + index.ToString("00"))
        }), OfficeAlignment.Left, Style());
        var note = document.Content.DefineFootnote(body => body.Table(new[] {
            new[] { Cell(Paragraph("NoteStart"), nested, Paragraph("NoteEnd")) }
        }, new PdfTableOptions { Style = Style() }));
        document.Content.Paragraph(paragraph => paragraph.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: ParagraphStyle());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        Assert.True(pdf.NumberOfPages > 1);
        foreach (string token in Enumerable.Range(0, 26).Select(index => "NoteRow" + index.ToString("00"))
                     .Concat(new[] { "Reference", "NoteStart", "NoteEnd" }))
            Assert.Single(words, word => word.Text == token);
        Assert.All(pdf.GetPages().SelectMany(page => page.Letters), letter => Assert.True(letter.BoundingBox.Bottom >= 19.99D));
    }

    [Fact]
    public void CellCopyOperationsRetainCapturedNestedStylesAndSourceOrder() {
        var style = Style(); style.MaxWidth = style.PreferredWidth = global::OfficeIMO.OfficeLength.Points(90D); style.PreserveWidth = true;
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("Captured") } }, OfficeAlignment.Left, style);
        PdfTableCell source = Cell(Paragraph("First"), nested, Paragraph("Last"));
        PdfTableCell copy = source.WithNamedDestination("CellTarget").WithNoWrap(false).WithShrinkTextToFit(false).WithViewport(null);
        nested.Style!.MaxWidth = nested.Style.PreferredWidth = global::OfficeIMO.OfficeLength.Points(160D);
        var document = PdfDocument.Create(Options()).Table(new[] { new[] { copy } }, style: Style());

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Contains(pdf.GetPage(1).Paths.Where(path => path.IsStroked).Select(path => path.GetBoundingRectangle()),
            bounds => bounds.HasValue && Math.Abs(bounds.Value.Width - 90D) < .001D);
        string text = string.Concat(pdf.GetPage(1).Letters.Select(letter => letter.Value));
        Assert.True(text.IndexOf("First", StringComparison.Ordinal) < text.IndexOf("Captured", StringComparison.Ordinal));
        Assert.True(text.IndexOf("Captured", StringComparison.Ordinal) < text.IndexOf("Last", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OversizedKeptParagraphInAnOrderedRowContinuesWithoutLosingItsPeers(bool noteTable) {
        var document = PdfDocument.Create(Options(190D));
        var expected = Enumerable.Range(0, 40).Select(index => "KeptLine" + index.ToString("00")).ToArray();
        var runs = new[] { PdfTextRun.Create(string.Join("\n", expected)) };
        var paragraph = new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(8D), lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(10D)),
            widowControl: false, keepTogether: true);
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("NestedPeer") } }, OfficeAlignment.Left, Style());
        var rows = new[] { new[] { new PdfTableCell(runs, new[] { paragraph }), Cell(nested), new PdfTableCell("ShortPeer") } };
        if (noteTable) {
            var note = document.Content.DefineFootnote(body => body.Table(rows, new PdfTableOptions { Style = Style() }));
            document.Content.Paragraph(body => body.AddRuns(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }), style: ParagraphStyle());
        } else document.Content.Table(rows, new PdfTableOptions { Style = Style() });

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.True(pdf.NumberOfPages > 1);
        var words = pdf.GetPages().SelectMany(page => page.GetWords()).ToArray();
        Assert.Equal(expected, words.Where(word => word.Text.StartsWith("KeptLine", StringComparison.Ordinal)).Select(word => word.Text));
        Assert.Single(words, word => word.Text == "NestedPeer");
        Assert.Single(words, word => word.Text == "ShortPeer");
        Assert.All(pdf.GetPages().SelectMany(page => page.Letters), letter => Assert.True(letter.BoundingBox.Bottom >= 19.99D));
    }

    [Fact]
    public void FittingKeptParagraphInAnOrderedRowMovesTogetherWhenTheCurrentFrameIsShort() {
        var document = PdfDocument.Create(Options(190D));
        document.Content.Paragraph("Prefix", style: ParagraphStyle());
        document.Content.Spacer(global::OfficeIMO.OfficeLength.Points(80D));
        var expected = Enumerable.Range(0, 6).Select(index => "FittingLine" + index.ToString("00")).ToArray();
        var runs = new[] { PdfTextRun.Create(string.Join("\n", expected)) };
        var paragraph = new PdfTableCellParagraph(runs, fontSize: global::OfficeIMO.OfficeLength.Points(8D), lineSpacing: PdfLineSpacing.Exact(global::OfficeIMO.OfficeLength.Points(10D)),
            widowControl: false, keepTogether: true);
        var nested = new TableBlock(new[] { new[] { new PdfTableCell("FittingPeer") } }, OfficeAlignment.Left, Style());
        document.Content.Table(new[] { new[] { new PdfTableCell(runs, new[] { paragraph }), Cell(nested) } }, new PdfTableOptions { Style = Style() });

        using var pdf = PdfPigDocument.Open(document.ToBytes());
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.DoesNotContain("FittingLine", pdf.GetPage(1).Text, StringComparison.Ordinal);
        Assert.DoesNotContain("FittingPeer", pdf.GetPage(1).Text, StringComparison.Ordinal);
        var words = pdf.GetPage(2).GetWords().ToArray();
        Assert.Equal(expected, words.Where(word => word.Text.StartsWith("FittingLine", StringComparison.Ordinal)).Select(word => word.Text));
        Assert.Single(words, word => word.Text == "FittingPeer");
    }

    [Fact]
    public void UnsupportedOrderedCellReferencesAreRejectedBeforeTheirNotesCanBeLost() {
        var document = PdfDocument.Create(Options());
        var note = document.Content.DefineFootnote(body => body.Paragraph("RequiredNote"));
        var reference = new RichParagraphBlock(new[] { PdfTextRun.Create("Reference").WithFootnoteReference(note) }, OfficeAlignment.Left, null, ParagraphStyle());
        document.Content.Table(new[] { new[] { Cell(reference) } }, new PdfTableOptions { Style = Style() });

        Assert.Throws<NotSupportedException>(() => document.ToBytes());
    }

    [Fact]
    public void NestedTopAnchoredTableLeavesPrecedingTextReadable() {
        var innerStyle = Style();
        innerStyle.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(110D) };
        innerStyle.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Margin, verticalAnchor: PdfTableAnchor.Margin);
        var inner = new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, innerStyle);
        var middleStyle = Style();
        middleStyle.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(180D) };
        middleStyle.Position = new PdfTablePosition();
        var middle = new TableBlock(new[] { new[] { Cell(Paragraph("BEFORE"), inner) } }, OfficeAlignment.Left, middleStyle);

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { Cell(middle) } }, style: Style()).ToBytes());
        var words = pdf.GetPage(1).GetWords().ToArray();
        var before = Assert.Single(words, word => word.Text == "BEFORE");
        var table = Assert.Single(words, word => word.Text == "INNER");
        Assert.True(before.BoundingBox.Bottom > table.BoundingBox.Top || before.BoundingBox.Left > table.BoundingBox.Right);
    }

    [Fact]
    public void SingleLineBesideAFloatingTableIsIndentedOnce() {
        var floating = Style();
        floating.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60D) };
        floating.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Margin, verticalAnchor: PdfTableAnchor.Margin,
            horizontalOffset: OfficeLength.Points(200D));
        var inner = new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, floating);
        var indented = ParagraphStyle();
        indented.FirstLineIndent = OfficeLength.Points(30D);
        var line = new RichParagraphBlock(new[] { PdfTextRun.Create("LINE") }, OfficeAlignment.Left, null, indented);

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { Cell(inner, line) } }, style: Style()).ToBytes());
        // The margin, the cell's padding and the indent.
        Assert.Equal(52D, Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "LINE").Letters[0].StartBaseLine.X, 1);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(2)]
    public void TableOnTheOutsideOfItsCellFollowsThePageSide(int page) {
        var floating = Style();
        floating.ColumnWidths = new List<OfficeLength?> { OfficeLength.Points(60D) };
        floating.Position = new PdfTablePosition(horizontalAnchor: PdfTableAnchor.Margin, verticalAnchor: PdfTableAnchor.Margin,
            horizontalAlignment: OfficeAlignment.Right, mirrorHorizontalOnEvenPages: true);
        var inner = new TableBlock(new[] { new[] { new PdfTableCell("INNER") } }, OfficeAlignment.Left, floating);
        PdfDocument document = PdfDocument.Create(Options());
        if (page == 2) document.Paragraph(text => text.AddText("FIRST")).PageBreak();

        using var pdf = PdfPigDocument.Open(document.Table(new[] { new[] { Cell(inner, Paragraph("TEXT")) } }, style: Style()).ToBytes());
        double X(string text) => Assert.Single(pdf.GetPage(page).GetWords(), word => word.Text == text).Letters[0].StartBaseLine.X;
        Assert.Equal(page == 1, X("INNER") > X("TEXT"));
    }

    // The first row can't show the picture, so it falls into the second, whose exact height cuts it.
    [Fact]
    public void MergedCellEndingInARowOfExactHeightCutsItsPicture() {
        var style = Style();
        style.FixedRowHeights = new List<OfficeLength?> { null, OfficeLength.Points(20D) };
        style.RowPageBreakBefore = new List<bool> { false, true };
        var picture = new ImageBlock(PdfPngTestImages.CreateRgbPng(2, 2), 60D, 60D, new OfficeImageInfo(OfficeImageFormat.Png, 2, 2));
        var merged = new PdfTableCell(Array.Empty<PdfTextRun>(), null, rowSpan: 2, blocks: new IPdfBlock[] { picture });
        var rows = new[] { new[] { merged, Cell(Paragraph("A")) }, new[] { Cell(Paragraph("B")) } };

        byte[] bytes = PdfDocument.Create(Options()).Table(rows, style: style).ToBytes();
        using var pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        int depth = 0, clipDepth = int.MaxValue;
        var clipped = new List<bool>();
        foreach (var operation in pdf.GetPage(2).Operations) {
            if (operation.Operator == "q") depth++;
            else if (operation.Operator == "Q" && --depth < clipDepth) clipDepth = int.MaxValue;
            else if (operation.Operator is "W" or "W*") clipDepth = Math.Min(clipDepth, depth);
            else if (operation.Operator == "Do") clipped.Add(clipDepth <= depth);
        }
        Assert.Equal(new[] { true }, clipped);
    }

    [Fact]
    public void MergedHeaderCellThatHoldsBlocksIsTaggedAsAHeader() {
        var style = Style();
        style.HeaderRowCount = 2;
        var merged = new PdfTableCell(Array.Empty<PdfTextRun>(), null, rowSpan: 2, blocks: new IPdfBlock[] { Paragraph("MERGED") });
        var rows = new[] {
            new[] { merged, Cell(Paragraph("TOP")) }, new[] { Cell(Paragraph("BELOW")) }, new[] { Cell(Paragraph("A")), Cell(Paragraph("B")) }
        };

        byte[] bytes = PdfDocument.Create(Options()).TaggedPdfCatalogMarkers().Table(rows, style: style).ToBytes();
        var elements = Assert.IsType<PdfTaggedContentInfo>(PdfInspector.Inspect(bytes).TaggedContent).StructureElements;
        Assert.Equal(3, elements.Count(element => element.StructureType == "TH"));
        Assert.Equal(2, elements.Count(element => element.StructureType == "TD"));
    }

    [Fact]
    public void ParagraphThatOnlyAnchorsADrawingPaintsIt() {
        var style = ParagraphStyle();
        style.AnchoredCanvas = new PdfCanvasBlock(new PdfPageCanvas().Image(PdfPngTestImages.CreateRgbPng(2, 2), OfficeLength.Points(50D), OfficeLength.Zero,
            OfficeLength.Points(40D), OfficeLength.Points(30D)).Items);
        var anchor = new RichParagraphBlock(Array.Empty<PdfTextRun>(), OfficeAlignment.Left, null, style);

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Table(new[] { new[] { Cell(anchor, Paragraph("TEXT")) } }, style: Style()).ToBytes());
        Assert.Single(pdf.GetPage(1).GetImages());
    }

    [Theory]
    [InlineData(new[] { false, true }, 1, 2)]
    [InlineData(new[] { true, false }, 2, 2)]
    public void FloatingTableOfOrderedCellsStartsAPageAtItsRows(bool[] breaks, int first, int second) {
        var style = Style();
        style.RowPageBreakBefore = breaks;
        style.Position = new PdfTablePosition(verticalAnchor: PdfTableAnchor.Flow);
        var rows = new[] { new[] { Cell(Paragraph("ONE")) }, new[] { Cell(Paragraph("TWO")) } };

        using var pdf = PdfPigDocument.Open(PdfDocument.Create(Options()).Paragraph(text => text.AddText("BEFORE")).Table(rows, style: style).ToBytes());
        int Page(string text) => Assert.Single(pdf.GetPages(), page => page.GetWords().Any(word => word.Text == text)).Number;
        Assert.Equal((first, second), (Page("ONE"), Page("TWO")));
    }

    private static PdfTableCell Cell(params IPdfBlock[] blocks) =>
        new PdfTableCell(Array.Empty<PdfTextRun>(), null, blocks: blocks);

    private static RichParagraphBlock Paragraph(string text) =>
        new(new[] { PdfTextRun.Create(text) }, OfficeAlignment.Left, null, ParagraphStyle());

    private static PdfParagraphStyle ParagraphStyle() => new() { FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D, SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D) };

    private static PdfTableStyle Style() => new() {
        FontSize = global::OfficeIMO.OfficeLength.Points(8D), LineHeight = 1D, CellPaddingLeft = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingRight = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingTop = global::OfficeIMO.OfficeLength.Points(2D), CellPaddingBottom = global::OfficeIMO.OfficeLength.Points(2D),
        BorderColor = global::OfficeIMO.OfficeColor.Black, BorderWidth = global::OfficeIMO.OfficeLength.Points(.5D), HeaderRowCount = 0,
        AllowRowBreakAcrossPages = true, SpacingBefore = global::OfficeIMO.OfficeLength.Points(0D), SpacingAfter = global::OfficeIMO.OfficeLength.Points(0D)
    };

    private static PdfCreateOptions Options(double height = 400D) => new() {
        PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(height)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(20D), Right = global::OfficeIMO.OfficeLength.Points(20D), Top = global::OfficeIMO.OfficeLength.Points(20D), Bottom = global::OfficeIMO.OfficeLength.Points(20D) }
        }, DefaultFont = PdfStandardFont.Helvetica, DefaultFontSize = global::OfficeIMO.OfficeLength.Points(8D)
    };
}
