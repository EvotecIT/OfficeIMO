using System.Xml.Linq;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Rdl;

internal sealed partial class RdlWriter {
    private XElement[] WriteSection(ReportSection section, string location) {
        _token.ThrowIfCancellationRequested();
        if ((section.PageBands is { } bands && !IsRdlPageBands(bands)) || section.UseStandardFontMetrics || section.HasAnchoredDrawings) {
            throw new ReportException("RDL_EXPORT_SECTION", location, "The report section contains page or placement behavior outside the RDL export profile.");
        }
        double bodyWidth = section.DeclaredBodyWidth ?? section.Width - section.LeftMargin - section.RightMargin;
        if (section.DeclaredBodyWidth is null) {
            _diagnostics.Add(new OfficeDiagnostic("RDL_EXPORT_INFERRED_WIDTH", OfficeDiagnosticSeverity.Information,
                "The original body width is unavailable. The printable page width is used.", location,
                lossKind: OfficeConversionLossKind.Approximation));
        }
        if (bodyWidth > section.Width - section.LeftMargin - section.RightMargin + 0.001 ||
            section.TopMargin + section.BottomMargin >= section.Height) {
            throw new ReportException("RDL_EXPORT_SIZE", location, "The paper and margins do not admit the report body.");
        }
        var body = new XElement(_ns + "Body", Size("Height", section.BodyHeight, location));
        if (section.Items.Count != 0) {
            body.AddFirst(new XElement(_ns + "ReportItems", section.Items.Select(item => WriteItem(item, location))));
        }
        return new[] { body, Size("Width", bodyWidth, location),
            new XElement(_ns + "Page", Size("PageWidth", section.Width, location, positive: true),
                Size("PageHeight", section.Height, location, positive: true),
                Size("LeftMargin", section.LeftMargin, location), Size("RightMargin", section.RightMargin, location),
                Size("TopMargin", section.TopMargin, location), Size("BottomMargin", section.BottomMargin, location),
                WritePageBand("PageHeader", section.PageBands?.Header, location), WritePageBand("PageFooter", section.PageBands?.Footer, location)) };
    }

    private static bool IsRdlPageBands(ReportPageBands bands) => bands.FirstPageHeader.SequenceEqual(bands.Header)
        && bands.Header.Count <= 1 && bands.Footer.Count <= 1
        && bands.Header.Concat(bands.Footer).All(item => item is ReportPositionedBandItem { HidesContent: RdlReader.RdlPageBandVisibility });

    private XElement? WritePageBand(string name, IReadOnlyList<ReportItem>? bands, string location) {
        if (bands is not { Count: 1 }) return null;
        var band = (ReportPositionedBandItem)bands[0];
        var visibility = (RdlReader.RdlPageBandVisibility)band.HidesContent!;
        return new XElement(_ns + name, Size("Height", band.Rectangle.Height, location),
            new XElement(_ns + "PrintOnFirstPage", visibility.OnFirstPage), new XElement(_ns + "PrintOnLastPage", visibility.OnLastPage),
            visibility.BetweenSections ? new XElement(_ns + "PrintBetweenSections", true) : null,
            band.Items.Count == 0 ? null : new XElement(_ns + "ReportItems", band.Items.Select(item => WriteItem(item, location))));
    }

    private XElement WriteImage(ReportImageItem image, string name) => new(_ns + "Image", new XAttribute("Name", name),
        new XElement(_ns + "Source", "Embedded"), new XElement(_ns + "Value", image.ResourceName),
        new XElement(_ns + "Sizing", image.KeptAspectRatio is null ? "Fit" : "FitProportional"),
        WriteRectangle(image.Rectangle, name),
        image.ToolTip is null ? null : new XElement(_ns + "ToolTip", image.ToolTip));

    private XElement WriteItem(ReportItem item, string location) {
        _token.ThrowIfCancellationRequested();
        return item switch {
            ReportTextItem text => WriteTextbox(text, text.Name ?? AnonymousName("Textbox")),
            ReportTableItem table => WriteTablix(table),
            ReportImageItem { ResourceName: not null } image => WriteImage(image, image.Name ?? AnonymousName("Image")),
            _ => throw new ReportException("RDL_EXPORT_ITEM", location, "The item has no qualified RDL representation.")
        };
    }

    private XElement WriteTextbox(ReportTextItem text, string name) {
        if (text.HasExtendedFormatting || text.Alignment != ReportTextAlignment.NumericRight || text.Runs.Count == 0) {
            throw new ReportException("RDL_EXPORT_TEXTBOX", name, "The textbox contains presentation behavior outside the qualified RDL profile.");
        }
        if (!(text.FontSize >= 1 && text.FontSize <= 200)) {
            throw new ReportException("RDL_EXPORT_FONT_SIZE", name, "RDL text requires a font size from 1 to 200 points.");
        }
        var runs = text.Runs.Select(run => new XElement(_ns + "TextRun", WriteExpression("Value", run, name),
            new XElement(_ns + "Style", Size("FontSize", text.FontSize, name, positive: true))));
        return new XElement(_ns + "Textbox", new XAttribute("Name", name),
            new XElement(_ns + "Paragraphs", new XElement(_ns + "Paragraph", new XElement(_ns + "TextRuns", runs))),
            text.Grows ? new XElement(_ns + "CanGrow", true) : null,
            text.KeepsTogether ? new XElement(_ns + "KeepTogether", true) : null,
            WriteRectangle(text.Rectangle, name));
    }

    private XElement WriteTablix(ReportTableItem table) {
        var columns = table.Columns.Select(width => new XElement(_ns + "TablixColumn", Size("Width", width, table.Name, positive: true)));
        var rows = table.Rows.Select(row => new XElement(_ns + "TablixRow", Size("Height", row.Height, table.Name, positive: true),
            new XElement(_ns + "TablixCells", row.Cells.Select(item => new XElement(_ns + "TablixCell",
                new XElement(_ns + "CellContents", WriteItem(item, table.Name)))))));
        return new XElement(_ns + "Tablix", new XAttribute("Name", table.Name),
            new XElement(_ns + "TablixBody", new XElement(_ns + "TablixColumns", columns), new XElement(_ns + "TablixRows", rows)),
            new XElement(_ns + "TablixColumnHierarchy", new XElement(_ns + "TablixMembers",
                table.Columns.Select(_ => new XElement(_ns + "TablixMember")))),
            new XElement(_ns + "TablixRowHierarchy", WriteMembers(table.Members)),
            table.Dataset is null ? null : new XElement(_ns + "DataSetName", table.Dataset),
            WriteRectangle(table.Rectangle, table.Name));
    }

    private XElement WriteMembers(IReadOnlyList<ReportRowGroup> members) =>
        new(_ns + "TablixMembers", members.Select(WriteMember));

    private XElement WriteMember(ReportRowGroup member) {
        _token.ThrowIfCancellationRequested();
        return new XElement(_ns + "TablixMember",
            member.Name is null ? null : new XElement(_ns + "Group", new XAttribute("Name", member.Name),
                member.Key is null ? null : new XElement(_ns + "GroupExpressions", WriteExpression("GroupExpression", member.Key, member.Name))),
            member.Sort is { } sort ? new XElement(_ns + "SortExpressions", new XElement(_ns + "SortExpression",
                WriteExpression("Value", sort.Value, member.Name!),
                new XElement(_ns + "Direction", sort.Descending ? "Descending" : "Ascending"))) : null,
            member.Children.Count == 0 ? null : WriteMembers(member.Children),
            member.KeepTogether ? new XElement(_ns + "KeepTogether", "true") : null);
    }

    private XElement[] WriteRectangle(ReportRectangle rectangle, string location) => new[] {
        Size("Left", rectangle.Left, location), Size("Top", rectangle.Top, location),
        Size("Width", rectangle.Width, location), Size("Height", rectangle.Height, location)
    };

    private XElement WriteExpression(string name, ReportExpression source, string location) {
        _token.ThrowIfCancellationRequested();
        if (!RdlReader.TryGetExportExpression(source, out bool constant) || (constant && name != "Value")) {
            throw new ReportException("RDL_EXPORT_EXPRESSION", location, "The expression has no qualified RDL translation.");
        }
        return new XElement(_ns + name, constant ? new XAttribute("EvaluationMode", "Constant") : null, source.Source);
    }

    private void RegisterItemNames(ReportItem item, int depth) {
        _token.ThrowIfCancellationRequested();
        CheckDepth(depth);
        switch (item) {
            case ReportTextItem { Name: { } name }:
                RegisterName(name, "Textbox");
                break;
            case ReportImageItem { Name: { } name }:
                RegisterName(name, "Image");
                break;
            case ReportPositionedBandItem band:
                foreach (var child in band.Items) RegisterItemNames(child, depth + 1);
                break;
            case ReportTableItem table:
                RegisterName(table.Name, "Tablix");
                foreach (var member in table.Members) RegisterGroupNames(member, depth + 1);
                foreach (var row in table.Rows) {
                    foreach (var cell in row.Cells) RegisterItemNames(cell, depth + 1);
                }
                break;
        }
    }

    private void RegisterGroupNames(ReportRowGroup member, int depth) {
        _token.ThrowIfCancellationRequested();
        CheckDepth(depth);
        if (member.Name is not null) RegisterName(member.Name, "Group");
        foreach (var child in member.Children) RegisterGroupNames(child, depth + 1);
    }

    private static void CheckDepth(int depth) {
        if (depth > RdlXmlDepthReader.MaximumDepth) {
            throw new ReportException("RDL_EXPORT_LIMIT", "Layout", "The report layout exceeds the RDL export nesting limit.");
        }
    }
}
