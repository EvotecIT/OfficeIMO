using System.Xml;

namespace OfficeIMO.Word;

public sealed partial class WordDocumentWriter {
    private static readonly char[] InlineSeparators = ['\r', '\n', '\t'];
    private bool _previousBlockWasTable;

    /// <summary>Writes one paragraph of text to the open document body.</summary>
    public void WriteParagraph(string text, WordWriterParagraphOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(text);
        EnterWrite(cancellationToken);
        try {
            WriteParagraphCore(_body!, text, options);
            _previousBlockWasTable = false;
        } catch {
            _failed = true;
            throw;
        } finally {
            ExitWrite();
        }
    }

    /// <summary>Writes a paragraph from a sequence of formatted runs, enumerated once.</summary>
    public void WriteFormattedParagraph(IEnumerable<WordWriterRun> runs, WordWriterParagraphOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(runs);
        WriteContent(cancellationToken, xml => {
            StartParagraph(xml, options);
            foreach (WordWriterRun run in runs) {
                cancellationToken.ThrowIfCancellationRequested();
                ArgumentNullException.ThrowIfNull(run);
                WriteRun(xml, run.Text, run.Options);
            }
            xml.WriteEndElement();
        });
    }

    /// <summary>Writes a rectangular table from a sequence of text rows, retaining only the current row.</summary>
    /// <remarks>Each table cell contains one paragraph. The first row supplies the column count.</remarks>
    public void WriteTable(IEnumerable<IReadOnlyList<string>> rows, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(rows);
        WriteContent(cancellationToken, xml => {
            using var enumerator = rows.GetEnumerator();
            if (!enumerator.MoveNext()) throw new ArgumentException("A table must have at least one row.", nameof(rows));
            int columns = enumerator.Current?.Count ?? 0;
            if (columns is < 1 or > 63) throw new ArgumentException("A table must have between 1 and 63 columns.", nameof(rows));
            // Word treats adjacent tables with the same style as one table.
            if (_previousBlockWasTable) WriteParagraphCore(xml, string.Empty, null);
            Start(xml, "tbl");
            Start(xml, "tblPr");
            Start(xml, "tblW");
            Attribute(xml, "w", "0");
            Attribute(xml, "type", "auto");
            xml.WriteEndElement();
            xml.WriteEndElement();
            Start(xml, "tblGrid");
            for (int column = 0; column < columns; column++) {
                Start(xml, "gridCol");
                Attribute(xml, "w", Number(8640 / columns));
                xml.WriteEndElement();
            }
            xml.WriteEndElement();

            do {
                cancellationToken.ThrowIfCancellationRequested();
                IReadOnlyList<string>? row = enumerator.Current;
                if (row == null || row.Count != columns)
                    throw new ArgumentException("Each table row must have the same number of cells.", nameof(rows));
                Start(xml, "tr");
                for (int column = 0; column < columns; column++)
                    WriteTableCell(xml, row[column], cancellationToken);
                xml.WriteEndElement();
            } while (enumerator.MoveNext());
            xml.WriteEndElement();
        }, isTable: true);
    }

    /// <summary>Closes this section and continues streaming the next section.</summary>
    /// <remarks>Word stores the section break on its own paragraph. Supply the final section to <see cref="Complete"/>.</remarks>
    public void WriteSectionBreak(WordWriterSectionOptions section, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(section);
        WriteContent(cancellationToken, xml => {
            Start(xml, "p");
            Start(xml, "pPr");
            WriteSectionProperties(section);
            xml.WriteEndElement();
            xml.WriteEndElement();
        });
    }

    private void WriteContent(CancellationToken token, Action<XmlWriter> operation, bool isTable = false) {
        EnterWrite(token);
        try {
            operation(_body!);
            _previousBlockWasTable = isTable;
        } catch {
            _failed = true;
            throw;
        } finally {
            ExitWrite();
        }
    }

    private void WriteTableCell(XmlWriter xml, string text, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(text);
        Start(xml, "tc");
        WriteParagraphCore(xml, text, null);
        xml.WriteEndElement();
    }

    private void WriteParagraphCore(XmlWriter xml, string text, WordWriterParagraphOptions? options) {
        StartParagraph(xml, options);
        WriteRun(xml, text, null);
        xml.WriteEndElement();
    }

    private void StartParagraph(XmlWriter xml, WordWriterParagraphOptions? options) {
        Start(xml, "p");
        if (options == null || (options.StyleId == null && options.ListId == null)) return;
        Start(xml, "pPr");
        if (options.StyleId is string style) {
            RequireStyle(style, paragraph: true);
            Val(xml, "pStyle", style);
        }
        if (options.ListId is int list) {
            if (list <= 0 || list > _lists.Count)
                throw new ArgumentOutOfRangeException(nameof(options.ListId), "Declare this list before using it.");
            Start(xml, "numPr");
            Val(xml, "ilvl", "0");
            Val(xml, "numId", Number(list));
            xml.WriteEndElement();
        }
        xml.WriteEndElement();
    }

    private void WriteRun(XmlWriter xml, string text, WordWriterRunOptions? options) {
        Start(xml, "r");
        if (options != null) {
            if (options.StyleId is string style) RequireStyle(style, paragraph: false);
            WriteRunProperties(xml, options);
        }

        int start = 0;
        int index = text.IndexOfAny(InlineSeparators);
        while (index >= 0) {
            if (index > start) WriteText(xml, text.Substring(start, index - start));
            Start(xml, text[index] == '\t' ? "tab" : "br");
            xml.WriteEndElement();
            if (text[index] == '\r' && index + 1 < text.Length && text[index + 1] == '\n') index++;
            start = index + 1;
            index = text.IndexOfAny(InlineSeparators, start);
        }
        if (start < text.Length) WriteText(xml, start == 0 ? text : text.Substring(start));
        xml.WriteEndElement();
    }

    private static void WriteText(XmlWriter xml, string value) {
        Start(xml, "t");
        xml.WriteAttributeString("xml", "space", Xml, "preserve");
        xml.WriteString(value);
        xml.WriteEndElement();
    }

    private static void WriteRunProperties(XmlWriter xml, WordWriterRunOptions format) {
        Start(xml, "rPr");
        if (format.StyleId is string style) Val(xml, "rStyle", style);
        if (format.FontFamily is string family) {
            ArgumentException.ThrowIfNullOrWhiteSpace(family);
            Start(xml, "rFonts");
            Attribute(xml, "ascii", family);
            Attribute(xml, "hAnsi", family);
            xml.WriteEndElement();
        }
        if (format.Bold is bool bold) {
            Val(xml, "b", bold ? "1" : "0");
            Val(xml, "bCs", bold ? "1" : "0");
        }
        if (format.Italic is bool italic) {
            Val(xml, "i", italic ? "1" : "0");
            Val(xml, "iCs", italic ? "1" : "0");
        }
        if (format.Color is OfficeColor color) Val(xml, "color", color.Resolve(OfficeTheme.Default).ToRgbHex());
        if (format.FontSize is OfficeLength size) {
            long halfPoints = (long)Math.Round(size.ToPoints() * 2);
            if (halfPoints is < 2 or > 1638) throw new ArgumentOutOfRangeException(nameof(format.FontSize));
            Val(xml, "sz", Number(halfPoints));
        }
        if (format.Underline is bool underline) Val(xml, "u", underline ? "single" : "none");
        xml.WriteEndElement();
    }

    private void WriteSectionProperties(WordWriterSectionOptions section) {
        string type = section.BreakType.ToOpenXmlToken();
        long width = section.PageWidth.ToTwips();
        long height = section.PageHeight.ToTwips();
        long margin = section.Margin.ToTwips();
        if (section.Orientation is not (OfficePageOrientation.Portrait or OfficePageOrientation.Landscape))
            throw new ArgumentOutOfRangeException(nameof(section.Orientation));
        bool landscape = section.Orientation == OfficePageOrientation.Landscape;
        if (landscape) (width, height) = (height, width);
        if (width is <= 0 or > 31680 || height is <= 0 or > 31680 || margin < 0 || margin >= Math.Min(width, height) / 2)
            throw new ArgumentOutOfRangeException(nameof(section), "The paper size and margins must leave room for content.");

        XmlWriter xml = _body!;
        Start(xml, "sectPr");
        WriteStoryReference(xml, section.Header, header: true);
        WriteStoryReference(xml, section.Footer, header: false);
        Val(xml, "type", type);
        Start(xml, "pgSz");
        Attribute(xml, "w", Number(width));
        Attribute(xml, "h", Number(height));
        if (landscape) Attribute(xml, "orient", "landscape");
        xml.WriteEndElement();

        Start(xml, "pgMar");
        string margins = Number(margin);
        Attribute(xml, "top", margins);
        Attribute(xml, "right", margins);
        Attribute(xml, "bottom", margins);
        Attribute(xml, "left", margins);
        Attribute(xml, "header", Number(Math.Min(margin, 720)));
        Attribute(xml, "footer", Number(Math.Min(margin, 720)));
        Attribute(xml, "gutter", "0");
        xml.WriteEndElement();
        xml.WriteEndElement();
    }
}
