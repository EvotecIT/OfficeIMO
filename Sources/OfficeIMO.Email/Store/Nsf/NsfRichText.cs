namespace OfficeIMO.Email.Store;

/// <summary>Projects Notes rich text (composite records) to plain text and basic HTML.</summary>
internal sealed class NsfRichText {
    // The high byte tells how the record length is stored, because the same signature can have two meanings.
    private const int Paragraph = 0x0181;
    private const int ParagraphStyle = 0xFF82;
    private const int ParagraphStyleReference = 0x0183;
    private const int TextRun = 0xFF85;
    private const int DocumentLink = 0xFF91;
    private const int Graphic = 0x0099;
    private const int ImageHeader = 0x007D;
    private const int ImageSegment = 0x007C;
    private const int TableBegin = 0x01A3;
    private const int TableCell = 0x01A4;
    private const int TableEnd = 0x01A5;
    private const int NestedTableBegin = 0x01CF;
    private const int NestedTableCell = 0x01D0;
    private const int NestedTableEnd = 0x01D1;
    private const int SectionTitle = 0xFFAC;
    private const int HotspotBegin = 0xFFAD;
    private const int HotspotEnd = 0x01AE;
    private const int ObjectHotspotBegin = 0xFFA9;
    private const int ObjectHotspotEnd = 0x01AA;

    private const int LinkHotspotType = 11;
    private const int FileHotspotType = 4;
    private const uint LinkAddressFlag = 0x1000;
    private const uint SectionColorFlag = 0x04000000;
    private const uint SectionFormulaFlag = 0x2000;
    private const int BulletFlag = 0x0400;
    private const int NumberFlag = 0x1000;
    private const int MaximumNesting = 64;

    private readonly long _maximumLength;
    private readonly StringBuilder _text = new StringBuilder();
    private readonly StringBuilder _html = new StringBuilder();
    private readonly Dictionary<int, int> _styles = new Dictionary<int, int>();
    private readonly Stack<TableState> _tables = new Stack<TableState>();
    private readonly Stack<bool> _hotspots = new Stack<bool>();
    private readonly List<NsfRichTextImage> _images = new List<NsfRichTextImage>();
    private MemoryStream? _image;
    private long _imageLength;
    private bool _graphicPending;
    private bool _inFileIcon;
    private bool _fileIconHasGraphic;
    private int _styleFlags;
    private int _listNumber;
    private bool _inParagraph;
    private bool _hasContent;
    private bool _emptyParagraph;
    private bool _lineBreakPending;
    private long _imageBytes;
    private bool _hasUnknownCharacters;

    /// <param name="maximumLength">Most bytes the decoded text and pictures may use.</param>
    internal NsfRichText(long maximumLength) => _maximumLength = maximumLength;

    internal IReadOnlyList<NsfRichTextImage> Images => _images;
    internal bool HasUnknownCharacters => _hasUnknownCharacters;
    /// <summary>True when links to other Notes documents were left out.</summary>
    internal bool HasDocumentLinks { get; private set; }
    /// <summary>Pictures in formats other than GIF, JPEG, PNG and BMP files, which are left out.</summary>
    internal int UnsupportedImageCount { get; private set; }
    /// <summary>True when a record had an invalid size, or a picture or file icon was incomplete, so content can be missing.</summary>
    internal bool IsDamaged { get; private set; }

    /// <summary>Appends one item. Long bodies continue in further items of the same name.</summary>
    internal void Append(NsfValue value, CancellationToken cancellationToken) {
        byte[] bytes = value.Bytes;
        int offset = value.Start;
        while (offset + 2 <= bytes.Length) {
            cancellationToken.ThrowIfCancellationRequested();
            int form = bytes[offset + 1] is 0 or 0xFF ? bytes[offset + 1] : 1;
            int headerLength = form == 0xFF ? 4 : form == 0 ? 6 : 2;
            if (offset + headerLength > bytes.Length) break;
            long length = form == 0xFF ? EmailBinary.ReadUInt16(bytes, offset + 2)
                : form == 0 ? EmailBinary.ReadUInt32(bytes, offset + 2) : bytes[offset + 1];
            if (length < headerLength || length > bytes.Length - offset) break;
            AppendRecord(form << 8 | bytes[offset], bytes, offset + headerLength, (int)length - headerLength);
            CheckLength();
            offset += (int)length;
            if (offset % 2 != value.Start % 2) offset++;
        }
        if (offset < bytes.Length) IsDamaged = true;
    }

    /// <summary>Completes the last picture and file icon. Call this after the last item.</summary>
    internal void Finish() {
        FinishImage();
        if (_graphicPending) UnsupportedImageCount++;
        _graphicPending = false;
        if (_inFileIcon) EndDamagedFileIcon();
    }

    internal string GetText() {
        Finish();
        return _text.ToString().TrimEnd('\r', '\n');
    }

    internal string GetHtml() {
        Finish();
        CloseParagraph();
        while (_tables.Count > 0) EndTable();
        return "<html><body><div style=\"white-space:pre-wrap\">" + _html + "</div></body></html>";
    }

    private void AppendRecord(int type, byte[] bytes, int offset, int length) {
        if (type != ImageSegment) FinishImage();
        // A picture starts with a graphic record. Without an image header its format is older than image files in Notes.
        if (_graphicPending && type != ImageHeader) UnsupportedImageCount++;
        _graphicPending = false;
        // The place of an attachment shows an icon with the file name. The file itself is an attachment of the message.
        if (_inFileIcon) {
            // An icon is one graphic inside a paragraph, so the next paragraph, icon or graphic shows that its end is missing.
            if (type is Paragraph or ObjectHotspotBegin || type == Graphic && _fileIconHasGraphic) {
                EndDamagedFileIcon();
            } else if (type is Graphic or ImageHeader or ImageSegment) {
                _fileIconHasGraphic |= type == Graphic;
                return;
            }
        }
        _graphicPending = type == Graphic;
        switch (type) {
            case Paragraph:
                StartParagraph();
                break;
            case ParagraphStyle:
                if (length >= 60) _styles[EmailBinary.ReadUInt16(bytes, offset)] = EmailBinary.ReadUInt16(bytes, offset + 58);
                break;
            case ParagraphStyleReference:
                if (length >= 2) {
                    _styles.TryGetValue(EmailBinary.ReadUInt16(bytes, offset), out _styleFlags);
                    if ((_styleFlags & NumberFlag) == 0 || (_styleFlags & BulletFlag) != 0) _listNumber = 0;
                }
                break;
            case TextRun:
                if (length > 4) {
                    AppendText(NsfText.Decode(bytes, offset + 4, length - 4, ref _hasUnknownCharacters), bytes[offset + 1]);
                }
                break;
            case DocumentLink:
                HasDocumentLinks = true;
                break;
            case ImageHeader:
                _image = new MemoryStream();
                _imageLength = length >= 10 ? EmailBinary.ReadUInt32(bytes, offset + 6) : 0;
                break;
            case ImageSegment:
                if (_image != null && length > 4) {
                    int count = Math.Min(EmailBinary.ReadUInt16(bytes, offset), length - 4);
                    _image.Write(bytes, offset + 4, count);
                } else {
                    IsDamaged = true;
                }
                break;
            case TableBegin:
            case NestedTableBegin:
                if (_tables.Count >= MaximumNesting) { IsDamaged = true; break; }
                CloseParagraph();
                _html.Append("<table border=\"1\">");
                _tables.Push(new TableState());
                break;
            case TableCell:
            case NestedTableCell:
                if (length >= 2 && _tables.Count > 0) {
                    StartCell(bytes[offset], length >= 14 ? bytes[offset + 12] : 1, length >= 14 ? bytes[offset + 13] : 1);
                }
                break;
            case TableEnd:
            case NestedTableEnd:
                if (_tables.Count > 0) EndTable();
                break;
            case SectionTitle:
                AppendSectionTitle(bytes, offset, length);
                break;
            case ObjectHotspotBegin:
                _inFileIcon = length >= 2 && EmailBinary.ReadUInt16(bytes, offset) == FileHotspotType;
                _fileIconHasGraphic = false;
                break;
            case ObjectHotspotEnd:
                _inFileIcon = false;
                break;
            case HotspotBegin:
                BeginHotspot(bytes, offset, length);
                break;
            case HotspotEnd:
                if (_hotspots.Count > 0 && _hotspots.Pop()) _html.Append("</a>");
                break;
        }
    }

    // A picture can be lost with the end of the icon.
    private void EndDamagedFileIcon() {
        _inFileIcon = false;
        IsDamaged = true;
    }

    private void StartParagraph() {
        CloseParagraph();
        if (!_hasContent) return;
        if (_emptyParagraph) {
            _text.Append("\r\n");
            _html.Append("<div><br></div>");
        }
        _emptyParagraph = true;
        _lineBreakPending = true;
    }

    private void OpenParagraph() {
        if (_lineBreakPending) _text.Append("\r\n");
        _lineBreakPending = false;
        _emptyParagraph = false;
        _hasContent = true;
        if (_inParagraph) return;
        _inParagraph = true;
        _html.Append("<div>");
        string marker = (_styleFlags & BulletFlag) != 0 ? "\u2022 "
            : (_styleFlags & NumberFlag) != 0 ? (++_listNumber).ToString(CultureInfo.InvariantCulture) + ". " : string.Empty;
        _text.Append(marker);
        _html.Append(marker);
    }

    private void CloseParagraph() {
        if (!_inParagraph) return;
        while (_hotspots.Count > 0) if (_hotspots.Pop()) _html.Append("</a>");
        _html.Append("</div>");
        _inParagraph = false;
    }

    private void AppendText(string value, int attributes) {
        OpenParagraph();
        string[] tags = { "b", "i", "u", "s", "sup", "sub" };
        for (int index = 0; index < tags.Length; index++) {
            if ((attributes & 1 << index) != 0) _html.Append('<').Append(tags[index]).Append('>');
        }
        foreach (char character in value) {
            switch (character) {
                case '\n':
                    _text.Append("\r\n");
                    _html.Append("<br>");
                    break;
                case '&': _text.Append(character); _html.Append("&amp;"); break;
                case '<': _text.Append(character); _html.Append("&lt;"); break;
                case '>': _text.Append(character); _html.Append("&gt;"); break;
                case '\r': break;
                default: _text.Append(character); _html.Append(character); break;
            }
        }
        for (int index = tags.Length - 1; index >= 0; index--) {
            if ((attributes & 1 << index) != 0) _html.Append("</").Append(tags[index]).Append('>');
        }
    }

    private void AppendSectionTitle(byte[] bytes, int offset, int length) {
        if (length < 8) return;
        uint flags = EmailBinary.ReadUInt32(bytes, offset);
        int start = (flags & SectionColorFlag) != 0 ? 10 : 8;
        if ((flags & SectionFormulaFlag) != 0 || length <= start) return;
        string title = NsfText.Decode(bytes, offset + start, length - start, ref _hasUnknownCharacters);
        int end = title.IndexOf('\n');
        if (end >= 0) title = title.Substring(0, end);
        if (title.Length > 0) AppendText(title, 1);
    }

    private void BeginHotspot(byte[] bytes, int offset, int length) {
        string? address = null;
        if (length >= 8 && EmailBinary.ReadUInt16(bytes, offset) == LinkHotspotType &&
            (EmailBinary.ReadUInt32(bytes, offset + 2) & LinkAddressFlag) != 0) {
            int count = Math.Min(EmailBinary.ReadUInt16(bytes, offset + 6), length - 8);
            address = NsfText.Decode(bytes, offset + 8, count, ref _hasUnknownCharacters).Trim('\n', ' ');
        }
        // Records of paragraphs and cells can lie between begin and end, so every begin is counted.
        if (_hotspots.Count >= MaximumNesting) { IsDamaged = true; return; }
        bool isLink = !string.IsNullOrEmpty(address) && !_hotspots.Contains(true);
        if (isLink) {
            OpenParagraph();
            _html.Append("<a href=\"").Append(EscapeAttribute(address!)).Append("\">");
        }
        _hotspots.Push(isLink);
    }

    private void StartCell(int row, int rowSpan, int columnSpan) {
        TableState table = _tables.Peek();
        CloseParagraph();
        if (table.Row != row) {
            if (table.Row >= 0) _html.Append("</td></tr>");
            _html.Append("<tr>");
            if (_text.Length > 0) _text.Append("\r\n");
            table.Row = row;
        } else {
            _html.Append("</td>");
            _text.Append('\t');
        }
        _html.Append("<td");
        if (rowSpan > 1) _html.Append(" rowspan=\"").Append(rowSpan.ToString(CultureInfo.InvariantCulture)).Append('"');
        if (columnSpan > 1) _html.Append(" colspan=\"").Append(columnSpan.ToString(CultureInfo.InvariantCulture)).Append('"');
        _html.Append('>');
        _hasContent = false;
        _emptyParagraph = false;
        _lineBreakPending = false;
    }

    private void EndTable() {
        CloseParagraph();
        _html.Append(_tables.Pop().Row >= 0 ? "</td></tr></table>" : "</table>");
        _hasContent = true;
        _emptyParagraph = false;
        _lineBreakPending = true;
    }

    private void FinishImage() {
        MemoryStream? image = _image;
        _image = null;
        if (image == null) return;
        if (image.Length != _imageLength) IsDamaged = true;
        // Notes also writes headers without a picture.
        if (image.Length == 0) return;
        byte[] content = image.ToArray();
        (string type, string extension) = content.Length > 3 && content[0] == 0xFF && content[1] == 0xD8 ? ("image/jpeg", ".jpg")
            : content.Length > 3 && content[0] == 'G' && content[1] == 'I' && content[2] == 'F' ? ("image/gif", ".gif")
            : content.Length > 3 && content[0] == 0x89 && content[1] == 'P' && content[2] == 'N' ? ("image/png", ".png")
            : content.Length > 3 && content[0] == 'B' && content[1] == 'M' ? ("image/bmp", ".bmp")
            : ("application/octet-stream", ".bin");
        string number = (_images.Count + 1).ToString(CultureInfo.InvariantCulture);
        var result = new NsfRichTextImage("picture" + number + extension, type, "picture" + number + "@notes", content);
        _images.Add(result);
        _imageBytes += content.Length;
        OpenParagraph();
        _html.Append("<img src=\"cid:").Append(result.ContentId).Append("\">");
    }

    private void CheckLength() {
        long length = 2L * (_text.Length + (long)_html.Length) + _imageBytes + (_image?.Length ?? 0);
        if (length > _maximumLength)
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes), length, _maximumLength);
    }

    private static string EscapeAttribute(string value) =>
        value.Replace("&", "&amp;").Replace("\"", "&quot;").Replace("<", "&lt;").Replace(">", "&gt;");

    private sealed class TableState {
        internal int Row { get; set; } = -1;
    }
}

/// <summary>A picture stored inside rich text.</summary>
internal sealed class NsfRichTextImage {
    internal NsfRichTextImage(string fileName, string contentType, string contentId, byte[] content) {
        FileName = fileName;
        ContentType = contentType;
        ContentId = contentId;
        Content = content;
    }
    internal string FileName { get; }
    internal string ContentType { get; }
    internal string ContentId { get; }
    internal byte[] Content { get; }
}
