using OfficeIMO.Reporting.Model;
namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalDefinitionReader {
    private readonly List<CrystalSection> _sections = [];
    private readonly List<CrystalReportObject> _objects = [];
    private readonly List<CrystalReportObject> _unplaced = [];
    private readonly List<CrystalTextRun> _runs = [];
    private CrystalSection? _section;
    private CrystalReportObject? _item;
    private CrystalTextRun? _run;
    private int _sectionOffset;
    private int _objectOffset;
    private int _expectedObjects;
    private readonly List<(string, decimal, int, int?)> _highlights = [];
    private int _expectedHighlights;
    private int _numericFormats;
    private bool _fieldFormatEnded;
    private (int X, int Y)? _pictureScale;
    private bool _pictureBound;
    private int _paragraphs;
    private int _paragraphRuns;
    private int _runEnd;
    private bool _paragraphEnded;
    private bool _headingExpected;
    private ushort _sectionEnd;
    private ushort _objectEnd;

    private bool _printerSeen;
    private bool _columnsSeen;
    private (int Offset, int Length)? _paperExtension;
    private (int Offset, CrystalPageOptions Header, CrystalPageExtension Extension)? _paper;

    private void ReadPrinter(CrystalRecordReader record, CrystalRecordReader records, bool named, int offset) {
        if (_printerSeen || _page.WidthTwips.HasValue) Unknown(offset);
        _printerSeen = true;
        var next = records.Fork();
        var printer = CrystalPrinterSettings.Read(record, next, static (supported, _) => {
            if (!supported) throw new NotSupportedException();
        }, value => budget.Text(value), named);
        records.Skip(next.Position - records.Position);
        if (printer is not { } settings) {
            _page.EmptyPrinterDirectory = true;
            return;
        }
        _page.Printer = settings;
        _page.Orientation = settings.Orientation switch { 1 => OfficePageOrientation.Portrait, 2 => OfficePageOrientation.Landscape, _ => null };
        _page.PaperForm = settings.FormName.Length > 0 ? settings.FormName
            : settings.PaperSize switch { 1 => "Letter", 9 => "A4", 10 => "A4Small", _ => null };
        if (!settings.HasCompatibleDeviceOptions || settings.UsesDeviceFonts || settings.PaperSize != 0 && _page.PaperForm is null)
            Unknown(offset);
    }

    private void ReadColumns(CrystalRecordReader record, int offset) {
        if (_columnsSeen) {
            Unknown(offset);
            return;
        }
        _columnsSeen = true;
        string first = budget.Text(record);
        string second = budget.Text(record);
        if (first.Length != 0 || second.Length != 0) Unknown(offset);
        int width = record.ReadInt32();
        int height = record.ReadInt32();
        int horizontal = record.ReadInt32();
        int vertical = record.ReadInt32();
        if (width > 0) {
            _page.ColumnWidthTwips = width;
            _page.ColumnGapTwips = horizontal;
            _page.RowGapTwips = vertical;
        }
        if (height != 0 || (width == 0 && (horizontal != 0 || vertical != 0)) ||
            record.Remaining != 0 && !record.Matches([(byte)(record.PeekByte(0) == 1 ? 1 : 0), 0, 0])) Unknown(offset);
    }

    private void ReadPageSetup(CrystalRecordReader record, int offset) {
        if (_page.Options.HasValue) {
            Unknown(offset);
            return;
        }
        var setup = CrystalPageOptions.Read(record);
        var extension = CrystalPageExtension.Read(record);
        _page.Options = (setup.Kind, setup.Mode, setup.Paper, extension.Style, extension.Option);
        if (!setup.HasValidMargins) {
            Unknown(offset);
            return;
        }
        _page.LeftTwips = setup.Left;
        _page.RightTwips = setup.Right;
        _page.TopTwips = setup.Top;
        _page.BottomTwips = setup.Bottom;
        _paper = (offset, setup, extension);
    }

    private void FinishPageSetup() {
        // With a driver these are padding. On a standalone sheet the extended
        // rectangle controls the allowed paper profile and edge rounding.
        if (prefix.Length == 0 && _page.Printer is null && _paperExtension is { } rectangle) {
            if (_printerSeen) Unknown(rectangle.Offset);
            else _page.RequiresCompactA4 = rectangle.Length == 4;
        }
        if (_paper is not { } paper) return;
        var (offset, setup, extension) = paper;
        if (!setup.IsSupported(_major == 11, _major == 14, prefix.Length != 0) || !Understood()) Unknown(offset);

        bool Understood() {
            if (setup.IsMailingLabel) return extension.Is(CrystalPaperStyle.Labels);
            if (setup.Paper == 9) return setup.AllDefault && (extension.Is(CrystalPaperStyle.DefaultForm) ||
                extension.Is(CrystalPaperStyle.Weekly) || extension.Length == 103 && extension.Is(CrystalPaperStyle.Compact));
            if (setup.Mode == 6) return extension.Is(CrystalPaperStyle.LetterRectangle) ||
                _major == 11 && prefix.Length == 0 && extension.Style is CrystalPaperStyle.Matrix or CrystalPaperStyle.GroupedMatrix;
            if (extension.Style == CrystalPaperStyle.Absent) return true;
            if (_page.Printer is { } printer) {
                if (printer.IsPhysicalLandscapeA4(_page.WidthTwips ?? 0, _page.HeightTwips ?? 0)
                    && setup.HalfInch && extension.Is(CrystalPaperStyle.NestedLandscape)) return true;
                return printer.MatchesPageSetupTail(extension, allowAlternateDefaultForm: _major == 14,
                    allowUngroupedDefaultForm: _major == 14);
            }
            if (setup.Mode == 4 && setup.AllDefault) {
                if (_major == 11 && prefix.Length == 0) return extension.Is(CrystalPaperStyle.Eleven);
                if (_major == 10) return extension.Style is CrystalPaperStyle.Legacy or CrystalPaperStyle.LegacyAlternate or
                    CrystalPaperStyle.LegacyEmbedded;
            }
            return setup.IsStandard && _major == 14 && prefix.Length == 0 && !_printerSeen &&
                CrystalPrinterSettings.MatchesPortraitA4(_page.WidthTwips ?? 0, _page.HeightTwips ?? 0)
                && extension.Length == 103 && (extension.Is(CrystalPaperStyle.Compact) || extension.Is(CrystalPaperStyle.DefaultForm));
        }
    }

    private bool ReadLayout(CrystalRecordReader record, ushort tag, int offset, CrystalRecordReader records) {
        if (tag is >= 0x008d and <= 0x009a) {
            if ((tag & 1) == 0) {
                if (tag != _sectionEnd || record.Remaining != 0) Unknown(offset);
                EndSection();
            } else {
                FinishLayout();
                var header = record.ReadRecord(0x008c, Schema);
                var (height, objects, name, known) = CrystalSectionProperties.ReadHeader(header,
                    budget.Limits.MaxTextCharacters, ref budget.Characters);
                _expectedObjects = objects;
                _section = new CrystalSection(SectionKind(CrystalSubreportReader.ReadBandKind(tag)), name, height);
                if (_sectionsLeft.HasValue) {
                    if (_sectionsLeft > 0) _sectionsLeft--;
                    else Unknown(offset);
                }
                if (tag == 0x0097) {
                    _section.RepeatGroupHeader = _repeatHeader;
                    _section.KeepGroupTogether = _keepGroup;
                }
                _sectionOffset = offset;
                _sectionEnd = (ushort)(tag + 1);
                budget.Claim();
                if (record.Remaining != 0 || !known) Unknown(offset);
            }
            return true;
        }
        if (_item is not null && tag == _objectEnd) {
            if (record.Remaining != 0) Unknown(offset);
            EndItem();
            return true;
        }
        CrystalObjectKind? kind = tag switch {
            0x009f => CrystalObjectKind.Field, 0x00a3 => CrystalObjectKind.Subreport, 0x00a5 => CrystalObjectKind.Text,
            0x00aa => CrystalObjectKind.Line, 0x00ac => CrystalObjectKind.Box, 0x00af or 0x00b1 => CrystalObjectKind.Picture,
            CrystalChartRecords.OpeningTag => CrystalObjectKind.Chart, CrystalChartRecords.MapOpening => CrystalObjectKind.Map,
            CrystalCrossTabRecords.OpeningTag => CrystalObjectKind.CrossTab,
            _ => null
        };
        if (kind is { } opened) {
            if (_item is not null) {
                Unknown(_objectOffset);
                EndItem();
            }
            HasSubreports |= tag == 0x00a3;
            StartItem(opened, tag, record, offset, records);
            return true;
        }
        if (_item is null) return false;
        // A text paragraph only owns field formats between the embedded reference
        // and its terminator. An empty format after a literal or field is still unbound.
        if (_item.Kind == CrystalObjectKind.Text && _runEnd != 0x00c5 &&
            tag is 0x00ea or 0x00eb or 0x00ef or 0x00f1 or 0x00f3 or 0x00f5 or 0x00f7 or 0x00f9 or 0x00fb) return false;
        if (_fieldStyle?.Track(tag, offset, record) == true) return true;
        if (_item.Kind is CrystalObjectKind.Line or CrystalObjectKind.Box) return ReadDrawingPart(_item, record, tag, offset);
        if (_fieldFormatEnded && _expectedHighlights > 0 && tag != 0x00bf) Unknown(offset);
        // A data-only placement can retain empty display properties, including child font slots.
        if (record.Remaining == 0 && tag is 0x00be or 0x00fd or 0x0101 or 0x0008) return false;
        switch (tag) {
            case 0x0009 when _objectEnd == 0x00b0 && !_pictureScale.HasValue:
                _pictureScale = CrystalLayoutReader.ReadPictureScale(record);
                return true;
            case 0x00bd when _objectEnd == 0x00b0 && _pictureScale is { } scale && !_pictureBound:
                var (ordinal, _) = CrystalLayoutReader.ReadPictureReference(record);
                AddPicture(_item, ordinal, scale, offset);
                _pictureBound = true;
                return true;
            case 0x00be:
                ReadPosition(_item, record);
                return true;
            case 0x00fd:
                ReadFormat(_item, record, offset);
                return true;
            case 0x00c0 when _item.Kind == CrystalObjectKind.Text && (_item.ParagraphAlignment is null || _paragraphEnded && _paragraphs > 0):
                // A line break separates the runs of two paragraphs.
                if (_paragraphEnded) {
                    budget.Claim();
                    _runs.Add(new CrystalTextRun("\n", null));
                }
                _paragraphEnded = false;
                _paragraphs--;
                var paragraph = CrystalLayoutReader.ReadParagraph(record);
                string align = paragraph.Alignment switch { 1 => "Left", 2 => "Center", 3 => "Right", _ => "Justify" };
                if (_item.ParagraphAlignment is { } first && first != align) Unknown(offset);
                else _item.ParagraphAlignment = align;
                _paragraphRuns = paragraph.Runs;
                return true;
            case 0x00c1 when _item.Kind == CrystalObjectKind.Text:
                if (_paragraphEnded || _paragraphRuns != 0 || _runEnd != 0) return false;
                _paragraphEnded = true;
                return record.Remaining == 0;
            case 0x0166 when _headingExpected && _paragraphEnded:
                _item.HeadingFor = budget.Text(record);
                _headingExpected = false;
                return _item.HeadingFor.Length != 0 && record.Remaining == 0;
            case 0x00c2:
                StartTextRun(tag, offset);
                Run(budget.Text(record, literal: true), null);
                return record.ReadInt32() == 0 && record.Remaining == 0;
            case 0x00c4:
                StartTextRun(tag, offset);
                if (!record.TryReadEmbeddedFieldReference(budget.Limits.MaxTextCharacters, ref budget.Characters, out var field)) return false;
                Run(null, field.Name);
                _run!.Binding = (field.Pool, field.Index);
                if (_cellType is null && _item.Kind == CrystalObjectKind.Text) {
                    _fieldStyle = new FieldStyle(_item, offset, _run);
                    _fieldStyles.Add(_fieldStyle);
                }
                if (field.Pool == 4) _groupRuns.Add((offset, field.Index, field.Name));
                return true;
            case 0x0101:
                if (_run is null) Run(null, _item.Field);
                var color = record.ReadRecord(0x0100, Schema);
                int rgb = color.ReadSignedInt32();
                _run!.ColorRgb = CrystalLayoutReader.ToRgb(rgb & 0x00ffffff);
                if (color.Remaining != 0 || (rgb >> 24) is not (0 or -1)) Unknown(offset);
                int conditions = _objectConditions.Count;
                ReadConditions(record, 6, _objectConditions, static slot => slot == 0 ? CrystalPrintProperty.FontColor : null);
                if (_objectConditions.Count > conditions) _run.ColorFormula = _objectConditions[conditions].Ordinal;
                return true;
            case 0x0008:
                if (_run is null) Run(null, _item.Field);
                ReadFont(record, _run!, offset);
                _run = null;
                return true;
            case 0x00c3 or 0x00c5:
                if (_fieldStyle?.Run is not null) _fieldStyle = null;
                if (_runEnd != tag) return false;
                _runEnd = 0;
                return _run is null && record.Remaining == 0;
            case 0x0102:
                return record.Remaining == 0;
            default:
                try {
                    return ReadFieldStyle(_item, record, tag);
                } catch (InvalidDataException) when (_fieldStyle is not null) {
                    // The outer field-property boundary is known. A damaged nested style
                    // cannot prevent inspection of the next field or declaration.
                    return false;
                }
        }
    }

    private static CrystalSectionKind SectionKind(ReportBandKind band) => band switch {
        ReportBandKind.ReportHeader => CrystalSectionKind.ReportHeader,
        ReportBandKind.ReportFooter => CrystalSectionKind.ReportFooter,
        ReportBandKind.PageHeader => CrystalSectionKind.PageHeader,
        ReportBandKind.PageFooter => CrystalSectionKind.PageFooter,
        ReportBandKind.GroupHeader => CrystalSectionKind.GroupHeader,
        ReportBandKind.GroupFooter => CrystalSectionKind.GroupFooter,
        _ => CrystalSectionKind.Detail
    };

    private void StartItem(CrystalObjectKind kind, ushort tag, CrystalRecordReader record, int offset, CrystalRecordReader records) {
        budget.Claim();
        _item = new CrystalReportObject(kind);
        _objectOffset = offset;
        _objectEnd = (ushort)(tag + 1);
        if (_section is null) Unknown(offset);

        // A chart or cross-tab has its own field, sort, group and summary scopes.
        // Consume its complete frame even if the presentation options are unfamiliar.
        if (tag is CrystalChartRecords.OpeningTag or CrystalChartRecords.MapOpening or CrystalCrossTabRecords.OpeningTag) {
            ReadDataObject(_item, tag != CrystalCrossTabRecords.OpeningTag, record, records, offset);
            EndItem();
            return;
        }
        var parent = tag switch {
            0x00aa or 0x00ac => record.ReadRecord(0x00a9, Schema),
            0x00af or 0x00b1 => record.ReadRecord(0x00ae, Schema),
            _ => record
        };
        var geometry = parent.ReadRecord(0x009e, Schema);
        ReadGeometry(_item, geometry);
        if (tag is 0x00aa or 0x00ac) {
            StartDrawing(_item, geometry, parent, record);
            return;
        }
        if (tag == 0x00a3) {
            ReadEmbeddedObject(_item, geometry, record, records, offset);
            EndItem();
            return;
        }
        if (tag == 0x00a5) {
            (int heading, _paragraphs) = CrystalLayoutReader.ReadTextHeader(record);
            _headingExpected = heading == 1;
        } else if (tag == 0x009f) {
            bool consistent = record.TryReadFieldObjectReference(budget.Limits.MaxTextCharacters,
                ref budget.Characters, out var reference, out int highlights);
            _item.Field = reference.Name;
            _item.Binding = (reference.Pool, reference.Index);
            _expectedHighlights = highlights;
            if (_cellType is null) {
                _fieldStyle = new FieldStyle(_item, offset);
                if (!consistent) _fieldStyle.Invalid = offset;
                _fieldStyles.Add(_fieldStyle);
            }
            if (!consistent) Unknown(offset);
        } else if (tag == 0x00af) {
            if (parent.ReadInt32() != 0 || record.ReadInt32() != 0) Unknown(offset);
        } else if (tag == 0x00b1) {
            var picture = record.ReadPictureBinding(budget.Limits.MaxTextCharacters, ref budget.Characters, allowThumbnail: true);
            _item.Field = picture.Name;
            _item.Binding = (0, picture.Index);
        }
        if (geometry.Remaining != 0 && !HasUnsetGridCell(geometry) || parent.Remaining != 0 || record.Remaining != 0) Unknown(offset);
    }

    // A positioned object ends with an empty grid cell.
    private static bool HasUnsetGridCell(CrystalRecordReader geometry) =>
        geometry.Matches([.. new byte[11], 1, 0, .. Enumerable.Repeat((byte)255, 8)]);

    private void ReadGeometry(CrystalReportObject item, CrystalRecordReader geometry) {
        item.WidthTwips = geometry.ReadInt32();
        item.HeightTwips = item.Kind == CrystalObjectKind.Line ? geometry.ReadSignedInt32() : geometry.ReadInt32();
        bool extended = false;
        for (int i = 0; i < 4; i++) extended |= geometry.ReadWideNarrow() != 0;
        if (geometry.Remaining == 0) {
            Unknown(_objectOffset);
            return;
        }
        item.Name = budget.Text(geometry);
        if (extended) Unknown(_objectOffset);
        if (geometry.Remaining == 0) return;
        if (CrystalLayoutReader.ReadGeometryDefinition(geometry).Remaining != 0 ||
            budget.Text(geometry).Length != 0) Unknown(_objectOffset);
    }

    private static void ReadPosition(CrystalReportObject item, CrystalRecordReader record) {
        item.LeftTwips = record.ReadWideNarrow();
        item.TopTwips = record.ReadWideNarrow();
        if (record.Remaining != 0) throw new NotSupportedException();
    }

    private void ReadFormat(CrystalReportObject item, CrystalRecordReader record, int offset) {
        var format = record.ReadRecord(0x00fc, Schema);
        item.Suppressed = !Flag(format);
        item.BaseAlignment = format.ReadNarrow() switch {
            0 => "Default", 1 => "Left", 2 => "Center", 3 => "Right", _ => null
        };
        int secondary = format.ReadNarrow();
        int sizing = format.ReadUInt16();
        int reserved = format.ReadUInt16();
        item.CanGrow = Flag(format);
        bool inGrid = _cellType.HasValue || item.Kind == CrystalObjectKind.CrossTab;
        if (item.BaseAlignment is null || secondary != 6 || (!inGrid && sizing != 1) || sizing > 1 || reserved != 0) Unknown(offset);
        if (_drawing.HasValue && format.Remaining == 0) throw new NotSupportedException();
        if (format.Remaining > 0 && (budget.Text(format).Length != 0 || budget.Text(format).Length != 0 ||
            format.ReadUInt16() != 0 || budget.Text(format).Length != 0)) {
            Unknown(offset);
        } else if (inGrid) {
            if (record.Remaining == 0) Unknown(offset);
            item.GridSizing = (sizing, CrystalLayoutReader.ReadObjectSizeOptions(format, box: true));
        } else if (_drawing.HasValue) {
            if (format.Remaining != 0) _fitToBox = CrystalLayoutReader.ReadObjectSizeOptions(format, item.Kind == CrystalObjectKind.Box);
            else if (item.Kind == CrystalObjectKind.Box || item.WidthTwips == 0) Unknown(offset);
            if (record.Remaining == 0) Unknown(offset);
        } else if (format.Remaining != 0 && !CrystalLayoutReader.HasPlainObjectTail(format)) {
            Unknown(offset);
        }
        ReadConditions(record, !inGrid && record.Remaining == 88 ? 11 : 14, _objectConditions, static slot => slot switch {
            0 => CrystalPrintProperty.ObjectVisibility, 6 => CrystalPrintProperty.ToolTip,
            10 => CrystalPrintProperty.DisplayString, _ => null
        });
    }

    private bool ReadFieldStyle(CrystalReportObject item, CrystalRecordReader record, ushort tag) {
        switch (tag) {
            case 0x00ed when _objectEnd == 0x00b0:
                CrystalLayoutReader.ReadPictureBorder(record);
                ReadConditions(record, 11, _objectConditions, static _ => null);
                return record.Remaining == 0;
            case 0x00ed when record.Remaining > 0:
                var border = CrystalLayoutReader.ReadBorderProperties(record, item.Kind == CrystalObjectKind.Chart);
                item.BackgroundRgb = border.Fill;
                ReadConditions(record, 11, _objectConditions, static _ => null);
                if (border.Frame || border.Top != 0 || border.Bottom != 0)
                    item.Border = (border.Top.ToString(), border.Bottom.ToString(), border.Frame, border.Shadow, border.Rgb ?? 0);
                return true;
            case 0x00f1 when record.Remaining > 0:
                var common = record.ReadRecord(0x00f0, Schema);
                if (common.ReadUInt16() != 0) return false;
                ReadConditions(record, 1, _objectConditions, static _ => null);
                if (common.Remaining == 0) return true;
                if (common.Remaining != 2 || _fieldStyle is null) return false;
                int defaults = common.ReadUInt16();
                _fieldStyle.Defaults = defaults;
                return defaults <= 1;
            case 0x00ea:
                _numericFormats = 0;
                return record.Remaining == 0;
            case 0x00eb when item.Kind == CrystalObjectKind.Field:
                if (_fieldFormatEnded) return false;
                _fieldFormatEnded = true;
                return record.Remaining == 0;
            case 0x00bf when item.Kind == CrystalObjectKind.Field && _fieldFormatEnded && _highlights.Count < _expectedHighlights:
                budget.Claim();
                var rule = CrystalLayoutReader.ReadHighlightRule(record, value => budget.Text(value));
                _highlights.Add((rule.AtMost ? "<=" : ">=", rule.Threshold, rule.TextRgb, rule.BackgroundRgb));
                return true;
            case 0x00f9:
                if (++_numericFormats > 2) return false;
                if (record.Remaining == 0) return true;
                if (_numericFormats == 1) {
                    var currency = CrystalLayoutReader.ReadCurrencyProperties(record, value => budget.Text(value));
                    if (_fieldStyle is not null) _fieldStyle.Currency = (currency.Format, currency.Culture?.Name);
                    if (_cellType is null or CrystalSavedFieldType.Currency) {
                        item.NumberFormat = currency.Format;
                        item.NumberCulture = currency.Culture?.Name;
                    }
                    ReadConditions(record, 14, _objectConditions, static _ => null);
                    return record.Remaining == 0;
                }
                var number = CrystalLayoutReader.ReadNumberProperties(record, CrystalSavedFieldType.Number,
                    false, false, false, false, false, value => budget.Text(value),
                    (wrapper, count) => ReadConditions(wrapper, count, _objectConditions, static _ => null), out _);
                if (_cellType is null or CrystalSavedFieldType.Number) {
                    item.NumberFormat = number.Format;
                    item.NumberCulture = number.NumberCulture?.Name;
                    item.SuppressZero = number.SuppressZero;
                }
                return record.Remaining == 0;
            case 0x00fb when record.Remaining > 0:
                int interpretation = CrystalLayoutReader.ReadTextInterpretation(record, out var text);
                item.TextInterpretation = interpretation switch { 0 => "Plain", 2 => "HTML", _ => null };
                ReadConditions(record, 7, _objectConditions, static _ => null);
                return (text.Remaining == 0 || text.Matches([0, 0])) && item.TextInterpretation is not null;
            case 0x00ed when item.Kind == CrystalObjectKind.CrossTab || _cellType.HasValue:
            case 0x00fb when _cellType == CrystalSavedFieldType.String:
                return false;
            case 0x00ef when record.Remaining > 0:
                var boolean = record.ReadRecord(0x00ee, Schema);
                int style = boolean.ReadNarrow();
                ReadConditions(record, 1, _objectConditions, static _ => null);
                return style <= 4 && boolean.Remaining == 0;
            case 0x00eb or 0x00ed or 0x00ef or 0x00f3 or 0x00f5 or 0x00f7 or 0x00fb:
                return record.Remaining == 0;
            default:
                return false;
        }
    }

    private static bool Flag(CrystalRecordReader record) => record.ReadUInt16() switch {
        0 => false, 1 => true, _ => throw new NotSupportedException()
    };

    private void StartTextRun(ushort tag, int offset) {
        if (_item?.Kind != CrystalObjectKind.Text || _paragraphEnded || _paragraphRuns <= 0 || _runEnd != 0) Unknown(offset);
        else --_paragraphRuns;
        _runEnd = tag + 1;
    }

    private void Run(string? text, string? field) {
        budget.Claim();
        _run = new CrystalTextRun(text, field);
        _runs.Add(_run);
    }

    private void ReadFont(CrystalRecordReader font, CrystalTextRun run, int offset) {
        run.FontName = budget.Text(font);
        for (int i = 0; i < 3; i++) font.ReadNarrow();
        font.Skip(2);
        run.Italic = Flag(font);
        run.Underline = Flag(font);
        run.StrikeThrough = Flag(font);
        run.FontWeight = font.ReadUInt16();
        run.FontSize = font.ReadInt32() / 20d;
        if (font.Remaining != 0) Unknown(offset);
    }

    private void EndItem() {
        if (_item is null) return;
        if (_item.Kind == CrystalObjectKind.Text && (!_paragraphEnded || _paragraphs != 0 || _headingExpected || _item.ParagraphAlignment is null
            || _paragraphRuns != 0 || _runEnd != 0)) Unknown(_objectOffset);
        _headingExpected = _paragraphEnded = false;
        _paragraphs = _paragraphRuns = _runEnd = 0;
        if (_objectEnd == 0x00b0 && !_pictureBound) Unknown(_objectOffset);
        if (_item.Kind is CrystalObjectKind.Line or CrystalObjectKind.Box && !_item.Drawing.HasValue) Unknown(_objectOffset);
        _drawing = null;
        _fitToBox = false;
        _pictureScale = null;
        _pictureBound = false;
        if (_expectedHighlights != _highlights.Count) Unknown(_objectOffset);
        if (_highlights.Count > 0) _item.Highlights = new ReportReadOnlyList<(string, decimal, int, int?)>(_highlights);
        _highlights.Clear();
        _expectedHighlights = _numericFormats = 0;
        _fieldFormatEnded = false;
        _fieldStyle = null;
        _item.Runs = new ReportReadOnlyList<CrystalTextRun>(_runs);
        if (_objectConditions.Count != 0) _item.FormatConditions = new CrystalConditions(_objectConditions);
        _objectConditions.Clear();
        (_section is null ? _unplaced : _objects).Add(_item);
        _runs.Clear();
        _item = null;
        _run = null;
        _objectEnd = 0;
    }

    private void EndSection() {
        if (_item is not null) {
            Unknown(_objectOffset);
            EndItem();
        }
        if (_section is not null) {
            if (_objects.Count != _expectedObjects) Unknown(_sectionOffset);
            _section.Objects = new ReportReadOnlyList<CrystalReportObject>(_objects);
            _sections.Add(_section);
        }
        _objects.Clear();
        _section = null;
        _sectionEnd = 0;
    }

    private void FinishLayout() {
        if (_section is not null) Unknown(_sectionOffset);
        EndSection();
    }
}
