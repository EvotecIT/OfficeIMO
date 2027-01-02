using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalLayoutReader {
    // The stream stores the areas in pairs. Drawing references count authored sections in print order.
    private static readonly ushort[] BandPrintOrder = [0x008d, 0x0091, 0x0097, 0x0095, 0x0099, 0x008f, 0x0093];

    // Keep the first band's existing ID and reserve the high bits for later authored report headers.
    private static int ReportHeaderAnchor(int index) => checked(index * 256 + 0x008d);

    private void RegisterInBandDrawing(ushort bandType, int bandIndex, int endSection, double right) {
        var anchor = (bandType, bandIndex);
        Require(!_inBandDrawingAnchors.TryGetValue(anchor, out int end) || end == endSection, "In-band drawing section reference");
        _inBandDrawingAnchors[anchor] = endSection;
        _inBandDrawingRight = Math.Max(_inBandDrawingRight, right);
    }

    private void ValidateInBandDrawings(double printableWidth) {
        foreach (var drawing in _inBandDrawingAnchors) {
            // Group pairs are stored outer to inner, but their footers print inner to outer.
            int ordinal = HasNestedBands && drawing.Key.Type == 0x0099
                ? _groupAreaCount - 1 - drawing.Key.Index : drawing.Key.Index;
            foreach (ushort type in BandPrintOrder) {
                if (type == drawing.Key.Type) break;
                if (_authoredBandCounts.TryGetValue(type, out int count)) ordinal += count;
            }
            Require(ordinal == drawing.Value, "In-band drawing section reference");
        }
        Require(_inBandDrawingRight <= printableWidth + .001, "In-band drawing printable width");
    }

    private void ValidateNestedGroupArea() {
        Require(_betweenGroups == ReportPageBreak.None && IsLevelBand(0x0097) && IsLevelBand(0x0099),
            "Nested group section layout");

        bool IsLevelBand(ushort tag) =>
            _authoredBandCounts[tag] == _groupAreaCount && Bands(tag).Count == _groupAreaCount &&
            Bands(tag)[_groupAreaCount - 1] is { HasSectionSuppression: false, PageBreakBefore: ReportPageBreak.None,
                RestartPageNumberAfter: false, SuppressesIfBlank: false };
    }

    private void ReadDetailArea(CrystalRecordReader records, bool hasExplicitPage) {
        records.Fork().ReadRecord(out ushort tag, out _);
        // The same direct links occur in data-only reports. They do not
        // supply a print layout without the authored page and its margins.
        if (!hasExplicitPage || tag != 0x00ff) {
            ReadAreaPair(records, 0x0087, 0x0095, 0x0095, areaKind: 4, emptyFooter: true);
            return;
        }

        // A direct area has no section directory. The validated link spans
        // supply the count and must match the one child in each section.
        int children = _positionedSubreports?.InvocationsByOffset.Count ?? 0;
        Require(children > 0, "Missing direct detail links");
        ReadArea(records, 0x0095, children);
        Require(records.ReadRecord(0x0087, Schema).Remaining == 0, "Detail area end");
    }

    private void ReadAreaPair(CrystalRecordReader records, ushort pairEnd, ushort header, ushort footer, int areaKind,
        bool emptyFooter = false, bool grouped = false) {
        var code = records.ReadRecord(0x009b, Schema);
        Require(code.ReadNarrow() == areaKind && code.ReadUInt16() == (grouped ? _groupAreaCount : 0) && code.Remaining == 0, "Area kind or group index");
        ReadArea(records, header);
        ReadArea(records, emptyFooter ? null : footer);
        if (grouped) {
            Require(records.ReadRecord(0x00e5, Schema).Remaining != 0, "Missing group definition");
            if (_dataset.Execution?.Group?.NamedCurrency is { } named) {
                // The data compiler already validated the labels and predicates in this packet.
                int count = CrystalNamedGroupRecords.ReadCount(records);
                Require(count == named.Rules.Count, "Named group count");
                for (int i = 0; i < count; i++) CrystalNamedGroupRecords.ReadRule(records);
                CrystalNamedGroupRecords.ReadEnd(records);
            } else {
                Require(records.ReadRecord(0x00e6, Schema).Remaining == 0, "Missing group definition");
            }
        }
        Require(records.ReadRecord(pairEnd, Schema).Remaining == 0, "Area end record");
    }

    private void ReadArea(CrystalRecordReader records, ushort? bandType, int directChildren = 0) {
        int sectionCount = directChildren;
        if (directChildren == 0) {
            var area = records.ReadRecord(0x008a, Schema);
            (sectionCount, bool known) = CrystalSectionProperties.ReadArea(area, _limits.MaxTextCharacters, ref _remainingCharacters);
            Require(known, "Area flags");
            Require(bandType.HasValue || sectionCount == 0, "Detail footer");
            Require(CrystalSectionProperties.IsFormatBoundary(records.ReadRecord(0x009c, Schema), section: false), "Area format boundary");
        }
        var areaFormat = ReadSectionFormat(records, sectionCount != 0, bandType, areaLevel: true);
        Require(!areaFormat.PrintAtPageBottom || sectionCount == 1, "Bottom-aligned multi-section report footer");
        Require(bandType != 0x0095 || sectionCount <= 1 || !areaFormat.KeepTogether,
            "Keep Together across repeating detail sections");
        if (bandType is ushort tag) {
            _authoredBandCounts.TryGetValue(tag, out int countBefore);
            _authoredBandCounts[tag] = countBefore + sectionCount;
            if (!_bands.TryGetValue(tag, out var bands)) _bands[tag] = bands = new List<ReportPositionedBandItem>();
            Require(tag != 0x0095 || countBefore == 0, "Multiple repeating detail areas");
            for (int i = 0; i < sectionCount; i++) {
                var band = records.ReadRecord(tag, Schema);
                var section = band.ReadRecord(0x008c, Schema);
                var (twips, count, name, recognized) = CrystalSectionProperties.ReadHeader(section,
                    _limits.MaxTextCharacters, ref _remainingCharacters);
                Require(recognized, "Section flags or name");
                double height = Points(twips);
                bool emptyFurniture = height == 0 && count == 0 && tag is 0x008d or 0x008f or 0x0091 or 0x0093;
                bool emptyDetail = height == 0 && count == 0 && tag == 0x0095;
                Require((height > 0 || emptyFurniture || emptyDetail) && band.Remaining == 0, "Invalid band height");
                if (directChildren == 0) {
                    Require(CrystalSectionProperties.IsFormatBoundary(records.ReadRecord(0x009d, Schema), section: true),
                        "Section format boundary");
                }
                var sectionFormat = ReadSectionFormat(records, true, tag, areaLevel: false);
                if (directChildren != 0) {
                    Require(name.Length != 0 && count == 1 && sectionFormat.Suppression is not null
                        && _positionedSubreports!.InvocationsByOffset.TryGetValue(records.Position, out var invocation)
                        && invocation.Site.Band == ReportBandKind.Detail && invocation.Links.Count != 0, "Direct detail placement");
                }
                if (areaFormat.PrintAtPageBottom) sectionFormat = sectionFormat with { PrintAtPageBottom = true };
                Require(!sectionFormat.PrintAtPageBottom || height > 0, "Bottom-aligned report footer height");
                Require(!sectionFormat.SuppressIfBlank || count > 0 || tag == 0x0097, "Blank suppression on an empty band");
                bool emptyGroupFooter = tag == 0x0099 && count == 0 && sectionFormat.Suppression is null;
                Require(!areaFormat.Suppressed || tag == 0x0095 || emptyGroupFooter || (sectionFormat.Suppressed && sectionFormat.Suppression is null),
                    "Hidden area with a visible section");
                Require(!emptyDetail || (!areaFormat.Suppressed && sectionFormat is {
                    Suppression: null, Background: null, BackgroundRgb: null
                }), "Zero-height detail section formatting");
                if ((_embeddedBand is null or ReportBandKind.ReportHeader) && tag == 0x008d
                    && sectionFormat.Suppression is { DependsOnPage: true } firstPageCondition) {
                    // This header appears only on page one of the report that owns the physical pages.
                    Require(firstPageCondition.TryComparePageNumber(1, out bool suppressed), "Report-header page-number comparison");
                    sectionFormat = sectionFormat with { Suppressed = suppressed, Suppression = null };
                }
                if (emptyFurniture || areaFormat.Suppressed || (sectionFormat.Suppressed && sectionFormat.Suppression is null)) {
                    for (int j = 0; j < count; j++) ReadSuppressedObject(records, tag, countBefore + i);
                    ReadBandEnd(records, (ushort)(tag + 1));
                    continue;
                }
                Require(sectionFormat.Suppression?.RequiresDetailRows != true || (tag != 0x0093 && BindRecordScope(tag)),
                    "Section suppression record scope");
                if (sectionFormat.Suppression?.DependsOnPage == true) {
                    Require(tag == 0x0091, "Page-number section suppression outside the page header");
                    _requiresPageScope = true;
                }
                Require(sectionFormat.Background?.RequiresDetailRows != true || tag == 0x0095, "Section background record scope");
                var objects = new List<ReportItem>();
                List<ReportItem>? drawings = null;
                for (int j = 0; j < count; j++) {
                    if (ReadObject(records, tag, countBefore + i, sectionFormat.PrintAtPageBottom) is { } item) {
                        Require(item is not ReportFilledBox || item.Rectangle.Top + item.Rectangle.Height <= height + .001,
                            "In-band box section height");
                        Require(item is not ReportHorizontalRule rule || rule.FitsBandHeight(height - item.Rectangle.Top),
                            "In-band line section height");
                        Require(item is not ReportSubreportItem || item.Rectangle.Top + item.Rectangle.Height <= height + .001,
                            "Linked object section height");
                        Require(item is not (ReportGroupedChartItem or ReportGroupedGaugeItem or ReportNumericChartItem)
                            || item.Rectangle.Top + item.Rectangle.Height <= height + .001,
                            "Grouped chart section height");
                        // Crystal paints line and box objects behind the other section contents.
                        if (item is ReportHorizontalRule or ReportFilledBox) {
                            (drawings ??= new List<ReportItem>()).Add(item);
                        } else {
                            objects.Add(item);
                        }
                    }
                }
                if (drawings is not null) objects.InsertRange(0, drawings);
                Require(tag != 0x0091 || sectionFormat.Suppression?.RequiresDetailRows != true
                    || !objects.Any(item => item is ReportSubreportItem), "Record-dependent page-header subreport visibility");
                ReadBandEnd(records, (ushort)(tag + 1));
                bands.Add(new ReportPositionedBandItem(new ReportRectangle(0, 0, 0, height), objects,
                    tag == 0x0095 ? DatasetName : null, sectionFormat.SuppressIfBlank,
                    anchorId: tag == 0x008d ? ReportHeaderAnchor(countBefore + i)
                        : !emptyDetail && tag is (0x008f or 0x0091 or 0x0095) ? tag : null,
                    suppress: sectionFormat.Suppression, suppressedByDefault: sectionFormat.Suppressed) {
                    PageBreakBefore = areaFormat.PageBreakBefore != ReportPageBreak.None
                        ? areaFormat.PageBreakBefore : sectionFormat.PageBreakBefore,
                    RestartPageNumberAfter = sectionFormat.RestartPageNumberAfter,
                    PrintAtPageBottom = sectionFormat.PrintAtPageBottom,
                    UnderlaysFollowing = sectionFormat.UnderlaysFollowing,
                    EvaluateOnPlacementPage = tag == 0x008f && objects.OfType<ReportTextItem>().Any(item => item.UsesPageScope),
                    BackgroundRgb = sectionFormat.BackgroundRgb,
                    Background = sectionFormat.Background
                });
            }
        }
        if (directChildren == 0) Require(records.ReadRecord(0x008b, Schema).Remaining == 0, "Area end record");
    }

    private void ReadSuppressedObject(CrystalRecordReader records, ushort bandType, int bandIndex) {
        var source = records.ReadRecord(out ushort startTag, out ushort? startSchema);
        Require(startSchema == Schema && startTag is 0x009f or 0x00a5 or 0x00aa or 0x00ac or 0x00af or CrystalChartRecords.OpeningTag,
            "Suppressed band object");
        if (startTag == CrystalChartRecords.OpeningTag) {
            CrystalChartRecords.Read(source, records, allowDetailGrid: _isVersionFourteen, versionTwelve: _isVersionTwelve);
            return;
        }
        if (startTag is 0x00aa or 0x00ac) {
            var drawing = source.ReadRecord(0x00a9, Schema);
            drawing.ReadRecord(0x009e, Schema);
            // Only a drawing ending in the same authored band can be omitted with it.
            RegisterInBandDrawing(bandType, bandIndex, drawing.ReadUInt16(), right: 0);
        }
        // Hidden text can contain direct or embedded assignments. Its print-time
        // side effects are outside the single shared-number placement profile.
        Require(!_sharedNumber || startTag is not (0x009f or 0x00a5), "Hidden shared number fields");
        if (_orderedFields.Count > 0 && startTag == 0x009f) {
            source.ReadRecord(0x009e, Schema);
            _printCounterInSuppressedObjects |= !source.TryReadFieldObjectReference(_limits.MaxTextCharacters,
                ref _remainingCharacters, out var reference, out _) || (reference.Pool == 1 && _orderedFields.Contains(reference.Index));
        }
        int endTag = startTag + 1;
        while (records.Remaining != 0) {
            _token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(schema == Schema, "Suppressed object record schema");
            if (tag == endTag) {
                Require(record.Remaining == 0, "Suppressed object end record");
                return;
            }
            if (_orderedFields.Count > 0 && tag == 0x00c4) {
                _printCounterInSuppressedObjects |= !record.TryReadEmbeddedFieldMetadata(out int pool, out int index)
                    || (pool == 1 && _orderedFields.Contains(index));
            }
            Require(tag is 0x0008 or 0x0009 or 0x00bd or 0x00be or 0x00bf or >= 0x00c0 and <= 0x00c5
                or 0x00ea or 0x00eb or 0x00ed or 0x00ef or 0x00f1 or 0x00f3 or 0x00f5 or 0x00f7 or 0x00f9
                or 0x00fb or 0x00fd or 0x0101 or 0x0102 or 0x0166, "Suppressed object boundary");
        }
        throw new InvalidDataException("A suppressed Crystal object is missing its end record.");
    }

    private static void ReadBandEnd(CrystalRecordReader records, ushort endTag) {
        while (records.Remaining != 0) {
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            Require(schema == Schema, "Band record schema");
            if (tag == endTag) {
                Require(record.Remaining == 0, "Band end record");
                return;
            }
            // Designer rulers, guidelines and their object associations.
            Require(tag is 0x010a or 0x010b or 0x010d or 0x010e or 0x0112, $"Unqualified band record {tag:x4}");
        }
        throw new InvalidDataException("A Crystal band is missing its end record.");
    }

    private readonly record struct SectionFormat(bool Suppressed, bool SuppressIfBlank, bool KeepTogether, CrystalDeclarativeFormula? Suppression,
        ReportPageBreak PageBreakBefore, bool RestartPageNumberAfter, bool PrintAtPageBottom, bool UnderlaysFollowing,
        int? BackgroundRgb, CrystalDeclarativeFormula? Background);

    private SectionFormat ReadSectionFormat(CrystalRecordReader records, bool populated, ushort? band, bool areaLevel) {
        var wrapper = records.ReadRecord(0x00ff, Schema);
        var format = wrapper.ReadRecord(0x00fe, Schema);
        var (areaKind, headerFlag, sectionFlag, visible, show, before, after, keepTogether, suppressBlank, reset,
            atBottom, underlay, backgroundRgb) = CrystalSectionProperties.Read(format);
        bool groupHeader = band == 0x0097;
        bool group = groupHeader || band == 0x0099;
        bool hiddenGroupFooterArea = band == 0x0099 && areaLevel && visible == 1 && show == 0;
        bool groupAreaBreak = groupHeader && areaLevel && before == 1;
        bool groupSectionBreak = groupHeader && !areaLevel && before == 1;
        bool reportFooterBreak = !_subreport && band == 0x008f && areaKind == 2 && headerFlag == 0 && before == 1;
        bool staticSuppression = !areaLevel && visible == 0 && show == 1 && sectionFlag == 1
            && keepTogether == 1 && before == 0 && after == 0 && reset == 0
            && (band, areaKind, headerFlag) is (0x008d, 2, 1) or (0x0093, 1, 0) or (0x0095, 4, 1) or (0x0097, 3, 1) or (0x0099, 3, 0);
        if (group) {
            Require(areaKind == 3 && headerFlag == (groupHeader ? 1 : 0) && sectionFlag == (areaLevel ? 0 : 1)
                && (visible == 1 || staticSuppression) && (show == 1 || hiddenGroupFooterArea)
                && keepTogether == (areaLevel ? 0 : 1), "Group band properties");
        }
        Require((before == 0 || (areaLevel && band == 0x008d && before == 1) || reportFooterBreak)
            && (after == 0 || (areaLevel && (band is 0x008f or 0x0093) && after == 1))
            || ((groupAreaBreak || groupSectionBreak) && after == 0), "Explicit page breaks");
        bool supportsSuppressBlank = !areaLevel && band is 0x0091 or 0x0095 or 0x0097;
        Require((suppressBlank == 0 || (supportsSuppressBlank && suppressBlank == 1))
            && (reset == 0 || ((groupAreaBreak || groupSectionBreak) && reset == 1)), "Suppress-blank or reset-page band");
        bool bottomAlignedReportFooter = atBottom == 1 && !_subreport && band == 0x008f && areaKind == 2 && headerFlag == 0
            && (areaLevel ? _isVersionFourteen && sectionFlag == 0 && keepTogether == 0 && visible == 1 && show == 1
                : sectionFlag == 1 && keepTogether == 1);
        bool headerUnderlay = underlay == 1 && !areaLevel && _embeddedBand is null
            && ((band == 0x008d && areaKind == 2) || (!_subreport && band == 0x0091 && areaKind == 1 && suppressBlank == 0))
            && headerFlag == 1 && sectionFlag == 1 && visible == 1 && show == 1 && keepTogether == 1;
        Require((atBottom == 0 || (areaLevel && band == 0x0093 && atBottom == 1) || bottomAlignedReportFooter)
            && (underlay == 0 || headerUnderlay), "Conditional band layout");
        Require(backgroundRgb == -1 || (!areaLevel && backgroundRgb is >= 0 and <= 0xffffff), "Band background color");
        bool legacyFormat = group ? _compactGroupBands : (_isVersionTen || _isVersionEleven) && format.Remaining == 19;
        Require(CrystalSectionProperties.MatchesStyle(format, legacyFormat, requireExtended: group),
            legacyFormat ? "Legacy band properties" : group ? "Extended group band properties" : "Band styling or per-page record limit");
        CrystalPrintCondition? visibility = null;
        CrystalPrintCondition? background = null;
        if (groupAreaBreak) {
            ReadUnsetReferences(wrapper, 2);
            _groupBreakCondition = ReadPrintProperty(wrapper, CrystalPrintProperty.NewPageBefore)?.Formula
                ?? throw Unsupported("Conditional group page break requires a formula.");
            _betweenGroups = reset == 1 ? ReportPageBreak.BeforeBandAndRestartNumbering : ReportPageBreak.BeforeBand;
            ReadUnsetReferences(wrapper, legacyFormat ? 9 : 11);
        } else if (legacyFormat) {
            if (_isVersionEleven && !areaLevel && band == 0x0095) {
                ReadUnsetReferences(wrapper, 9);
                background = ReadPrintProperty(wrapper, CrystalPrintProperty.SectionBackgroundColor);
                ReadUnsetReferences(wrapper, 2);
            } else {
                ReadUnsetReferences(wrapper, 12);
            }
        } else if (areaLevel) {
            ReadUnsetReferences(wrapper, 14);
        } else {
            visibility = ReadPrintProperty(wrapper, CrystalPrintProperty.SectionVisibility);
            if (visibility?.UsesRepeatedHeader == true) {
                Require(groupHeader && _groupPagination.Count != 0 && _groupPagination[_groupPagination.Count - 1].RepeatHeader,
                    "Repeated-header visibility outside a repeating group header");
                _hasContinuationFormula = true;
            }
            Require(visibility?.UsesFooterCount != true || (band == 0x0099 && !areaLevel), "Group count outside a group footer section");
            Require(visibility?.UsesGroupName != true || band is 0x0097 or 0x0099, "Group name outside a group section");
            ReadUnsetReferences(wrapper, 8);
            background = ReadPrintProperty(wrapper, CrystalPrintProperty.SectionBackgroundColor);
            ReadUnsetReferences(wrapper, 4);
        }
        Require(wrapper.Remaining == 0, "Extra conditional band properties");
        Require(!groupSectionBreak || (_betweenGroups == ReportPageBreak.None && suppressBlank == 0 && visibility is null),
            "Combined group area, section break or suppression");
        Require(!group || !staticSuppression || visibility is null, "Conditional override of a suppressed group band");
        bool hiddenFooterArea = (_subreport || (_isVersionFourteen && keepTogether == 0)) && areaLevel && band == 0x008f && areaKind == 2 && headerFlag == 0
            && sectionFlag == 0 && visible == 1 && show == 0;
        bool hiddenDetailArea = areaLevel && band == 0x0095 && areaKind == 4 && headerFlag == 1
            && sectionFlag == 0 && visible == 1 && show == 0 && keepTogether == 0;
        bool suppressed = populated && (hiddenFooterArea || hiddenDetailArea || hiddenGroupFooterArea || (staticSuppression && visibility is null)
            || (visible == 0 && show == 1 && !areaLevel
            && (visibility is not null || band is 0x0091 or 0x008f)));
        Require(!populated || suppressed || (visible == 1 && show == 1), "Suppressed band");
        if (background is { UsesPrintCounter: true }) {
            // The color reads the same formula as the one visible detail counter.
            // Its value is the selected row ordinal, including after remeasurement.
            Require(_printColorOrdinal is null && !areaLevel && band == 0x0095 && !suppressed && visibility is null
                && _orderedFields.Contains(background.References[0].Index), "Print-time background counter placement");
            _printColorOrdinal = background.References[0].Index;
        }
        return new SectionFormat(suppressed, suppressBlank == 1, keepTogether != 0, visibility?.Formula,
            groupSectionBreak || reportFooterBreak ? ReportPageBreak.BeforeBand : ReportPageBreak.None,
            groupSectionBreak && reset == 1,
            bottomAlignedReportFooter, headerUnderlay,
            backgroundRgb == -1 ? null : ToRgb(backgroundRgb), background?.Formula);
    }
}
