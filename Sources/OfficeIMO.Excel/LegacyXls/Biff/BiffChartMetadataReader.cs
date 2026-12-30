using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Biff {
    internal static class BiffChartMetadataReader {
        internal static bool TryRead(
            BiffRecord record,
            string? sheetName,
            List<LegacyXlsChartRecord> records,
            BiffChartMetadataReaderState? state = null,
            IReadOnlyList<BiffExternSheetReference>? externSheets = null,
            IReadOnlyList<LegacyXlsExternalReference>? externalReferences = null,
            IReadOnlyList<string>? sheetNames = null,
            IReadOnlyList<BiffDefinedNameEntry>? definedNames = null,
            LegacyXlsDecodedImageBudget? decodedImageBudget = null) {
            if (!BiffUnsupportedRecordDiagnostics.IsChartRecord(record.Type)) {
                return false;
            }

            BiffChartNestingInfo nestingInfo = (state ?? new BiffChartMetadataReaderState()).Capture(record.Type);
            TryReadChartRectangle(record, out int? chartX, out int? chartY, out int? chartWidth, out int? chartHeight);
            TryReadChartGroupOptions(record, out LegacyXlsChartGroupOptions? chartGroupOptions);
            TryReadAxisType(record, out ushort? axisType, out string? axisTypeName);
            TryReadAxesUsedCount(record, out ushort? axesUsedCount);
            TryReadCategorySeriesRange(record, out LegacyXlsChartCategorySeriesRange? categorySeriesRange);
            TryReadCategoryLabelOptions(record, out LegacyXlsChartCategoryLabelOptions? categoryLabelOptions);
            TryReadAxisLineFormat(record, out LegacyXlsChartAxisLineFormat? axisLineFormat);
            TryReadSeries(record, out ushort? seriesCategoryDataType, out string? seriesCategoryDataTypeName, out ushort? seriesValueDataType, out string? seriesValueDataTypeName, out ushort? seriesCategoryCount, out ushort? seriesValueCount, out ushort? seriesBubbleSizeDataType, out string? seriesBubbleSizeDataTypeName, out ushort? seriesBubbleSizeCount);
            TryReadSeriesChartGroupReference(record, out LegacyXlsChartSeriesChartGroupReference? seriesChartGroupReference);
            TryReadSeriesList(record, out LegacyXlsChartSeriesList? seriesList);
            TryReadPivotViewReference(record, out LegacyXlsChartPivotViewReference? pivotViewReference);
            TryReadSeriesDataCacheIndex(record, out ushort? seriesDataCacheIndex, out string? seriesDataCacheIndexName);
            TryReadDataFormat(record, out ushort? dataFormatPointIndex, out ushort? dataFormatSeriesIndex, out ushort? dataFormatOrder, out string? dataFormatTarget);
            TryReadNumberFormat(record, out ushort? numberFormatId);
            TryReadFontIndex(record, out ushort? fontIndex);
            TryReadLineFormat(record, out LegacyXlsChartLineFormat? lineFormat);
            TryReadAreaFormat(record, out LegacyXlsChartAreaFormat? areaFormat);
            TryReadMarkerFormat(record, out LegacyXlsChartMarkerFormat? markerFormat);
            TryReadPieFormat(record, out LegacyXlsChartPieFormat? pieFormat);
            TryReadSeriesFormat(record, out LegacyXlsChartSeriesFormat? seriesFormat);
            TryReadClientColorPalette(record, out LegacyXlsChartClientColorPalette? clientColorPalette);
            TryReadAttachedLabel(record, out LegacyXlsChartAttachedLabel? attachedLabel);
            BiffChartTextMetadataReader.TryReadDefaultText(record, out ushort? defaultTextId, out string? defaultTextTargetName);
            BiffChartTextMetadataReader.TryReadText(record, out LegacyXlsChartText? text);
            BiffChartTextMetadataReader.TryReadObjectLink(record, out LegacyXlsChartObjectLink? objectLink);
            BiffChartTextMetadataReader.TryReadLegend(record, out LegacyXlsChartLegend? legend);
            BiffChartTextMetadataReader.TryReadTick(record, out LegacyXlsChartTick? tick);
            TryReadValueRange(record, out LegacyXlsChartValueRange? valueRange);
            TryReadPosition(record, out LegacyXlsChartPosition? position);
            TryReadDataSource(record, externSheets, externalReferences, sheetNames, definedNames, out LegacyXlsChartDataSource? dataSource);
            TryReadFrame(record, out LegacyXlsChartFrame? frame);
            TryReadPlotGrowth(record, out LegacyXlsChartPlotGrowth? plotGrowth);
            TryReadDataTableOptions(record, out LegacyXlsChartDataTableOptions? dataTableOptions);
            TryReadErrorBarOptions(record, out LegacyXlsChartErrorBarOptions? errorBarOptions);
            TryReadSheetProperties(record, out LegacyXlsChartSheetProperties? sheetProperties);
            TryReadBarOptions(record, out LegacyXlsChartBarOptions? barOptions);
            TryReadLineOptions(record, out LegacyXlsChartLineOptions? lineOptions);
            TryReadAreaOptions(record, out LegacyXlsChartAreaOptions? areaOptions);
            TryReadBopPopOptions(record, out LegacyXlsChartBopPopOptions? bopPopOptions);
            TryReadBopPopCustomSplit(record, out LegacyXlsChartBopPopCustomSplit? bopPopCustomSplit);
            TryReadThreeDimensionalOptions(record, out LegacyXlsChart3DOptions? threeDimensionalOptions);
            TryReadThreeDimensionalBarShapeOptions(record, out LegacyXlsChart3DBarShapeOptions? threeDimensionalBarShapeOptions);
            TryReadScatterOptions(record, out LegacyXlsChartScatterOptions? scatterOptions);
            TryReadFontBasisOptions(record, out LegacyXlsChartFontBasisOptions? fontBasisOptions);
            TryReadLayout12(record, out LegacyXlsChartLayout12? layout12);
            TryReadFutureRecordInfo(record, out LegacyXlsChartFutureRecordInfo? futureRecordInfo);
            TryReadXmlTokenChain(record, out LegacyXlsChartXmlTokenChain? xmlTokenChain);
            TryReadPlotAreaLayout12(record, out LegacyXlsChartPlotAreaLayout12? plotAreaLayout12);
            TryReadFutureBlock(record, out LegacyXlsChartFutureBlock? futureBlock);
            TryReadUnits(record, out LegacyXlsChartUnits? units);
            TryReadAxisExtension(record, out LegacyXlsChartAxisExtension? axisExtension);
            TryReadGelFrame(record, out LegacyXlsChartGelFrame? gelFrame, decodedImageBudget);
            records.Add(new LegacyXlsChartRecord(
                GetKind(record.Type),
                BiffUnsupportedRecordDiagnostics.GetBiffRecordName(record.Type),
                sheetName,
                record.Offset,
                record.Type,
                record.Payload.Length,
                nestingInfo.SequenceIndex,
                nestingInfo.DepthBefore,
                nestingInfo.DepthAfter,
                nestingInfo.Transition,
                GetChartTypeName(record.Type),
                chartX,
                chartY,
                chartWidth,
                chartHeight,
                chartGroupOptions,
                axisType,
                axisTypeName,
                axesUsedCount,
                categorySeriesRange,
                categoryLabelOptions,
                axisLineFormat,
                seriesCategoryDataType,
                seriesCategoryDataTypeName,
                seriesValueDataType,
                seriesValueDataTypeName,
                seriesCategoryCount,
                seriesValueCount,
                seriesBubbleSizeDataType,
                seriesBubbleSizeDataTypeName,
                seriesBubbleSizeCount,
                seriesChartGroupReference,
                pivotViewReference,
                seriesDataCacheIndex,
                seriesDataCacheIndexName,
                dataFormatPointIndex,
                dataFormatSeriesIndex,
                dataFormatOrder,
                dataFormatTarget,
                numberFormatId,
                fontIndex,
                lineFormat,
                areaFormat,
                markerFormat,
                pieFormat,
                attachedLabel,
                defaultTextId,
                defaultTextTargetName,
                text,
                objectLink,
                legend,
                tick,
                position,
                dataSource,
                frame,
                plotGrowth,
                dataTableOptions,
                errorBarOptions,
                sheetProperties,
                valueRange,
                barOptions,
                lineOptions,
                areaOptions,
                bopPopOptions,
                bopPopCustomSplit,
                threeDimensionalOptions,
                threeDimensionalBarShapeOptions,
                scatterOptions,
                fontBasisOptions,
                layout12,
                futureRecordInfo,
                xmlTokenChain,
                plotAreaLayout12,
                futureBlock,
                units,
                axisExtension,
                seriesList,
                seriesFormat,
                clientColorPalette,
                gelFrame,
                record.Type == 0x1041 && record.Payload.Length >= 18 ? BiffRecordReader.ReadUInt16(record.Payload, 0) : (ushort?)null,
                ReadSeriesText(record),
                record.Type == 0x1019 && record.Payload.Length >= 4 ? BiffRecordReader.ReadUInt16(record.Payload, 2) : (ushort?)null) {
                PieFirstAngle = record.Type == 0x1019 && record.Payload.Length >= 2 ? BiffRecordReader.ReadUInt16(record.Payload, 0) : null,
                PieLeaderLines = record.Type == 0x1019 && record.Payload.Length >= 6 ? (record.Payload[4] & 2) != 0 : null,
                ParentSeries = record.Type == 0x104a && record.Payload.Length >= 2 ? BiffRecordReader.ReadUInt16(record.Payload, 0) : null,
                GroupLine = record.Type == 0x101c && record.Payload.Length >= 2 ? BiffRecordReader.ReadUInt16(record.Payload, 0) : null,
                UpDownBarGap = record.Type == 0x103d && record.Payload.Length >= 2 ? BiffRecordReader.ReadInt16(record.Payload, 0) : null,
                RadarLabels = record.Type is 0x103e or 0x1040 && record.Payload.Length >= 2 ? (record.Payload[0] & 1) != 0 : null,
                FillsSurface = record.Type == 0x103f && record.Payload.Length >= 2 ? (record.Payload[0] & 1) != 0 : null,
                LegendEntry = record.Type == 0x1043 && record.Payload.Length >= 4 ? BiffRecordReader.ReadUInt16(record.Payload, 0) : null,
                HidesLegendEntry = record.Type == 0x1043 && record.Payload.Length >= 4 && (record.Payload[2] & 1) != 0,
                Trendline = ReadTrendline(record),
                LogarithmBase = ReadLogarithmBase(record),
                AutomaticDateUnits = ReadAutomaticDateUnits(record)
            });
            return true;
        }

        private static LegacyXlsChartTrendline? ReadTrendline(BiffRecord record) {
            if (record.Type != 0x104b || record.Payload.Length < 28) return null;
            // A missing intercept is a value that is not a number.
            double intercept = BiffRecordReader.ReadDouble(record.Payload, 2);
            return new LegacyXlsChartTrendline(record.Payload[0], record.Payload[1], double.IsNaN(intercept) || double.IsInfinity(intercept) ? null : intercept,
                record.Payload[10] != 0, record.Payload[11] != 0, BiffRecordReader.ReadDouble(record.Payload, 12), BiffRecordReader.ReadDouble(record.Payload, 20));
        }

        // The chain of a category axis (4) names the units of a date axis that Excel chooses, and the format of its cells when the labels follow them.
        private static LegacyXlsChartAutomaticDateUnits? ReadAutomaticDateUnits(BiffRecord record) {
            byte[] bytes = record.Payload;
            if (record.Type != 0x089e || bytes.Length < 20 || BiffRecordReader.ReadUInt16(bytes, 18) != 4) return null;
            byte units = 0;
            bool followsCells = false;
            long end = Math.Min(bytes.Length, 16L + BiffRecordReader.ReadUInt32(bytes, 12)), offset = 20;
            while (offset + 6 <= end) {
                int position = (int)offset;
                ushort tag = BiffRecordReader.ReadUInt16(bytes, position + 2);
                units |= tag switch { 0x53 or 0x6a => 0x04, 0x54 or 0x6b => 0x08, 0x5f => 0x20, _ => (byte)0 };
                followsCells |= tag == 0x64;
                switch (bytes[position]) {
                    case 2 or 6: offset += 6; break;
                    case 3: offset += 16; break;
                    case 4: offset += 8; break;
                    case 5 when offset + 8 <= end: offset += 8L + BiffRecordReader.ReadUInt32(bytes, position + 4) * 2L; break;
                    default: offset = end; break;
                }
            }
            return units == 0 && !followsCells ? null : new LegacyXlsChartAutomaticDateUnits(units, followsCells);
        }

        // The chain of a value axis (1) holds its base as the number with tag 0, unless the base is 10.
        private static double? ReadLogarithmBase(BiffRecord record) {
            byte[] bytes = record.Payload;
            if (record.Type != 0x089e || bytes.Length < 20 || BiffRecordReader.ReadUInt16(bytes, 18) != 1) return null;
            for (int offset = 20; offset + 16 <= bytes.Length && bytes[offset] == 3; offset += 16) {
                if (BiffRecordReader.ReadUInt16(bytes, offset + 2) != 0) continue;
                double value = BiffRecordReader.ReadDouble(bytes, offset + 8);
                return value is >= 2D and <= 1000D ? value : null;
            }
            return null;
        }

        /// <summary>Remembers where the values a chart showed last start, which only few charts need.</summary>
        internal static void NoteCachedValue(ushort type, int offset, byte[] stream, List<LegacyXlsChartRecord> records) {
            if (type is 0x0201 or 0x0203 or 0x0204 or 0x0205 && records.Count > 0 && records[records.Count - 1] is { SeriesDataCacheIndex: not null } cache) cache.NoteCachedValues(stream, offset);
        }

        /// <summary>Reads the cells of a chart's data cache by series and point.</summary>
        internal static IReadOnlyDictionary<(ushort Series, ushort Point), object> ReadCachedValues(byte[] stream, int offset) {
            var values = new Dictionary<(ushort Series, ushort Point), object>();
            while (offset + 4 <= stream.Length) {
                ushort type = BiffRecordReader.ReadUInt16(stream, offset), length = BiffRecordReader.ReadUInt16(stream, offset + 2);
                offset += 4;
                // Empty cells, numbers, texts and errors; the next cache or the end of the chart follows.
                if (type is not (>= 0x0201 and <= 0x0205) || offset + length > stream.Length) break;
                if (type == 0x0201 && length >= 6) {
                    Add(""); // An empty cell keeps its place.
                } else if (type == 0x0203 && length >= 14) {
                    Add(BiffRecordReader.ReadDouble(stream, offset + 6));
                } else if (type == 0x0205 && length >= 8 && stream[offset + 7] == 1) {
                    Add(BiffErrorValue.ToText(stream[offset + 6])); // No number, and the text of a category.
                } else if (type == 0x0204 && length >= 9) {
                    var text = new byte[length - 6];
                    Buffer.BlockCopy(stream, offset + 6, text, 0, text.Length);
                    int start = 0;
                    try {
                        Add(OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(BiffStringReader.ReadUnicodeString(text, ref start)) ?? "");
                    } catch (InvalidDataException) {
                        // A damaged text leaves its point without one.
                    }
                }
                offset += length;
            }
            return values;

            void Add(object value) => values[(BiffRecordReader.ReadUInt16(stream, offset + 2), BiffRecordReader.ReadUInt16(stream, offset))] = value;
        }

        // The DrawingML form of a line, which holds the width and color that the LineFormat record rounds. A series numbers itself 0 and its
        // markers 1; an axis numbers its line 0 and its gridlines 1 and 2.
        internal static void ReadExactLine(BiffRecord record, List<LegacyXlsChartRecord> records) {
            if (records.Count > 0 && ReadExactLine(record) is { } line) records[records.Count - 1].AddExactLine(line);
        }

        private static LegacyXlsChartExactLine? ReadExactLine(BiffRecord record) {
            if (record.Type != 0x08a4 || record.Payload.Length < 24) return null;
            uint count = BiffRecordReader.ReadUInt32(record.Payload, 20);
            if (count > record.Payload.Length - 24) return null;
            string xml = System.Text.Encoding.ASCII.GetString(record.Payload, 24, (int)count);
            const string Start = "<a:ln w=\"";
            int start = xml.IndexOf(Start, StringComparison.Ordinal) + Start.Length;
            int end = start < Start.Length ? -1 : xml.IndexOf('"', start);
            const string Solid = "<a:solidFill><a:srgbClr val=\"";
            int fill = end < 0 ? -1 : xml.IndexOf('>', end) + 1;
            // A color with changes such as transparency has more than the value and is left to the older record.
            OfficeColor? color = fill > 0 && string.CompareOrdinal(xml, fill, Solid, 0, Solid.Length) == 0 && fill + Solid.Length + 9 <= xml.Length
                && string.CompareOrdinal(xml, fill + Solid.Length + 6, "\"/>", 0, 3) == 0
                && OfficeColor.TryParse("#" + xml.Substring(fill + Solid.Length, 6), out OfficeColor parsed) ? parsed : null;
            return end > start && long.TryParse(xml.Substring(start, end - start), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out long emus) && emus <= 20116800L
                ? new LegacyXlsChartExactLine(BiffRecordReader.ReadUInt16(record.Payload, 12), OfficeLength.Emus(emus), color) : null;
        }

        private static string? ReadSeriesText(BiffRecord record) {
            if (record.Type != 0x100d || record.Payload.Length < 4) return null;
            int offset = 3;
            int count = record.Payload[2];
            int width = (record.Payload[3] & 1) != 0 ? 2 : 1;
            // Chart text reaches chart XML, which cannot hold control characters.
            return count * width <= record.Payload.Length - 4
                ? OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(BiffStringReader.ReadUnicodeStringNoCch(record.Payload, ref offset, count))
                : null;
        }

        internal static void ScanFormulaTokens(
            BiffRecord record,
            string? sheetName,
            IList<LegacyXlsFormulaTokenRecord> formulaTokenRecords) {
            if (record.Type != 0x1051) {
                return;
            }

            BiffFormulaTokenScanner.ScanLengthPrefixed(
                record.Payload,
                6,
                "ChartDataSource",
                sheetName,
                cellReference: null,
                record.Offset,
                record.Type,
                formulaTokenRecords);
        }

        private static bool TryReadChartGroupOptions(BiffRecord record, out LegacyXlsChartGroupOptions? options) {
            options = null;
            if (record.Type != 0x1014 || record.Payload.Length < 20) {
                return false;
            }

            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 16);
            options = new LegacyXlsChartGroupOptions(
                (flags & 0x0001) != 0,
                BiffRecordReader.ReadUInt16(record.Payload, 18));
            return true;
        }

        private static bool TryReadSeriesChartGroupReference(BiffRecord record, out LegacyXlsChartSeriesChartGroupReference? reference) {
            reference = null;
            if (record.Type != 0x1045 || record.Payload.Length < 2) {
                return false;
            }

            reference = new LegacyXlsChartSeriesChartGroupReference(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadSeriesList(BiffRecord record, out LegacyXlsChartSeriesList? seriesList) {
            seriesList = null;
            if (record.Type != 0x1016 || record.Payload.Length < 2) {
                return false;
            }

            ushort declaredSeriesCount = BiffRecordReader.ReadUInt16(record.Payload, 0);
            int availableSeriesCount = (record.Payload.Length - 2) / 2;
            int decodedSeriesCount = Math.Min(declaredSeriesCount, availableSeriesCount);
            var seriesIndexes = new List<ushort>(decodedSeriesCount);
            for (int index = 0; index < decodedSeriesCount; index++) {
                seriesIndexes.Add(BiffRecordReader.ReadUInt16(record.Payload, 2 + (index * 2)));
            }

            seriesList = new LegacyXlsChartSeriesList(declaredSeriesCount, seriesIndexes);
            return true;
        }

        private static bool TryReadUnits(BiffRecord record, out LegacyXlsChartUnits? units) {
            units = null;
            if (record.Type != 0x1001 || record.Payload.Length < 2) {
                return false;
            }

            units = new LegacyXlsChartUnits(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadAxisExtension(BiffRecord record, out LegacyXlsChartAxisExtension? extension) {
            extension = null;
            if (record.Type != 0x1062 || record.Payload.Length < 18) {
                return false;
            }

            extension = new LegacyXlsChartAxisExtension(
                BiffRecordReader.ReadUInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadUInt16(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 6),
                BiffRecordReader.ReadUInt16(record.Payload, 8),
                BiffRecordReader.ReadUInt16(record.Payload, 10),
                BiffRecordReader.ReadUInt16(record.Payload, 12),
                BiffRecordReader.ReadUInt16(record.Payload, 14),
                record.Payload[16],
                record.Payload[17]);
            return true;
        }

        private static bool TryReadPivotViewReference(BiffRecord record, out LegacyXlsChartPivotViewReference? reference) {
            reference = null;
            if (record.Type != 0x1048 || record.Payload.Length < 8) {
                return false;
            }

            ushort firstRow = BiffRecordReader.ReadUInt16(record.Payload, 0);
            ushort lastRow = BiffRecordReader.ReadUInt16(record.Payload, 2);
            ushort firstColumn = BiffRecordReader.ReadUInt16(record.Payload, 4);
            ushort lastColumn = BiffRecordReader.ReadUInt16(record.Payload, 6);
            if (lastRow < firstRow || lastColumn < firstColumn || firstColumn > 0x00ff || lastColumn > 0x00ff) {
                return false;
            }

            reference = new LegacyXlsChartPivotViewReference(firstRow + 1, firstColumn + 1, lastRow + 1, lastColumn + 1);
            return true;
        }

        private static bool TryReadSeriesDataCacheIndex(
            BiffRecord record,
            out ushort? seriesDataCacheIndex,
            out string? seriesDataCacheIndexName) {
            seriesDataCacheIndex = null;
            seriesDataCacheIndexName = null;
            if (record.Type != 0x1065 || record.Payload.Length < 2) {
                return false;
            }

            seriesDataCacheIndex = BiffRecordReader.ReadUInt16(record.Payload, 0);
            seriesDataCacheIndexName = GetSeriesDataCacheIndexName(seriesDataCacheIndex.Value);
            return true;
        }

        private static bool TryReadAttachedLabel(BiffRecord record, out LegacyXlsChartAttachedLabel? attachedLabel) {
            attachedLabel = null;
            // Newer versions list the parts of a label in a record of its own.
            if (record.Type == 0x086B && record.Payload.Length >= 16) {
                byte[] payload = record.Payload;
                int parts = BiffRecordReader.ReadUInt16(payload, 12), length = BiffRecordReader.ReadUInt16(payload, 14);
                string? separator = null;
                if (length > 0 && payload.Length > 16) {
                    bool isWide = (payload[16] & 1) != 0;
                    if (payload.Length >= 17 + (isWide ? length * 2 : length)) {
                        separator = OfficeIMO.Core.Internal.OfficeXmlCharacters.ReplaceOrNull(isWide ? System.Text.Encoding.Unicode.GetString(payload, 17, length * 2)
                            : string.Concat(payload.Skip(17).Take(length).Select(static item => (char)item)));
                    }
                }
                attachedLabel = new LegacyXlsChartAttachedLabel((ushort)((parts & 1) << 6 | (parts & 2) << 3 | (parts & 4) >> 2 | (parts & 8) >> 2 | (parts & 0x10) << 1), separator);
                return true;
            }
            if (record.Type != 0x100C || record.Payload.Length < 2) {
                return false;
            }

            attachedLabel = new LegacyXlsChartAttachedLabel(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadPieFormat(BiffRecord record, out LegacyXlsChartPieFormat? pieFormat) {
            pieFormat = null;
            if (record.Type != 0x100B || record.Payload.Length < 2) {
                return false;
            }

            pieFormat = new LegacyXlsChartPieFormat(BiffRecordReader.ReadInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadSeriesFormat(BiffRecord record, out LegacyXlsChartSeriesFormat? seriesFormat) {
            seriesFormat = null;
            if (record.Type != 0x105D || record.Payload.Length < 2) {
                return false;
            }

            seriesFormat = new LegacyXlsChartSeriesFormat(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadClientColorPalette(BiffRecord record, out LegacyXlsChartClientColorPalette? palette) {
            palette = null;
            if (record.Type != 0x105C || record.Payload.Length < 2) {
                return false;
            }

            short declaredColorCount = BiffRecordReader.ReadInt16(record.Payload, 0);
            int availableColorCount = (record.Payload.Length - 2) / 4;
            int decodedColorCount = Math.Min(Math.Max((int)declaredColorCount, 0), availableColorCount);
            var colors = new List<string>(decodedColorCount);
            for (int index = 0; index < decodedColorCount; index++) {
                colors.Add(ReadLongRgbHex(record.Payload, 2 + (index * 4)));
            }

            palette = new LegacyXlsChartClientColorPalette(declaredColorCount, colors);
            return true;
        }

        private static bool TryReadChartRectangle(BiffRecord record, out int? x, out int? y, out int? width, out int? height) {
            x = null;
            y = null;
            width = null;
            height = null;
            if (record.Type != 0x1002 || record.Payload.Length < 16) {
                return false;
            }

            x = BiffRecordReader.ReadInt32(record.Payload, 0);
            y = BiffRecordReader.ReadInt32(record.Payload, 4);
            width = BiffRecordReader.ReadInt32(record.Payload, 8);
            height = BiffRecordReader.ReadInt32(record.Payload, 12);
            return true;
        }

        private static bool TryReadAxisType(BiffRecord record, out ushort? axisType, out string? axisTypeName) {
            axisType = null;
            axisTypeName = null;
            if (record.Type != 0x101d || record.Payload.Length < 2) {
                return false;
            }

            ushort value = BiffRecordReader.ReadUInt16(record.Payload, 0);
            axisType = value;
            axisTypeName = GetAxisTypeName(value);
            return true;
        }

        private static bool TryReadAxesUsedCount(BiffRecord record, out ushort? axesUsedCount) {
            axesUsedCount = null;
            if (record.Type != 0x1046 || record.Payload.Length < 2) {
                return false;
            }

            axesUsedCount = BiffRecordReader.ReadUInt16(record.Payload, 0);
            return true;
        }

        private static bool TryReadCategorySeriesRange(BiffRecord record, out LegacyXlsChartCategorySeriesRange? categorySeriesRange) {
            categorySeriesRange = null;
            if (record.Type != 0x1020 || record.Payload.Length < 8) {
                return false;
            }

            categorySeriesRange = new LegacyXlsChartCategorySeriesRange(
                BiffRecordReader.ReadInt16(record.Payload, 0),
                BiffRecordReader.ReadInt16(record.Payload, 2),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 6));
            return true;
        }

        private static bool TryReadCategoryLabelOptions(BiffRecord record, out LegacyXlsChartCategoryLabelOptions? options) {
            options = null;
            if (record.Type != 0x0856 || record.Payload.Length < 10) {
                return false;
            }

            ushort offsetPercentage = BiffRecordReader.ReadUInt16(record.Payload, 4);
            ushort alignment = BiffRecordReader.ReadUInt16(record.Payload, 6);
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 8);
            options = new LegacyXlsChartCategoryLabelOptions(offsetPercentage, alignment, (flags & 0x0001) != 0);
            return true;
        }

        private static bool TryReadAxisLineFormat(BiffRecord record, out LegacyXlsChartAxisLineFormat? axisLineFormat) {
            axisLineFormat = null;
            if (record.Type != 0x1021 || record.Payload.Length < 2) {
                return false;
            }

            ushort targetId = BiffRecordReader.ReadUInt16(record.Payload, 0);
            axisLineFormat = new LegacyXlsChartAxisLineFormat(targetId, GetAxisLineFormatTargetName(targetId));
            return true;
        }

        private static bool TryReadSeries(
            BiffRecord record,
            out ushort? categoryDataType,
            out string? categoryDataTypeName,
            out ushort? valueDataType,
            out string? valueDataTypeName,
            out ushort? categoryCount,
            out ushort? valueCount,
            out ushort? bubbleSizeDataType,
            out string? bubbleSizeDataTypeName,
            out ushort? bubbleSizeCount) {
            categoryDataType = null;
            categoryDataTypeName = null;
            valueDataType = null;
            valueDataTypeName = null;
            categoryCount = null;
            valueCount = null;
            bubbleSizeDataType = null;
            bubbleSizeDataTypeName = null;
            bubbleSizeCount = null;
            if (record.Type != 0x1003 || record.Payload.Length < 12) {
                return false;
            }

            categoryDataType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            categoryDataTypeName = GetSeriesDataTypeName(categoryDataType.Value);
            valueDataType = BiffRecordReader.ReadUInt16(record.Payload, 2);
            valueDataTypeName = GetSeriesDataTypeName(valueDataType.Value);
            categoryCount = BiffRecordReader.ReadUInt16(record.Payload, 4);
            valueCount = BiffRecordReader.ReadUInt16(record.Payload, 6);
            bubbleSizeDataType = BiffRecordReader.ReadUInt16(record.Payload, 8);
            bubbleSizeDataTypeName = GetSeriesDataTypeName(bubbleSizeDataType.Value);
            bubbleSizeCount = BiffRecordReader.ReadUInt16(record.Payload, 10);
            return true;
        }

        private static bool TryReadDataFormat(
            BiffRecord record,
            out ushort? pointIndex,
            out ushort? seriesIndex,
            out ushort? order,
            out string? target) {
            pointIndex = null;
            seriesIndex = null;
            order = null;
            target = null;
            if (record.Type != 0x1006 || record.Payload.Length < 8) {
                return false;
            }

            ushort xi = BiffRecordReader.ReadUInt16(record.Payload, 0);
            pointIndex = xi;
            seriesIndex = BiffRecordReader.ReadUInt16(record.Payload, 2);
            order = BiffRecordReader.ReadUInt16(record.Payload, 4);
            target = xi == 0xffff ? "Series" : "Point";
            return true;
        }

        private static bool TryReadNumberFormat(BiffRecord record, out ushort? numberFormatId) {
            numberFormatId = null;
            if (record.Type != 0x104e || record.Payload.Length < 2) {
                return false;
            }

            numberFormatId = BiffRecordReader.ReadUInt16(record.Payload, 0);
            return true;
        }

        private static bool TryReadFontIndex(BiffRecord record, out ushort? fontIndex) {
            fontIndex = null;
            if (record.Type != 0x1026 || record.Payload.Length < 2) {
                return false;
            }

            fontIndex = BiffRecordReader.ReadUInt16(record.Payload, 0);
            return true;
        }

        private static bool TryReadLineFormat(BiffRecord record, out LegacyXlsChartLineFormat? lineFormat) {
            lineFormat = null;
            if (record.Type != 0x1007 || record.Payload.Length < 12) {
                return false;
            }

            ushort style = BiffRecordReader.ReadUInt16(record.Payload, 4);
            short weight = BiffRecordReader.ReadInt16(record.Payload, 6);
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 8);
            lineFormat = new LegacyXlsChartLineFormat(
                ReadLongRgbHex(record.Payload, 0),
                style,
                GetLineStyleName(style),
                weight,
                GetLineWeightName(weight),
                (flags & 0x0001) != 0,
                (flags & 0x0004) != 0,
                (flags & 0x0008) != 0,
                BiffRecordReader.ReadUInt16(record.Payload, 10));
            return true;
        }

        private static bool TryReadAreaFormat(BiffRecord record, out LegacyXlsChartAreaFormat? areaFormat) {
            areaFormat = null;
            if (record.Type != 0x100a || record.Payload.Length < 16) {
                return false;
            }

            ushort pattern = BiffRecordReader.ReadUInt16(record.Payload, 8);
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 10);
            areaFormat = new LegacyXlsChartAreaFormat(
                ReadLongRgbHex(record.Payload, 0),
                ReadLongRgbHex(record.Payload, 4),
                pattern,
                GetAreaPatternName(pattern),
                (flags & 0x0001) != 0,
                (flags & 0x0002) != 0,
                BiffRecordReader.ReadUInt16(record.Payload, 12),
                BiffRecordReader.ReadUInt16(record.Payload, 14));
            return true;
        }

        private static bool TryReadMarkerFormat(BiffRecord record, out LegacyXlsChartMarkerFormat? markerFormat) {
            markerFormat = null;
            if (record.Type != 0x1009 || record.Payload.Length < 20) {
                return false;
            }

            ushort markerType = BiffRecordReader.ReadUInt16(record.Payload, 8);
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 10);
            markerFormat = new LegacyXlsChartMarkerFormat(
                ReadLongRgbHex(record.Payload, 0),
                ReadLongRgbHex(record.Payload, 4),
                markerType,
                GetMarkerTypeName(markerType),
                (flags & 0x0001) != 0,
                (flags & 0x0010) != 0,
                (flags & 0x0020) != 0,
                BiffRecordReader.ReadUInt16(record.Payload, 12),
                BiffRecordReader.ReadUInt16(record.Payload, 14),
                BiffRecordReader.ReadUInt32(record.Payload, 16));
            return true;
        }

        private static bool TryReadPosition(BiffRecord record, out LegacyXlsChartPosition? position) {
            position = null;
            if (record.Type != 0x104f || record.Payload.Length < 20) {
                return false;
            }

            ushort topLeftMode = BiffRecordReader.ReadUInt16(record.Payload, 0);
            ushort bottomRightMode = BiffRecordReader.ReadUInt16(record.Payload, 2);
            position = new LegacyXlsChartPosition(
                topLeftMode,
                GetPositionModeName(topLeftMode),
                bottomRightMode,
                GetPositionModeName(bottomRightMode),
                GetPositionSemanticTypeName(topLeftMode, bottomRightMode),
                GetPositionX1Y1MeaningName(topLeftMode, bottomRightMode),
                GetPositionX2Y2MeaningName(topLeftMode, bottomRightMode),
                GetPositionIgnoredCoordinateStateName(topLeftMode, bottomRightMode),
                IsKnownPositionSemanticCombination(topLeftMode, bottomRightMode),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadInt16(record.Payload, 8),
                BiffRecordReader.ReadInt16(record.Payload, 12),
                BiffRecordReader.ReadInt16(record.Payload, 16));
            return true;
        }

        private static bool TryReadDataSource(
            BiffRecord record,
            IReadOnlyList<BiffExternSheetReference>? externSheets,
            IReadOnlyList<LegacyXlsExternalReference>? externalReferences,
            IReadOnlyList<string>? sheetNames,
            IReadOnlyList<BiffDefinedNameEntry>? definedNames,
            out LegacyXlsChartDataSource? dataSource) {
            dataSource = null;
            if (record.Type != 0x1051 || record.Payload.Length < 8) {
                return false;
            }

            byte sourceId = record.Payload[0];
            byte referenceType = record.Payload[1];
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 2);
            ushort numberFormatId = BiffRecordReader.ReadUInt16(record.Payload, 4);
            ushort formulaByteCount = BiffRecordReader.ReadUInt16(record.Payload, 6);
            int formulaBytesAvailable = record.Payload.Length - 8;
            string? formulaText = null;
            BiffFormulaReadFailure? formulaFailure = null;
            if (formulaByteCount > 0 && formulaByteCount <= formulaBytesAvailable) {
                BiffFormulaTextReader.TryRead(
                    record.Payload,
                    6,
                    formulaRow: 0,
                    formulaColumn: 0,
                    externSheets ?? Array.Empty<BiffExternSheetReference>(),
                    externalReferences ?? Array.Empty<LegacyXlsExternalReference>(),
                    sheetNames ?? Array.Empty<string>(),
                    definedNames ?? Array.Empty<BiffDefinedNameEntry>(),
                    out formulaText,
                    out formulaFailure);
            }

            dataSource = new LegacyXlsChartDataSource(
                sourceId,
                GetDataSourceIdName(sourceId),
                referenceType,
                GetDataSourceReferenceTypeName(referenceType),
                flags,
                (flags & 0x0001) != 0,
                numberFormatId,
                formulaByteCount,
                formulaBytesAvailable,
                formulaByteCount <= formulaBytesAvailable,
                formulaText,
                formulaFailure?.DetailCode,
                formulaFailure?.Description,
                formulaFailure?.Token,
                formulaFailure?.TokenName,
                formulaFailure?.TokenOffset);
            return true;
        }

        private static bool TryReadValueRange(BiffRecord record, out LegacyXlsChartValueRange? valueRange) {
            valueRange = null;
            if (record.Type != 0x101f || record.Payload.Length < 42) {
                return false;
            }

            valueRange = new LegacyXlsChartValueRange(
                BiffRecordReader.ReadDouble(record.Payload, 0),
                BiffRecordReader.ReadDouble(record.Payload, 8),
                BiffRecordReader.ReadDouble(record.Payload, 16),
                BiffRecordReader.ReadDouble(record.Payload, 24),
                BiffRecordReader.ReadDouble(record.Payload, 32),
                BiffRecordReader.ReadUInt16(record.Payload, 40));
            return true;
        }

        private static bool TryReadFrame(BiffRecord record, out LegacyXlsChartFrame? frame) {
            frame = null;
            if (record.Type != 0x1032 || record.Payload.Length < 4) {
                return false;
            }

            ushort frameType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 2);
            frame = new LegacyXlsChartFrame(
                frameType,
                GetFrameTypeName(frameType),
                flags,
                (flags & 0x0001) != 0,
                (flags & 0x0002) != 0);
            return true;
        }

        private static bool TryReadPlotGrowth(BiffRecord record, out LegacyXlsChartPlotGrowth? plotGrowth) {
            plotGrowth = null;
            if (record.Type != 0x1064 || record.Payload.Length < 8) {
                return false;
            }

            plotGrowth = new LegacyXlsChartPlotGrowth(
                BiffRecordReader.ReadInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 6));
            return true;
        }

        private static bool TryReadDataTableOptions(BiffRecord record, out LegacyXlsChartDataTableOptions? dataTableOptions) {
            dataTableOptions = null;
            if (record.Type != 0x1063 || record.Payload.Length < 2) {
                return false;
            }

            dataTableOptions = new LegacyXlsChartDataTableOptions(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadErrorBarOptions(BiffRecord record, out LegacyXlsChartErrorBarOptions? errorBarOptions) {
            errorBarOptions = null;
            if (record.Type != 0x105B || record.Payload.Length < 14) {
                return false;
            }

            errorBarOptions = new LegacyXlsChartErrorBarOptions(
                record.Payload[0],
                record.Payload[1],
                record.Payload[2] != 0,
                record.Payload[3],
                BiffRecordReader.ReadDouble(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 12));
            return true;
        }

        private static bool TryReadGelFrame(
            BiffRecord record,
            out LegacyXlsChartGelFrame? gelFrame,
            LegacyXlsDecodedImageBudget? decodedImageBudget) {
            gelFrame = null;
            if (record.Type != 0x1066 || record.Payload.Length < 8) {
                return false;
            }

            BiffDrawingMetadataReader.ReadOfficeArtPayload(
                record.Payload,
                out _,
                out _,
                out _,
                out _,
                out IReadOnlyList<LegacyXlsDrawingOfficeArtRecord> officeArtRecords,
                out _,
                out _,
                out IReadOnlyList<LegacyXlsDrawingShapeProperty> shapeProperties,
                out _,
                decodedImageBudget);
            gelFrame = new LegacyXlsChartGelFrame(officeArtRecords, shapeProperties);
            return true;
        }

        private static bool TryReadBarOptions(BiffRecord record, out LegacyXlsChartBarOptions? barOptions) {
            barOptions = null;
            if (record.Type != 0x1017 || record.Payload.Length < 6) {
                return false;
            }

            barOptions = new LegacyXlsChartBarOptions(
                BiffRecordReader.ReadInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadUInt16(record.Payload, 4));
            return true;
        }

        private static bool TryReadLineOptions(BiffRecord record, out LegacyXlsChartLineOptions? lineOptions) {
            lineOptions = null;
            if (record.Type != 0x1018 || record.Payload.Length < 2) {
                return false;
            }

            lineOptions = new LegacyXlsChartLineOptions(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadAreaOptions(BiffRecord record, out LegacyXlsChartAreaOptions? areaOptions) {
            areaOptions = null;
            if (record.Type != 0x101A || record.Payload.Length < 2) {
                return false;
            }

            areaOptions = new LegacyXlsChartAreaOptions(BiffRecordReader.ReadUInt16(record.Payload, 0));
            return true;
        }

        private static bool TryReadBopPopOptions(BiffRecord record, out LegacyXlsChartBopPopOptions? options) {
            options = null;
            if (record.Type != 0x1061 || record.Payload.Length < 22) {
                return false;
            }

            options = new LegacyXlsChartBopPopOptions(
                record.Payload[0],
                record.Payload[1] != 0,
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadInt16(record.Payload, 6),
                BiffRecordReader.ReadInt16(record.Payload, 8),
                BiffRecordReader.ReadInt16(record.Payload, 10),
                BiffRecordReader.ReadDouble(record.Payload, 12),
                BiffRecordReader.ReadUInt16(record.Payload, 20));
            return true;
        }

        private static bool TryReadBopPopCustomSplit(BiffRecord record, out LegacyXlsChartBopPopCustomSplit? split) {
            split = null;
            if (record.Type != 0x1067 || record.Payload.Length < 3) {
                return false;
            }

            ushort bitCount = BiffRecordReader.ReadUInt16(record.Payload, 0);
            int expectedBitmapByteCount = 1 + (bitCount / 8);
            int bitmapBytesAvailable = Math.Max(0, record.Payload.Length - 2);
            int bitmapBytesToRead = Math.Min(expectedBitmapByteCount, bitmapBytesAvailable);
            int paddingBits = Math.Max(0, (expectedBitmapByteCount * 8) - bitCount);
            int dataPointCount = bitCount == 0 ? 0 : bitCount - 1;
            var secondaryDataPointIndexes = new List<int>();
            bool noSecondaryDataPointsMarker = false;

            for (int bitIndex = 0; bitIndex < bitCount; bitIndex++) {
                int absoluteBitIndex = paddingBits + bitIndex;
                int byteIndex = absoluteBitIndex / 8;
                if (byteIndex >= bitmapBytesToRead) {
                    break;
                }

                int bitInByte = 7 - (absoluteBitIndex % 8);
                bool isSet = (record.Payload[2 + byteIndex] & (1 << bitInByte)) != 0;
                if (bitIndex < dataPointCount) {
                    if (isSet) {
                        secondaryDataPointIndexes.Add(bitIndex);
                    }
                } else {
                    noSecondaryDataPointsMarker = isSet;
                }
            }

            split = new LegacyXlsChartBopPopCustomSplit(
                bitCount,
                bitmapBytesAvailable,
                secondaryDataPointIndexes,
                noSecondaryDataPointsMarker);
            return true;
        }

        private static bool TryReadThreeDimensionalOptions(BiffRecord record, out LegacyXlsChart3DOptions? options) {
            options = null;
            if (record.Type != 0x103A || record.Payload.Length < 14) {
                return false;
            }

            options = new LegacyXlsChart3DOptions(
                BiffRecordReader.ReadInt16(record.Payload, 0),
                BiffRecordReader.ReadInt16(record.Payload, 2),
                BiffRecordReader.ReadInt16(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 6),
                BiffRecordReader.ReadInt16(record.Payload, 8),
                BiffRecordReader.ReadUInt16(record.Payload, 10),
                BiffRecordReader.ReadUInt16(record.Payload, 12));
            return true;
        }

        private static bool TryReadThreeDimensionalBarShapeOptions(BiffRecord record, out LegacyXlsChart3DBarShapeOptions? options) {
            options = null;
            if (record.Type != 0x105F || record.Payload.Length < 2) {
                return false;
            }

            options = new LegacyXlsChart3DBarShapeOptions(record.Payload[0], record.Payload[1]);
            return true;
        }

        private static bool TryReadScatterOptions(BiffRecord record, out LegacyXlsChartScatterOptions? options) {
            options = null;
            if (record.Type != 0x101B || record.Payload.Length < 6) {
                return false;
            }

            options = new LegacyXlsChartScatterOptions(
                BiffRecordReader.ReadUInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadUInt16(record.Payload, 4));
            return true;
        }

        private static bool TryReadFontBasisOptions(BiffRecord record, out LegacyXlsChartFontBasisOptions? options) {
            options = null;
            if ((record.Type != 0x1060 && record.Type != 0x1068) || record.Payload.Length < 10) {
                return false;
            }

            options = new LegacyXlsChartFontBasisOptions(
                BiffRecordReader.ReadUInt16(record.Payload, 0),
                BiffRecordReader.ReadUInt16(record.Payload, 2),
                BiffRecordReader.ReadUInt16(record.Payload, 4),
                BiffRecordReader.ReadUInt16(record.Payload, 6),
                BiffRecordReader.ReadUInt16(record.Payload, 8));
            return true;
        }

        private static bool TryReadLayout12(BiffRecord record, out LegacyXlsChartLayout12? layout) {
            layout = null;
            if (record.Type != 0x089D || record.Payload.Length < 60) {
                return false;
            }

            ushort frtRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (frtRecordType != 0x089D) {
                return false;
            }

            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 16);
            layout = new LegacyXlsChartLayout12(
                BiffRecordReader.ReadUInt32(record.Payload, 12),
                (byte)((flags >> 1) & 0x000F),
                BiffRecordReader.ReadUInt16(record.Payload, 18),
                BiffRecordReader.ReadUInt16(record.Payload, 20),
                BiffRecordReader.ReadUInt16(record.Payload, 22),
                BiffRecordReader.ReadUInt16(record.Payload, 24),
                BiffRecordReader.ReadDouble(record.Payload, 26),
                BiffRecordReader.ReadDouble(record.Payload, 34),
                BiffRecordReader.ReadDouble(record.Payload, 42),
                BiffRecordReader.ReadDouble(record.Payload, 50));
            return true;
        }

        private static bool TryReadFutureRecordInfo(BiffRecord record, out LegacyXlsChartFutureRecordInfo? info) {
            info = null;
            if (record.Type != 0x0850 || record.Payload.Length < 8) {
                return false;
            }

            ushort frtRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (frtRecordType != 0x0850) {
                return false;
            }

            ushort rangeCount = BiffRecordReader.ReadUInt16(record.Payload, 6);
            int availableRanges = Math.Max(0, (record.Payload.Length - 8) / 4);
            int rangesToRead = Math.Min(rangeCount, availableRanges);
            var ranges = new List<LegacyXlsChartFutureRecordRange>(rangesToRead);
            for (int index = 0; index < rangesToRead; index++) {
                int offset = 8 + (index * 4);
                ranges.Add(new LegacyXlsChartFutureRecordRange(
                    BiffRecordReader.ReadUInt16(record.Payload, offset),
                    BiffRecordReader.ReadUInt16(record.Payload, offset + 2)));
            }

            info = new LegacyXlsChartFutureRecordInfo(record.Payload[4], record.Payload[5], ranges);
            return true;
        }

        private static bool TryReadFutureBlock(BiffRecord record, out LegacyXlsChartFutureBlock? block) {
            block = null;
            if (record.Type != 0x0852 && record.Type != 0x0853) {
                return false;
            }

            if (record.Payload.Length < 6) {
                return false;
            }

            ushort frtRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (frtRecordType != record.Type) {
                return false;
            }

            ushort objectKind = BiffRecordReader.ReadUInt16(record.Payload, 4);
            if (record.Type == 0x0853) {
                block = new LegacyXlsChartFutureBlock(false, objectKind, null, null, null);
                return true;
            }

            if (record.Payload.Length < 12) {
                return false;
            }

            block = new LegacyXlsChartFutureBlock(
                true,
                objectKind,
                BiffRecordReader.ReadUInt16(record.Payload, 6),
                BiffRecordReader.ReadUInt16(record.Payload, 8),
                BiffRecordReader.ReadUInt16(record.Payload, 10));
            return true;
        }

        private static bool TryReadXmlTokenChain(BiffRecord record, out LegacyXlsChartXmlTokenChain? chain) {
            chain = null;
            if (record.Type != 0x089E || record.Payload.Length < 20) {
                return false;
            }

            ushort frtRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (frtRecordType != 0x089E) {
                return false;
            }

            uint declaredByteCount = BiffRecordReader.ReadUInt32(record.Payload, 12);
            int firstSegmentByteCount = Math.Max(0, record.Payload.Length - 20);
            uint trailingUnusedValue = BiffRecordReader.ReadUInt32(record.Payload, record.Payload.Length - 4);
            chain = new LegacyXlsChartXmlTokenChain(declaredByteCount, firstSegmentByteCount, trailingUnusedValue) { View = ReadViewTokens(record.Payload) };
            return true;
        }

        private static IReadOnlyDictionary<ushort, int>? ReadViewTokens(byte[] payload) {
            const ushort view = 0x37;
            if (BiffRecordReader.ReadUInt16(payload, 18) != view) return null;
            var values = new Dictionary<ushort, int>();
            for (int offset = 20; offset + 6 <= payload.Length;) {
                ushort tag = BiffRecordReader.ReadUInt16(payload, offset + 2);
                switch (payload[offset]) {
                    case 0x02:
                        values[tag] = payload[offset + 4];
                        offset += 6;
                        break;
                    case 0x03 when offset + 16 <= payload.Length:
                        if (BitConverter.ToDouble(payload, offset + 8) is >= 0d and <= short.MaxValue and var number) values[tag] = (int)Math.Round(number);
                        offset += 16;
                        break;
                    case 0x04 when offset + 8 <= payload.Length:
                        values[tag] = unchecked((int)BiffRecordReader.ReadUInt32(payload, offset + 4));
                        offset += 8;
                        break;
                    default:
                        return values;
                }
            }
            return values;
        }

        private static bool TryReadPlotAreaLayout12(BiffRecord record, out LegacyXlsChartPlotAreaLayout12? layout) {
            layout = null;
            if (record.Type != 0x08A7 || record.Payload.Length < 68) {
                return false;
            }

            ushort frtRecordType = BiffRecordReader.ReadUInt16(record.Payload, 0);
            if (frtRecordType != 0x08A7) {
                return false;
            }

            ushort flags = BiffRecordReader.ReadUInt16(record.Payload, 16);
            layout = new LegacyXlsChartPlotAreaLayout12(
                BiffRecordReader.ReadUInt32(record.Payload, 12),
                (flags & 0x0001) != 0,
                BiffRecordReader.ReadInt16(record.Payload, 18),
                BiffRecordReader.ReadInt16(record.Payload, 20),
                BiffRecordReader.ReadInt16(record.Payload, 22),
                BiffRecordReader.ReadInt16(record.Payload, 24),
                BiffRecordReader.ReadUInt16(record.Payload, 26),
                BiffRecordReader.ReadUInt16(record.Payload, 28),
                BiffRecordReader.ReadUInt16(record.Payload, 30),
                BiffRecordReader.ReadUInt16(record.Payload, 32),
                BiffRecordReader.ReadDouble(record.Payload, 34),
                BiffRecordReader.ReadDouble(record.Payload, 42),
                BiffRecordReader.ReadDouble(record.Payload, 50),
                BiffRecordReader.ReadDouble(record.Payload, 58));
            return true;
        }

        private static bool TryReadSheetProperties(BiffRecord record, out LegacyXlsChartSheetProperties? sheetProperties) {
            sheetProperties = null;
            if (record.Type != 0x1044 || record.Payload.Length < 4) {
                return false;
            }

            sheetProperties = new LegacyXlsChartSheetProperties(
                BiffRecordReader.ReadUInt16(record.Payload, 0),
                record.Payload[2]);
            return true;
        }

        private static string ReadLongRgbHex(byte[] bytes, int offset) {
            if (offset < 0 || offset + 3 > bytes.Length) throw new InvalidDataException("Unexpected end of BIFF chart color.");
            return "#" + bytes[offset].ToString("X2") + bytes[offset + 1].ToString("X2") + bytes[offset + 2].ToString("X2");
        }

        private static string GetAxisTypeName(ushort axisType) {
            switch (axisType) {
                case 0x0000:
                    return "CategoryOrHorizontalValue";
                case 0x0001:
                    return "ValueOrVerticalValue";
                case 0x0002:
                    return "Series";
                default:
                    return $"Unknown:0x{axisType:X4}";
            }
        }

        private static string GetSeriesDataTypeName(ushort dataType) {
            switch (dataType) {
                case 0x0001:
                    return "Numeric";
                case 0x0003:
                    return "Text";
                default:
                    return $"Unknown:0x{dataType:X4}";
            }
        }

        private static string GetSeriesDataCacheIndexName(ushort index) {
            switch (index) {
                case 0x0001:
                    return "ValuesOrVerticalValues";
                case 0x0002:
                    return "CategoryLabelsOrHorizontalValues";
                case 0x0003:
                    return "BubbleSizes";
                default:
                    return $"Unknown:0x{index:X4}";
            }
        }

        private static string GetLineStyleName(ushort style) {
            switch (style) {
                case 0x0000:
                    return "Solid";
                case 0x0001:
                    return "Dash";
                case 0x0002:
                    return "Dot";
                case 0x0003:
                    return "DashDot";
                case 0x0004:
                    return "DashDotDot";
                case 0x0005:
                    return "None";
                case 0x0006:
                    return "DarkGrayPattern";
                case 0x0007:
                    return "MediumGrayPattern";
                case 0x0008:
                    return "LightGrayPattern";
                default:
                    return $"Unknown:0x{style:X4}";
            }
        }

        private static string GetLineWeightName(short weight) {
            switch (weight) {
                case -1:
                    return "Hairline";
                case 0:
                    return "Narrow";
                case 1:
                    return "Medium";
                case 2:
                    return "Wide";
                default:
                    return $"Unknown:0x{unchecked((ushort)weight):X4}";
            }
        }

        private static string GetAreaPatternName(ushort pattern) {
            switch (pattern) {
                case 0x0000:
                    return "None";
                case 0x0001:
                    return "Solid";
                case 0x0002:
                    return "MediumGray";
                case 0x0003:
                    return "DarkGray";
                case 0x0004:
                    return "LightGray";
                case 0x0005:
                    return "HorizontalStripes";
                case 0x0006:
                    return "VerticalStripes";
                case 0x0007:
                    return "DownwardDiagonalStripes";
                case 0x0008:
                    return "UpwardDiagonalStripes";
                case 0x0009:
                    return "Grid";
                case 0x000a:
                    return "Trellis";
                case 0x000b:
                    return "LightHorizontalStripes";
                case 0x000c:
                    return "LightVerticalStripes";
                case 0x000d:
                    return "LightDown";
                case 0x000e:
                    return "LightUp";
                case 0x000f:
                    return "LightGrid";
                case 0x0010:
                    return "LightTrellis";
                case 0x0011:
                    return "Gray125";
                case 0x0012:
                    return "Gray0625";
                default:
                    return $"Unknown:0x{pattern:X4}";
            }
        }

        private static string GetMarkerTypeName(ushort markerType) {
            switch (markerType) {
                case 0x0000:
                    return "None";
                case 0x0001:
                    return "Square";
                case 0x0002:
                    return "Diamond";
                case 0x0003:
                    return "Triangle";
                case 0x0004:
                    return "SquareWithX";
                case 0x0005:
                    return "SquareWithAsterisk";
                case 0x0006:
                    return "ShortBar";
                case 0x0007:
                    return "LongBar";
                case 0x0008:
                    return "Circle";
                case 0x0009:
                    return "SquareWithPlus";
                default:
                    return $"Unknown:0x{markerType:X4}";
            }
        }

        private static string GetPositionModeName(ushort mode) {
            switch (mode) {
                case 0x0000:
                    return "MDFX";
                case 0x0001:
                    return "MDABS";
                case 0x0002:
                    return "MDPARENT";
                case 0x0003:
                    return "MDKTH";
                case 0x0005:
                    return "MDCHART";
                default:
                    return $"Unknown:0x{mode:X4}";
            }
        }

        private static string GetDataSourceIdName(byte sourceId) {
            switch (sourceId) {
                case 0x00:
                    return "Name";
                case 0x01:
                    return "ValuesOrHorizontalValues";
                case 0x02:
                    return "CategoriesOrVerticalValues";
                case 0x03:
                    return "BubbleSizes";
                default:
                    return $"Unknown:0x{sourceId:X2}";
            }
        }

        private static string GetDataSourceReferenceTypeName(byte referenceType) {
            switch (referenceType) {
                case 0x00:
                    return "AutomaticallyGenerated";
                case 0x01:
                    return "FormulaTextOrValue";
                case 0x02:
                    return "WorksheetRange";
                default:
                    return $"Unknown:0x{referenceType:X2}";
            }
        }

        private static string GetPositionSemanticTypeName(ushort topLeftMode, ushort bottomRightMode) {
            if (topLeftMode == 0x0002 && bottomRightMode == 0x0002) {
                return "PlotAreaOrAttachedLabel";
            }

            if (topLeftMode == 0x0005 && bottomRightMode == 0x0001) {
                return "LegendManualSize";
            }

            if (topLeftMode == 0x0005 && bottomRightMode == 0x0002) {
                return "LegendApplicationSize";
            }

            if (topLeftMode == 0x0003 && bottomRightMode == 0x0002) {
                return "LegendInDataTable";
            }

            return "Unknown";
        }

        private static string GetPositionX1Y1MeaningName(ushort topLeftMode, ushort bottomRightMode) {
            if (topLeftMode == 0x0002 && bottomRightMode == 0x0002) {
                return "ChartAreaSprcOffsetOrAttachedLabelOffset";
            }

            if (topLeftMode == 0x0005 && (bottomRightMode == 0x0001 || bottomRightMode == 0x0002)) {
                return "ChartAreaSprcOffset";
            }

            if (topLeftMode == 0x0003 && bottomRightMode == 0x0002) {
                return "Ignored";
            }

            return "Unknown";
        }

        private static string GetPositionX2Y2MeaningName(ushort topLeftMode, ushort bottomRightMode) {
            if (topLeftMode == 0x0002 && bottomRightMode == 0x0002) {
                return "SprcSizeOrIgnored";
            }

            if (topLeftMode == 0x0005 && bottomRightMode == 0x0001) {
                return "PointSize";
            }

            if ((topLeftMode == 0x0005 && bottomRightMode == 0x0002)
                || (topLeftMode == 0x0003 && bottomRightMode == 0x0002)) {
                return "Ignored";
            }

            return "Unknown";
        }

        private static string GetPositionIgnoredCoordinateStateName(ushort topLeftMode, ushort bottomRightMode) {
            if (topLeftMode == 0x0002 && bottomRightMode == 0x0002) {
                return "ContextDependentX2Y2";
            }

            if (topLeftMode == 0x0005 && bottomRightMode == 0x0001) {
                return "None";
            }

            if (topLeftMode == 0x0005 && bottomRightMode == 0x0002) {
                return "X2Y2";
            }

            if (topLeftMode == 0x0003 && bottomRightMode == 0x0002) {
                return "All";
            }

            return "Unknown";
        }

        private static bool IsKnownPositionSemanticCombination(ushort topLeftMode, ushort bottomRightMode) {
            return (topLeftMode == 0x0002 && bottomRightMode == 0x0002)
                || (topLeftMode == 0x0005 && bottomRightMode == 0x0001)
                || (topLeftMode == 0x0005 && bottomRightMode == 0x0002)
                || (topLeftMode == 0x0003 && bottomRightMode == 0x0002);
        }

        private static string GetFrameTypeName(ushort frameType) {
            switch (frameType) {
                case 0x0000:
                    return "Frame";
                case 0x0004:
                    return "ShadowFrame";
                default:
                    return $"Unknown:0x{frameType:X4}";
            }
        }

        private static string GetAxisLineFormatTargetName(ushort targetId) {
            switch (targetId) {
                case 0x0000:
                    return "AxisLine";
                case 0x0001:
                    return "MajorGridlines";
                case 0x0002:
                    return "MinorGridlines";
                case 0x0003:
                    return "WallsOrFloor3D";
                default:
                    return $"Unknown:0x{targetId:X4}";
            }
        }

        private static string? GetChartTypeName(ushort type) {
            switch (type) {
                case 0x1017:
                    return "Bar";
                case 0x1018:
                    return "Line";
                case 0x1019:
                    return "Pie";
                case 0x101A:
                    return "Area";
                case 0x101B:
                    return "Scatter";
                case 0x103A:
                    return "ThreeDimensional";
                case 0x103E:
                    return "Radar";
                case 0x103F:
                    return "Surface";
                case 0x1040:
                    return "FilledRadar";
                case 0x105F:
                    return "ThreeDimensionalBarShape";
                case 0x1061:
                    return "BarOfPieOrPieOfPie";
                case 0x1067:
                    return "CustomBarOfPieOrPieOfPie";
                default:
                    return null;
            }
        }

        private static XlsChartRecordKind GetKind(ushort type) {
            switch (type) {
                case 0x0850: // ChartFrtInfo
                case 0x0852: // StartBlock
                case 0x0853: // EndBlock
                    return XlsChartRecordKind.FutureMetadata;
                case 0x0856: // CatLab
                    return XlsChartRecordKind.Axis;
                case 0x1001: // Units
                case 0x1002: // Chart
                case 0x1033: // Begin
                case 0x1034: // End
                case 0x1044: // ShtProps
                    return XlsChartRecordKind.Container;
                case 0x1003: // Series
                case 0x1016: // SeriesList
                case 0x1022: // ChartFormatLink
                case 0x1045: // SerToCrt
                case 0x1048: // SBaseRef
                case 0x104A: // SerParent
                case 0x1051: // BRAI
                case 0x1065: // SIIndex
                    return XlsChartRecordKind.Series;
                case 0x101D: // Axis
                case 0x101E: // Tick
                case 0x101F: // ValueRange
                case 0x1020: // CatSerRange
                case 0x1021: // AxisLineFormat
                case 0x1041: // AxisParent
                case 0x1046: // AxesUsed
                case 0x1062: // AxcExt
                    return XlsChartRecordKind.Axis;
                case 0x086B: // DataLabExtContents
                case 0x100C: // AttachedLabel
                case 0x100D: // SeriesText
                case 0x1024: // DefaultText
                case 0x1025: // Text
                case 0x1026: // FontX
                case 0x1027: // ObjectLink
                    return XlsChartRecordKind.Text;
                case 0x1006: // DataFormat
                case 0x1007: // LineFormat
                case 0x1009: // MarkerFormat
                case 0x100A: // AreaFormat
                case 0x100B: // PieFormat
                case 0x1014: // ChartFormat
                case 0x101C: // ChartLine
                case 0x103D: // DropBar
                case 0x104B: // SerAuxTrend
                case 0x104E: // Ifmt
                case 0x1050: // AlRuns
                case 0x105B: // SerAuxErrBar
                case 0x105C: // ClrtClient
                case 0x105D: // SerFmt
                case 0x1063: // Dat
                case 0x1066: // GelFrame
                    return XlsChartRecordKind.Formatting;
                case 0x1032: // Frame
                case 0x1035: // PlotArea
                case 0x104F: // Pos
                case 0x1064: // PlotGrowth
                case 0x089D: // CrtLayout12
                case 0x08A7: // CrtLayout12A
                    return XlsChartRecordKind.Layout;
                case 0x089E: // CrtMlFrt
                    return XlsChartRecordKind.Extension;
                case 0x1015: // Legend
                case 0x1043: // LegendException
                case 0x1017: // Bar
                case 0x1018: // Line
                case 0x1019: // Pie
                case 0x101A: // Area
                case 0x101B: // Scatter
                case 0x103A: // Chart3d
                case 0x103E: // Radar
                case 0x103F: // Surf
                case 0x1040: // RadarArea
                case 0x105F: // Chart3DBarShape
                case 0x1061: // BopPop
                case 0x1067: // BopPopCustom
                    return XlsChartRecordKind.ChartType;
                case 0x1060: // Fbi
                case 0x1068: // Fbi2
                    return XlsChartRecordKind.Text;
                default:
                    return XlsChartRecordKind.PreserveOnly;
            }
        }
    }
}
