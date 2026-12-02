using System.Xml;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Core.Internal.OpenXml;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel.OpenXml {
    /// <summary>The kinds of part drawing, chart and image code adds to a package.</summary>
    internal enum ExcelPartKind {
        Other,
        Workbook,
        Worksheet,
        Chartsheet,
        Drawings,
        Chart,
        ExtendedChart,
        ChartStyle,
        ChartColorStyle,
        ChartDrawing,
        Image,
        EmbeddedPackage,
        Theme,
        ThemeOverride,
        Pivot,
        Table,
        QueryTable,
        WorksheetComments,
        ThreadedComments,
        VmlDrawing,
        ExternalWorkbook,
        Connections,
        CustomXml,
        SingleCellTable,
        CustomXmlMappings,
        PivotCacheDefinition,
        PivotCacheRecords,
        SlicerCache,
        TimelineCache,
        Extended,
        ApplicationProperties,
        CustomProperties,
        DialogSheet,
        ControlProperties,
        EmbeddedObject,
        MacroSheet,
        InternationalMacroSheet,
        WorkbookRevisionHeader,
        VbaProject,
        WorkbookStyles,
        SharedStrings,
        CoreProperties,
        CellMetadata,
        RichValues,
        RichValueStructures,
        WorkbookPeople,
        DiagramColors,
        DiagramData,
        DiagramLayout,
        DiagramPersistLayout,
        CalculationChain,
        NamedSheetViews,
        Slicers,
        Timeline,
        DiagramStyle
    }

    /// <summary>
    /// A part of the workbook package that drawing, chart and image code reads and edits: its root element, its
    /// relationships, the parts it relates to and its bytes. Code outside this file names no SDK type for parts. While
    /// the workbook is held by the Open XML SDK the part is an SDK part, passed as <see cref="object"/>; this is the only
    /// place drawing code touches SDK parts, and it goes when charts are written to OfficeIMO's own package.
    /// </summary>
    internal readonly partial struct ExcelPartRef : IEquatable<ExcelPartRef> {
        private readonly OpenXmlPart? _part;
        private readonly ExcelSheet? _worksheet;

        private ExcelPartRef(OpenXmlPart part, ExcelSheet? worksheet = null) {
            _part = part;
            _worksheet = worksheet;
        }

        /// <summary>An SDK part, passed as <see cref="object"/> so callers name no SDK type.</summary>
        internal static ExcelPartRef FromSdk(object? part) => part is SpreadsheetDocument workbook ? FromSdk(workbook.WorkbookPart) : part is OpenXmlPart sdk ? new ExcelPartRef(sdk) : default;

        internal static ExcelPartRef None => default;

        internal bool IsNone => _part == null;
        internal bool Exists => _part != null;

        /// <summary>The SDK part, or null.</summary>
        internal object? SdkPart => _part;

        internal object? Identity => _part;

        // ---- Parts of the workbook --------------------------------------------------------------------------------

        /// <summary>The worksheet part after pending cell and comment edits have been applied.</summary>
        internal static ExcelPartRef Worksheet(ExcelSheet sheet) => new((WorksheetPart)sheet.GetWorksheetPartForExternalAccess()._part!, sheet);

        /// <summary>Gets the part for metadata and identity lookups. Cell readers and package writers use <see cref="Worksheet"/> to include pending edits.</summary>
        internal static ExcelPartRef WorksheetForMetadata(ExcelSheet sheet) => new((WorksheetPart)sheet.WorksheetMetadataPart._part!, sheet);

        /// <summary>The workbook part.</summary>
        internal static ExcelPartRef Workbook(ExcelDocument document) => new(document.WorkbookPartRoot);

        /// <summary>The worksheet parts of the workbook, with their relationship ids.</summary>
        internal static IEnumerable<ExcelPartRef> WorksheetParts(ExcelDocument document) {
            foreach (WorksheetPart part in document.WorkbookPartRoot.WorksheetParts) yield return new ExcelPartRef(part);
        }

        /// <summary>The chartsheet parts of the workbook.</summary>
        internal static IEnumerable<ExcelPartRef> ChartsheetParts(ExcelDocument document) {
            foreach (ChartsheetPart part in document.WorkbookPartRoot.ChartsheetParts) yield return new ExcelPartRef(part);
        }

        /// <summary>Whether the sheet's element is still in the workbook's sheet list.</summary>
        internal static bool IsSheetAttached(ExcelSheet sheet) => sheet.SheetElement.Parent != null;

        /// <summary>The sheet id the workbook gives the sheet, or null.</summary>
        internal static uint? SheetId(ExcelSheet sheet) => sheet.SheetElement.SheetId?.Value;

        // ---- The part ---------------------------------------------------------------------------------------------

        /// <summary>The part name, such as <c>/xl/charts/chart1.xml</c>.</summary>
        internal string Name => _part?.Uri.OriginalString ?? string.Empty;

        /// <summary>The URI of an existing part, which identifies it across relationships.</summary>
        internal Uri Uri => _part?.Uri ?? throw new InvalidOperationException("There is no part.");

        internal string ContentType => _part?.ContentType ?? string.Empty;
        internal string? RelationshipType => _part?.RelationshipType;
        internal bool IsReadOnly => _part?.OpenXmlPackage.FileOpenAccess == FileAccess.Read;
        internal bool ProcessesMarkupCompatibility => _part?.OpenXmlPackage.MarkupCompatibilityProcessSettings.ProcessMode != MarkupCompatibilityProcessMode.NoProcess;
        /// <summary>
        /// The Office version whose markup-compatibility branches the package reads, or null when it keeps alternate
        /// content as written.
        /// </summary>
        internal OfficeOpenXmlFileFormatVersion? CompatibilityTarget {
            get {
                if (_part == null) return null;
                MarkupCompatibilityProcessSettings settings = _part.OpenXmlPackage.MarkupCompatibilityProcessSettings;
                if (settings.ProcessMode == MarkupCompatibilityProcessMode.NoProcess) return null;
                return settings.TargetFileFormatVersions switch {
                    FileFormatVersions.Office2010 => OfficeOpenXmlFileFormatVersion.Office2010,
                    FileFormatVersions.Office2013 => OfficeOpenXmlFileFormatVersion.Office2013,
                    FileFormatVersions.Office2016 => OfficeOpenXmlFileFormatVersion.Office2016,
                    FileFormatVersions.Office2019 => OfficeOpenXmlFileFormatVersion.Office2019,
                    FileFormatVersions.Office2021 => OfficeOpenXmlFileFormatVersion.Office2021,
                    FileFormatVersions.Microsoft365 => OfficeOpenXmlFileFormatVersion.Microsoft365,
                    _ => OfficeOpenXmlFileFormatVersion.Office2007
                };
            }
        }
        internal bool HasExternalRelationships => _part?.ExternalRelationships.Any() == true;
        internal bool IsRootLoaded => _part?.IsRootElementLoaded == true;
        internal ExcelPartKind Kind => _part switch {
            WorkbookPart => ExcelPartKind.Workbook,
            WorksheetPart => ExcelPartKind.Worksheet,
            ChartsheetPart => ExcelPartKind.Chartsheet,
            DrawingsPart => ExcelPartKind.Drawings,
            ChartPart => ExcelPartKind.Chart,
            ExtendedChartPart => ExcelPartKind.ExtendedChart,
            ChartStylePart => ExcelPartKind.ChartStyle,
            ChartColorStylePart => ExcelPartKind.ChartColorStyle,
            ChartDrawingPart => ExcelPartKind.ChartDrawing,
            ImagePart => ExcelPartKind.Image,
            EmbeddedPackagePart => ExcelPartKind.EmbeddedPackage,
            ThemePart => ExcelPartKind.Theme,
            ThemeOverridePart => ExcelPartKind.ThemeOverride,
            PivotTablePart => ExcelPartKind.Pivot,
            PivotTableCacheDefinitionPart => ExcelPartKind.PivotCacheDefinition,
            PivotTableCacheRecordsPart => ExcelPartKind.PivotCacheRecords,
            SlicerCachePart => ExcelPartKind.SlicerCache,
            TimeLineCachePart => ExcelPartKind.TimelineCache,
            TableDefinitionPart => ExcelPartKind.Table,
            QueryTablePart => ExcelPartKind.QueryTable,
            WorksheetCommentsPart => ExcelPartKind.WorksheetComments,
            WorksheetThreadedCommentsPart => ExcelPartKind.ThreadedComments,
            WorkbookPersonPart => ExcelPartKind.WorkbookPeople,
            DiagramColorsPart => ExcelPartKind.DiagramColors,
            DiagramDataPart => ExcelPartKind.DiagramData,
            DiagramLayoutDefinitionPart => ExcelPartKind.DiagramLayout,
            DiagramPersistLayoutPart => ExcelPartKind.DiagramPersistLayout,
            DiagramStylePart => ExcelPartKind.DiagramStyle,
            VmlDrawingPart => ExcelPartKind.VmlDrawing,
            ExternalWorkbookPart => ExcelPartKind.ExternalWorkbook,
            ConnectionsPart => ExcelPartKind.Connections,
            ExtendedPart => ExcelPartKind.Extended,
            ExtendedFilePropertiesPart => ExcelPartKind.ApplicationProperties,
            CustomFilePropertiesPart => ExcelPartKind.CustomProperties,
            CustomXmlPart => ExcelPartKind.CustomXml,
            SingleCellTablePart => ExcelPartKind.SingleCellTable,
            CustomXmlMappingsPart => ExcelPartKind.CustomXmlMappings,
            DialogsheetPart => ExcelPartKind.DialogSheet,
            ControlPropertiesPart => ExcelPartKind.ControlProperties,
            EmbeddedObjectPart => ExcelPartKind.EmbeddedObject,
            MacroSheetPart => ExcelPartKind.MacroSheet,
            InternationalMacroSheetPart => ExcelPartKind.InternationalMacroSheet,
            WorkbookRevisionHeaderPart => ExcelPartKind.WorkbookRevisionHeader,
            VbaProjectPart => ExcelPartKind.VbaProject,
            WorkbookStylesPart => ExcelPartKind.WorkbookStyles,
            CellMetadataPart => ExcelPartKind.CellMetadata,
            RdRichValuePart => ExcelPartKind.RichValues,
            RdRichValueStructurePart => ExcelPartKind.RichValueStructures,
            SharedStringTablePart => ExcelPartKind.SharedStrings,
            CoreFilePropertiesPart => ExcelPartKind.CoreProperties,
            CalculationChainPart => ExcelPartKind.CalculationChain,
            NamedSheetViewsPart => ExcelPartKind.NamedSheetViews,
            SlicersPart => ExcelPartKind.Slicers,
            TimeLinePart => ExcelPartKind.Timeline,
            _ => ExcelPartKind.Other
        };

        /// <summary>The root element, read from the part on first use; none for a part without XML content.</summary>
        internal OfficeXmlNode Root => OfficeXmlNode.FromSdk(_part?.RootElement);

        internal bool IsOwnedPivotPart => _part?.IsOwnedPivotPart() == true;

        internal PivotXml.Element? ReadLoadedPivotRootForSave() => IsOwnedPivotPart ? _part!.ReadLoadedPivotForSave() : null;

        /// <summary>Reads a pivot payload without loading an SDK part root.</summary>
        internal OfficeXmlNode ReadPivotRoot() {
            if (_part == null || !_part.IsOwnedPivotPart()) return default;
            // An unloaded part still has its original encoded stream. Loaded SDK markup is already decoded.
            string? exposedMarkup = _part.IsRootElementLoaded ? _part.ReadExposedPivotMarkup() : null;
            using Stream source = exposedMarkup == null ? OpenRead() : new MemoryStream(Encoding.UTF8.GetBytes(exposedMarkup), writable: false);
            long maximum = _part.OpenXmlPackage.MaxCharactersInPart;
            if (maximum > 0) {
                var settings = new XmlReaderSettings {
                    DtdProcessing = DtdProcessing.Prohibit, MaxCharactersInDocument = maximum
                };
                using var text = exposedMarkup == null ? null : new StringReader(exposedMarkup);
                using var reader = text == null ? XmlReader.Create(source, settings) : XmlReader.Create(text, settings);
                while (reader.Read()) { }
            }
            using var copy = new MemoryStream();
            if (maximum == 0) {
                source.CopyTo(copy);
            } else if (source.CanSeek) {
                source.Position = 0;
                source.CopyTo(copy);
            } else {
                using Stream reread = OpenRead();
                reread.CopyTo(copy);
            }
            if (copy.Length == 0) return default;
            var compatibility = _part.PivotCompatibilityNamespaceResolver();
            OfficeXmlTree tree = OfficeXmlTree.Parse(copy.GetBuffer(), checked((int)copy.Length), new OfficeXmlNamespaces.Table(),
                compatibility != null, compatibility);
            _part.MarkInspectedPivotPayload();
            return new OfficeXmlNode(tree, tree.Root);
        }

        /// <summary>Writes the root element back to the part.</summary>
        internal void SaveRoot() {
            if (_worksheet != null) {
                _worksheet.SaveWorksheetMetadata();
            } else if (_part?.RootElement is OpenXmlPartRootElement root) {
                root.Save();
            }
        }

        /// <summary>Replaces the part's root element with a new one of this name, written back to the part.</summary>
        internal OfficeXmlNode SetRootMarkup(byte[] markup) {
            if (_part == null) throw new InvalidOperationException("There is no part.");
            RestoreUnloadedMetadata(markup);
            return Root;
        }

        /// <summary>Attaches table markup for editing before the worksheet saves pending parts.</summary>
        internal OfficeXmlNode SetTableRoot(OfficeXmlNode markup) {
            var part = (TableDefinitionPart)_part!;
            part.Table = new Table(Encoding.UTF8.GetString(markup.OuterXml()));
            return OfficeXmlNode.FromSdk(part.Table);
        }

        /// <summary>Opens the part's bytes for reading.</summary>
        internal Stream OpenRead() => _part!.GetStream(FileMode.Open, FileAccess.Read);

        internal Stream OpenWrite() => _part!.GetStream(FileMode.Create, FileAccess.Write);

        /// <summary>Reads the current worksheet, including changes still held in its grid.</summary>
        internal Stream OpenWorksheetSnapshot() {
            if (_part is not WorksheetPart worksheet || !ExcelSheet.TryGetLoadedGrid(ExcelPartRef.FromSdk(worksheet), out ExcelWorksheetGrid grid)) {
                return OpenRead();
            }
            var snapshot = new MemoryStream();
            try {
                ExcelSheet.WriteWorksheet(grid, snapshot);
                snapshot.Position = 0;
                return snapshot;
            } catch {
                snapshot.Dispose();
                throw;
            }
        }

        internal bool TryGetWorksheetGrid(out ExcelWorksheetGrid grid) {
            grid = null!;
            return _part is WorksheetPart worksheet && ExcelSheet.TryGetLoadedGrid(ExcelPartRef.FromSdk(worksheet), out grid);
        }

        /// <summary>The part's bytes.</summary>
        internal byte[] ReadAllBytes() {
            using Stream stream = _part!.GetStream(FileMode.Open, FileAccess.Read);
            using var copy = new MemoryStream();
            stream.CopyTo(copy);
            return copy.ToArray();
        }

        /// <summary>Replaces the part's bytes.</summary>
        internal void Feed(byte[] data) {
            using var stream = new MemoryStream(data, writable: false);
            Feed(stream);
        }

        internal void Feed(Stream stream) => _part!.FeedData(stream);

        internal IEnumerable<ExcelPartRef> ParentParts() {
            if (_part == null) yield break;
            foreach (OpenXmlPart parent in _part.GetParentParts()) yield return new ExcelPartRef(parent);
        }

        /// <summary>Reads the current XML element as text for serializers that write textual fragments.</summary>
        internal static string ReadMarkupText(OfficeXmlNode node) =>
            node.SdkElement is OpenXmlElement element ? element.OuterXml : Encoding.UTF8.GetString(node.OuterXmlPreservingMarkup());

        /// <summary>Writes the current XML root into an existing XML writer.</summary>
        internal static void WriteMarkup(OfficeXmlNode root, XmlWriter writer) {
            if (root.SdkElement is OpenXmlElement sdk) {
                sdk.WriteTo(writer);
                return;
            }
            byte[] markup = root.OuterXmlPreservingMarkup();
            using var source = new MemoryStream(markup, writable: false);
            using XmlReader reader = XmlReader.Create(source, new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit });
            reader.MoveToContent();
            writer.WriteNode(reader, true);
        }

        /// <summary>Writes materialized children in order, preserving non-element markup alongside projected elements.</summary>
        internal static void WriteMaterializedChildren(OfficeXmlNode root, XmlWriter writer, Action<OfficeXmlNode> writeElement) {
            foreach (OpenXmlElement child in ((OpenXmlElement)root.SdkElement!).ChildElements) {
                if (child is OpenXmlMiscNode) child.WriteTo(writer);
                else writeElement(OfficeXmlNode.FromSdk(child));
            }
        }

        /// <summary>Reads recognized column definitions, excluding markup the worksheet schema leaves opaque.</summary>
        internal static IEnumerable<OfficeXmlNode> ReadMaterializedColumnDefinitions(OfficeXmlNode worksheet) =>
            ((Worksheet)worksheet.SdkElement!).Descendants<Column>().Select(OfficeXmlNode.FromSdk);

        internal bool HasDataPartReferences => _part?.DataPartReferenceRelationships.Any() == true;

        internal IEnumerable<(string Id, string Type, string Target, bool External)> ReferenceRelationships() =>
            _part == null ? Enumerable.Empty<(string, string, string, bool)>() : ReadReferenceRelationships(_part);

        internal static IEnumerable<(string Id, string Type, string Target, bool External)> ReadReferenceRelationships(OpenXmlPartContainer part) {
            foreach (ExternalRelationship relationship in part.ExternalRelationships)
                yield return (relationship.Id, relationship.RelationshipType, relationship.Uri.OriginalString, true);
            foreach (HyperlinkRelationship relationship in part.HyperlinkRelationships)
                yield return (relationship.Id, relationship.RelationshipType, relationship.Uri.OriginalString, relationship.IsExternal);
        }

        internal IEnumerable<(string Id, string Type, string Target)> FingerprintReferenceRelationships() {
            if (_part == null) yield break;
            foreach (var relationship in _part.ExternalRelationships.OrderBy(item => item.Id, StringComparer.Ordinal))
                yield return (relationship.Id, relationship.RelationshipType, relationship.Uri.OriginalString);
            foreach (var relationship in _part.HyperlinkRelationships.OrderBy(item => item.Id, StringComparer.Ordinal))
                yield return (relationship.Id, "hyperlink", relationship.Uri.OriginalString);
        }

        // ---- Relationships ----------------------------------------------------------------------------------------

        /// <summary>The internal part a relationship id targets, or none.</summary>
        internal ExcelPartRef GetPartById(string? id) =>
            _part != null && !string.IsNullOrEmpty(id) && _part.TryGetPartById(id!, out OpenXmlPart? related) ? new ExcelPartRef(related!) : default;

        /// <summary>The internal target of a required relationship.</summary>
        internal ExcelPartRef GetRequiredPartById(string id) => new(_part!.GetPartById(id));

        /// <summary>The relationship id under which this part relates to <paramref name="child"/>, or null.</summary>
        internal string? GetIdOfPart(ExcelPartRef child) {
            if (_part == null || child._part == null) return null;
            foreach (IdPartPair pair in _part.Parts) {
                if (ReferenceEquals(pair.OpenXmlPart, child._part)) return pair.RelationshipId;
            }
            return null;
        }

        /// <summary>The parts this part relates to, with their relationship ids, in relationship order.</summary>
        internal IEnumerable<(string Id, ExcelPartRef Part)> Parts {
            get {
                if (_part == null) yield break;
                foreach (IdPartPair pair in _part.Parts) yield return (pair.RelationshipId, new ExcelPartRef(pair.OpenXmlPart));
            }
        }

        /// <summary>The related parts of one kind, in relationship order.</summary>
        internal IEnumerable<ExcelPartRef> PartsOfKind(ExcelPartKind kind) {
            if (_part == null) yield break;
            foreach (IdPartPair pair in _part.Parts) {
                var part = new ExcelPartRef(pair.OpenXmlPart);
                if (part.Kind == kind) yield return part;
            }
        }

        /// <summary>The first related part of one kind, or none.</summary>
        internal ExcelPartRef FirstPartOfKind(ExcelPartKind kind) {
            foreach (ExcelPartRef part in PartsOfKind(kind)) return part;
            return default;
        }

        /// <summary>The drawing part of a worksheet or chartsheet, or none.</summary>
        internal ExcelPartRef Drawings => _part switch {
            WorksheetPart worksheet => new ExcelPartRef(worksheet.DrawingsPart!),
            ChartsheetPart chartsheet => new ExcelPartRef(chartsheet.DrawingsPart!),
            _ => default
        };

        /// <summary>The theme part of the workbook, or none.</summary>
        internal ExcelPartRef Theme => _part is WorkbookPart workbook ? new ExcelPartRef(workbook.ThemePart!) : default;

        /// <summary>Adds a new part of a kind that has a fixed content type, related under a new or given id.</summary>
        internal ExcelPartRef AddNewPart(ExcelPartKind kind, string? id = null) {
            if (_part == null) throw new InvalidOperationException("There is no part to add a part to.");
            OpenXmlPart added = kind switch {
                ExcelPartKind.CellMetadata => id == null ? _part.AddNewPart<CellMetadataPart>() : _part.AddNewPart<CellMetadataPart>(id),
                ExcelPartKind.SharedStrings => id == null ? _part.AddNewPart<SharedStringTablePart>() : _part.AddNewPart<SharedStringTablePart>(id),
                ExcelPartKind.RichValues => id == null ? _part.AddNewPart<RdRichValuePart>() : _part.AddNewPart<RdRichValuePart>(id),
                ExcelPartKind.RichValueStructures => id == null ? _part.AddNewPart<RdRichValueStructurePart>() : _part.AddNewPart<RdRichValueStructurePart>(id),
                ExcelPartKind.ThreadedComments => id == null ? _part.AddNewPart<WorksheetThreadedCommentsPart>() : _part.AddNewPart<WorksheetThreadedCommentsPart>(id),
                ExcelPartKind.WorkbookPeople => id == null ? _part.AddNewPart<WorkbookPersonPart>() : _part.AddNewPart<WorkbookPersonPart>(id),
                ExcelPartKind.Worksheet => id == null ? _part.AddNewPart<WorksheetPart>() : _part.AddNewPart<WorksheetPart>(id),
                ExcelPartKind.WorksheetComments => id == null ? _part.AddNewPart<WorksheetCommentsPart>() : _part.AddNewPart<WorksheetCommentsPart>(id),
                ExcelPartKind.VmlDrawing => id == null ? _part.AddNewPart<VmlDrawingPart>() : _part.AddNewPart<VmlDrawingPart>(id),
                ExcelPartKind.Connections => id == null ? _part.AddNewPart<ConnectionsPart>() : _part.AddNewPart<ConnectionsPart>(id),
                ExcelPartKind.CustomXml when id == null => ((WorkbookPart)_part).AddCustomXmlPart(CustomXmlPartType.CustomXml),
                ExcelPartKind.Table => id == null ? _part.AddNewPart<TableDefinitionPart>() : _part.AddNewPart<TableDefinitionPart>(id),
                ExcelPartKind.QueryTable => id == null ? _part.AddNewPart<QueryTablePart>() : _part.AddNewPart<QueryTablePart>(id),
                ExcelPartKind.Pivot => id == null ? _part.AddNewPart<PivotTablePart>() : _part.AddNewPart<PivotTablePart>(id),
                ExcelPartKind.PivotCacheDefinition => id == null ? _part.AddNewPart<PivotTableCacheDefinitionPart>() : _part.AddNewPart<PivotTableCacheDefinitionPart>(id),
                ExcelPartKind.PivotCacheRecords => id == null ? _part.AddNewPart<PivotTableCacheRecordsPart>() : _part.AddNewPart<PivotTableCacheRecordsPart>(id),
                ExcelPartKind.Theme => id == null ? _part.AddNewPart<ThemePart>() : _part.AddNewPart<ThemePart>(id),
                ExcelPartKind.Chartsheet => id == null ? _part.AddNewPart<ChartsheetPart>() : _part.AddNewPart<ChartsheetPart>(id),
                ExcelPartKind.Drawings => id == null ? _part.AddNewPart<DrawingsPart>() : _part.AddNewPart<DrawingsPart>(id),
                ExcelPartKind.Chart => id == null ? _part.AddNewPart<ChartPart>() : _part.AddNewPart<ChartPart>(id),
                ExcelPartKind.ExtendedChart => id == null ? _part.AddNewPart<ExtendedChartPart>() : _part.AddNewPart<ExtendedChartPart>(id),
                ExcelPartKind.ChartStyle => id == null ? _part.AddNewPart<ChartStylePart>() : _part.AddNewPart<ChartStylePart>(id),
                ExcelPartKind.ChartColorStyle => id == null ? _part.AddNewPart<ChartColorStylePart>() : _part.AddNewPart<ChartColorStylePart>(id),
                ExcelPartKind.ChartDrawing => id == null ? _part.AddNewPart<ChartDrawingPart>() : _part.AddNewPart<ChartDrawingPart>(id),
                ExcelPartKind.DiagramColors => id == null ? _part.AddNewPart<DiagramColorsPart>() : _part.AddNewPart<DiagramColorsPart>(id),
                ExcelPartKind.DiagramData => id == null ? _part.AddNewPart<DiagramDataPart>() : _part.AddNewPart<DiagramDataPart>(id),
                ExcelPartKind.DiagramLayout => id == null ? _part.AddNewPart<DiagramLayoutDefinitionPart>() : _part.AddNewPart<DiagramLayoutDefinitionPart>(id),
                ExcelPartKind.DiagramPersistLayout => id == null ? _part.AddNewPart<DiagramPersistLayoutPart>() : _part.AddNewPart<DiagramPersistLayoutPart>(id),
                ExcelPartKind.DiagramStyle => id == null ? _part.AddNewPart<DiagramStylePart>() : _part.AddNewPart<DiagramStylePart>(id),
                ExcelPartKind.ThemeOverride => id == null ? _part.AddNewPart<ThemeOverridePart>() : _part.AddNewPart<ThemeOverridePart>(id),
                ExcelPartKind.VbaProject => id == null ? _part.AddNewPart<VbaProjectPart>() : _part.AddNewPart<VbaProjectPart>(id),
                ExcelPartKind.CalculationChain => id == null ? _part.AddNewPart<CalculationChainPart>() : _part.AddNewPart<CalculationChainPart>(id),
                ExcelPartKind.NamedSheetViews => id == null ? _part.AddNewPart<NamedSheetViewsPart>() : _part.AddNewPart<NamedSheetViewsPart>(id),
                ExcelPartKind.Slicers => id == null ? _part.AddNewPart<SlicersPart>() : _part.AddNewPart<SlicersPart>(id),
                ExcelPartKind.Timeline => id == null ? _part.AddNewPart<TimeLinePart>() : _part.AddNewPart<TimeLinePart>(id),
                ExcelPartKind.SlicerCache => id == null ? _part.AddNewPart<SlicerCachePart>() : _part.AddNewPart<SlicerCachePart>(id),
                ExcelPartKind.TimelineCache => id == null ? _part.AddNewPart<TimeLineCachePart>() : _part.AddNewPart<TimeLineCachePart>(id),
                _ => throw new NotSupportedException("Parts of kind " + kind + " are added with a content type.")
            };
            return new ExcelPartRef(added);
        }

        internal ExcelPartRef AddExtendedPart(string relationshipType, string contentType, string extension, string? id = null) =>
            new ExcelPartRef(id == null ? _part!.AddExtendedPart(relationshipType, contentType, extension)
                : _part!.AddExtendedPart(relationshipType, contentType, extension, id));

        internal ExcelPartRef AddRelatedPart(ExcelPartRef part, string? id = null) =>
            new(id == null ? _part!.AddPart(part._part!) : _part!.AddPart(part._part!, id));

        internal ExcelPartRef AddBinaryPart(ExcelPartKind kind, string contentType, string id) => kind switch {
            ExcelPartKind.Image => new ExcelPartRef(_part!.AddNewPart<ImagePart>(contentType, id)),
            ExcelPartKind.EmbeddedPackage => new ExcelPartRef(_part!.AddNewPart<EmbeddedPackagePart>(contentType, id)),
            _ => throw new NotSupportedException("Unexpected binary part kind " + kind + ".")
        };

        internal void AddExternalReference(string relationshipType, Uri target, string id) =>
            _part!.AddExternalRelationship(relationshipType, target, id);

        internal void FeedMetadata(string xml) {
            Connections? connections = _part is ConnectionsPart ? new Connections(xml) : null;
            Feed(Encoding.UTF8.GetBytes(xml));
            if (connections != null) ((ConnectionsPart)_part!).Connections = connections;
        }

        internal void RestoreUnloadedMetadata(byte[] bytes) {
            Feed(bytes);
            if (IsRootLoaded) _part!.UnloadRootElement();
        }

        internal void MeasureLoadedRoot(long maximumCharacters) {
            if (_part?.RootElement is OpenXmlPartRootElement root)
                ExcelSheet.MeasureMutationSnapshotRoot(OfficeXmlNode.FromSdk(root), maximumCharacters, maximumCharacters);
        }

        internal static OfficeXmlNode CloneSnapshotRoot(OfficeXmlNode root) =>
            OfficeXmlNode.FromSdk(((OpenXmlPartRootElement)root.SdkElement!).CloneNode(true));

        internal void AttachSnapshotRoot(OfficeXmlNode root) {
            var sdk = (OpenXmlPartRootElement)root.SdkElement!;
            switch (_part) {
                case WorkbookPart part: part.Workbook = (Workbook)sdk; break;
                case ConnectionsPart part: part.Connections = (Connections)sdk; break;
                case CellMetadataPart part: part.Metadata = (Metadata)sdk; break;
                case RdRichValuePart part: part.RichValueData = (DocumentFormat.OpenXml.Office2019.Excel.RichData.RichValueData)sdk; break;
                case RdRichValueStructurePart part: part.RichValueStructures = (DocumentFormat.OpenXml.Office2019.Excel.RichData.RichValueStructures)sdk; break;
                case CalculationChainPart part: part.CalculationChain = (CalculationChain)sdk; break;
                case DrawingsPart part: part.WorksheetDrawing = (DocumentFormat.OpenXml.Drawing.Spreadsheet.WorksheetDrawing)sdk; break;
                case ChartPart part: part.ChartSpace = (DocumentFormat.OpenXml.Drawing.Charts.ChartSpace)sdk; break;
                case ExtendedChartPart part: part.ChartSpace = (DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing.ChartSpace)sdk; break;
                case WorksheetCommentsPart part: part.Comments = (Comments)sdk; break;
                case WorksheetThreadedCommentsPart part: part.ThreadedComments = (DocumentFormat.OpenXml.Office2019.Excel.ThreadedComments.ThreadedComments)sdk; break;
                case NamedSheetViewsPart part: part.NamedSheetViews = (DocumentFormat.OpenXml.Office2021.Excel.NamedSheetViews.NamedSheetViews)sdk; break;
                case TableDefinitionPart part: part.Table = (Table)sdk; break;
                case QueryTablePart part: part.QueryTable = (QueryTable)sdk; break;
                default: throw new InvalidOperationException("The part does not support a root snapshot.");
            }
        }

        /// <summary>The root of a shared string part, created as an empty table when the part has none.</summary>
        internal OfficeXmlNode EnsureSharedStringRoot() {
            var part = (SharedStringTablePart)_part!;
            return OfficeXmlNode.FromSdk(part.SharedStringTable ??= new SharedStringTable());
        }

        internal void AttachSharedStringSnapshot(byte[] xml) =>
            ((SharedStringTablePart)_part!).SharedStringTable = new SharedStringTable(Encoding.UTF8.GetString(xml));

        internal bool HasWrittenPivotSnapshot => _part!.HasWrittenPivotPayload();

        internal void RestoreSnapshotPayload(byte[] bytes, bool pivot, bool wasWrittenPivot) {
            if (pivot) _part!.ClearPivotXml();
            Feed(bytes);
            if (wasWrittenPivot) _part!.MarkWrittenPivotPayload();
        }

        internal ExcelWorksheetGrid LoadGridFromSnapshot(Stream source) {
            var result = ExcelWorksheetGridReader.Load(source);
            Worksheet metadata = result.WorksheetShell.Length > 0
                ? new Worksheet(Encoding.UTF8.GetString(result.WorksheetShell))
                : new Worksheet(new SheetData());
            ((WorksheetPart)_part!).Worksheet = metadata;
            result.Grid.Metadata = OfficeXmlNode.FromSdk(metadata);
            return result.Grid;
        }

        internal ExcelPartRef AddVmlImagePart(string contentType, string extension) =>
            new ExcelPartRef(((VmlDrawingPart)_part!).AddImagePart(new PartTypeInfo(contentType, extension)));

        /// <summary>Adds an image part with the given content type to a drawing part.</summary>
        internal ExcelPartRef AddImagePart(string contentType, string? id = null) {
            switch (_part) {
                case DrawingsPart drawings:
                    return new ExcelPartRef(id == null ? drawings.AddImagePart(contentType) : drawings.AddImagePart(contentType, id));
                case ChartPart chart:
                    return new ExcelPartRef(id == null ? chart.AddImagePart(contentType) : chart.AddImagePart(contentType, id));
                default:
                    throw new NotSupportedException("Image parts are added to drawing and chart parts.");
            }
        }



        /// <summary>Removes the relationship to a related part, deleting it when nothing else relates to it.</summary>
        internal void DeletePart(string id) => _part!.DeletePart(id);

        internal void DeletePart(ExcelPartRef child) {
            if (_part != null && child._part != null) _part.DeletePart(child._part);
        }


        /// <summary>
        /// The target of an external relationship, or of an internal hyperlink relationship, with this id; null when
        /// the part has none.
        /// </summary>
        internal Uri? GetHyperlinkUri(string id, bool externalOnly) {
            if (_part == null) return null;
            foreach (HyperlinkRelationship relationship in _part.HyperlinkRelationships) {
                if (relationship.Id == id && (!externalOnly || relationship.IsExternal)) return relationship.Uri;
            }
            return null;
        }


        internal IEnumerable<(string Id, Uri Target, bool IsExternal)> Hyperlinks() {
            if (_part == null) yield break;
            foreach (HyperlinkRelationship relationship in _part.HyperlinkRelationships) {
                yield return (relationship.Id, relationship.Uri, relationship.IsExternal);
            }
        }

        internal void AddHyperlink(Uri target, bool isExternal, string id) => _part!.AddHyperlinkRelationship(target, isExternal, id);

        internal IEnumerable<string> RelationshipIds() {
            if (_part == null) yield break;
            foreach (var part in _part.Parts) yield return part.RelationshipId;
            foreach (var relationship in _part.ExternalRelationships) yield return relationship.Id;
            foreach (var relationship in _part.HyperlinkRelationships) yield return relationship.Id;
            foreach (var relationship in _part.DataPartReferenceRelationships) yield return relationship.Id;
        }

        internal string AddExternalHyperlink(Uri target) => _part!.AddHyperlinkRelationship(target, isExternal: true).Id;

        internal string AddExternalHyperlink(Uri target, string id) =>
            _part!.AddHyperlinkRelationship(target, isExternal: true, id).Id;

        /// <summary>Whether the part has a hyperlink relationship with this id.</summary>
        internal bool HasHyperlink(string id) {
            if (_part == null) return false;
            foreach (HyperlinkRelationship relationship in _part.HyperlinkRelationships) {
                if (relationship.Id == id) return true;
            }
            return false;
        }

        /// <summary>Removes the hyperlink relationship with this id.</summary>
        internal void RemoveHyperlink(string id) {
            if (_part == null) return;
            foreach (HyperlinkRelationship relationship in _part.HyperlinkRelationships) {
                if (relationship.Id == id) {
                    _part.DeleteReferenceRelationship(relationship);
                    return;
                }
            }
        }

        internal void RemoveUnreferencedHyperlinks(ISet<string> referencedIds) {
            if (_part == null) return;
            foreach (HyperlinkRelationship relationship in _part.HyperlinkRelationships.ToArray()) {
                if (!referencedIds.Contains(relationship.Id)) _part.DeleteReferenceRelationship(relationship);
            }
        }

        /// <summary>The target of an external relationship with this id, or null.</summary>
        internal Uri? GetExternalRelationshipUri(string id) => GetExternalRelationship(id)?.Target;

        /// <summary>The type and target of an external relationship with this id.</summary>
        internal (string Type, Uri Target)? GetExternalRelationship(string id) {
            if (_part == null) return null;
            foreach (ExternalRelationship relationship in _part.ExternalRelationships) {
                if (relationship.Id == id) return (relationship.RelationshipType, relationship.Uri);
            }
            return null;
        }

        // ---- Chart utilities (group C) ----------------------------------------------------------------------------

        /// <summary>The workbook part of the spreadsheet package this part belongs to, or none.</summary>
        internal ExcelPartRef PackageWorkbook =>
            _part?.OpenXmlPackage is SpreadsheetDocument document && document.WorkbookPart is WorkbookPart workbook ? new ExcelPartRef(workbook) : default;
        // ---- Worksheet drawings and images (group D) -------------------------------------------------------------

        /// <summary>
        /// The sheet's <c>drawing</c> element in its worksheet, or none. The worksheet is read the way the sheet loads it,
        /// so this doesn't bypass the sheet's own loader.
        /// </summary>
        internal static OfficeXmlNode WorksheetDrawingElement(ExcelSheet sheet) =>
            OfficeXmlNode.FromSdk(sheet.WorksheetRoot.GetFirstChild<DocumentFormat.OpenXml.Spreadsheet.Drawing>());

        /// <summary>Links the worksheet to its drawing part: appends <c>drawing r:id</c> to the worksheet element.</summary>
        internal static void LinkWorksheetDrawing(ExcelSheet sheet, string relationshipId) =>
            sheet.WorksheetRoot.Append(new DocumentFormat.OpenXml.Spreadsheet.Drawing { Id = relationshipId });

        /// <summary>Writes the sheet's worksheet element back to its part.</summary>
        internal static void SaveWorksheetElement(ExcelSheet sheet) => sheet.WorksheetRoot.Save();

        /// <summary>Whether the workbook package was opened for reading only.</summary>
        internal static bool IsReadOnlyPackage(ExcelDocument document) =>
            document._spreadSheetDocument.FileOpenAccess == FileAccess.Read;

        /// <summary>The first worksheet part this part is related from, or none.</summary>
        internal ExcelPartRef ParentWorksheet {
            get {
                if (_part == null) return default;
                foreach (OpenXmlPart parent in _part.GetParentParts()) {
                    if (parent is WorksheetPart worksheet) return new ExcelPartRef(worksheet);
                }
                return default;
            }
        }

        /// <summary>The column and row geometry of this worksheet part; the default geometry for none.</summary>
        internal Utilities.ExcelWorksheetGeometryIndex CreateWorksheetGeometry() =>
            CreateGeometryIndex(this);

        /// <summary>Adds an image part with this content type and file extension to a drawing part.</summary>
        internal ExcelPartRef AddImagePartWithExtension(string contentType, string extension) {
            if (_part is not DrawingsPart drawings) throw new NotSupportedException("Image parts with an extension are added to drawing parts.");
            return new ExcelPartRef(drawings.AddImagePart(new PartTypeInfo(contentType, extension)));
        }

        /// <summary>
        /// The id of an external hyperlink relationship whose target is written exactly as <paramref name="uri"/>, added
        /// when there is none.
        /// </summary>
        internal string GetOrAddExternalHyperlinkWithSameText(Uri uri) {
            foreach (HyperlinkRelationship relationship in _part!.HyperlinkRelationships) {
                if (relationship.IsExternal && string.Equals(relationship.Uri.OriginalString, uri.OriginalString, StringComparison.Ordinal)) {
                    return relationship.Id;
                }
            }
            return _part.AddHyperlinkRelationship(uri, true).Id;
        }

        /// <summary>This chart part as the shared chart reader and writer take it.</summary>
        internal IOfficeChartPart AsChartPart() =>
            _part is ChartPart chart ? new OfficeSdkChartPart(chart) : throw new InvalidOperationException("The part is not a chart part.");

        /// <summary>The column and row geometry of a worksheet part; the default geometry for none.</summary>
        internal static Utilities.ExcelWorksheetGeometryIndex CreateGeometryIndex(ExcelPartRef worksheet) {
            double digitWidth = GetMaximumDigitWidth(worksheet);
            if (worksheet._part is not WorksheetPart part) return Utilities.ExcelWorksheetGeometryIndex.Create(default, digitWidth);
            ExcelWorksheetGrid? grid = worksheet._worksheet?.GetOrCreateSheetData();
            if (grid != null || ExcelSheet.TryGetLoadedGrid(ExcelPartRef.FromSdk(part), out grid)) {
                return Utilities.ExcelWorksheetGeometryIndex.Create(grid.Metadata, grid.Root, digitWidth);
            }
            using Stream source = part.GetStream(FileMode.Open, FileAccess.Read);
            var buffer = new ExcelPartBuffer();
            try {
                buffer.ReadFrom(source);
                OfficeXmlNode layout = ExcelWorksheetLayoutProjection.Read(buffer.Buffer, buffer.ContentLength, new Core.Internal.OpenXml.OfficeXmlNamespaces.Table());
                return Utilities.ExcelWorksheetGeometryIndex.Create(layout, digitWidth);
            } finally {
                buffer.Release();
            }
        }

        /// <summary>The maximum digit width of a worksheet part's default font.</summary>
        internal static double GetMaximumDigitWidth(ExcelPartRef worksheet) =>
            Utilities.ExcelColumnGeometry.GetMaximumDigitWidth(worksheet._part as WorksheetPart);

        /// <summary>The largest <c>xdr:cNvPr</c> id in a worksheet drawing, read through the SDK's typed elements.</summary>
        internal uint MaxSdkDrawingId() {
            uint max = 0;
            if ((_part as DrawingsPart)?.WorksheetDrawing is { } drawing) {
                foreach (DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties properties in
                    drawing.Descendants<DocumentFormat.OpenXml.Drawing.Spreadsheet.NonVisualDrawingProperties>()) {
                    if (properties.Id?.Value is uint id && id > max) max = id;
                }
            }
            return max;
        }

        // ---- Identity ---------------------------------------------------------------------------------------------

        public bool Equals(ExcelPartRef other) => ReferenceEquals(_part, other._part);
        public override bool Equals(object? obj) => obj is ExcelPartRef other && Equals(other);
        public override int GetHashCode() => _part == null ? 0 : System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(_part);
        public static bool operator ==(ExcelPartRef left, ExcelPartRef right) => left.Equals(right);
        public static bool operator !=(ExcelPartRef left, ExcelPartRef right) => !left.Equals(right);

        // ---- Chart core (group A1) ---------------------------------------------------------------------------------

        /// <summary>
        /// The chart part a relationship id targets. Throws as the SDK's lookup and cast do when the id is unknown or
        /// targets another kind of part.
        /// </summary>
        internal ExcelPartRef GetChartPartById(string id) => new((ChartPart)_part!.GetPartById(id));

        // ---- Chart image export (group B) -------------------------------------------------------------------------

        /// <summary>The styles part of the workbook, or none.</summary>
        internal ExcelPartRef WorkbookStyles => _part is WorkbookPart workbook ? new ExcelPartRef(workbook.WorkbookStylesPart!) : default;

        internal ExcelPartRef WorkbookSharedStrings =>
            _part is WorkbookPart workbook ? FromSdk(workbook.SharedStringTablePart) : default;
    }
}

namespace OfficeIMO.Excel {
    // Chart utilities (group C): the SDK-typed entry the package bridge calls when it opens a package.
    internal static partial class ExcelChartAxisIdGenerator {
        /// <summary>
        /// Reads the relationships the load-time axis scan used to read, without parsing any chart, so a malformed
        /// relationship part still fails the load itself. Loading a chart root reads every part's relationships,
        /// which is why a workbook with charts reads them all here too.
        /// </summary>
        internal static void ReadChartRelationships(SpreadsheetDocument document) {
            if (document.WorkbookPart == null) return;
            if (HasWorksheetCharts(OpenXml.ExcelPartRef.FromSdk(document.WorkbookPart))) {
                _ = document.StrictRelationshipFound;
            }
        }
    }
}
