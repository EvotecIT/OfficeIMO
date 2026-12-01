using System.Text;
using System.Xml.Linq;
using OfficeIMO.Excel.OpenXml;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        internal const int MaximumWorkbookConnectionMetadataCharacters = 1_000_000;
        private const string WorkbookConnectionRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/connections";
        private const string WorkbookConnectionContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml";
        private const string WorksheetQueryTableRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/queryTable";
        private const string WorksheetQueryTableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml";
        private const string OfficeDocumentRelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private const string MicrosoftWorkbookSlicerCacheRelationshipType = "http://schemas.microsoft.com/office/2007/relationships/slicerCache";
        private const string MicrosoftWorkbookSlicerCacheContentType = "application/vnd.ms-excel.slicerCache+xml";
        private const string MicrosoftWorkbookSlicerCacheNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
        private const string MicrosoftWorkbookTimelineCacheRelationshipType = "http://schemas.microsoft.com/office/2011/relationships/timelineCache";
        private const string MicrosoftWorkbookTimelineCacheContentType = "application/vnd.ms-excel.timelineCache+xml";
        private const string MicrosoftWorkbookTimelineCacheNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2011/1/main";
        private const string WorkbookSlicerCacheRelationshipType = "https://schemas.evotec.xyz/officeimo/excel/relationships/slicerCacheMetadata";
        private const string WorkbookSlicerCacheContentType = "application/vnd.officeimo.excel.slicerCache-metadata+xml";
        private const string WorkbookTimelineCacheRelationshipType = "https://schemas.evotec.xyz/officeimo/excel/relationships/timelineCacheMetadata";
        private const string WorkbookTimelineCacheContentType = "application/vnd.officeimo.excel.timelineCache-metadata+xml";
        private const string WorkbookPivotInteractionRelationshipType = "https://schemas.evotec.xyz/officeimo/excel/relationships/pivotInteractionMetadata";
        private const string WorkbookPivotInteractionContentType = "application/vnd.officeimo.excel.pivot-interaction-metadata+xml";
        private const string WorkbookPivotInteractionNamespace = "https://schemas.evotec.xyz/officeimo/excel";

        /// <summary>
        /// Adds caller-supplied workbook connection metadata XML as a workbook package part.
        /// OfficeIMO preserves this metadata but does not execute or refresh external connections.
        /// </summary>
        /// <param name="xml">Connection metadata XML.</param>
        /// <returns>Information identifying the added or updated package part.</returns>
        public ExcelPackagePartInfo AddWorkbookConnectionMetadata(string xml) {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef existingPart = GetWorkbookConnectionPart();
            if (existingPart.IsNone) {
                ExcelPartRef addedPart = AddMetadataPart(
                    workbook,
                    WorkbookConnectionRelationshipType,
                    WorkbookConnectionContentType,
                    NormalizeWorkbookConnectionMetadata(xml),
                    "xml");
                return DescribePart(workbook, addedPart);
            }

            string mergedXml = MergeWorkbookConnectionMetadata(ReadConnectionPartText(existingPart), xml);
            existingPart.FeedMetadata(mergedXml);
            MarkMetadataPartChanged();
            return DescribePart(workbook, existingPart);
        }

        /// <summary>
        /// Adds caller-supplied query-table metadata XML as a worksheet package part.
        /// OfficeIMO preserves this metadata but does not execute or refresh external queries.
        /// </summary>
        /// <param name="worksheetName">Worksheet that owns the query-table metadata.</param>
        /// <param name="xml">Query-table metadata XML.</param>
        /// <returns>Information identifying the added package part.</returns>
        public ExcelPackagePartInfo AddWorksheetQueryTableMetadata(string worksheetName, string xml) {
            if (string.IsNullOrWhiteSpace(worksheetName)) throw new ArgumentNullException(nameof(worksheetName));
            ExcelPartRef worksheet = ExcelPartRef.Worksheet(this[worksheetName]);
            ExcelPartRef part = AddMetadataPart(
                worksheet,
                WorksheetQueryTableRelationshipType,
                WorksheetQueryTableContentType,
                xml,
                "xml");
            return DescribePart(worksheet, part);
        }

        /// <summary>
        /// Adds OfficeIMO-owned workbook-level slicer binding metadata. This does not impersonate a native Excel slicer-cache part;
        /// native cache structures and UI shapes must be materialized separately.
        /// </summary>
        /// <param name="options">Slicer cache metadata options.</param>
        /// <returns>Information identifying the added package part.</returns>
        public ExcelPackagePartInfo AddWorkbookSlicerCache(ExcelSlicerCacheOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            return AddWorkbookPivotInteractionMetadata(options.ToXml(), ExcelPivotInteractionCacheKind.Slicer);
        }

        /// <summary>
        /// Adds OfficeIMO-owned workbook-level timeline binding metadata. This does not impersonate a native Excel timeline-cache part;
        /// native cache structures and UI shapes must be materialized separately.
        /// </summary>
        /// <param name="options">Timeline cache metadata options.</param>
        /// <returns>Information identifying the added package part.</returns>
        public ExcelPackagePartInfo AddWorkbookTimelineCache(ExcelTimelineCacheOptions options) {
            ArgumentNullException.ThrowIfNull(options);
            return AddWorkbookPivotInteractionMetadata(options.ToXml(), ExcelPivotInteractionCacheKind.Timeline);
        }

        private ExcelPackagePartInfo AddWorkbookPivotInteractionMetadata(
            string bindingXml,
            ExcelPivotInteractionCacheKind kind) {
            XDocument binding = XDocument.Parse(bindingXml);
            XElement bindingRoot = binding.Root
                ?? throw new InvalidDataException("Pivot interaction metadata must have a root element.");
            string expectedName = kind == ExcelPivotInteractionCacheKind.Slicer
                ? "pivotSlicerBinding"
                : "pivotTimelineBinding";
            XElement storedBinding = string.Equals(bindingRoot.Name.LocalName, expectedName, StringComparison.Ordinal)
                ? new XElement(bindingRoot)
                : new XElement(
                    XName.Get(expectedName, WorkbookPivotInteractionNamespace),
                    new XAttribute("customPayload", true),
                    new XElement(bindingRoot));
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            List<ExcelPartRef> existingParts = workbook.Parts
                .Select(pair => pair.Part)
                .Where(IsCombinedPivotInteractionMetadataPart)
                .ToList();
            var root = new XElement(XName.Get("pivotInteractionBindings", WorkbookPivotInteractionNamespace));
            foreach (ExcelPartRef existingPart in existingParts) {
                XDocument existingMetadata = XDocument.Parse(ReadPivotInteractionPartText(existingPart));
                XElement existingRoot = existingMetadata.Root
                    ?? throw new InvalidDataException("Pivot interaction metadata part has no root element.");
                foreach (XElement existingBinding in existingRoot.Elements()) {
                    root.Add(new XElement(existingBinding));
                }
            }

            root.Add(storedBinding);
            string mergedXml = new XDocument(root).ToString(SaveOptions.DisableFormatting);
            if (mergedXml.Length > MaximumPivotInteractionPartCharacters) {
                throw new InvalidDataException(
                    "Pivot interaction metadata exceeds the supported character limit.");
            }

            ExcelPartRef canonicalPart = existingParts.FirstOrDefault(part => part.Kind == ExcelPartKind.CustomXml);
            if (canonicalPart.IsNone) canonicalPart = workbook.AddNewPart(ExcelPartKind.CustomXml);
            canonicalPart.FeedMetadata(mergedXml);
            foreach (ExcelPartRef obsoletePart in existingParts.Where(part => part != canonicalPart)) {
                workbook.DeletePart(obsoletePart);
            }
            MarkMetadataPartChanged();
            return DescribePart(workbook, canonicalPart);
        }

        /// <summary>
        /// Adds caller-supplied XML as a workbook package metadata part.
        /// </summary>
        /// <param name="relationshipType">Open XML relationship type.</param>
        /// <param name="contentType">Package part content type.</param>
        /// <param name="xml">Metadata XML.</param>
        /// <param name="targetExtension">Target extension for the generated package part.</param>
        /// <returns>Information identifying the added package part.</returns>
        public ExcelPackagePartInfo AddWorkbookMetadataPart(string relationshipType, string contentType, string xml, string targetExtension = "xml") {
            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            ExcelPartRef part = AddMetadataPart(workbook, relationshipType, contentType, xml, targetExtension);
            return DescribePart(workbook, part);
        }

        /// <summary>
        /// Adds caller-supplied XML as a worksheet package metadata part.
        /// </summary>
        /// <param name="sheet">Worksheet that owns the metadata part.</param>
        /// <param name="relationshipType">Open XML relationship type.</param>
        /// <param name="contentType">Package part content type.</param>
        /// <param name="xml">Metadata XML.</param>
        /// <param name="targetExtension">Target extension for the generated package part.</param>
        /// <returns>Information identifying the added package part.</returns>
        public ExcelPackagePartInfo AddWorksheetMetadataPart(ExcelSheet sheet, string relationshipType, string contentType, string xml, string targetExtension = "xml") {
            ArgumentNullException.ThrowIfNull(sheet);
            if (!ReferenceEquals(sheet.Document, this)) {
                throw new ArgumentException("Worksheet metadata can only be added to a worksheet owned by this workbook.", nameof(sheet));
            }

            ExcelPartRef worksheet = ExcelPartRef.Worksheet(sheet);
            ExcelPartRef part = AddMetadataPart(worksheet, relationshipType, contentType, xml, targetExtension);
            return DescribePart(worksheet, part);
        }

        private ExcelPartRef AddMetadataPart(ExcelPartRef owner, string relationshipType, string contentType, string xml, string targetExtension) {
            if (string.IsNullOrWhiteSpace(relationshipType)) throw new ArgumentNullException(nameof(relationshipType));
            if (string.IsNullOrWhiteSpace(contentType)) throw new ArgumentNullException(nameof(contentType));
            if (string.IsNullOrWhiteSpace(xml)) throw new ArgumentNullException(nameof(xml));

            ExcelPartRef part = owner.AddExtendedPart(relationshipType, contentType, NormalizeMetadataPartExtension(targetExtension));
            part.FeedMetadata(xml);
            MarkMetadataPartChanged();
            return part;
        }

        private static ExcelPackagePartInfo DescribePart(ExcelPartRef owner, ExcelPartRef part) =>
            new(owner.GetIdOfPart(part)!, part.Name, part.ContentType, part.RelationshipType!);

        private ExcelPartRef GetWorkbookConnectionPart() => EnumerateWorkbookConnectionParts()
            .FirstOrDefault(part => part.Kind == ExcelPartKind.Connections
                || string.Equals(part.ContentType, WorkbookConnectionContentType, StringComparison.OrdinalIgnoreCase));

        private IEnumerable<ExcelPartRef> EnumerateWorkbookConnectionParts() {
            foreach (var (_, part) in ExcelPartRef.Workbook(this).Parts) {
                if (part.Kind == ExcelPartKind.Connections
                    || string.Equals(part.RelationshipType, WorkbookConnectionRelationshipType, StringComparison.Ordinal)
                    || part.ContentType.IndexOf("connections", StringComparison.OrdinalIgnoreCase) >= 0) {
                    yield return part;
                }
            }
        }

        private static string MergeWorkbookConnectionMetadata(string existingXml, string newXml) {
            XDocument existingDocument = XDocument.Parse(existingXml);
            XDocument newDocument = XDocument.Parse(newXml);
            if (existingDocument.Root == null || newDocument.Root == null) {
                throw new InvalidDataException("Workbook connection metadata must have a document root.");
            }

            IEnumerable<XElement> newConnections = newDocument.Root.Name.LocalName == "connection"
                ? new[] { newDocument.Root }
                : newDocument.Root.Elements().Where(element => element.Name.LocalName == "connection");

            foreach (XElement connection in newConnections) {
                existingDocument.Root.Add(new XElement(connection));
            }

            return existingDocument.ToString(SaveOptions.DisableFormatting);
        }

        private static string NormalizeWorkbookConnectionMetadata(string xml) {
            XDocument document = XDocument.Parse(xml);
            if (document.Root == null) {
                throw new InvalidDataException("Workbook connection metadata must have a document root.");
            }

            if (document.Root.Name.LocalName != "connection") {
                return document.ToString(SaveOptions.DisableFormatting);
            }

            XNamespace ns = document.Root.Name.Namespace;
            var connections = new XElement(ns + "connections", new XElement(document.Root));
            return new XDocument(connections).ToString(SaveOptions.DisableFormatting);
        }

        internal static string ReadConnectionPartText(ExcelPartRef part) {
            if (part.Kind == ExcelPartKind.Connections && part.IsRootLoaded) {
                try {
                    part.MeasureLoadedRoot(MaximumWorkbookConnectionMetadataCharacters);
                } catch (InvalidOperationException exception) {
                    throw new InvalidDataException(
                        $"Workbook connection metadata exceeds {MaximumWorkbookConnectionMetadataCharacters} characters.",
                        exception);
                }
                string xml = Encoding.UTF8.GetString(part.Root.OuterXml());
                if (xml.Length > MaximumWorkbookConnectionMetadataCharacters) {
                    throw new InvalidDataException(
                        $"Workbook connection metadata exceeds {MaximumWorkbookConnectionMetadataCharacters} characters.");
                }
                return xml;
            }

            using Stream stream = part.OpenRead();
            return ReadConnectionPartText(stream);
        }

        private static string ReadConnectionPartText(Stream stream) {
            using var reader = new StreamReader(stream, Encoding.UTF8);
            var text = new StringBuilder(Math.Min(8192, MaximumWorkbookConnectionMetadataCharacters));
            var buffer = new char[4096];
            while (true) {
                int read = reader.Read(buffer, 0, buffer.Length);
                if (read == 0) break;
                if (text.Length > MaximumWorkbookConnectionMetadataCharacters - read) {
                    throw new InvalidDataException(
                        $"Workbook connection metadata exceeds {MaximumWorkbookConnectionMetadataCharacters} characters.");
                }
                text.Append(buffer, 0, read);
            }
            return text.ToString();
        }

        private void MarkMetadataPartChanged() {
            _packageDirty = true;
            _packageContentTypesKnownNormalized = true;
            _simplePackageContentKnown = false;
            MarkRequiresSavePreflight();
        }

        private static string NormalizeMetadataPartExtension(string targetExtension) {
            if (string.IsNullOrWhiteSpace(targetExtension)) {
                return "xml";
            }

            return targetExtension.Trim().TrimStart('.');
        }
    }
}
