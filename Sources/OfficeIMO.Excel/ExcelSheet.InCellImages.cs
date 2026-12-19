using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using System.Collections.ObjectModel;
using System.Xml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Native image stored as an Excel rich value in a worksheet cell.</summary>
    public sealed class ExcelInCellImage {
        internal ExcelInCellImage(string cellReference, string contentType, string altText, byte[] bytes) {
            CellReference = cellReference;
            ContentType = contentType;
            AltText = altText;
            Bytes = bytes;
        }
        /// <summary>Owning A1 cell.</summary>
        public string CellReference { get; }
        /// <summary>Image MIME type.</summary>
        public string ContentType { get; }
        /// <summary>Accessible alternative text.</summary>
        public string AltText { get; }
        /// <summary>Stored image payload.</summary>
        public byte[] Bytes { get; }
    }

    public partial class ExcelSheet {
        private const string RichValueRelRelationshipType = "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel";
        private const string RichValueRelNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel";
        private const string RichValueRelContentType = "application/vnd.ms-excel.richvaluerel+xml";
        private const string ImageRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
        private const long MaximumRichValueMetadataBytes = 16L * 1024L * 1024L;
        private const long MaximumRichValueRelationshipBytes = 16L * 1024L * 1024L;

        internal static void ValidateInCellImageMetadataStream(
            Stream source,
            long maximumBytes,
            string description) {
            ArgumentNullException.ThrowIfNull(source);
            ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
            ArgumentException.ThrowIfNullOrWhiteSpace(description);

            if (source.CanSeek) {
                long position = source.Position;
                try {
                    if (source.Length > maximumBytes) {
                        throw new InvalidDataException(
                            $"{description} exceeds the supported {maximumBytes}-byte limit.");
                    }
                } finally {
                    source.Position = position;
                }
                return;
            }

            var buffer = new byte[81920];
            long total = 0;
            while (true) {
                int read = source.Read(buffer, 0, buffer.Length);
                if (read == 0) return;
                total += read;
                if (total > maximumBytes) {
                    throw new InvalidDataException(
                        $"{description} exceeds the supported {maximumBytes}-byte limit.");
                }
            }
        }

        private static void ValidateInCellImageMetadataPart(ExcelPartRef part, string description) {
            using Stream stream = part.OpenRead();
            ValidateInCellImageMetadataStream(stream, MaximumRichValueMetadataBytes, description);
        }

        /// <summary>Adds or replaces a native in-cell image without creating a drawing anchor.</summary>
        public ExcelInCellImage SetInCellImage(
            int row,
            int column,
            byte[] imageBytes,
            string contentType = "image/png",
            string? altText = null,
            long maxImageBytes = 32_000_000) {
            if (row < 1 || row > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
            if (column < 1 || column > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(column));
            ArgumentNullException.ThrowIfNull(imageBytes);
            if (imageBytes.LongLength == 0 || imageBytes.LongLength > maxImageBytes) throw new ArgumentOutOfRangeException(nameof(imageBytes));
            if (!IsSupportedImageContentType(contentType)) throw new NotSupportedException($"Image content type '{contentType}' is not supported.");
            string text = altText ?? string.Empty;
            ValidateInCellImageAltText(text);
            WriteLock(() => {
                using var imageStream = new MemoryStream(imageBytes, writable: false);
                SetInCellImageCore(row, column, imageStream, contentType, text);
                CompleteCellValueMutation(row, column);
                SaveWorksheetMetadata();
            });
            return new ExcelInCellImage(ExcelA1.CellReference(row, column), contentType, text, (byte[])imageBytes.Clone());
        }

        private static void ValidateInCellImageAltText(string altText) {
            if (altText.Length > 32_767) {
                throw new ArgumentException("In-cell image alternative text exceeds Excel's 32,767-character limit.", nameof(altText));
            }
            try {
                XmlConvert.VerifyXmlChars(altText);
            } catch (XmlException ex) {
                throw new ArgumentException("In-cell image alternative text must contain valid Excel XML text.", nameof(altText), ex);
            }
        }

        private void SetInCellImageCore(int row, int column, Stream imageStream, string contentType, string altText) {
            _ = SetInCellImageCore(row, column, imageStream, contentType, altText, reusableImagePart: default);
        }

        private ExcelPartRef SetInCellImageCore(
            int row,
            int column,
            Stream? imageStream,
            string contentType,
            string altText,
            ExcelPartRef reusableImagePart) {
            EnsureDynamicArrayCellWritable(row, column);
            ExcelGridCell cell = GetCell(row, column);
            if (reusableImagePart.IsNone
                && cell.ValueMetadataIndex != null
                && TryReplaceExclusiveInCellImage(
                    cell,
                    imageStream!,
                    contentType,
                    altText,
                    out ExcelPartRef replacedImagePart)) {
                SetInCellImageCellValue(cell);
                return replacedImagePart;
            }

            ExcelPartRef metadataPart = _excelDocument.GetOrCreateCellMetadataPart();
            OfficeXmlNode metadata = metadataPart.Root;
            uint typeIndex = EnsureRichValueMetadataType(metadata);
            OfficeXmlNode future = EnsureFutureMetadata(metadata, RichValueMetadataName);
            OfficeXmlNode valueMetadata = GetOrCreateMetadataChild(metadata, "valueMetadata");

            ExcelPartRef valuePart = _excelDocument.GetOrCreateRichValuePart();
            OfficeXmlNode values = valuePart.Root;
            ExcelPartRef structurePart = _excelDocument.GetOrCreateRichValueStructurePart();
            OfficeXmlNode structures = structurePart.Root;
            var structureElements = RichElements(structures, "s");
            uint structureIndex = EnsureLocalImageStructure(structures, structureElements);

            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef relationshipPart = FindRichValueRelationshipPart(workbook);
            if (relationshipPart.IsNone) {
                relationshipPart = workbook.AddExtendedPart(RichValueRelRelationshipType, RichValueRelContentType, "xml");
            }
            OfficeXmlNode relationships = LoadRichValueRelationships(relationshipPart);
            var relationshipElements = RichRelationshipElements(relationships);
            ExcelPartRef resolvedImagePart;
            if (reusableImagePart.Exists) {
                if (relationshipPart.GetIdOfPart(reusableImagePart) == null) {
                    throw new InvalidOperationException("The reusable in-cell image asset is not owned by the target rich-value relationship part.");
                }
                resolvedImagePart = reusableImagePart;
            } else {
                ArgumentNullException.ThrowIfNull(imageStream);
                resolvedImagePart = relationshipPart.AddExtendedPart(ImageRelationshipType, contentType, GetImageExtension(contentType));
                resolvedImagePart.Feed(imageStream);
            }

            string imageRelationshipId = relationshipPart.GetIdOfPart(resolvedImagePart)!;
            int relationshipIndex = relationshipElements.FindIndex(item => RichRelationshipId(item) == imageRelationshipId);
            if (relationshipIndex < 0) {
                relationshipIndex = relationshipElements.Count;
                relationships.Append(relationships.CreateElement(RichValueRelNamespace, "rel", "xlrvr"))
                    .SetAttribute(OfficeXmlNamespaces.Relationships, "id", imageRelationshipId);
                relationshipPart.Feed(relationships.OuterXmlPreservingMarkup());
            }

            uint valueIndex = (uint)RichElements(values, "rv").Count;
            AppendLocalImageValue(values, structureElements[(int)structureIndex], structureIndex, relationshipIndex, altText);
            values.SetUInt32Attribute("count", valueIndex + 1U);
            valuePart.SaveRoot();
            structures.SetUInt32Attribute("count", (uint)structureElements.Count);
            structurePart.SaveRoot();

            uint futureIndex = (uint)future.Children(WorksheetMarkup, "bk").Count;
            AppendMetadataFutureExtension(future, RichValueMetadataExtensionUri)
                .Append(future.CreateElement(RichValueErrorLookup.RichData, "rvb", "xlrd")).SetUInt32Attribute("i", valueIndex);
            future.SetUInt32Attribute("count", futureIndex + 1U);

            OfficeXmlNode metadataBlock = valueMetadata.Append(valueMetadata.CreateElement(WorksheetMarkup, "bk"));
            OfficeXmlNode record = metadataBlock.Append(metadataBlock.CreateElement(WorksheetMarkup, "rc"));
            record.SetUInt32Attribute("t", typeIndex);
            record.SetUInt32Attribute("v", futureIndex);
            uint metadataIndex = (uint)valueMetadata.Children(WorksheetMarkup, "bk").Count;
            valueMetadata.SetUInt32Attribute("count", metadataIndex);
            SetInCellImageCellValue(cell);
            cell.ValueMetadataIndex = metadataIndex;
            metadataPart.SaveRoot();
            return resolvedImagePart;
        }

        internal void PreflightInCellImages(ExcelDocument.InCellImageCopyContext context) {
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)) return;
            foreach (ExcelGridCell sourceCell in ExcelWorksheetScan.CellMarkup(GetOrCreateSheetData())) {
                if (!lookup!.TryResolve(sourceCell, out ExcelPartRef imagePart, out _)
                    || imagePart.IsNone) {
                    continue;
                }

                if (!context.TryGetSourcePayload(imagePart, out byte[] payload)) {
                    using Stream imageStream = imagePart.OpenRead();
                    long maximumReadableBytes = context.GetMaximumReadableBytes();
                    payload = ReadInCellImagePayload(
                        imageStream,
                        maximumReadableBytes,
                        maximumReadableBytes);
                    context.AddSourcePayload(imagePart, payload);
                }
                context.Consume(payload.LongLength);
            }
        }

        internal void CopyInCellImagesTo(
            ExcelSheet targetSheet,
            ExcelDocument.InCellImageCopyContext context) {
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)) return;
            bool copied = false;
            foreach (ExcelGridCell sourceCell in ExcelWorksheetScan.CellMarkup(GetOrCreateSheetData())) {
                if (!lookup!.TryResolve(sourceCell, out ExcelPartRef imagePart, out string altText)
                    || imagePart.IsNone
                    || sourceCell.Reference is not string cellReference) {
                    continue;
                }

                (int row, int column) = ExcelA1.ParseCellRef(cellReference);
                if (context.TryGetCopiedAsset(imagePart, out ExcelPartRef copiedAsset)) {
                    _ = targetSheet.SetInCellImageCore(
                        row,
                        column,
                        imageStream: null,
                        imagePart.ContentType,
                        altText,
                        copiedAsset);
                } else {
                    if (!context.TryGetSourcePayload(imagePart, out byte[] payload)) {
                        throw new InvalidOperationException("In-cell images must be preflighted before package copy.");
                    }
                    using var payloadStream = new MemoryStream(payload, writable: false);
                    ExcelPartRef targetImagePart = targetSheet.SetInCellImageCore(
                        row,
                        column,
                        payloadStream,
                        imagePart.ContentType,
                        altText,
                        reusableImagePart: default);
                    context.AddCopiedAsset(imagePart, targetImagePart);
                }
                copied = true;
            }

            if (copied) {
                targetSheet.SaveWorksheetMetadata();
            }
        }

        internal IReadOnlyList<string> GetInCellImageCellReferences() =>
            _excelDocument.ExecuteReadWithoutMaterializing(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryReadWorksheetPackage(entry,
                    ReadOwnedInCellImageLocations, out IReadOnlyList<PackageRichImage> owned)) {
                    return owned.Where(image => image.Reference.Length != 0).Select(image => image.Reference).ToArray();
                }
                return ReadModelInCellImageLocations().Where(image => image.Reference.Length != 0).Select(image => image.Reference).ToArray();
            });

        /// <summary>Reads native in-cell images with a deterministic aggregate payload budget.</summary>
        public IReadOnlyList<ExcelInCellImage> GetInCellImages(long maxTotalImageBytes = 64_000_000) {
            ArgumentOutOfRangeException.ThrowIfLessThan(maxTotalImageBytes, 1);
            return _excelDocument.ExecuteReadWithoutMaterializing(() => {
                if (DeferredEntry is { } entry && _excelDocument.TryReadWorksheetPackage(entry, (package, sheet) =>
                    ReadInCellImages(ReadOwnedInCellImageLocations(package, sheet)
                        .Select(image => (image.Reference, image.PartName, image.ContentType, image.AltText)),
                        (part, remaining) => ReadOwnedImagePayload(package, part, remaining, maxTotalImageBytes),
                        maxTotalImageBytes), out IReadOnlyList<ExcelInCellImage> owned)) return owned;

                return ReadInCellImages(ReadModelInCellImageLocations(), (part, remaining) => {
                    using Stream source = part.OpenRead();
                    return ReadInCellImagePayload(source, remaining, maxTotalImageBytes);
                }, maxTotalImageBytes);
            });
        }

        private IEnumerable<(string Reference, ExcelPartRef Asset, string ContentType, string AltText)> ReadModelInCellImageLocations() {
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)) yield break;
            foreach (ExcelGridCell cell in ExcelWorksheetScan.CellMarkup(GetOrCreateSheetData())) {
                if (lookup!.TryResolve(cell, out ExcelPartRef image, out string altText) && image.Exists) {
                    yield return (cell.Reference ?? string.Empty, image, image.ContentType, altText);
                }
            }
        }

        private static IReadOnlyList<ExcelInCellImage> ReadInCellImages<TAsset>(
            IEnumerable<(string Reference, TAsset Asset, string ContentType, string AltText)> locations,
            Func<TAsset, long, byte[]> readPayload, long maximumTotalImageBytes) where TAsset : notnull {
            var result = new List<ExcelInCellImage>();
            var payloads = new Dictionary<TAsset, byte[]>();
            long total = 0;
            foreach (var image in locations) {
                bool shared = payloads.TryGetValue(image.Asset, out byte[]? payload);
                if (!shared) {
                    payload = readPayload(image.Asset, maximumTotalImageBytes - total);
                    payloads.Add(image.Asset, payload);
                }
                total = checked(total + payload!.LongLength);
                if (total > maximumTotalImageBytes) {
                    throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "maxTotalImageBytes", maximumTotalImageBytes, total, $"In-cell image payloads exceed maximumTotalImageBytes ({maximumTotalImageBytes}).");
                }
                result.Add(new ExcelInCellImage(image.Reference, image.ContentType, image.AltText, shared ? (byte[])payload.Clone() : payload));
            }
            return new ReadOnlyCollection<ExcelInCellImage>(result);
        }

        /// <summary>Reads one image without allowing a non-seekable package stream to exceed the remaining aggregate budget.</summary>
        internal static byte[] ReadInCellImagePayload(
            Stream source,
            long remainingAggregateBytes,
            long maximumTotalImageBytes) {
            if (ExcelImageExportLimits.TryReadSourceImageBytes(source, remainingAggregateBytes, out byte[] payload)) {
                return payload;
            }
            throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "maxTotalImageBytes", maximumTotalImageBytes, message:
                $"In-cell image payloads exceed maximumTotalImageBytes ({maximumTotalImageBytes}).");
        }

        /// <summary>Removes the in-cell image value from one cell. Shared rich-data assets remain available to copied cells.</summary>
        public bool RemoveInCellImage(int row, int column) {
            bool removed = false;
            WriteLock(() => {
                ExcelGridCell? cell = TryGetExistingCell(row, column);
                if (cell == null || !TryResolveInCellImage(cell, out _, out _)) return;
                if (!TryRemoveExclusiveInCellImage(cell)) ClearCellValueMetadataAttribute(cell);
                cell.ValueText = null;
                cell.ValueType = null;
                cell.InlineString = default;
                CompleteCellValueMutation(row, column);
                SaveWorksheetMetadata();
                removed = true;
            });
            return removed;
        }

        private static bool HasCellValueMetadata(ExcelGridCell cell) => cell.ValueMetadataIndex != null;

        private void ClearCellValueMetadata(ExcelGridCell cell) {
            if (cell.ValueMetadataIndex == null) return;
            if (TryRemoveExclusiveInCellImage(cell)) return;
            ClearCellValueMetadataAttribute(cell);
        }

        private static void ClearCellValueMetadataAttribute(ExcelGridCell cell) {
            cell.ValueMetadataIndex = null;
        }

        private void RemoveCellWithValueMetadataCleanup(ExcelGridCell cell) {
            ClearCellValueMetadata(cell);
            cell.Remove();
        }

        private bool TryResolveInCellImage(ExcelGridCell cell, out ExcelPartRef imagePart, out string altText) {
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)) {
                imagePart = default;
                altText = string.Empty;
                return false;
            }
            return lookup!.TryResolve(cell, out imagePart, out altText);
        }

        private static void SetInCellImageCellValue(ExcelGridCell cell) {
            cell.ValueType = ExcelCellValueType.Error;
            cell.ValueText = "#VALUE!";
            cell.CellFormula = null;
            cell.InlineString = default;
        }

        private static uint EnsureLocalImageStructure(OfficeXmlNode structures, List<OfficeXmlNode> existing) {
            int index = existing.FindIndex(structure => string.Equals(structure.Attribute("t"), "_localImage", StringComparison.OrdinalIgnoreCase));
            if (index >= 0) return (uint)index;
            OfficeXmlNode element = AppendRichElement(structures, "s");
            element.SetAttribute("t", "_localImage");
            AddKey("_rvRel:LocalImageIdentifier", "i");
            AddKey("CalcOrigin", "i");
            AddKey("Text", "s");
            existing.Add(element);
            return (uint)existing.Count - 1U;

            void AddKey(string name, string type) {
                OfficeXmlNode key = AppendRichElement(element, "k");
                key.SetAttribute("n", name);
                key.SetAttribute("t", type);
            }
        }

        private static void AppendLocalImageValue(OfficeXmlNode values, OfficeXmlNode structure, uint structureIndex, int relationshipIndex, string altText) {
            OfficeXmlNode value = AppendRichElement(values, "rv");
            value.SetUInt32Attribute("s", structureIndex);
            foreach (OfficeXmlNode key in RichElements(structure, "k")) {
                string name = key.Attribute("n") ?? string.Empty;
                AppendRichElement(value, "v").SetInnerText(
                    string.Equals(name, "_rvRel:LocalImageIdentifier", StringComparison.OrdinalIgnoreCase) ? relationshipIndex.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    : string.Equals(name, "CalcOrigin", StringComparison.OrdinalIgnoreCase) ? "5"
                    : string.Equals(name, "Text", StringComparison.OrdinalIgnoreCase) ? altText
                    : string.Empty);
            }
        }

        private static OfficeXmlNode AppendRichElement(OfficeXmlNode parent, string name) =>
            parent.Append(parent.CreateElement(RichValueErrorLookup.RichData, name, "xlrd"));

        private static bool IsRichValueMetadataType(OfficeXmlNode metadata, uint oneBasedIndex) {
            if (oneBasedIndex == 0U || oneBasedIndex > int.MaxValue) return false;
            OfficeXmlNode type = metadata.Child(WorksheetMarkup, "metadataTypes")
                .Children(WorksheetMarkup, "metadataType").ToList().ElementAtOrDefault((int)oneBasedIndex - 1);
            return string.Equals(type.Attribute("name"), RichValueMetadataName, StringComparison.OrdinalIgnoreCase);
        }

        private static ExcelPartRef FindRichValueRelationshipPart(ExcelPartRef workbook) =>
            workbook.PartsOfKind(ExcelPartKind.Extended).FirstOrDefault(part => part.RelationshipType == RichValueRelRelationshipType);

        private static List<OfficeXmlNode> RichRelationshipElements(OfficeXmlNode root) =>
            root.Children().ToList().Where(child => child.Is(RichValueRelNamespace, "rel")).ToList();

        private static string? RichRelationshipId(OfficeXmlNode node) => node.Attribute(OfficeXmlNamespaces.Relationships, "id");

        private static OfficeXmlNode LoadRichValueRelationships(ExcelPartRef part) {
            using Stream stream = part.OpenRead();
            var namespaces = new OfficeXmlNamespaces.Table();
            OfficeXmlTree tree;
            if (stream.CanSeek && stream.Length == 0) {
                tree = OfficeXmlTree.Create(namespaces, namespaces.GetId(RichValueRelNamespace), "richValueRels", 8);
                var root = new OfficeXmlNode(tree, tree.Root);
                root.DeclareNamespace("xlrvr", RichValueRelNamespace);
                return root;
            }

            byte[] bytes;
            try {
                bytes = OfficeStreamReader.ReadAllBytes(stream, MaximumRichValueRelationshipBytes);
            } catch (InvalidDataException exception) {
                throw new InvalidDataException(
                    $"Rich-value relationship metadata exceeds the supported {MaximumRichValueRelationshipBytes}-byte limit.",
                    exception);
            }
            tree = OfficeXmlTree.Parse(bytes, bytes.Length, namespaces);
            return new OfficeXmlNode(tree, tree.Root);
        }

        private static string GetImageExtension(string contentType) => contentType.ToLowerInvariant() switch {
            "image/jpeg" => "jpeg",
            "image/jpg" => "jpg",
            "image/gif" => "gif",
            "image/bmp" => "bmp",
            "image/tiff" => "tiff",
            "image/svg+xml" => "svg",
            _ => "png"
        };
    }
}
