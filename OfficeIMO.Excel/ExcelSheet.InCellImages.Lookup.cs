using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        private sealed class InCellImageLookup {
            private readonly OfficeXmlNode _metadata;
            private readonly List<OfficeXmlNode> _metadataBlocks;
            private readonly List<OfficeXmlNode> _futureBlocks;
            private readonly List<OfficeXmlNode> _richValues;
            private readonly List<OfficeXmlNode> _structures;
            private readonly List<OfficeXmlNode> _relationships;
            private readonly ExcelPartRef _relationshipPart;
            internal ExcelPartRef MetadataPart { get; }
            internal ExcelPartRef ValuePart { get; }
            internal OfficeXmlNode RelationshipRoot { get; }
            private readonly RichImageIndex _index;
            private readonly Dictionary<uint, (ExcelPartRef Part, string AltText)> _resolved =
                new Dictionary<uint, (ExcelPartRef Part, string AltText)>();
            private readonly HashSet<uint> _invalid = new HashSet<uint>();

            internal InCellImageLookup(
                OfficeXmlNode metadata,
                List<OfficeXmlNode> metadataBlocks,
                List<OfficeXmlNode> futureBlocks,
                List<OfficeXmlNode> richValues,
                List<OfficeXmlNode> structures,
                List<OfficeXmlNode> relationships,
                ExcelPartRef relationshipPart,
                ExcelPartRef metadataPart,
                ExcelPartRef valuePart,
                OfficeXmlNode relationshipRoot) {
                MetadataPart = metadataPart;
                ValuePart = valuePart;
                RelationshipRoot = relationshipRoot;
                _metadata = metadata;
                _metadataBlocks = metadataBlocks;
                _futureBlocks = futureBlocks;
                _richValues = richValues;
                _structures = structures;
                _relationships = relationships;
                _relationshipPart = relationshipPart;
                _index = new RichImageIndex(metadata, metadataBlocks.ElementAtOrDefault, futureBlocks.ElementAtOrDefault,
                    richValues.ElementAtOrDefault, structures.ElementAtOrDefault);
            }

            internal OfficeXmlNode Metadata => _metadata;
            internal IReadOnlyList<OfficeXmlNode> MetadataBlocks => _metadataBlocks;
            internal IReadOnlyList<OfficeXmlNode> FutureBlocks => _futureBlocks;
            internal IReadOnlyList<OfficeXmlNode> RichValues => _richValues;
            internal IReadOnlyList<OfficeXmlNode> Structures => _structures;
            internal IReadOnlyList<OfficeXmlNode> Relationships => _relationships;
            internal ExcelPartRef RelationshipPart => _relationshipPart;

            internal bool TryResolve(ExcelGridCell cell, out ExcelPartRef imagePart, out string altText) {
                imagePart = default;
                altText = string.Empty;
                uint metadataIndex = cell.ValueMetadataIndex ?? 0U;
                if (metadataIndex == 0U || _invalid.Contains(metadataIndex)) return false;
                if (_resolved.TryGetValue(metadataIndex, out (ExcelPartRef Part, string AltText) cached)) {
                    imagePart = cached.Part;
                    altText = cached.AltText;
                    return true;
                }
                if (!TryResolveSlot(metadataIndex, out InCellImageSlot slot)) {
                    _invalid.Add(metadataIndex);
                    return false;
                }
                OfficeXmlNode relationship = _relationships[slot.RelationshipIndex];
                if (RichRelationshipId(relationship) is not string relationshipId) {
                    _invalid.Add(metadataIndex);
                    return false;
                }
                imagePart = _relationshipPart.GetPartById(relationshipId);
                if (imagePart.IsNone || !imagePart.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase)) {
                    _invalid.Add(metadataIndex);
                    imagePart = default;
                    return false;
                }
                altText = slot.AltText;
                _resolved[metadataIndex] = (imagePart, altText);
                return true;
            }

            internal bool TryResolveSlot(uint metadataIndex, out InCellImageSlot slot) {
                slot = default;
                if (!_index.TryResolve(metadataIndex, out var image) || image.Relationship >= _relationships.Count) return false;
                slot = new InCellImageSlot(metadataIndex, image.Future, image.Value, image.Relationship,
                    _richValues[image.Value], _structures[image.Structure], image.AltText);
                return true;
            }
        }

        private readonly struct InCellImageSlot {
            internal InCellImageSlot(
                uint metadataIndex,
                int futureIndex,
                int valueIndex,
                int relationshipIndex,
                OfficeXmlNode value,
                OfficeXmlNode structure,
                string altText) {
                MetadataIndex = metadataIndex;
                FutureIndex = futureIndex;
                ValueIndex = valueIndex;
                RelationshipIndex = relationshipIndex;
                Value = value;
                Structure = structure;
                AltText = altText;
            }

            internal uint MetadataIndex { get; }
            internal int FutureIndex { get; }
            internal int ValueIndex { get; }
            internal int RelationshipIndex { get; }
            internal OfficeXmlNode Value { get; }
            internal OfficeXmlNode Structure { get; }
            internal string AltText { get; }
        }

        private bool TryCreateInCellImageLookup(out InCellImageLookup? lookup) {
            lookup = null;
            ExcelPartRef workbook = ExcelPartRef.Workbook(_excelDocument);
            ExcelPartRef metadataPart = workbook.FirstPartOfKind(ExcelPartKind.CellMetadata);
            ExcelPartRef valuePart = workbook.FirstPartOfKind(ExcelPartKind.RichValues);
            ExcelPartRef structurePart = workbook.FirstPartOfKind(ExcelPartKind.RichValueStructures);
            ExcelPartRef relationshipPart = FindRichValueRelationshipPart(workbook);
            if (metadataPart.IsNone || valuePart.IsNone || structurePart.IsNone || relationshipPart.IsNone) return false;

            ValidateInCellImageMetadataPart(metadataPart, "Cell metadata");
            ValidateInCellImageMetadataPart(valuePart, "Rich-value data");
            ValidateInCellImageMetadataPart(structurePart, "Rich-value structures");

            OfficeXmlNode metadata = metadataPart.Root;
            OfficeXmlNode valueMetadata = metadata.Child(WorksheetMarkup, "valueMetadata");
            OfficeXmlNode future = metadata.Children(WorksheetMarkup, "futureMetadata").ToList()
                .FirstOrDefault(item => string.Equals(item.Attribute("name"), RichValueMetadataName, StringComparison.OrdinalIgnoreCase));
            OfficeXmlNode values = valuePart.Root;
            OfficeXmlNode structures = structurePart.Root;
            if (valueMetadata.IsNone || future.IsNone || values.IsNone || structures.IsNone) return false;

            OfficeXmlNode relationships = LoadRichValueRelationships(relationshipPart);
            lookup = new InCellImageLookup(metadata, valueMetadata.Children(WorksheetMarkup, "bk").ToList(),
                future.Children(WorksheetMarkup, "bk").ToList(), RichElements(values, "rv"), RichElements(structures, "s"),
                RichRelationshipElements(relationships), relationshipPart, metadataPart, valuePart, relationships);
            return true;
        }

        private bool TryReplaceExclusiveInCellImage(
            ExcelGridCell cell,
            Stream imageStream,
            string contentType,
            string altText,
            out ExcelPartRef resolvedImagePart) {
            resolvedImagePart = default;
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)
                || !lookup!.TryResolveSlot(cell.ValueMetadataIndex ?? 0U, out InCellImageSlot slot)
                || !IsExclusiveInCellImageSlot(lookup, slot)) {
                return false;
            }
            OfficeXmlNode relationship = lookup.Relationships[slot.RelationshipIndex];
            if (RichRelationshipId(relationship) is not string relationshipId) return false;
            ExcelPartRef currentImagePart = lookup.RelationshipPart.GetPartById(relationshipId);
            if (!currentImagePart.ContentType.StartsWith("image/", StringComparison.OrdinalIgnoreCase)) return false;

            if (imageStream.CanSeek) imageStream.Position = 0;
            if (string.Equals(currentImagePart.ContentType, contentType, StringComparison.OrdinalIgnoreCase)) {
                currentImagePart.Feed(imageStream);
                resolvedImagePart = currentImagePart;
            } else {
                ExcelPartRef replacement = lookup.RelationshipPart.AddExtendedPart(
                    ImageRelationshipType,
                    contentType,
                    GetImageExtension(contentType));
                replacement.Feed(imageStream);
                relationship.SetAttribute(OfficeXmlNamespaces.Relationships, "id", lookup.RelationshipPart.GetIdOfPart(replacement));
                lookup.RelationshipPart.Feed(lookup.RelationshipRoot.OuterXmlPreservingMarkup());
                lookup.RelationshipPart.DeletePart(currentImagePart);
                resolvedImagePart = replacement;
            }
            SetRichValueAltText(slot.Value, slot.Structure, altText);
            lookup.ValuePart.SaveRoot();
            return true;
        }

        private bool TryRemoveExclusiveInCellImage(ExcelGridCell cell) {
            if (!TryCreateInCellImageLookup(out InCellImageLookup? lookup)
                || !lookup!.TryResolveSlot(cell.ValueMetadataIndex ?? 0U, out InCellImageSlot slot)
                || !IsExclusiveInCellImageSlot(lookup, slot)) {
                return false;
            }
            string? relationshipId = RichRelationshipId(lookup.Relationships[slot.RelationshipIndex]);
            ExcelPartRef imagePart = lookup.RelationshipPart.GetPartById(relationshipId);
            if (imagePart.IsNone) return false;
            OfficeXmlNode valuesRoot = lookup.ValuePart.Root;
            OfficeXmlNode futureRoot = lookup.FutureBlocks[slot.FutureIndex].Parent;
            OfficeXmlNode valueMetadata = lookup.Metadata.Child(WorksheetMarkup, "valueMetadata");

            foreach (OfficeXmlNode value in lookup.RichValues) {
                uint structureIndex = value.UInt32Attribute("s") ?? uint.MaxValue;
                if (structureIndex > int.MaxValue) continue;
                OfficeXmlNode structure = lookup.Structures.ElementAtOrDefault((int)structureIndex);
                if (TryGetImageRelationshipIndex(value, structure, out int index, out _)
                    && index > slot.RelationshipIndex) {
                    SetImageRelationshipIndex(value, structure, index - 1);
                }
            }
            lookup.RelationshipPart.DeletePart(imagePart);
            lookup.Relationships[slot.RelationshipIndex].RemoveKeepingLeadingMarkup();
            if (HasRichPartPayload(lookup.RelationshipRoot)) {
                lookup.RelationshipPart.Feed(lookup.RelationshipRoot.OuterXmlPreservingMarkup());
            } else {
                ExcelPartRef.Workbook(_excelDocument).DeletePart(lookup.RelationshipPart);
            }

            foreach (OfficeXmlNode block in lookup.FutureBlocks) {
                if (TryGetRichValueIndex(block, out uint index) && index > (uint)slot.ValueIndex) {
                    SetRichValueIndex(block, index - 1U);
                }
            }
            slot.Value.RemoveKeepingLeadingMarkup();
            if (HasRichPartPayload(valuesRoot)) {
                valuesRoot.SetUInt32Attribute("count", (uint)RichElements(valuesRoot, "rv").Count);
                lookup.ValuePart.SaveRoot();
            } else {
                ExcelPartRef.Workbook(_excelDocument).DeletePart(lookup.ValuePart);
            }

            foreach (OfficeXmlNode block in lookup.MetadataBlocks) {
                foreach (OfficeXmlNode record in block.Children(WorksheetMarkup, "rc")) {
                    if (IsRichValueMetadataType(lookup.Metadata, record.UInt32Attribute("t") ?? 0U)
                        && record.UInt32Attribute("v") is uint index
                        && index > (uint)slot.FutureIndex) {
                        record.SetUInt32Attribute("v", index - 1U);
                    }
                }
            }
            lookup.FutureBlocks[slot.FutureIndex].RemoveKeepingLeadingMarkup();
            UpdateRichMetadataBlockCount(futureRoot);

            int removedMetadataIndex = checked((int)slot.MetadataIndex - 1);
            lookup.MetadataBlocks[removedMetadataIndex].RemoveKeepingLeadingMarkup();
            UpdateRichMetadataBlockCount(valueMetadata);
            foreach (ExcelPartRef worksheetPart in ExcelPartRef.WorksheetParts(_excelDocument)) {
                bool changed = false;
                foreach (ExcelGridCell candidate in ExcelWorksheetScan.CellMarkup(_excelDocument.GetWorksheetForPart(worksheetPart).GetOrCreateSheetData())) {
                    if (candidate.ValueMetadataIndex == slot.MetadataIndex) {
                        ClearCellValueMetadataAttribute(candidate);
                        changed = true;
                    } else if (candidate.ValueMetadataIndex is uint index && index > slot.MetadataIndex) {
                        candidate.ValueMetadataIndex = index - 1U;
                        changed = true;
                    }
                }
                if (changed) worksheetPart.SaveRoot();
            }
            lookup.MetadataPart.SaveRoot();
            return true;
        }

        private static void SetRichValueIndex(OfficeXmlNode block, uint valueIndex) =>
            RichValueErrorLookup.FindValueBlock(block).SetUInt32Attribute("i", valueIndex);

        private static void SetImageRelationshipIndex(OfficeXmlNode value, OfficeXmlNode structure, int relationshipIndex) {
            OfficeXmlNode field = FindRichImageField(value, structure, "_rvRel:LocalImageIdentifier");
            if (field.Exists) field.SetInnerText(relationshipIndex.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        private bool IsExclusiveInCellImageSlot(InCellImageLookup lookup, InCellImageSlot slot) {
            int cellReferences = ExcelPartRef.WorksheetParts(_excelDocument)
                .SelectMany(part => ExcelWorksheetScan.CellMarkup(_excelDocument.GetWorksheetForPart(part).GetOrCreateSheetData()))
                .Count(cell => cell.ValueMetadataIndex == slot.MetadataIndex);
            if (cellReferences != 1) return false;
            int futureReferences = lookup.MetadataBlocks.Count(block =>
                block.Children(WorksheetMarkup, "rc").ToList().Any(record =>
                    IsRichValueMetadataType(lookup.Metadata, record.UInt32Attribute("t") ?? 0U)
                    && record.UInt32Attribute("v") == (uint)slot.FutureIndex));
            if (futureReferences != 1) return false;
            int valueReferences = lookup.FutureBlocks.Count(block =>
                TryGetRichValueIndex(block, out uint index) && index == (uint)slot.ValueIndex);
            if (valueReferences != 1) return false;
            string? relationshipId = RichRelationshipId(lookup.Relationships[slot.RelationshipIndex]);
            if (relationshipId == null
                || lookup.Relationships.Count(item => string.Equals(
                    RichRelationshipId(item),
                    relationshipId,
                    StringComparison.Ordinal)) != 1) {
                return false;
            }
            ExcelPartRef imagePart = lookup.RelationshipPart.GetPartById(relationshipId);
            if (imagePart.IsNone) return false;
            ExcelPartRef[] parents = imagePart.ParentParts().Take(2).ToArray();
            if (parents.Length != 1 || parents[0] != lookup.RelationshipPart) return false;
            int relationshipReferences = 0;
            foreach (OfficeXmlNode value in lookup.RichValues) {
                uint structureIndex = value.UInt32Attribute("s") ?? uint.MaxValue;
                if (structureIndex > int.MaxValue) continue;
                OfficeXmlNode structure = lookup.Structures.ElementAtOrDefault((int)structureIndex);
                if (TryGetImageRelationshipIndex(value, structure, out int index, out _)
                    && index == slot.RelationshipIndex) {
                    relationshipReferences++;
                }
            }
            return relationshipReferences == 1;
        }

        private static bool TryGetRichValueIndex(OfficeXmlNode futureBlock, out uint valueIndex) {
            valueIndex = RichValueErrorLookup.FindValueBlock(futureBlock).UInt32Attribute("i") ?? uint.MaxValue;
            return valueIndex != uint.MaxValue;
        }

        private static void UpdateRichMetadataBlockCount(OfficeXmlNode container) {
            if (container.IsNone) return;
            if (HasRichPartPayload(container)) {
                container.SetUInt32Attribute("count", (uint)container.Children(WorksheetMarkup, "bk").Count);
            } else {
                container.RemoveKeepingLeadingMarkup();
            }
        }

        private static bool HasRichPartPayload(OfficeXmlNode root) {
            if (root.FirstChild.Exists) return true;
            byte[] markup = root.OuterXmlPreservingMarkup();
            return OfficeXmlTree.HasCommentsOrInstructions(markup, 0, markup.Length);
        }

        private static bool TryGetImageRelationshipIndex(OfficeXmlNode value, OfficeXmlNode structure,
            out int relationshipIndex, out string altText) {
            relationshipIndex = -1;
            altText = string.Empty;
            if (!string.Equals(structure.Attribute("t"), "_localImage", StringComparison.OrdinalIgnoreCase)) return false;
            OfficeXmlNode identifier = FindRichImageField(value, structure, "_rvRel:LocalImageIdentifier");
            if (!uint.TryParse(identifier.InnerText, out uint index) || index > int.MaxValue) return false;
            relationshipIndex = (int)index;
            altText = FindRichImageField(value, structure, "Text").InnerText;
            return true;
        }

        private static void SetRichValueAltText(OfficeXmlNode value, OfficeXmlNode structure, string altText) {
            OfficeXmlNode text = FindRichImageField(value, structure, "Text");
            if (text.Exists) text.SetInnerText(altText);
        }

        private static OfficeXmlNode FindRichImageField(OfficeXmlNode value, OfficeXmlNode structure, string fieldName) {
            const string rich = RichValueErrorLookup.RichData;
            OfficeXmlNode field = value.FirstChild;
            foreach (OfficeXmlNode key in structure.Children()) {
                if (!key.Is(rich, "k")) continue;
                while (field.Exists && !field.Is(rich, "v")) field = field.NextSibling;
                if (field.IsNone || string.Equals(key.Attribute("n"), fieldName, StringComparison.OrdinalIgnoreCase)) return field;
                field = field.NextSibling;
            }
            return default;
        }
    }
}
