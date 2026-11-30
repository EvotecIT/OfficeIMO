using System.Collections.ObjectModel;
using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Format-neutral snapshot of one worksheet sparkline.</summary>
    public sealed class ExcelSparklineInfo {
        internal ExcelSparklineInfo(int groupIndex, string dataRange, string locationRange, ExcelSparklineType type) {
            GroupIndex = groupIndex;
            DataRange = dataRange;
            LocationRange = locationRange;
            Type = type;
        }

        /// <summary>Zero-based group index in worksheet order.</summary>
        public int GroupIndex { get; }
        /// <summary>Source data formula or range.</summary>
        public string DataRange { get; }
        /// <summary>Destination cell or range.</summary>
        public string LocationRange { get; }
        /// <summary>Sparkline rendering type.</summary>
        public ExcelSparklineType Type { get; }
    }

    public partial class ExcelSheet {
        /// <summary>Lists authored worksheet sparklines in package order.</summary>
        public IReadOnlyList<ExcelSparklineInfo> GetSparklines() =>
            _excelDocument.ExecuteReadWithoutMaterializing(() => {
                if (DeferredEntry is { } entry &&
                    _excelDocument.TryReadWorksheetPackage(entry, ReadOwnedSparklines, out IReadOnlyList<ExcelSparklineInfo> result)) return result;
                return ReadSparklines(ViewWorksheetRoot);
            });

        private static IReadOnlyList<ExcelSparklineInfo> ReadOwnedSparklines(OfficeOpcPackage package, ExcelDeferredSheet sheet) {
            OfficeXmlPullReader reader = package.OpenXml(sheet.PartName, out OfficePooledBytes bytes, processMarkupCompatibility: false);
            using (bytes) {
                while (reader.Read() && reader.NodeKind != OfficeXmlNodeKind.StartElement) { }
                if (!reader.IsElement(WorksheetMarkup, "worksheet") || reader.IsEmptyElement)
                    return Array.Empty<ExcelSparklineInfo>();

                int rootStart = reader.MarkupStart;
                int rootLength = reader.MarkupEnd - rootStart;
                string prefix = reader.ElementPrefix;
                while (reader.Read()) {
                    if (reader.Depth != 2 || reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                    int start = reader.MarkupStart;
                    bool extensions = reader.IsElement(WorksheetMarkup, "extLst");
                    if (!reader.IsEmptyElement) reader.SkipElement();
                    if (!extensions) continue;

                    int length = reader.MarkupEnd - start;
                    byte[] close = Encoding.UTF8.GetBytes(prefix.Length == 0 ? "</worksheet>" : "</" + prefix + ":worksheet>");
                    using var fragment = new MemoryStream(rootLength + length + close.Length);
                    fragment.Write(reader.Data, rootStart, rootLength);
                    fragment.Write(reader.Data, start, length);
                    fragment.Write(close, 0, close.Length);
                    OfficeXmlTree tree = OfficeXmlTree.Parse(fragment.GetBuffer(), (int)fragment.Length, package.Namespaces);
                    return ReadSparklines(new OfficeXmlNode(tree, tree.Root));
                }
                return Array.Empty<ExcelSparklineInfo>();
            }
        }

        private static IReadOnlyList<ExcelSparklineInfo> ReadSparklines(OfficeXmlNode worksheet) {
            var result = new List<ExcelSparklineInfo>();
            int groupIndex = 0;
            foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                ExcelSparklineType type = ReadSparklineType(group);
                foreach (OfficeXmlNode sparkline in FindSparklines(group)) {
                    result.Add(new ExcelSparklineInfo(
                        groupIndex,
                        sparkline.Child(ExcelFormulaNamespace, "f").InnerText,
                        sparkline.Child(ExcelFormulaNamespace, "sqref").InnerText,
                        type));
                }
                groupIndex++;
            }
            return new ReadOnlyCollection<ExcelSparklineInfo>(result);
        }

        private void EditSparklineGroups(Func<OfficeXmlNode, Dictionary<OfficeXmlNode, ExcelSparklineGroup>, bool> edit) {
            Locking.ExecuteWrite(_excelDocument.EnsureLock(), () => {
                List<(int Index, ExcelSparklineGroup Handle, ExcelSparklineType Type)>? next = null;
                EditWorksheetObject(worksheet => {
                    var handles = TrackSparklineNodes(worksheet);
                    if (!edit(worksheet, handles)) return false;
                    next = ReadSparklineHandlePositions(worksheet, handles);
                    foreach (var entry in handles) entry.Value.SdkGroup = entry.Key.SdkElement;
                    return true;
                }, save: true, afterInMemoryEdit: PublishPositions);
                PublishPositions();

                void PublishPositions() {
                    if (next == null) return;
                    PublishSparklineHandlePositions(next);
                    next = null;
                }
            });
        }

        private Dictionary<OfficeXmlNode, ExcelSparklineGroup> TrackSparklineNodes(OfficeXmlNode worksheet) {
            var handles = new Dictionary<OfficeXmlNode, ExcelSparklineGroup>();
            if (Persistence.SparklineGroups is not { } tracked) return handles;

            if (worksheet.IsSdk) {
                var byNode = new Dictionary<OfficeXmlNode, ExcelSparklineGroup>(tracked.Count);
                foreach (ExcelSparklineGroup handle in tracked.Values) {
                    if (handle.SdkGroup != null) byNode.Add(OfficeXmlNode.FromSdk(handle.SdkGroup), handle);
                }
                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                    if (byNode.TryGetValue(group, out ExcelSparklineGroup? handle)) handles.Add(group, handle);
                }
            } else {
                int index = 0;
                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                    if (tracked.TryGetValue(index++, out ExcelSparklineGroup? handle)) handles.Add(group, handle);
                }
            }
            return handles;
        }

        private static List<(int Index, ExcelSparklineGroup Handle, ExcelSparklineType Type)> ReadSparklineHandlePositions(
            OfficeXmlNode worksheet, Dictionary<OfficeXmlNode, ExcelSparklineGroup> handles) {
            var positions = new List<(int, ExcelSparklineGroup, ExcelSparklineType)>(handles.Count);
            int index = 0;
            foreach (OfficeXmlNode group in FindSparklineGroups(worksheet)) {
                if (handles.TryGetValue(group, out ExcelSparklineGroup? handle)) {
                    positions.Add((index, handle, ReadSparklineType(group)));
                }
                index++;
            }
            return positions;
        }

        private void PublishSparklineHandlePositions(List<(int Index, ExcelSparklineGroup Handle, ExcelSparklineType Type)> updated) {
            var positions = new Dictionary<int, ExcelSparklineGroup>(updated.Count);
            foreach ((int index, ExcelSparklineGroup handle, ExcelSparklineType type) in updated) {
                handle.RememberPosition(index, type);
                positions.Add(index, handle);
            }
            Persistence.SparklineGroups = positions.Count == 0 ? null : positions;
        }

        // A package reload or transaction restore replaces SDK nodes while preserving the captured group order.
        private void BindSparklineHandlesToSdk() {
            if (Persistence.SparklineGroups is not { } tracked) return;
            int index = 0;
            foreach (OfficeXmlNode group in FindSparklineGroups(ExcelPartRef.WorksheetForMetadata(this).Root)) {
                if (tracked.TryGetValue(index++, out ExcelSparklineGroup? handle)) handle.SdkGroup = group.SdkElement;
            }
        }

        internal void RefreshSparklineHandlePositionsForReload() {
            if (Persistence.SparklineGroups == null) return;
            OfficeXmlNode root = ExcelPartRef.WorksheetForMetadata(this).Root;
            PublishSparklineHandlePositions(ReadSparklineHandlePositions(root, TrackSparklineNodes(root)));
        }

        private List<(int Index, ExcelSparklineGroup Handle, ExcelSparklineType Type)> CaptureSparklineHandlePositions() {
            RefreshSparklineHandlePositionsForReload();
            var positions = new List<(int, ExcelSparklineGroup, ExcelSparklineType)>();
            if (Persistence.SparklineGroups is { } tracked) {
                foreach (var entry in tracked) positions.Add((entry.Key, entry.Value, entry.Value.LastKnownType));
            }
            return positions;
        }

        internal ExcelSparklineType ReadSparklineGroupType(ExcelSparklineGroup handle, ExcelSparklineType detachedType) =>
            _excelDocument.ExecuteReadWithoutMaterializing(() => {
                if (Persistence.SparklineGroups?.TryGetValue(handle.GroupIndex, out ExcelSparklineGroup? current) != true
                    || current != handle) return detachedType;
                return ReadWorksheetObject(worksheet => {
                    OfficeXmlNode group = worksheet.IsSdk
                        ? FindSparklineGroups(worksheet).FirstOrDefault(candidate => ReferenceEquals(candidate.SdkElement, handle.SdkGroup))
                        : FindSparklineGroups(worksheet).ElementAtOrDefault(handle.GroupIndex);
                    return group.IsNone ? detachedType : ReadSparklineType(group);
                });
            });

        internal void EditSparklineGroupType(ExcelSparklineGroup handle, string type) =>
            EditSparklineGroups((_, handles) => {
                foreach (var entry in handles) {
                    if (entry.Value != handle) continue;
                    entry.Key.SetAttribute("type", type);
                    return true;
                }
                return false;
            });

        /// <summary>Changes the type of every sparkline whose destination intersects a range.</summary>
        public int SetSparklineType(string locationRange, ExcelSparklineType type) {
            string typeName = SparklineTypeName(type);
            ExcelReference target = ParseLocalSparklineReference(locationRange);
            int changed = 0;
            EditSparklineGroups((worksheet, _) => {
                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet).ToList()) {
                    if (ReadSparklineType(group) == type) continue;
                    OfficeXmlNode[] all = FindSparklines(group).ToArray();
                    OfficeXmlNode[] matches = all.Where(sparkline => SparklineLocationIntersects(sparkline, target)).ToArray();
                    if (matches.Length == 0) continue;
                    if (matches.Length == all.Length) {
                        group.SetAttribute("type", typeName);
                    } else {
                        OfficeXmlNode changedGroup = group.Clone(preserveMarkup: true);
                        foreach (OfficeXmlNode sparkline in FindSparklines(changedGroup).ToList()) {
                            if (!SparklineLocationIntersects(sparkline, target)) sparkline.Remove();
                        }
                        foreach (OfficeXmlNode match in matches) match.Remove();
                        changedGroup.SetAttribute("type", typeName);
                        group.InsertAfterSelf(changedGroup);
                    }
                    changed += matches.Length;
                }
                return changed != 0;
            });
            return changed;
        }

        /// <summary>Removes every sparkline whose destination intersects a range and prunes empty groups.</summary>
        public int RemoveSparklines(string locationRange) {
            ExcelReference target = ParseLocalSparklineReference(locationRange);
            return RemoveSparklinesCore(sparkline => SparklineLocationIntersects(sparkline, target));
        }

        /// <summary>Removes all worksheet sparkline groups.</summary>
        public int ClearSparklines() => RemoveSparklinesCore(static _ => true);

        private int RemoveSparklinesCore(Func<OfficeXmlNode, bool> remove) {
            int removed = 0;
            EditSparklineGroups((worksheet, _) => {
                bool pruned = false;
                foreach (OfficeXmlNode group in FindSparklineGroups(worksheet).ToList()) {
                    foreach (OfficeXmlNode sparkline in FindSparklines(group).ToList()) {
                        if (!remove(sparkline)) continue;
                        sparkline.RemoveKeepingLeadingMarkup();
                        removed++;
                    }
                    if (FindSparklines(group).Any()) continue;
                    OfficeXmlNode collection = group.Parent;
                    OfficeXmlNode extension = collection.Parent;
                    OfficeXmlNode list = extension.Parent;
                    group.RemoveKeepingLeadingMarkup();
                    pruned = true;
                    if (collection.FirstChild.IsNone) collection.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                    if (extension.FirstChild.IsNone) extension.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                    if (list.FirstChild.IsNone) list.RemoveKeepingLeadingMarkup(keepEmptyElementMarkup: true);
                }
                return removed != 0 || pruned;
            });
            return removed;
        }

        private ExcelReference ParseLocalSparklineReference(string reference) {
            if (!ExcelReference.TryParse(reference, out ExcelReference? parsed)) {
                throw new ArgumentException($"Invalid sparkline destination reference '{reference}'.", nameof(reference));
            }
            if (parsed!.Kind != ExcelReferenceKind.Cell && parsed.Kind != ExcelReferenceKind.Range) {
                throw new ArgumentException("Sparkline destination must be a cell or rectangular cell range.", nameof(reference));
            }
            if (parsed.IsQualified && !IsCurrentSheetQualifier(parsed.Qualifier!, Name)) {
                throw new ArgumentException("Sparkline destination must belong to the current worksheet.", nameof(reference));
            }
            return parsed!;
        }

        private static bool SparklineLocationIntersects(OfficeXmlNode sparkline, ExcelReference target) {
            string? text = sparkline.Child(ExcelFormulaNamespace, "sqref").InnerText;
            return ExcelReference.TryParse(text, out ExcelReference? location)
                && ReferencesIntersectIgnoringQualifier(location!, target);
        }

        private static bool ReferencesIntersectIgnoringQualifier(ExcelReference left, ExcelReference right) {
            left.GetBounds(out int lr1, out int lc1, out int lr2, out int lc2);
            right.GetBounds(out int rr1, out int rc1, out int rr2, out int rc2);
            return lr1 <= rr2 && lr2 >= rr1 && lc1 <= rc2 && lc2 >= rc1;
        }
    }
}
