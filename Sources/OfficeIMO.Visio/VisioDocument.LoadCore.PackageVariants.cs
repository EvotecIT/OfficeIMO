using OfficeIMO.Core.Internal;

namespace OfficeIMO.Visio {
    public partial class VisioDocument {
        private const int MaximumVbaSubtreeParts = 256;
        private const long MaximumVbaSubtreeBytes = 128L * 1024L * 1024L;

        private sealed class PreservedVbaRelationship {
            internal PreservedVbaRelationship(string id, string type,
                string target, bool isExternal) {
                Id = id;
                Type = type;
                Target = target;
                IsExternal = isExternal;
            }
            internal string Id { get; }
            internal string Type { get; }
            internal string Target { get; }
            internal bool IsExternal { get; }
        }

        private sealed class PreservedVbaPart {
            internal PreservedVbaPart(string name, string contentType, byte[] data,
                IReadOnlyList<PreservedVbaRelationship> relationships) {
                Name = name;
                ContentType = contentType;
                Data = data;
                Relationships = relationships;
            }
            internal string Name { get; }
            internal string ContentType { get; }
            internal byte[] Data { get; }
            internal IReadOnlyList<PreservedVbaRelationship> Relationships { get; }
        }

        private static void LoadVbaProject(VisioPackagePart documentPart, VisioDocument document) {
            OfficeOpcRelationship[] relationships = documentPart
                .GetRelationships(VbaProjectRelationshipType).ToArray();
            if (relationships.Length > 1)
                throw new InvalidDataException("A Visio document may contain only one VBA project relationship.");
            OfficeOpcRelationship? relationship = relationships.SingleOrDefault();
            if (relationship == null) return;
            if (relationship.IsExternal) {
                throw new InvalidDataException("A Visio VBA project relationship must target an internal package part.");
            }

            string partName = VisioPackage.GetTargetName(relationship);
            VisioPackage package = documentPart.Package;
            if (!package.PartExists(partName)) {
                throw new InvalidDataException("The Visio VBA project relationship targets a missing package part.");
            }

            CaptureVbaSubtree(package, partName, document);
            PreservedVbaPart root = document._preservedVbaParts[partName];
            document._vbaProjectPartName = partName;
            document._vbaProjectBytes = root.Data;
            document._vbaProjectContentType = root.ContentType;
        }

        private static void CaptureVbaSubtree(VisioPackage package, string rootName,
            VisioDocument document) {
            var pending = new Queue<string>();
            var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            pending.Enqueue(rootName);
            long totalBytes = 0L;
            while (pending.Count > 0) {
                string name = pending.Dequeue();
                if (!visited.Add(name)) continue;
                if (visited.Count > MaximumVbaSubtreeParts)
                    throw new InvalidDataException(
                        "The Visio VBA relationship subtree contains too many package parts.");
                if (!package.PartExists(name))
                    throw new InvalidDataException(
                        $"The Visio VBA relationship subtree targets missing part '{name}'.");
                VisioPackagePart part = package.GetPart(name);
                byte[] bytes;
                using (Stream stream = part.OpenRead()) {
                    bytes = OfficeStreamReader.ReadAllBytes(stream,
                        64L * 1024L * 1024L);
                }
                totalBytes = checked(totalBytes + bytes.LongLength);
                if (totalBytes > MaximumVbaSubtreeBytes)
                    throw new InvalidDataException(
                        "The Visio VBA relationship subtree exceeds the supported preservation size.");
                IReadOnlyList<OfficeOpcRelationship> relationships = part.GetRelationships();
                document._preservedVbaParts[name] = new PreservedVbaPart(name, part.ContentType, bytes,
                    relationships.Select(item => new PreservedVbaRelationship(item.Id, item.Type, item.Target, item.IsExternal)).ToList());
                foreach (OfficeOpcRelationship item in relationships.Where(item => !item.IsExternal)) {
                    string target = VisioPackage.GetTargetName(item);
                    if (!package.PartExists(target))
                        throw new InvalidDataException(
                            $"The Visio VBA relationship subtree targets missing part '{target}'.");
                    pending.Enqueue(target);
                }
            }
        }
    }
}
