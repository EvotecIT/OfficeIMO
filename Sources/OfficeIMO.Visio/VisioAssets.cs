using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using OfficeIMO.Drawing;

namespace OfficeIMO.Visio {
    /// <summary>
    /// Utilities for discovering and extracting assets (masters) from existing Visio packages.
    /// </summary>
    public static class VisioAssets {
        private const string V = "http://schemas.microsoft.com/office/visio/2012/main";
        private const string REL_PKG = "http://schemas.openxmlformats.org/package/2006/relationships";
        private const string REL_ODC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        /// <summary>Maximum uncompressed size accepted for a Visio master-related XML part.</summary>
        public static long MaxMasterXmlPartBytes => 12_000_000;
        /// <summary>Maximum uncompressed size accepted for a single embedded master relationship payload.</summary>
        public static long MaxMasterRelationshipBytes => 16_000_000;
        /// <summary>Maximum cumulative uncompressed size accepted for embedded master relationship payloads.</summary>
        public static long MaxTotalMasterRelationshipBytes => 64_000_000;
        /// <summary>Maximum number of master relationships copied from one Visio package import.</summary>
        public static int MaxMasterRelationships => 4096;
        private const int MaxExtractedFileNameComponentLength = 64;

        private static readonly XmlReaderSettings PackageXmlReaderSettings = new() {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = MaxMasterXmlPartBytes,
            MaxCharactersFromEntities = 0,
        };

        /// <summary>
        /// Lightweight info about a master available inside a Visio package.
        /// </summary>
        public sealed class MasterInfo {
            internal MasterInfo() { }
            /// <summary>Master identifier from masters.xml.</summary>
            public string Id { get; internal set; } = string.Empty;
            /// <summary>Universal (language-independent) master name.</summary>
            public string NameU { get; internal set; } = string.Empty;
            /// <summary>Localized master name, when present.</summary>
            public string? Name { get; internal set; }
            /// <summary>Relationship Id from masters.xml linking to the master part.</summary>
            public string RelationshipId { get; internal set; } = string.Empty;
            /// <summary>Returns a readable representation for diagnostics.</summary>
            public override string ToString() => $"{Id}:{NameU} ({Name})";
        }

        /// <summary>
        /// Full master payload (MasterContents plus the masters.xml element) for importing.
        /// </summary>
        [PowerForge.Fluent.Fluent]
        public sealed class MasterContent {
            /// <summary>Master identifier.</summary>
            public string Id { get; set; } = string.Empty;
            /// <summary>Universal (language-independent) master name.</summary>
            public string NameU { get; set; } = string.Empty;
            /// <summary>The full XML of the master part (masterNNNN.xml).</summary>
            public XDocument MasterXml { get; set; } = new XDocument();
            /// <summary>The corresponding <c>Master</c> element from masters.xml.</summary>
            public XElement MasterElement { get; set; } = new XElement(XName.Get("Master", V));
            /// <summary>Relationships owned by the master part, including copied media payloads.</summary>
            public IReadOnlyList<MasterRelationshipContent> Relationships => RelationshipList;
            internal List<MasterRelationshipContent> RelationshipList { get; } = new List<MasterRelationshipContent>();
        }

        /// <summary>
        /// A relationship from a master part to another package part or external target.
        /// </summary>
        [PowerForge.Fluent.Fluent]
        public sealed class MasterRelationshipContent {
            /// <summary>Relationship id from the source master part.</summary>
            public string Id { get; set; } = string.Empty;
            /// <summary>Relationship type URI.</summary>
            public string Type { get; set; } = string.Empty;
            /// <summary>Original relationship target.</summary>
            public string Target { get; set; } = string.Empty;
            /// <summary>Whether the relationship points outside the package.</summary>
            public bool IsExternal { get; set; }
            /// <summary>Content type of the internal target part, when known.</summary>
            public string ContentType { get; set; } = string.Empty;
            /// <summary>File extension for the copied internal target part.</summary>
            public string Extension { get; set; } = string.Empty;
            /// <summary>Raw internal target part bytes.</summary>
            public byte[]? Bytes { get; set; }
        }

        /// <summary>
        /// Visual context from a Visio package document part that imported masters may inherit.
        /// </summary>
        [PowerForge.Fluent.Fluent]
        public sealed class PackageVisualContext {
            /// <summary>Raw visio/document.xml from the source package.</summary>
            public XDocument? DocumentXml { get; set; }
            /// <summary>Raw theme XML from the source package, when present.</summary>
            public XDocument? ThemeXml { get; set; }
        }

        /// <summary>
        /// Lists masters available in the provided Visio package.
        /// </summary>
        public static IReadOnlyList<MasterInfo> ListMasters(string vsdxPath) {
            using ZipArchive zip = OpenAssetArchive(vsdxPath);
            var mastersEntry = zip.GetEntry("visio/masters/masters.xml");
            if (mastersEntry == null) return Array.Empty<MasterInfo>();
            EnsureZipEntryWithinLimit(mastersEntry, MaxMasterXmlPartBytes, "masters XML part");
            using var s = mastersEntry.Open();
            XDocument doc = LoadXml(s);
            XNamespace v = V;
            return doc.Root!.Elements(v + "Master").Select(m => new MasterInfo {
                Id = (string?)m.Attribute("ID") ?? string.Empty,
                NameU = (string?)m.Attribute("NameU") ?? string.Empty,
                Name = (string?)m.Attribute("Name"),
                RelationshipId = (string?)m.Element(v + "Rel")?.Attribute(XName.Get("id", REL_ODC)) ?? string.Empty
            }).Where(x => !string.IsNullOrEmpty(x.Id) && !string.IsNullOrEmpty(x.NameU)).ToList();
        }

        /// <summary>
        /// Loads full master contents for selected masters. If <paramref name="filterNames"/> is null, loads all.
        /// </summary>
        public static IReadOnlyList<MasterContent> LoadMasterContents(string vsdxPath, IEnumerable<string>? filterNames = null) {
            HashSet<string>? filter = filterNames != null ? new HashSet<string>(filterNames, StringComparer.OrdinalIgnoreCase) : null;
            using ZipArchive zip = OpenAssetArchive(vsdxPath);
            var mastersEntry = zip.GetEntry("visio/masters/masters.xml");
            if (mastersEntry == null) return Array.Empty<MasterContent>();
            EnsureZipEntryWithinLimit(mastersEntry, MaxMasterXmlPartBytes, "masters XML part");
            using var mStream = mastersEntry.Open();
            XDocument mastersDoc = LoadXml(mStream);
            XNamespace v = V;
            XNamespace r = REL_ODC;
            // map relId->target
            var relsEntry = zip.GetEntry("visio/masters/_rels/masters.xml.rels");
            var relMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (relsEntry != null) {
                EnsureZipEntryWithinLimit(relsEntry, MaxMasterXmlPartBytes, "masters relationship part");
                using var relsStream = relsEntry.Open();
                var relsDoc = LoadXml(relsStream);
                XNamespace pr = REL_PKG;
                foreach (var e in relsDoc.Root!.Elements(pr + "Relationship")) {
                    string id = (string?)e.Attribute("Id") ?? string.Empty;
                    string target = (string?)e.Attribute("Target") ?? string.Empty;
                    if (!string.IsNullOrEmpty(id) && !string.IsNullOrEmpty(target)) relMap[id] = target;
                }
            }
            List<MasterContent> result = new();
            long totalRelationshipBytes = 0;
            int totalRelationships = 0;
            foreach (var m in mastersDoc.Root!.Elements(v + "Master")) {
                string id = (string?)m.Attribute("ID") ?? string.Empty;
                string nameU = (string?)m.Attribute("NameU") ?? string.Empty;
                if (string.IsNullOrEmpty(id) || string.IsNullOrEmpty(nameU)) continue;
                if (filter != null && !filter.Contains(nameU)) continue;
                string relId = (string?)m.Element(v + "Rel")?.Attribute(r + "id") ?? string.Empty;
                if (string.IsNullOrEmpty(relId) || !relMap.TryGetValue(relId, out var targetTmp)) continue;
                string target = targetTmp;
                string partPath = "visio/masters/" + target.Replace("\\", "/");
                var part = zip.GetEntry(partPath);
                if (part == null) continue;
                EnsureZipEntryWithinLimit(part, MaxMasterXmlPartBytes, "master XML part");
                using var pStream = part.Open();
                XDocument masterXml = LoadXml(pStream);
                MasterContent content = new() { Id = id, NameU = nameU, MasterXml = masterXml, MasterElement = new XElement(m) };
                foreach (MasterRelationshipContent relationship in LoadMasterRelationships(zip, partPath, ref totalRelationshipBytes, ref totalRelationships)) {
                    content.RelationshipList.Add(relationship);
                }

                result.Add(content);
            }
            return result;
        }

        /// <summary>
        /// Loads package-level visual context that imported masters can depend on for inherited colors, styles, and theme values.
        /// </summary>
        public static PackageVisualContext LoadVisualContext(string vsdxPath) {
            using ZipArchive zip = OpenAssetArchive(vsdxPath);
            PackageVisualContext context = new();
            ZipArchiveEntry? documentEntry = zip.GetEntry("visio/document.xml");
            if (documentEntry != null) {
                EnsureZipEntryWithinLimit(documentEntry, MaxMasterXmlPartBytes, "document XML part");
                using Stream stream = documentEntry.Open();
                context.DocumentXml = LoadXml(stream);
            }

            ZipArchiveEntry? themeEntry = zip.GetEntry("visio/theme/theme1.xml");
            if (themeEntry != null) {
                EnsureZipEntryWithinLimit(themeEntry, MaxMasterXmlPartBytes, "theme XML part");
                using Stream stream = themeEntry.Open();
                context.ThemeXml = LoadXml(stream);
            }

            return context;
        }

        private static ZipArchive OpenAssetArchive(string vsdxPath) {
            var stream = new FileStream(vsdxPath, FileMode.Open, FileAccess.Read, FileShare.Read);
            try {
                // Stencils and templates pass the same structural package limits as document
                // loads (entry count, sizes, compression ratio, part names) before any part is read.
                OfficePackageSecurityInspector.Validate(stream, OfficePackageSecurityOptions.SecureDefaults);
                return new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: false);
            } catch {
                stream.Dispose();
                throw;
            }
        }

        /// <summary>
        /// Extracts masters from a VSDX file to a folder as standalone XML files (one per master).
        /// </summary>
        public static void ExtractMasters(string vsdxPath, string outputFolder, IEnumerable<string>? filterNames = null) {
            string outputRoot = Path.GetFullPath(outputFolder);
            Directory.CreateDirectory(outputRoot);
            string outputRootPrefix = outputRoot.TrimEnd(
                Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                + Path.DirectorySeparatorChar;
            foreach (var m in LoadMasterContents(vsdxPath, filterNames)) {
                string safeId = CreateSafeFileNameComponent(m.Id, "master");
                string safeName = CreateSafeFileNameComponent(m.NameU, "unnamed");
                string filePath = Path.GetFullPath(Path.Combine(outputRoot,
                    $"{safeId}-{safeName}.xml"));
                if (!filePath.StartsWith(outputRootPrefix,
                        StringComparison.OrdinalIgnoreCase)) {
                    throw new InvalidDataException(
                        "The generated Visio master filename escapes the requested output directory.");
                }
                using var fs = new FileStream(filePath, FileMode.CreateNew,
                    FileAccess.Write, FileShare.None);
                m.MasterXml.Save(fs, SaveOptions.DisableFormatting);
            }
        }

        private static string CreateSafeFileNameComponent(
            string value,
            string fallback) {
            StringBuilder builder = new(MaxExtractedFileNameComponentLength);
            bool modified = string.IsNullOrEmpty(value);
            foreach (char character in value ?? string.Empty) {
                char safeCharacter = char.IsLetterOrDigit(character)
                    || character == '-'
                    || character == '_'
                    ? character
                    : '_';
                if (safeCharacter != character) modified = true;
                if (builder.Length < MaxExtractedFileNameComponentLength) {
                    builder.Append(safeCharacter);
                } else {
                    modified = true;
                }
            }

            string safeValue = builder.Length == 0
                ? fallback
                : builder.ToString();
            if (!modified) return safeValue;

            string suffix = "-" + ComputeStableFileNameSuffix(value ?? string.Empty);
            int prefixLength = Math.Min(safeValue.Length,
                MaxExtractedFileNameComponentLength - suffix.Length);
            return safeValue.Substring(0, prefixLength) + suffix;
        }

        private static string ComputeStableFileNameSuffix(string value) {
            byte[] bytes = Encoding.UTF8.GetBytes(value);
            byte[] digest;
            using (SHA256 sha256 = SHA256.Create()) {
                digest = sha256.ComputeHash(bytes);
            }
            return BitConverter.ToString(digest, 0, 6)
                .Replace("-", string.Empty)
                .ToLowerInvariant();
        }

        private static IEnumerable<MasterRelationshipContent> LoadMasterRelationships(ZipArchive zip, string masterPartPath, ref long totalRelationshipBytes, ref int totalRelationships) {
            string fileName = Path.GetFileName(masterPartPath.Replace('\\', '/'));
            string relsPath = "visio/masters/_rels/" + fileName + ".rels";
            ZipArchiveEntry? relsEntry = zip.GetEntry(relsPath);
            if (relsEntry == null) {
                return Array.Empty<MasterRelationshipContent>();
            }

            EnsureZipEntryWithinLimit(relsEntry, MaxMasterXmlPartBytes, "master relationship XML part");
            using Stream relsStream = relsEntry.Open();
            XDocument relsDoc = LoadXml(relsStream);
            XNamespace pr = REL_PKG;
            List<MasterRelationshipContent> relationships = new();
            foreach (XElement rel in relsDoc.Root?.Elements(pr + "Relationship") ?? Enumerable.Empty<XElement>()) {
                string id = (string?)rel.Attribute("Id") ?? string.Empty;
                string type = (string?)rel.Attribute("Type") ?? string.Empty;
                string target = (string?)rel.Attribute("Target") ?? string.Empty;
                bool external = string.Equals((string?)rel.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                if (string.IsNullOrWhiteSpace(id) || string.IsNullOrWhiteSpace(type) || string.IsNullOrWhiteSpace(target)) {
                    continue;
                }

                totalRelationships++;
                if (totalRelationships > MaxMasterRelationships) {
                    throw new InvalidDataException($"Visio package master relationships exceed {MaxMasterRelationships} entries.");
                }

                MasterRelationshipContent relationship = new() {
                    Id = id,
                    Type = type,
                    Target = target,
                    IsExternal = external
                };

                if (!external) {
                    string masterDirectory = (Path.GetDirectoryName(masterPartPath.Replace('\\', '/')) ?? string.Empty).Replace('\\', '/');
                    string targetPath = ResolveZipPath(masterDirectory, target);
                    ZipArchiveEntry? targetEntry = zip.GetEntry(targetPath);
                    if (targetEntry == null) {
                        continue;
                    }

                    relationship.Bytes = ReadMasterRelationshipBytes(targetEntry, ref totalRelationshipBytes);
                    relationship.Extension = Path.GetExtension(targetPath);
                    relationship.ContentType = ResolveImageContentTypeFromExtension(relationship.Extension);
                }

                relationships.Add(relationship);
            }

            return relationships;
        }

        private static byte[] ReadMasterRelationshipBytes(ZipArchiveEntry entry, ref long totalRelationshipBytes) {
            EnsureZipEntryWithinLimit(entry, MaxMasterRelationshipBytes, "master relationship target");
            if (totalRelationshipBytes > MaxTotalMasterRelationshipBytes - entry.Length) {
                throw new InvalidDataException($"Visio package master relationship targets exceed {MaxTotalMasterRelationshipBytes} total bytes.");
            }

            using Stream source = entry.Open();
            using MemoryStream buffer = entry.Length > 0 && entry.Length <= int.MaxValue
                ? new MemoryStream((int)entry.Length)
                : new MemoryStream();
            CopyToWithLimit(source, buffer, MaxMasterRelationshipBytes, entry.FullName);
            if (totalRelationshipBytes > MaxTotalMasterRelationshipBytes - buffer.Length) {
                throw new InvalidDataException($"Visio package master relationship targets exceed {MaxTotalMasterRelationshipBytes} total bytes.");
            }

            totalRelationshipBytes += buffer.Length;
            return buffer.ToArray();
        }

        private static void EnsureZipEntryWithinLimit(ZipArchiveEntry entry, long maxBytes, string description) {
            if (entry.Length > maxBytes) {
                throw new InvalidDataException($"Visio package {description} '{entry.FullName}' exceeds {maxBytes} bytes.");
            }
        }

        private static XDocument LoadXml(Stream stream) {
            using XmlReader reader = XmlReader.Create(stream, PackageXmlReaderSettings);
            return XDocument.Load(reader, LoadOptions.None);
        }

        private static void CopyToWithLimit(Stream source, Stream destination, long maxBytes, string entryName) {
            byte[] buffer = new byte[81920];
            long copied = 0;
            int read;
            while ((read = source.Read(buffer, 0, buffer.Length)) > 0) {
                copied += read;
                if (copied > maxBytes) {
                    throw new InvalidDataException($"Visio package master relationship target '{entryName}' exceeds {maxBytes} bytes.");
                }

                destination.Write(buffer, 0, read);
            }
        }

        private static string ResolveZipPath(string basePath, string target) {
            string normalizedTarget = target.Replace('\\', '/');
            if (normalizedTarget.StartsWith("/", StringComparison.Ordinal)) {
                return normalizedTarget.TrimStart('/');
            }

            string combined = string.IsNullOrWhiteSpace(basePath) ? normalizedTarget : basePath.TrimEnd('/') + "/" + normalizedTarget;
            Stack<string> parts = new();
            foreach (string part in combined.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries)) {
                if (part == ".") {
                    continue;
                }

                if (part == "..") {
                    if (parts.Count > 0) {
                        parts.Pop();
                    }
                    continue;
                }

                parts.Push(part);
            }

            return string.Join("/", parts.Reverse());
        }

        private static string ResolveImageContentTypeFromExtension(string extension) {
            return OfficeImageInfo.GetContentTypeFromExtension(extension);
        }
    }
}
