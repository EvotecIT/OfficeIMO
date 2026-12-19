using System.Xml;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Excel {
    /// <summary>Format-neutral workbook named-style metadata.</summary>
    public sealed class ExcelNamedStyleInfo {
        internal ExcelNamedStyleInfo(string name, uint formatId, uint? builtInId, bool hidden) {
            Name = name;
            FormatId = formatId;
            BuiltInId = builtInId;
            Hidden = hidden;
        }
        /// <summary>Style name.</summary>
        public string Name { get; }
        /// <summary>Workbook style-format index.</summary>
        public uint FormatId { get; }
        /// <summary>Built-in Excel style identifier, when applicable.</summary>
        public uint? BuiltInId { get; }
        /// <summary>Whether the style is hidden from the gallery.</summary>
        public bool Hidden { get; }
    }

    public partial class ExcelDocument {
        private DeferredNamedStyleCatalog? _deferredNamedStyles;

        /// <summary>Lists workbook named styles.</summary>
        public IReadOnlyList<ExcelNamedStyleInfo> GetNamedStyles() =>
            Locking.ExecuteRead(EnsureLock(), () => {
                if (_deferredWorkbook is not { } workbook || _deferredPackageBytes is not { } bytes) {
                    Volatile.Write(ref _deferredNamedStyles, null);
                    return ReadNamedStyles(ReadWorkbookStyles(ExcelPartRef.Workbook(this)));
                }
                DeferredNamedStyleCatalog? cached = Volatile.Read(ref _deferredNamedStyles);
                if (cached != null && cached.Matches(bytes)) return cached.Styles;

                using var stream = new MemoryStream(bytes, writable: false);
                using var package = OfficeOpcPackage.Open(stream);
                string? partName = package.GetRelatedPartName(workbook.WorkbookPartName, StylesRelationshipType);
                IReadOnlyList<ExcelNamedStyleInfo> result = Array.Empty<ExcelNamedStyleInfo>();
                if (partName != null && package.PartExists(partName)) {
                    using OfficePooledBytes content = package.ReadPart(partName);
                    OfficeXmlTree tree = OfficeXmlTree.Parse(content.Array, content.Length, package.Namespaces);
                    result = ReadNamedStyles(new OfficeXmlNode(tree, tree.Root));
                }
                Volatile.Write(ref _deferredNamedStyles, new DeferredNamedStyleCatalog(bytes, result));
                return result;
            });

        private static IReadOnlyList<ExcelNamedStyleInfo> ReadNamedStyles(OfficeXmlNode stylesheet) {
            OfficeXmlNode styles = ExcelStylesheet.StyleCollection(stylesheet, "cellStyles");
            if (styles.IsNone) return Array.Empty<ExcelNamedStyleInfo>();
            var result = new List<ExcelNamedStyleInfo>();
            foreach (OfficeXmlNode style in ExcelStylesheet.StyleChildren(styles, "cellStyle")) {
                string? name = style.Attribute("name");
                if (string.IsNullOrWhiteSpace(name)) continue;
                uint formatId = style.Attribute("xfId") is string format ? XmlConvert.ToUInt32(format) : 0U;
                uint? builtInId = style.Attribute("builtinId") is string builtIn ? XmlConvert.ToUInt32(builtIn) : null;
                bool hidden = style.Attribute("hidden") is string flag && XmlConvert.ToBoolean(flag);
                result.Add(new ExcelNamedStyleInfo(name!, formatId, builtInId, hidden));
            }
            return result.AsReadOnly();
        }

        private sealed class DeferredNamedStyleCatalog {
            private readonly WeakReference<byte[]> _package;

            internal DeferredNamedStyleCatalog(byte[] package, IReadOnlyList<ExcelNamedStyleInfo> styles) {
                _package = new WeakReference<byte[]>(package);
                Styles = styles;
            }

            internal IReadOnlyList<ExcelNamedStyleInfo> Styles { get; }

            internal bool Matches(byte[] package) =>
                _package.TryGetTarget(out byte[]? source) && ReferenceEquals(source, package);
        }

        /// <summary>Removes a custom named-style catalog entry without changing already formatted cells.</summary>
        public bool RemoveNamedStyle(string name) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            return Locking.ExecuteWrite(EnsureLock(), () => {
                bool removed = EditWorkbookStyles(styles => styles.RemoveNamedStyle(name.Trim()));
                if (removed) MarkPackageDirty();
                return removed;
            });
        }
    }

    public partial class ExcelSheet {
        /// <summary>Creates or replaces a workbook named style from a cell's current formatting.</summary>
        public ExcelNamedStyleInfo DefineNamedStyle(string name, int sourceRow, int sourceColumn, bool hidden = false) {
            string normalizedName = ExcelStyleDefinition.ValidateNamedStyleName(name);
            if (sourceRow < 1 || sourceRow > ExcelA1.MaxRows) throw new ArgumentOutOfRangeException(nameof(sourceRow));
            if (sourceColumn < 1 || sourceColumn > ExcelA1.MaxColumns) throw new ArgumentOutOfRangeException(nameof(sourceColumn));
            ExcelNamedStyleInfo? result = null;
            WriteLock(() => {
                uint cellStyleIndex = TryGetExistingCell(sourceRow, sourceColumn)?.StyleIndex ?? 0U;
                result = _excelDocument.EditWorkbookStyles(styles => styles.DefineNamedStyle(normalizedName, cellStyleIndex, hidden));
            });
            return result!;
        }

        /// <summary>Applies a workbook named style to a range with cancellation and a hard cell budget.</summary>
        public void ApplyNamedStyle(
            string name,
            string range,
            int maxCells = 1_000_000,
            CancellationToken cancellationToken = default) {
            if (string.IsNullOrWhiteSpace(name)) throw new ArgumentNullException(nameof(name));
            ArgumentOutOfRangeException.ThrowIfLessThan(maxCells, 1);
            var (r1, c1, r2, c2) = ExcelA1.ParseRange(range);
            long cellCount = ((long)r2 - r1 + 1L) * ((long)c2 - c1 + 1L);
            if (cellCount > maxCells) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, nameof(maxCells), maxCells, cellCount, $"Named-style application requires {cellCount} cells, exceeding maxCells ({maxCells}).");
            }
            ApplyTransactionalMutation(_ => {
                cancellationToken.ThrowIfCancellationRequested();
                uint cellFormatId = _excelDocument.EditWorkbookStyles(styles => styles.GetNamedStyleIndex(name.Trim()));
                for (int row = r1; row <= r2; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    for (int column = c1; column <= c2; column++) GetCell(row, column).StyleIndex = cellFormatId;
                }
                ClearHeaderCacheForCellMutation(r1, c1);
                if (c2 != c1) ClearHeaderCacheForCellMutation(r1, c2);
                return checked((int)cellCount);
            }, new ExcelMutationPlanOptions(), cancellationToken);
        }

    }
}
