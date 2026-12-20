using System.Runtime.CompilerServices;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    internal sealed class ExcelChartAxisIdGenerator {
        private static readonly ConditionalWeakTable<object, ExcelChartAxisIdGenerator> ByWorkbook = new();
        private readonly HashSet<uint> _imported = new();
        private long _next = 48650112L;

        // Imported axis ids can span UInt32, but the Office chart validator expects new ids
        // in the positive signed range. Skip occupied ids without seeding other workbooks.
        internal static ExcelChartAxisIdGenerator For(ExcelPartRef part) {
            ExcelPartRef workbook = part.PackageWorkbook;
            if (workbook.IsNone || workbook.Identity is not { } key)
                throw new InvalidOperationException("Chart axes require a workbook.");
            return ByWorkbook.GetValue(key, _ => new ExcelChartAxisIdGenerator(workbook));
        }

        // A package import can introduce axis ids after the first allocation.
        internal static void Invalidate(ExcelPartRef workbook) {
            if (workbook.Identity is { } key) ByWorkbook.Remove(key);
        }

        /// <summary>
        /// Reads every relationship part of a workbook with worksheet charts, without parsing any chart, so a malformed
        /// relationship part fails the load itself, as loading a chart root would.
        /// </summary>
        internal static void ReadChartRelationships(ExcelPartRef workbook) {
            if (workbook.IsNone || !HasWorksheetCharts(workbook)) return;
            ExcelPackage package = workbook.Package!;
            foreach (string? source in package.RelationshipSources()) _ = package.Relationships(source);
        }

        /// <summary>Whether any worksheet of the workbook has a chart in its drawing.</summary>
        internal static bool HasWorksheetCharts(ExcelPartRef workbook) {
            foreach (ExcelPartRef worksheetPart in workbook.PartsOfKind(ExcelPartKind.Worksheet)) {
                if (worksheetPart.Drawings.FirstPartOfKind(ExcelPartKind.Chart).Exists) return true;
            }
            return false;
        }

        private ExcelChartAxisIdGenerator(ExcelPartRef workbook) {
            foreach (ExcelPartRef sheet in workbook.PartsOfKind(ExcelPartKind.Worksheet)
                .Concat(workbook.PartsOfKind(ExcelPartKind.Chartsheet))) {
                ExcelPartRef drawings = sheet.Drawings;
                if (drawings.IsNone) {
                    continue;
                }

                foreach (ExcelPartRef chartPart in drawings.PartsOfKind(ExcelPartKind.Chart)) {
                    OfficeXmlNode chart = chartPart.Root.Child(C, "chart");
                    if (chart.IsNone) {
                        continue;
                    }

                    foreach (OfficeXmlNode axisId in chart.DescendantsOutsideExtensions(C, "axId")) {
                        if (axisId.UInt32Val() is uint value) _imported.Add(value);
                    }
                }
            }
        }

        internal uint GetNextId() {
            while (true) {
                long next = Interlocked.Increment(ref _next);
                if (next > int.MaxValue) throw new InvalidOperationException("No chart axis ids remain in this workbook.");
                if (!_imported.Contains((uint)next)) return (uint)next;
            }
        }
    }
}
