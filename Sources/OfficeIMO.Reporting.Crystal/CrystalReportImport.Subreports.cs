using System.Collections.ObjectModel;
using System.Data;
using System.Globalization;
using OfficeIMO.Core.Internal;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

public static partial class CrystalReportImport {
    /// <summary>Compiles an explicitly selected embedded report whose placements have no parent data links.</summary>
    /// <remarks>Any saved data comes from that report's own compound storage, including for on-demand placements.</remarks>
    internal static (ReportDefinition Definition, DataTable? SavedData) LoadIndependentChildReport(Stream source, byte[] formatKey,
        int subdocument, bool useSavedData, int defaultPrintMarginTwips, OfficeLegacyImportLimits? limits = null,
        CancellationToken cancellationToken = default, bool usePortablePrinterFonts = false) {
        if (subdocument <= 0) throw new ArgumentOutOfRangeException(nameof(subdocument));
        return ReadFromCompound(source, limits, "crystal-subreport-definition", cancellationToken, (compound, settings) => {
            int inspectedRecords = 0;
            using Stream contents = OpenRootStream(compound, "Contents");
            byte[] parent = CrystalDefinitionPayload.Read(contents, settings, formatKey, cancellationToken, ref inspectedRecords);
            int decodedBytes = parent.Length;
            byte[]? child = null;
            var invocations = CrystalSubreportReader.ReadChildPlacements(parent, subdocument, id => {
                return child ??= ReadChildDefinition(compound, id, formatKey, settings, ref inspectedRecords, ref decodedBytes, cancellationToken);
            }, settings, cancellationToken);
            string prefix = ChildStreamPrefix(subdocument);
            if (child is null || invocations.Count == 0) {
                throw new ReportException("CRYSTAL_SUBREPORT_MISSING", prefix + "Contents", "The parent report does not invoke this child definition.");
            }
            if (invocations.Any(item => item.Links.Count != 0)) {
                throw new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", prefix + "Contents", "The child definition requires a linked parent invocation.");
            }

            var report = CompileIndependentChild(compound, child, invocations[0], decodedBytes, inspectedRecords,
                formatKey, useSavedData, defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts);
            return (report.Definition, report.SavedData);
        });
    }

    private static CrystalReportCompilation CompileIndependentChild(OfficeCompoundFileReader.ReadSession compound, byte[] data,
        CrystalSubreportInvocation invocation, int decodedBytes, int inspectedRecords, byte[] formatKey, bool useSavedData,
        int defaultPrintMarginTwips, OfficeLegacyImportLimits settings, CancellationToken cancellationToken, bool usePortablePrinterFonts) {
        var (catalog, accountedBytes, _) = ReadSavedCatalog(compound, data, ref inspectedRecords, formatKey, settings, cancellationToken,
            allowUnsupportedLayout: !useSavedData, prefix: ChildStreamPrefix(invocation.Subdocument), bytesAlreadyDecoded: decodedBytes);
        return CompileReport(compound, data, catalog, accountedBytes, inspectedRecords, formatKey, useSavedData,
            defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts, invocation);
    }

    /// <summary>Compiles an embedded child for the typed application rows and parameters supplied by its linked data plan.</summary>
    internal static ReportDefinition LoadLinkedChildReport(Stream source, byte[] formatKey, int subdocument, int defaultPrintMarginTwips,
        OfficeLegacyImportLimits? limits = null, CancellationToken cancellationToken = default, bool usePortablePrinterFonts = false) {
        if (subdocument <= 0) throw new ArgumentOutOfRangeException(nameof(subdocument));
        return ReadFromCompound(source, limits, "crystal-subreport-definition", cancellationToken, (compound, settings) => {
            int inspectedRecords = 0;
            using Stream contents = OpenRootStream(compound, "Contents");
            byte[] parent = CrystalDefinitionPayload.Read(contents, settings, formatKey, cancellationToken, ref inspectedRecords);
            int decodedBytes = parent.Length;
            byte[]? requested = null;
            var linked = CrystalSubreportReader.ReadLinkedData(parent, id => {
                byte[] child = ReadChildDefinition(compound, id, formatKey, settings, ref inspectedRecords, ref decodedBytes, cancellationToken);
                if (id == subdocument) requested = child;
                return child;
            }, settings, cancellationToken, out var invocations);
            var invocation = invocations.FirstOrDefault(item => item.Subdocument == subdocument);
            string childId = ChildStreamPrefix(subdocument).TrimEnd('/');
            if (requested is null || invocation is null) {
                throw new ReportException("CRYSTAL_SUBREPORT_MISSING", childId, "The report does not link to this child definition.");
            }
            var childInput = linked.Children.First(child => child.Definition.Id == childId).Definition.Dataset;
            return CompileReport(compound, requested, catalog: null, decodedBytes, inspectedRecords, formatKey, useSavedData: false,
                defaultPrintMarginTwips, settings, cancellationToken, usePortablePrinterFonts, invocation, childInput).Definition;
        });
    }

    private static string ChildStreamPrefix(int subdocument) => "Subdocument " + subdocument.ToString(CultureInfo.InvariantCulture) + "/";

    private static byte[] ReadChildDefinition(OfficeCompoundFileReader.ReadSession compound, int subdocument, byte[]? formatKey,
        OfficeLegacyImportLimits settings, ref int inspectedRecords, ref int decodedBytes, CancellationToken token) {
        string storagePath = ChildStreamPrefix(subdocument).TrimEnd('/');
        var storages = compound.Entries.Where(entry => entry.IsStorage && !entry.IsFallback
            && string.Equals(entry.Path, storagePath, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        if (storages.Length != 1) {
            throw storages.Length == 0
                ? new ReportException("CRYSTAL_SUBREPORT_MISSING", storagePath, "The referenced subreport storage is missing.")
                : new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", storagePath, "The referenced subreport storage is ambiguous.");
        }

        string path = storages[0].Path + "/Contents";
        var matches = compound.Entries.Where(entry => entry.IsStream && !entry.IsFallback
            && string.Equals(entry.Path, path, StringComparison.OrdinalIgnoreCase)).Take(2).ToArray();
        if (matches.Length != 1) {
            throw matches.Length == 0
                ? new ReportException("CRYSTAL_SUBREPORT_MISSING", path, "The referenced subreport definition is missing.")
                : new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", path, "The referenced subreport definition is ambiguous.");
        }
        using Stream child = compound.OpenStream(matches[0].Path);
        byte[] logical = CrystalDefinitionPayload.Read(child, settings, formatKey, token, ref inspectedRecords,
            remainingBytes: settings.MaxResourceBytes - decodedBytes, location: path);
        decodedBytes += logical.Length;
        return logical;
    }

    private static IReadOnlyDictionary<string, string> BindChildInput(byte[] definition, IReadOnlyList<CrystalDatabaseField> fields,
        ReportDataset childInput, OfficeLegacyImportLimits limits, CancellationToken token) {
        var declarations = CrystalDatabaseField.ReadDeclarations(definition, limits, token);
        if (declarations.Count != fields.Count || declarations.Count != childInput.Fields.Count || childInput.FieldTypes is not { } types) {
            throw new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", childInput.Name, "The child field declarations differ from its linked schema.");
        }

        var bindings = new Dictionary<string, string>(StringComparer.Ordinal);
        for (int i = 0; i < fields.Count; i++) {
            token.ThrowIfCancellationRequested();
            string name = declarations[i].Name;
            var field = fields[i];
            if (!childInput.Fields.TryGetValue(name, out string? column) || !types.TryGetValue(name, out Type? type) || type != field.ClrType
                || !field.Name.EndsWith("." + name, StringComparison.Ordinal)) {
                throw new ReportException("CRYSTAL_SUBREPORT_UNSUPPORTED", name, "The child field does not match its linked input column.");
            }
            bindings.Add(field.Name, column);
        }
        return new ReadOnlyDictionary<string, string>(bindings);
    }
}
