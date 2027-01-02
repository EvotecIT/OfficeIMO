using System.Diagnostics.CodeAnalysis;
using OfficeIMO.Legacy;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>A qualified, typed binding from the native field definition.</summary>
internal class CrystalDatabaseField {
    internal CrystalDatabaseField(string name, CrystalSavedFieldType type, int fixedStringWidth = 0,
        bool requiresSavedStringBoundary = false) =>
        (Name, Type, FixedStringWidth, RequiresSavedStringBoundary) = (name, type, fixedStringWidth, requiresSavedStringBoundary);

    internal string Name { get; }
    internal bool MatchesQualifiedName(string name) =>
        Name.Length > 0 && name.Length > Name.Length + 1 && name[name.Length - Name.Length - 1] == '.'
        && name.EndsWith(Name, StringComparison.Ordinal);
    internal CrystalSavedFieldType Type { get; }
    internal int FixedStringWidth { get; }
    internal bool RequiresSavedStringBoundary { get; }
    internal bool IsApplicationPicture { get; init; }
    internal bool IsThumbnail { get; private init; }
    internal bool IsSingleCharacter => FixedStringWidth == 4;
#if NET8_0_OR_GREATER
    [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicFields | DynamicallyAccessedMemberTypes.PublicProperties)]
#endif
    internal Type ClrType => Type switch {
        CrystalSavedFieldType.Picture when IsApplicationPicture => typeof(string),
        CrystalSavedFieldType.Int16 => typeof(short),
        CrystalSavedFieldType.Int32 => typeof(int),
        CrystalSavedFieldType.Number => typeof(double),
        CrystalSavedFieldType.Currency => typeof(decimal),
        CrystalSavedFieldType.String or CrystalSavedFieldType.Memo => typeof(string),
        CrystalSavedFieldType.Date or CrystalSavedFieldType.DateTime => typeof(DateTime),
        _ => throw new NotSupportedException($"Crystal database field type {(int)Type} is unsupported.")
    };

    internal static IReadOnlyList<CrystalDatabaseField> ReadDeclarations(byte[] definition, LegacyImportLimits limits,
        CancellationToken token) {
        int remainingCharacters = limits.MaxTextCharacters;
        return ReadDeclarations(definition, limits, token, ref remainingCharacters);
    }

    internal static IReadOnlyList<CrystalDatabaseField> ReadDeclarations(byte[] definition, LegacyImportLimits limits,
        CancellationToken token, ref int remainingCharacters) {
        var fields = new List<CrystalDatabaseField>();
        var records = new CrystalRecordReader(definition);
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if ((tag, schema) == (CrystalChartRecords.OpeningTag, 0x0700)) {
                CrystalChartRecords.Skip(records, token);
                continue;
            }
            if (tag != 0x0073) continue;
            if (schema != 0x0700) throw new NotSupportedException("The Crystal database field schema is unsupported.");
            fields.Add(ReadDeclaration(record, limits, ref remainingCharacters, out _));
        }
        return fields;
    }

    internal static CrystalDatabaseField ReadDeclaration(CrystalRecordReader record, LegacyImportLimits limits,
        ref int remainingCharacters, out bool complete) {
        var declaration = record.ReadRecord(0x0072, 0x0700);
        var field = declaration.ReadRecord(0x0071, 0x0700);
        string name = field.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        var type = (CrystalSavedFieldType)field.ReadNarrow();
        bool hasStorage = field.Remaining != 0;
        var (width, requiresBoundary) = type == CrystalSavedFieldType.String ? ReadStringStorage(field) : (0, false);
        bool known = !hasStorage || width > 0 || type != CrystalSavedFieldType.String && HasScalarStorage(field);
        // The designer numbers each field. The number is not used by the data or the layout.
        if (record.Remaining == 10) record.Skip(sizeof(int));
        complete = known && declaration.Remaining == 0 && record.Matches(new byte[record.Remaining == 6 ? 6 : 0]);
        return new CrystalDatabaseField(name, type, width, requiresBoundary);
    }

    private static bool HasScalarStorage(CrystalRecordReader field) {
        if (field.Remaining != 11) return false;
        int width = field.ReadUInt16();
        return field.Consume([0, 0, 0, 1, 0, 0, 0]) && field.ReadUInt16() == (width == 255 ? 65534 : width);
    }

    private static (int Width, bool RequiresBoundary) ReadStringStorage(CrystalRecordReader field) {
        if (field.Remaining != 11) return (0, false);
        int characters = field.ReadUInt16();
        if (!field.Consume([0, 0, 0, 1, 0, 0, 0])) return (0, false);
        int bytes = field.ReadUInt16();
        // A fixed UTF-16 slot declares a character capacity including the terminator and its byte width.
        if (bytes == characters * sizeof(char)) return (bytes, false);
        // The capped declaration can describe more text than the 512-byte inline saved slot. Confirm it in the batch.
        return characters == 255 && bytes is 512 or 1002 or 1602 or 10002 ? (512, true) : (0, false);
    }

    internal static IReadOnlyList<CrystalDatabaseField> ReadPushedFields(byte[] definition, LegacyImportLimits limits,
        CancellationToken token, Func<IReadOnlyList<CrystalSubreportInvocation>>? loadRootInvocations = null) {
        var declared = ReadDeclarations(definition, limits, token);
        var names = new string?[declared.Count];
        var records = new CrystalRecordReader(definition);
        int remainingCharacters = limits.MaxTextCharacters;
        bool hasSubreport = false;
        CrystalRecordReader? group = null;
        int? pictureIndex = null;
        bool thumbnail = false;
        while (records.Remaining != 0) {
            token.ThrowIfCancellationRequested();
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            switch (tag) {
                case 0x0029 when schema == 0x0701:
                    ReadBinding(record);
                    break;
                case 0x00e5 when schema == 0x0700:
                    group ??= record;
                    break;
                case 0x00b1 when schema == 0x0700:
                    record.ReadRecord(0x00ae, 0x0700);
                    var picture = record.ReadPictureBinding(limits.MaxTextCharacters, ref remainingCharacters, allowThumbnail: true);
                    Bind(picture.Name, 0, picture.Index);
                    if (pictureIndex.HasValue || declared[picture.Index].Type != CrystalSavedFieldType.Picture) throw FieldBindingUnsupported();
                    pictureIndex = picture.Index;
                    thumbnail = picture.Thumbnail;
                    break;
                case 0x009f:
                    if (schema != 0x0700) throw FieldBindingUnsupported();
                    record.ReadRecord(0x009e, 0x0700);
                    if (!record.TryReadFieldObjectReference(limits.MaxTextCharacters, ref remainingCharacters, out var field, out _)) {
                        throw FieldBindingUnsupported();
                    }
                    Bind(field.Name, field.Pool, field.Index);
                    break;
                case 0x0077 when schema == 0x0700:
                    var formula = record.ReadRecord(0x0076, 0x0700);
                    formula.ReadRecord(0x0071, 0x0700);
                    int count = formula.ReadUInt16();
                    if (count > CrystalReportProgram.MaximumFormulaReferences) throw FieldBindingUnsupported();
                    for (int i = 0; i < count; i++) ReadBinding(formula);
                    break;
                case CrystalSqlExpressionDeclaration.Tag when schema == 0x0700:
                    // The operands may be the only qualified names for these columns.
                    // Compilation verifies the expression, types and ordering separately.
                    record.ReadRecord(0x0071, 0x0700);
                    record.Skip(record.ReadInt32());
                    if (CrystalSqlExpressionDeclaration.ReadDateDependencyHeader(record)) {
                        ReadBinding(record);
                        ReadBinding(record);
                    }
                    break;
                case 0x007f when schema == 0x0700:
                    ReadSummaryBinding(record);
                    break;
                case 0x0080 when schema == 0x0700:
                    ReadSummaryBinding(record);
                    // A change-triggered running total also qualifies the field that triggers evaluation.
                    if (record.ReadUInt16() == 1) ReadBinding(record);
                    break;
                case 0x00a3 when schema == 0x0700:
                    hasSubreport = true;
                    break;
                case CrystalCrossTabRecords.OpeningTag when schema == 0x0700:
                    CrystalCrossTabRecords.ReadBody(records, token);
                    break;
                case CrystalChartRecords.OpeningTag when schema == 0x0700:
                    CrystalChartRecords.Skip(records, token, ReadSummaryBinding);
                    break;
            }
        }
        if (names.Any(name => name is null)) ReadEmbeddedBindings();
        if (hasSubreport && loadRootInvocations is not null) {
            foreach (var invocation in loadRootInvocations()) {
                foreach (var link in invocation.Links) {
                    token.ThrowIfCancellationRequested();
                    if (link.SourceKind == CrystalLinkSourceKind.Field) Bind(link.SourceReference, 0, link.SourceOrdinal);
                }
            }
        }
        if (names.Any(name => name is null) && group is not null
            && declared.Count(field => field.Type == CrystalSavedFieldType.Int32) >= 2) {
            ReadHierarchyBindings(group);
        }
        if (names.Length == 0 || names.Any(name => name is null)
            || names.Distinct(StringComparer.Ordinal).Count() != names.Length) throw FieldBindingUnsupported();
        return declared.Select((field, index) => new CrystalDatabaseField(names[index]!, field.Type,
            field.FixedStringWidth, field.RequiresSavedStringBoundary) {
                IsApplicationPicture = index == pictureIndex, IsThumbnail = thumbnail && index == pictureIndex
            }).ToArray();

        void ReadHierarchyBindings(CrystalRecordReader record) {
            // The parent ID can be used exclusively in the hierarchy. Only inspect the
            // first integer group here. The data compiler verifies all its options.
            record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            if (record.ReadNarrow() != 0) return;
            int key = record.ReadUInt16();
            if ((uint)key >= (uint)declared.Count || declared[key].Type != CrystalSavedFieldType.Int32
                || !record.Consume([0, 0, 0])) return;
            record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            if (!record.Consume([0, 0, 0, 1])) return;
            record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            for (int i = 0; i < 2; i++) {
                record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
                record.Skip(3);
            }
            if (!record.Consume([255, 255, .. new byte[10], 0, 0, 0, 1, 0, 0, 255, 255, 0, 1])) return;
            ReadBinding(record);
            ReadBinding(record);
        }

        void ReadBinding(CrystalRecordReader record) {
            string name = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
            Bind(name, record.ReadNarrow(), record.ReadUInt16());
        }

        void ReadSummaryBinding(CrystalRecordReader record) {
            var summary = record.ReadRecord(0x007e, 0x0700);
            summary.ReadRecord(0x0071, 0x0700);
            summary.Skip(4); // Summary operation fields are validated by CrystalReportProgram.
            ReadBinding(summary);
        }

        void ReadEmbeddedBindings() {
            // Embedded print runs can fill missing names but cannot replace a binding established by another record.
            var established = names.Select(name => name is not null).ToArray();
            var embeddedRecords = new CrystalRecordReader(definition);
            while (embeddedRecords.Remaining != 0) {
                token.ThrowIfCancellationRequested();
                var record = embeddedRecords.ReadRecord(out ushort tag, out ushort? schema);
                if ((tag, schema) == (CrystalChartRecords.OpeningTag, 0x0700)) {
                    CrystalChartRecords.Skip(embeddedRecords, token);
                    continue;
                }
                if (tag != 0x00c4 || schema != 0x0700) continue;

                int candidateBudget = remainingCharacters;
                string name;
                int pool, index;
                try {
                    if (!record.TryReadEmbeddedFieldMetadata(out pool, out index)
                        || pool != 0 || (uint)index >= (uint)declared.Count || established[index]) continue;
                    name = record.ReadName(limits.MaxTextCharacters, ref candidateBudget);
                } catch (Exception exception) when (exception is InvalidDataException or NotSupportedException) {
                    continue;
                }

                Bind(name, pool, index);
                remainingCharacters = candidateBudget;
            }
        }

        void Bind(string name, int pool, int index) {
            if (pool != 0) return;
            if ((uint)index >= (uint)declared.Count || !declared[index].MatchesQualifiedName(name)
                || (names[index] is { } known && known != name)) throw FieldBindingUnsupported();
            names[index] = name;
        }
    }

    private static ReportException FieldBindingUnsupported() => new("CRYSTAL_DATA_UNSUPPORTED", "Contents",
        "Application binding requires one consistent qualified reference for each declared database field.");
}
