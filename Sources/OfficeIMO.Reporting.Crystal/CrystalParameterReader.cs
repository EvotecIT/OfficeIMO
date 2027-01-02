using OfficeIMO.Legacy;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads caller-bound report parameters from qualified native declarations.</summary>
internal static class CrystalParameterReader {
    internal static IReadOnlyList<ReportParameter> ReadRootDeclarations(byte[] data, LegacyImportLimits limits, CancellationToken token) {
        int characters = limits.MaxTextCharacters;
        int items = limits.MaxItems;
        var fields = CrystalDatabaseField.ReadDeclarations(data, limits, token, ref characters);
        var records = new CrystalRecordReader(data);
        var parameters = new List<ReportParameter>();
        var names = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int inventoryMajor = 0;
        while (records.Remaining > 0) {
            token.ThrowIfCancellationRequested();
            bool first = records.Position == 0;
            var record = records.ReadRecord(out ushort tag, out ushort? schema);
            if ((tag, schema) == (CrystalChartRecords.OpeningTag, 0x0700)) {
                CrystalChartRecords.Skip(records, token);
                continue;
            }
            if (first && (tag, schema) == (0x0064, 0x0700) && record.Remaining >= 5) {
                int major = record.ReadUInt16();
                if (record.Consume([0, 0, 0])) inventoryMajor = major;
            }
            if (tag != 0x007a) continue;
            Require(schema == 0x0701, "Parameter record schema");
            if (items <= 0) throw OfficeInspectionLimit.Exceeded("crystal-report-parameters", nameof(limits.MaxItems), limits.MaxItems);
            items--;
            parameters.Add(ReadInventoryParameter(record, fields, limits, ref characters, ref items, inventoryMajor, names));
        }
        return new ReportReadOnlyList<ReportParameter>(parameters);
    }

    internal static ReportParameter ReadInventoryParameter(CrystalRecordReader record, IReadOnlyList<CrystalDatabaseField> fields,
        LegacyImportLimits limits, ref int characters, ref int items, int inventoryMajor, HashSet<string> names) {
        var declaration = ReadDeclaration(record, fields, limits, ref characters, ref items,
            allowLinkedProfile: false, childBand: null, isChild: false, allowModernOptional: inventoryMajor == 14,
            lookupByDeclaration: true, inventoryMajor: inventoryMajor);
        Require(names.Add(declaration.Parameter.Name)
            && (declaration.RetainedAlias is null || names.Add(declaration.RetainedAlias)), "Duplicate report parameter or caption");
        return declaration.Parameter;
    }

    internal static (ReportParameter Parameter, CrystalParameterBinding Binding) Read(CrystalRecordReader record,
        IReadOnlyList<CrystalDatabaseField> fields, LegacyImportLimits limits, ref int remainingCharacters, ref int remainingItems,
        IReadOnlyDictionary<int, CrystalSubreportLink>? parameterLinks, ReportBandKind? childBand, bool isChild, bool isVersionFourteen) {
        var declaration = ReadDeclaration(record, fields, limits, ref remainingCharacters, ref remainingItems,
            allowLinkedProfile: parameterLinks is not null, childBand: childBand, isChild: isChild,
            allowModernOptional: isVersionFourteen && !isChild, allowProcedure: isVersionFourteen && !isChild,
            fieldSelection: isVersionFourteen && parameterLinks is { Count: 1 } && parameterLinks.Values.Single().SelectionField.HasValue);
        if (parameterLinks is not null) {
            Require(parameterLinks.TryGetValue(declaration.Identifier, out var link) && link.ParameterName == declaration.Parameter.Name &&
                link.ParameterType is (CrystalSavedFieldType.Number or CrystalSavedFieldType.String) &&
                declaration.Parameter.ValueType == (link.ParameterType == CrystalSavedFieldType.Number ? typeof(double) : typeof(string)),
                "Linked child parameter identity");
            Require(declaration.RetainedAlias is null || link!.MatchesParentAlias(declaration.RetainedAlias), "Linked child parameter alias");
        }
        return (declaration.Parameter, new CrystalParameterBinding(declaration.Identifier, declaration.Parameter.IsCommandParameter == true));
    }

    internal static int ReadIdentifier(CrystalRecordReader record) {
        record.ReadRecord(0x0071, 0x0700);
        return record.ReadUInt16();
    }

    internal static (int Identifier, ReportParameter Parameter, string? RetainedAlias) ReadDeclaration(CrystalRecordReader record,
        IReadOnlyList<CrystalDatabaseField> fields, LegacyImportLimits limits, ref int remainingCharacters,
        ref int remainingItems, bool allowLinkedProfile, ReportBandKind? childBand, bool isChild,
        bool allowModernOptional = false, bool lookupByDeclaration = false, int inventoryMajor = 0, bool allowProcedure = false, bool fieldSelection = false) {
        var metadata = record.ReadRecord(0x0071, 0x0700);
        string name = metadata.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int type = metadata.ReadNarrow();
        // Inspection does not authorize running stored procedures or using their captured inputs.
        bool procedure = (inventoryMajor == 14 || allowProcedure) && type is 6 or 15 && name.Length > 1 && name[0] == '@'
            && name.Skip(1).All(ch => char.IsLetterOrDigit(ch) || ch == '_');
        Require(name.Length != 0 && (name[0] != '@' || procedure), "Non-report parameter");
        bool inventoryScalar = (type == 7 && inventoryMajor is 11 or 14) || (type == 15 && inventoryMajor == 14);
        Require(type switch {
            _ when type == 6 || inventoryScalar || procedure => metadata.Matches([0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            11 => metadata.Matches([0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            8 when !allowLinkedProfile => metadata.Matches([0, 2, 0, 0, 0, 1, 0, 0, 0, 0, 2]),
            9 when !allowLinkedProfile => metadata.Matches([0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]),
            _ => false
        }, "Parameter value type");

        int identifier = record.ReadUInt16();
        // The prompt is display text. Its field, lookup and other binding identifiers
        // still use the narrower name profile and their own identity checks.
        string promptLabel = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters, utf8Text: true);
        Require(record.ReadUInt16() == (fieldSelection ? 1 : 0), "Parameter prompt options");
        string lookup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int lookupPool = record.ReadNarrow();
        int lookupIndex = record.ReadUInt16();
        // Declarations carry the unqualified column name; the lookup carries the table-qualified binding.
        Require(lookupPool == 0 && (lookup.Length == 0 ? lookupIndex == 0xffff
            : lookupIndex < fields.Count && (lookupByDeclaration
                ? lookup.EndsWith("." + fields[lookupIndex].Name, StringComparison.Ordinal)
                : lookup == fields[lookupIndex].Name)), "Parameter lookup reference");
        Require(record.ReadNarrow() == type, "Parameter kind");
        int choiceCount = record.ReadUInt16();
        Require(type == 8 ? choiceCount is 0 or 2 : choiceCount == 0 || type is 6 or 11, "Parameter choices");
        if (choiceCount > remainingItems) {
            throw OfficeInspectionLimit.Exceeded("crystal-report-parameters", nameof(limits.MaxItems), limits.MaxItems);
        }
        remainingItems -= choiceCount;
        var choices = new object[choiceCount];
        var uniqueChoices = new HashSet<object>();
        for (int i = 0; i < choices.Length; i++) {
            object choice = ReadChoice(record, type, limits.MaxTextCharacters, ref remainingCharacters);
            Require(uniqueChoices.Add(choice), "Duplicate parameter choice");
            choices[i] = choice;
        }
        int boundsFlag = record.ReadUInt16();
        bool rootCommand = childBand is null && lookup.Length == 0;
        bool boundedCommand = boundsFlag == 1 && type == 6 && rootCommand && !isChild && choiceCount == 0;
        Require(boundsFlag == 0 || boundedCommand, "Parameter range choice");
        double minimum = -float.MaxValue;
        double maximum = float.MaxValue;
        bool optionalText = false;
        bool optionalNumber = false;
        if (boundedCommand) {
            // These are the maximum and minimum of one discrete prompt value, stored without scaling.
            maximum = record.ReadDouble();
            minimum = record.ReadDouble();
            Require(minimum >= -float.MaxValue && maximum <= float.MaxValue && minimum <= maximum,
                "Numeric parameter bounds");
        } else {
            byte[] boundValues = record.ReadBytes(16);
            optionalText = allowModernOptional && rootCommand && promptLabel.Length == 0 && type == 11 && choiceCount != 0
                && boundValues.All(value => value == 0);
            optionalNumber = allowModernOptional && rootCommand && promptLabel.Length == 0 && type == 6 && choiceCount == 0
                && boundValues.All(value => value == 0);
            Require(optionalNumber || optionalText || boundValues.SequenceEqual(type switch {
                7 when inventoryMajor == 14 => new byte[16],
                6 or 7 => [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
                8 or 9 or 15 => new byte[16],
                _ => [64, 239, 255, 192, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
            }), "Parameter limits");
        }
        Require(record.Consume([0, 0, 0, 1, 0]), "Parameter discrete settings");
        bool optionalDate = allowModernOptional && rootCommand && promptLabel.Length == 0 && type == 9
            && record.PeekByte(0) == 0;
        bool timestamp = type == 15 && !procedure;
        ReadDefaultMarkers(record, optionalDate, timestamp);
        int commandBinding = record.ReadNarrow();
        bool linkedCommand = allowLinkedProfile && (name.EndsWith("@", StringComparison.Ordinal)
            || (childBand == ReportBandKind.Detail && type == 6));
        bool xi = inventoryMajor == 11 && !boundedCommand;
        bool modernScalar = inventoryMajor == 14 && !procedure && type is 7 or 15;
        bool xiMultiple = xi && commandBinding == 0 && record.Remaining >= 16 && record.PeekByte(5) == 1
            && ((type == 6 && rootCommand && choiceCount == 0) || (type == 11 && lookup.Length > 0 && choiceCount != 0));
        bool modernList = inventoryMajor == 14 && !procedure && commandBinding == 0 && rootCommand
            && promptLabel.Length == 0 && type == 6 && choiceCount == 0 && !boundedCommand && !optionalNumber
            && record.Remaining >= 16 && record.PeekByte(5) == 1;
        bool isOptional = optionalText || optionalDate || optionalNumber || modernList;
        // A prompt can accept ranges, or ranges beside single values. Only inspection reads these settings.
        bool modernRange = inventoryMajor == 14 && optionalNumber && commandBinding == 0 && record.Remaining >= 16 && record.PeekByte(9) == 1;
        bool rangeList = modernRange && record.PeekByte(5) == 1;
        bool suggestions = inventoryMajor is 11 or 12 && type == 6 && commandBinding == 0 && rootCommand && promptLabel.Length > 0
            && choiceCount > 0 && record.Remaining >= 16 && record.PeekByte(3) == 0;
        bool xiTextRange = xi && rootCommand && !isChild && !allowLinkedProfile && type == 11 && commandBinding == 0
            && choiceCount == 0 && promptLabel.Length > 0 && record.Remaining >= 16 && record.PeekByte(9) == 1;
        bool qualifiedSettings;
        if (fieldSelection) {
            qualifiedSettings = isChild && childBand == ReportBandKind.Detail && type == 6 && commandBinding == 0
                && lookup.Length == 0 && choiceCount == 0 && promptLabel.Length > 0
                && record.Consume([0, 1, 0, 0, 0, 0, 0, 1, .. new byte[7], 1]);
        } else if (procedure) {
            qualifiedSettings = commandBinding == 2 && rootCommand && promptLabel.Length == 0 && !boundedCommand
                && !isOptional && choiceCount == 0 && record.Consume([0, 1, 0, 0, 0, 0, 0, 1, .. new byte[8]]);
        } else if (modernScalar) {
            qualifiedSettings = commandBinding == 0 && rootCommand && promptLabel.Length == 0
                && record.Consume([.. new byte[7], 1, .. new byte[7], 1]);
        } else if (modernRange) {
            qualifiedSettings = record.Consume([0, 0, 0, 0, 0, rangeList ? (byte)1 : (byte)0, 0, rangeList ? (byte)1 : (byte)0, 0, 1,
                0, 0, 0, 0, 0, 1]);
        } else if (modernList) {
            qualifiedSettings = record.Consume([0, 1, 0, 0, 0, 1, 0, 1, .. new byte[7], 1]);
        } else if (xiTextRange) {
            qualifiedSettings = record.Consume([.. new byte[9], 1, .. new byte[6]]);
        } else if (xiMultiple) {
            qualifiedSettings = record.Consume([0, 0, 0, type == 11 ? (byte)1 : (byte)0, 0, 1, 0, 1, .. new byte[8]]);
        } else if (isOptional) {
            qualifiedSettings = commandBinding == 0 && record.Consume(optionalText
                ? [0, 0, 0, 0, 0, 1, 0, 1, .. new byte[7], 1]
                : optionalNumber
                    ? [.. new byte[7], 1, .. new byte[7], 1]
                    : [.. new byte[9], 1, .. new byte[5], 1]);
        } else {
            qualifiedSettings = (commandBinding == 0 || (commandBinding == 2 && (rootCommand || linkedCommand)))
                && record.Consume([0, 0, 0, choiceCount == 0 || suggestions ? (byte)0 : (byte)1, 0, 0, 0, 1, .. new byte[8]]);
        }
        Require(qualifiedSettings, $"Parameter value settings for '{name}'");

        string storedName = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        // Linked children may retain the authored string prompt alias after the canonical target is renamed.
        // The native parameter identifier and canonical name own the data binding.
        bool retainedPromptAlias = childBand == ReportBandKind.Detail && type == 11 && lookup.Length == 0 && commandBinding == 0
            && storedName.Length != 0 && storedName.All(ch => char.IsLetterOrDigit(ch) || ch == '_');
        // A report-footer child's numeric prompt can retain the parent's name. Check it against the actual link.
        bool retainedFooterAlias = childBand == ReportBandKind.ReportFooter && type == 6 && commandBinding == 0
            && lookup.Length == 0 && choiceCount != 0 && storedName.Length != 0
            && !string.Equals(storedName, name, StringComparison.OrdinalIgnoreCase);
        bool choicePromptAlias = !allowLinkedProfile && type == 11 && lookup.Length == 0 && commandBinding == 0
            && choices.Length > 0 && storedName.Length != 0 && storedName == promptLabel;
        // The stored prompt label is not a second parameter. Preserve the canonical name
        // and identifier and allow only the observed command casing or a qualified choice name.
        bool commandLabel = !isChild && rootCommand && commandBinding == 2 && type == 6 && choices.Length == 0
            && name.EndsWith("@", StringComparison.Ordinal) && storedName == promptLabel
            && name.Equals(storedName, StringComparison.OrdinalIgnoreCase);
        bool qualifiedChoice = !isChild && rootCommand && commandBinding == 0 && type == 6 && choices.Length > 0
            && IsQualifiedChoiceName(name, storedName);
        // The text command choice profile can display the descriptions in place of the underlying values.
        byte[] nameOptions = record.ReadBytes(8);
        // Some v12 scalar captions separate two words in the canonical identifier.
        // Reserve both spellings during inventory, but never treat a caption as a binding.
        int space = storedName.IndexOf(' ');
        bool spacedCaption = inventoryMajor == 12 && !isChild && !allowLinkedProfile && rootCommand
            && type is 6 or 11 && commandBinding == 0 && choiceCount == 0 && !boundedCommand && !isOptional
            && promptLabel.Length > 0 && storedName.Length == name.Length + 1 && space > 0 && space < name.Length
            && char.IsUpper(name[space]) && name.All(char.IsLetter) && storedName.Remove(space, 1) == name;
        // A compact XI range can retain a caption with one letter missing. Require
        // corroboration from the prompt and reserve the caption against other declarations.
        bool rangeCaption = xiTextRange && IsRangeCaption(name, storedName, promptLabel);
        bool descriptionFlag = nameOptions.SequenceEqual(new byte[] { 0, 0, 0, 0, 1, 0, 0, 0 });
        bool xiDescription = xi && rootCommand && commandBinding == 0 && type is 6 or 11 && choices.Length > 0 && descriptionFlag;
        bool xiNumberList = xiMultiple && type == 6 && nameOptions.SequenceEqual(new byte[] { 0, 0, 0, 0, 0, 1, 0, 0 });
        bool rangeOptions = rangeList && nameOptions.SequenceEqual(new byte[] { 0, 1, 0, 0, 0, 0, 0, 0 });
        bool displaysDescriptions = rootCommand && commandBinding == 2 && type == 11 && choices.Length > 0 && descriptionFlag;
        bool scalarText = allowModernOptional && rootCommand && commandBinding == 0 && type == 11 && choices.Length == 0
            && storedName == name && nameOptions.SequenceEqual(new byte[] { 0, 0, 0, 0, 0, 1, 0, 0 });
        Require((string.Equals(storedName, name, allowLinkedProfile ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal)
                || retainedPromptAlias || retainedFooterAlias || choicePromptAlias || commandLabel || qualifiedChoice || spacedCaption || rangeCaption)
            && (displaysDescriptions || rangeOptions || scalarText || xiDescription || xiNumberList || nameOptions.All(value => value == 0))
            && (!suggestions || (storedName == name && nameOptions.All(value => value == 0)))
            && (!(procedure || modernScalar || modernList) || storedName == name), "Parameter identity");
        var labeledChoices = new ReportParameterChoice[choices.Length];
        for (int i = 0; i < choices.Length; i++) {
            labeledChoices[i] = new ReportParameterChoice(choices[i], record.ReadName(limits.MaxTextCharacters, ref remainingCharacters));
        }
        Require(record.ReadNarrow() == 0 && record.ReadName(limits.MaxTextCharacters, ref remainingCharacters) == lookup,
            "Parameter lookup identity");
        string promptGroup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        bool compactNumeric = !spacedCaption && !isOptional && rootCommand && !isChild && type == 6 && commandBinding == 0 && choiceCount == 0 && record.Remaining == 2;
        bool compactXi = xi && record.Remaining == 2 && storedName == name && (xiNumberList || xiDescription || suggestions ||
            (type == 11 && choices.Length > 0 && commandBinding == 0) ||
            (rootCommand && choices.Length == 0 && (type is 7 or 9 && commandBinding == 0 || type == 6 && commandBinding == 2)));
        if (xiTextRange) {
            Require(record.Remaining == 2, "Compact range settings");
            compactXi = true;
        }
        if (xiDescription || xiMultiple || xi && (suggestions || type == 7)) {
            Require(compactXi && (!xiMultiple || type != 6 || xiNumberList), "Compact prompt settings");
        }
        const string prefix = "crobj://";
        Require(promptGroup.StartsWith(prefix, StringComparison.Ordinal)
            && Guid.TryParseExact(promptGroup.Substring(prefix.Length), "B", out _)
            && (boundedCommand || compactNumeric || compactXi ? record.Matches([0, 0]) : record.Matches([0, 0, 0, isOptional ? (byte)1 : (byte)0])),
            "Parameter prompt group or optional behavior");
        var source = new ReportParameter.Source(promptLabel, lookup.Length == 0 ? null : (lookup, lookupIndex), commandBinding == 2);
        return (identifier, type switch {
            6 => new ReportParameter(name, typeof(double), isOptional: optionalNumber || modernList, minimum: minimum, maximum: maximum,
                choices: labeledChoices, allowsMultipleValues: xiMultiple || modernList || rangeList, allowsRange: modernRange, allowsCustomValues: suggestions) { Declaration = source },
            7 => new ReportParameter(name, typeof(decimal)) { Declaration = source },
            8 => new ReportParameter(name, typeof(bool), choices: labeledChoices) { Declaration = source },
            9 => new ReportParameter(name, typeof(DateTime), isOptional: optionalDate, allowsRange: optionalDate) {
                Declaration = source, IsDateOnly = optionalDate || compactXi
            },
            15 => new ReportParameter(name, typeof(DateTime)) { Declaration = source },
            _ => new ReportParameter(name, typeof(string), maxLength: 65534, choices: labeledChoices, isOptional: optionalText,
                allowsMultipleValues: optionalText || xiMultiple, allowsRange: xiTextRange, allowsCustomValues: optionalText) { Declaration = source }
        }, retainedFooterAlias || spacedCaption || rangeCaption ? storedName : null);
    }

    private static bool IsRangeCaption(string name, string caption, string prompt) {
        if (caption.Length == 0 || name.Length != caption.Length + 1
            || !name.All(ch => char.IsLetter(ch) || ch == ' ') || prompt.IndexOf(caption, StringComparison.Ordinal) < 0) return false;
        int offset = 0;
        while (offset < caption.Length && caption[offset] == name[offset]) offset++;
        return char.IsLetter(name[offset]) && name.Remove(offset, 1) == caption;
    }

    private static void ReadDefaultMarkers(CrystalRecordReader record, bool optionalDate, bool timestamp) {
        // These are empty slots. The calendar date and timestamp profiles put
        // the two zero-date markers on opposite sides of the unused words.
        const int zeroDate = 0x24d9aa;
        if (optionalDate) {
            Require(record.ReadInt32() == zeroDate && record.ReadInt32() == zeroDate, "Parameter range or default");
        }
        int emptyWords = timestamp ? 8 : optionalDate ? 12 : 16;
        for (int i = 0; i < emptyWords; i++) Require(record.ReadUInt16() == 0xffff, "Parameter range or default");
        if (timestamp) {
            for (int i = 0; i < 2; i++) {
                Require(record.ReadSignedInt32() == zeroDate && record.ReadSignedInt32() == 0, "Timestamp range or default");
            }
        }
    }

    private static bool IsQualifiedChoiceName(string name, string storedName) {
        // Some numeric choices keep the unqualified column token with different casing.
        if (name.StartsWith("$[", StringComparison.Ordinal) && name.EndsWith("]", StringComparison.Ordinal) && name.Length > 4) {
            var tokens = name.Substring(2, name.Length - 3).Split('_');
            if (tokens.Length == 2 && tokens[1].Equals(storedName, StringComparison.OrdinalIgnoreCase) && tokens.All(part => part.Length > 0 && part.All(char.IsLetterOrDigit))) return true;
        }
        // A numeric choice can retain $[Table_Field] after the canonical name gains a suffix.
        if (storedName.Length < 4 || !storedName.StartsWith("$[", StringComparison.Ordinal)
            || !storedName.EndsWith("]", StringComparison.Ordinal) || !name.EndsWith("]", StringComparison.Ordinal)
            || !name.StartsWith(storedName.Substring(0, storedName.Length - 1) + "_", StringComparison.Ordinal)) return false;
        string[] parts = name.Substring(2, name.Length - 3).Split('_');
        return parts.Length == 4 && storedName == "$[" + parts[0] + "_" + parts[1] + "]"
            && parts.All(part => part.Length > 0 && part.All(char.IsLetterOrDigit));
    }

    private static object ReadChoice(CrystalRecordReader record, int type, int characterLimit, ref int remainingCharacters) {
        int size = record.ReadInt32();
        if (type == 11) {
            Require(size is >= 1 and <= 65535, "Text parameter choice size");
            string value = record.ReadName(characterLimit, ref remainingCharacters);
            Require(value.Length + 1 == size, "Text parameter choice length");
            return value;
        }

        if (type == 8) {
            int flag = size == 2 ? record.ReadUInt16() : -1;
            Require(flag is 0 or 1, "Yes or no parameter choice");
            return flag == 1;
        }

        Require(size == 8, "Numeric parameter choice size");
        // Like a saved Number column, the static choice payload stores hundredths.
        double choice = record.ReadNumberInHundredths();
        Require(choice is >= -float.MaxValue and <= float.MaxValue, "Numeric parameter choice");
        return choice;
    }

    internal static void ReadPromptDirectory(CrystalRecordReader record, long? promptStreamLength, bool isVersionEleven,
        bool allowSharedText = false) {
        if (promptStreamLength is null or 0) {
            // Crystal XI can omit the two text directory fields when there are no prompts.
            int emptyDirectoryBytes = isVersionEleven && promptStreamLength is null && record.Remaining == 24 ? 24 : 32;
            Require(record.Matches(new byte[emptyDirectoryBytes]), "Unexpected prompt metadata");
            return;
        }

        int start = record.ReadInt32();
        int headerLength = record.ReadInt32();
        int valuesStart = record.ReadInt32();
        int valuesLength = record.ReadInt32();
        int choicesStart = record.ReadInt32();
        int choicesLength = record.ReadInt32();
        // The optional choice directory must immediately follow the values. Its
        // presence does not supply a default or authorize replaying parameterized data.
        long valuesEnd = (long)valuesStart + valuesLength;
        Require(start == 0 && headerLength > 0 && valuesStart == headerLength && valuesLength > 0
            && (choicesLength == 0 ? choicesStart == 0 : choicesLength > 0 && choicesStart == valuesEnd),
            "Prompt manager directory");
        long choicesEnd = valuesEnd + choicesLength;
        // The six-word XI directory ends after the choices span.
        if (isVersionEleven && record.Remaining == 0) {
            Require(choicesEnd == promptStreamLength,
                "Compact XI prompt manager directory");
            return;
        }
        int textStart = record.ReadInt32();
        int textLength = record.ReadInt32();
        // A v14 root can point the text directory back to the entire values span.
        // Partial aliases, gaps and bytes after the choices are not part of this layout.
        bool sharedText = allowSharedText && !isVersionEleven && choicesLength > 0 && choicesEnd == promptStreamLength
            && textStart == valuesStart && textLength == valuesLength;
        Require(record.Remaining == 0 && (sharedText ||
            (textStart == choicesEnd && (long)textStart + textLength == promptStreamLength)), "Prompt manager directory");
    }

    private static void Require(bool accepted, string option) {
        if (!accepted) throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents",
            option + " is outside the supported scalar parameter profile.");
    }
}
