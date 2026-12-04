namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads caller-bound scalar report parameters from the recognized native declaration shape.</summary>
internal static class CrystalParameterReader {
    internal static (ReportParameter Parameter, CrystalParameterBinding Binding) Read(CrystalRecordReader record,
        IReadOnlyList<CrystalDatabaseField> fields, OfficeLegacyImportLimits limits, ref int remainingCharacters, ref int remainingItems) {
        var declaration = ReadDeclaration(record, fields, limits, ref remainingCharacters, ref remainingItems,
            out bool usesCommandBinding, allowLinkedProfile: false);
        return (declaration.Parameter, new CrystalParameterBinding(declaration.Identifier, usesCommandBinding));
    }

    internal static (int Identifier, ReportParameter Parameter) ReadDeclaration(CrystalRecordReader record,
        IReadOnlyList<CrystalDatabaseField> fields, OfficeLegacyImportLimits limits, ref int remainingCharacters,
        ref int remainingItems, out bool usesCommandBinding, bool allowLinkedProfile, bool detailChild = false) {
        var metadata = record.ReadRecord(0x0071, 0x0700);
        string name = metadata.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int type = metadata.ReadNarrow();
        bool isDate = type == (int)CrystalSavedFieldType.Date;
        Require(name.Length != 0 && name[0] != '@', "Non-report parameter");
        Require(type switch {
            6 => metadata.Matches([0, 8, 0, 0, 0, 1, 0, 0, 0, 0, 8]),
            11 => metadata.Matches([0, 255, 0, 0, 0, 1, 0, 0, 1, 255, 254]),
            9 when !allowLinkedProfile => metadata.Matches([0, 4, 0, 0, 0, 1, 0, 0, 0, 0, 4]),
            _ => false
        }, "Parameter value type");

        int identifier = record.ReadUInt16();
        record.ReadName(limits.MaxTextCharacters, ref remainingCharacters); // Prompt label.
        Require(record.ReadUInt16() == 0, "Parameter prompt options");
        string lookup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        int lookupPool = record.ReadNarrow();
        int lookupIndex = record.ReadUInt16();
        Require(lookupPool == 0 && (lookup.Length == 0 ? lookupIndex == 0xffff
            : lookupIndex < fields.Count && lookup == fields[lookupIndex].Name), "Parameter lookup reference");
        Require(record.ReadNarrow() == type, "Parameter kind");
        int choiceCount = record.ReadUInt16();
        Require(choiceCount == 0 || type == 6, "Parameter choices");
        if (choiceCount > remainingItems) {
            throw new OfficeInspectionResourceLimitException("crystal-report-parameters", nameof(limits.MaxItems), limits.MaxItems);
        }
        remainingItems -= choiceCount;
        var choices = new double[choiceCount];
        var uniqueChoices = new HashSet<double>();
        for (int i = 0; i < choices.Length; i++) {
            Require(record.ReadInt32() == 8, "Numeric parameter choice size");
            // Like a saved Number column, the static choice payload stores hundredths.
            double choice = record.ReadNumberInHundredths();
            Require(choice is >= -float.MaxValue and <= float.MaxValue && uniqueChoices.Add(choice), "Numeric parameter choice");
            choices[i] = choice;
        }
        Require(record.ReadUInt16() == 0, "Parameter range choice");

        Require(record.Consume(type switch {
            6 => [71, 239, 255, 255, 224, 0, 0, 0, 199, 239, 255, 255, 224, 0, 0, 0],
            9 => new byte[16],
            _ => [64, 239, 255, 192, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]
        }), "Parameter limits");
        Require(record.Consume([0, 0, 0, 1, 0]), "Parameter discrete settings");
        for (int i = 0; i < 16; i++) Require(record.ReadUInt16() == 0xffff, "Parameter range or default");
        int commandBinding = record.ReadNarrow();
        bool rootCommand = lookup.Length == 0 && (isDate || (type == 6 && name.EndsWith("@", StringComparison.Ordinal)));
        bool linkedCommand = allowLinkedProfile && (name.EndsWith("@", StringComparison.Ordinal) || (detailChild && type == 6));
        Require((commandBinding == 0 || (commandBinding == 2 && (rootCommand || linkedCommand)))
            && record.Consume([0, 0, 0])
            && record.ReadNarrow() == (choiceCount == 0 ? 0 : 1)
            && record.Consume([0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 0, 0]), "Parameter scalar settings");

        string storedName = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        // Linked children may retain the authored string prompt alias after the canonical target is renamed.
        // The native parameter identifier and canonical name own the data binding.
        bool retainedPromptAlias = detailChild && type == 11 && lookup.Length == 0 && commandBinding == 0
            && storedName.Length != 0 && storedName.All(ch => char.IsLetterOrDigit(ch) || ch == '_');
        Require((string.Equals(storedName, name, allowLinkedProfile ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal)
                || retainedPromptAlias)
            && record.Consume([0, 0, 0, 0, 0, 0, 0, 0]), "Parameter identity");
        var labeledChoices = new ReportParameterChoice[choices.Length];
        for (int i = 0; i < choices.Length; i++) {
            labeledChoices[i] = new ReportParameterChoice(choices[i], record.ReadName(limits.MaxTextCharacters, ref remainingCharacters));
        }
        Require(record.ReadNarrow() == 0 && record.ReadName(limits.MaxTextCharacters, ref remainingCharacters) == lookup,
            "Parameter lookup identity");
        string promptGroup = record.ReadName(limits.MaxTextCharacters, ref remainingCharacters);
        const string prefix = "crobj://";
        Require(promptGroup.StartsWith(prefix, StringComparison.Ordinal)
            && Guid.TryParseExact(promptGroup.Substring(prefix.Length), "B", out _)
            && record.Matches([0, 0, 0, 0]), "Parameter prompt group or optional behavior");
        usesCommandBinding = commandBinding == 2;
        return (identifier, type switch {
            6 => new ReportParameter(name, typeof(double), minimum: -float.MaxValue, maximum: float.MaxValue, choices: labeledChoices),
            9 => new ReportParameter(name, typeof(DateTime)),
            _ => new ReportParameter(name, typeof(string), maxLength: 65534)
        });
    }

    internal static void ReadPromptDirectory(CrystalRecordReader record, long promptStreamLength) {
        if (promptStreamLength == 0) {
            Require(record.Matches(new byte[32]), "Unexpected prompt metadata");
            return;
        }

        int start = record.ReadInt32();
        int headerLength = record.ReadInt32();
        int valuesStart = record.ReadInt32();
        int valuesLength = record.ReadInt32();
        int choicesStart = record.ReadInt32();
        int choicesLength = record.ReadInt32();
        int textStart = record.ReadInt32();
        int textLength = record.ReadInt32();
        Require(start == 0 && headerLength > 0 && valuesStart == headerLength && valuesLength > 0
            && choicesStart == 0 && choicesLength == 0
            && textStart == (long)valuesStart + valuesLength && (long)textStart + textLength == promptStreamLength
            && record.Remaining == 0, "Prompt manager directory");
    }

    private static void Require(bool accepted, string option) {
        if (!accepted) throw new ReportException("CRYSTAL_DATA_UNSUPPORTED", "Contents",
            option + " is outside the supported scalar parameter profile.");
    }
}
