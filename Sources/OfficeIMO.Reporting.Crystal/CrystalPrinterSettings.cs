namespace OfficeIMO.Reporting.Crystal;

/// <summary>Reads the active DEVMODE fields stored by the compact Crystal printer record.</summary>
internal readonly record struct CrystalPrinterSettings(int Orientation, int PaperSize, string FormName,
    bool HasCompatibleDeviceOptions, bool UsesDeviceFonts) {
    private const int OrientationField = 0x0001;
    private const int PaperSizeField = 0x0002;
    private const int PaperLengthField = 0x0004;
    private const int PaperWidthField = 0x0008;
    private const int ScaleField = 0x0010;
    private const int CopiesField = 0x0100;
    private const int SourceField = 0x0200;
    private const int QualityField = 0x0400;
    private const int ColorField = 0x0800;
    private const int DuplexField = 0x1000;
    private const int YResolutionField = 0x2000;
    private const int TrueTypeField = 0x4000;
    private const int CollateField = 0x8000;
    private const int FormNameField = 0x10000;
    private const int DefaultFormFields = OrientationField | PaperSizeField | SourceField | DuplexField | FormNameField;
    private const string DefaultFormName = "crPaperSizeDefault";
    private const string NamedA4Form = "A4 (210x297mm)";
    private const int SubstituteDeviceFonts = 3;
    private const int ShortFields = 0xff1f;
    private const int Letter = 1;
    private const int A4 = 9;
    private const int A4Small = 10;
    private const ushort Schema = 0x0700;

    internal const int RoundingToleranceTwips = 8;
    internal int RightMarginOverlapTwips => FormName == DefaultFormName ? RoundingToleranceTwips : 0;

    internal static bool MatchesDefaultFormSetup(CrystalRecordReader setup, bool weekly = false) =>
        setup.Matches(weekly && setup.Remaining == WeeklyPageSetupTail.Length && setup.PeekByte(23) == 5 ? WeeklyPageSetupTail : DefaultFormPageSetupTail);

    internal bool IsPhysicalLandscapeA4(int width, int height) =>
        Orientation == 2 && PaperSize == A4 && FormName == DefaultFormName && MatchesPaperRectangle(height, width);

    internal static bool MatchesNestedLandscapeSetup(CrystalRecordReader setup) =>
        setup.Matches(NestedLandscapePageSetupTail);

    internal static bool MatchesPortraitA4(int width, int height) =>
        MatchesRectangle(width, height, 11906, 16838);

    internal static CrystalPrinterSettings? Read(CrystalRecordReader opening, CrystalRecordReader records,
        Action<bool, string> require, Func<CrystalRecordReader, string> readName, bool namedPrinter = false) {
        int count = opening.ReadUInt16();
        // Older Windows reports store the driver, device and port before the same settings record.
        // These are inert descriptors. Never open a printer or resolve a network device.
        if (namedPrinter) {
            require(count == 1 && readName(opening) == "winspool" && readName(opening).Length > 0
                && readName(opening).Length > 0, "Named printer descriptor");
        }
        require(count <= 1 && opening.Remaining == 0, "Printer settings count");
        if (count == 0) {
            if (records.ReadRecord(0x0006, Schema).Remaining != 0)
                throw new InvalidDataException("The empty printer settings end record contains unexpected data.");
            return null;
        }
        var settings = records.ReadRecord(0x0007, Schema);
        int fields = settings.ReadSignedInt32();
        require(fields != 0 && (fields & ~(ShortFields | FormNameField)) == 0, "Printer settings fields");
        int orientation = 0;
        int paperSize = 0;
        int source = 0;
        bool defaultDuplex = false;
        bool compatible = true;
        bool usesDeviceFonts = false;
        for (int field = 1; field < FormNameField; field <<= 1) {
            if ((fields & field) == 0) continue;
            int value = unchecked((short)settings.ReadUInt16());
            if (field == OrientationField) {
                require(value is 1 or 2, "Printer orientation");
                orientation = value;
            } else if (field == PaperSizeField) {
                paperSize = value;
            } else if (field == DuplexField && value == 0) {
                defaultDuplex = true;
            } else {
                compatible &= IsCompatibleDeviceOption(field, value);
                usesDeviceFonts |= field == TrueTypeField && value == SubstituteDeviceFonts;
                if (field == SourceField) source = value;
            }
        }

        string form = string.Empty;
        if ((fields & FormNameField) != 0) {
            // Four length bytes and a 32-byte form name, including its terminator.
            require(settings.Remaining is >= 5 and <= 36, "Printer form name");
            form = readName(settings);
        }
        if (defaultDuplex || form == DefaultFormName) {
            compatible &= defaultDuplex && form == DefaultFormName && fields == DefaultFormFields && source == 15;
        }
        require(settings.Remaining == 0 && records.ReadRecord(namedPrinter ? (ushort)0x0004 : (ushort)0x0006, Schema).Remaining == 0, "Printer settings boundary");
        return new CrystalPrinterSettings(orientation, paperSize, form, compatible, usesDeviceFonts);
    }

    // The compact A4 setup can carry a non-default value in the four-byte field
    // after the 0165 marker. Its effect is unknown. A matching paper rectangle and
    // driver settings are still required, and the caller must accept the loss.
    internal bool HasUnassessedCompactOption(CrystalRecordReader setup, bool versionTwelve, bool versionFourteen) {
        if (FormName.Length != 0 || !HasCompatibleDeviceOptions || UsesDeviceFonts ||
            !(Orientation == 1 && PaperSize == A4 || Orientation == 2 && PaperSize is A4 or A4Small)) return false;
        int length = setup.Remaining;
        if (!(versionFourteen && length == 103 || versionTwelve && length == 101 && Orientation == 1)) return false;
        const int option = 83;
        if (setup.PeekByte(option) is 0 or 100) return false;
        for (int i = 0; i < length; i++) {
            if (i != option && setup.PeekByte(i) != CompactPageSetupTail[i]) return false;
        }
        return true;
    }

    internal bool MatchesPageSetupTail(CrystalRecordReader setup, bool allowAlternateDefaultForm = false,
        bool allowUngroupedDefaultForm = false) {
        if (FormName == DefaultFormName) {
            if (allowUngroupedDefaultForm && Orientation == 1 && PaperSize == A4
                && setup.Remaining == UngroupedPageSetupTail.Length && setup.PeekByte(23) == 3)
                return setup.Matches(UngroupedPageSetupTail);
            bool alternateForm = allowAlternateDefaultForm && Orientation == 1 && PaperSize == A4
                && setup.Remaining == DefaultFormPageSetupTail.Length && setup.PeekByte(19) == 1;
            return setup.Matches(alternateForm ? AlternateDefaultFormPageSetupTail : DefaultFormPageSetupTail);
        }
        if (setup.Remaining == 0) return true;

        // The observed portrait A4 record also occurs without its final zero word.
        var (alternate, shortLength) = (Orientation, PaperSize, FormName) switch {
            (1, A4, "") => (CompactPageSetupTail, 101),
            (2, A4Small, "") => (CompactPageSetupTail, 0),
            (2, Letter, "") when setup.Remaining == 101 => (LandscapePageSetupTail, 101),
            (2, A4, "A4") => (CompactPageSetupTail, 0),
            (2, A4, NamedA4Form) => (LandscapePageSetupTail, 0),
            _ => ((byte[]?)null, 0)
        };
        if (alternate is null) return setup.Matches(PageSetupTail);
        int length = setup.Remaining;
        if (length != PageSetupTail.Length && length != shortLength) return false;
        var tail = setup.ReadBytes(length);
        return tail.SequenceEqual(PageSetupTail) || tail.SequenceEqual(alternate.Take(length));
    }

    internal static bool MatchesCompactPaperSetup(CrystalRecordReader setup) => setup.Matches(CompactPageSetupTail);

    internal static bool MatchesLetterPageRectangleSetup(CrystalRecordReader setup) {
        const int length = 101;
        if (setup.Remaining != length) return false;
        byte[] tail = setup.ReadBytes(length);
        for (int i = 0; i < tail.Length; i++) {
            byte expected = i switch {
                13 or 19 => 0,
                79 => 1,
                _ => PageSetupTail[i]
            };
            if (tail[i] != expected) return false;
        }
        return true;
    }

    internal static bool MatchesMailingLabelSetup(CrystalRecordReader setup) =>
        setup.Consume(MailingLabelPrefix) && ConsumeCompactSetupMarkers(setup)
        && setup.Matches([0, 0, 0, 0, 0, 1, 0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0]);

    internal static bool MatchesVersionElevenDefaultPaperSetup(CrystalRecordReader setup) =>
        setup.Remaining == 93 && setup.Consume(VersionElevenDefaultPaperPrefix) && ConsumeCompactSetupMarkers(setup)
        && setup.Matches([0, 0, 0, 0, 0, 1, 0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 1, 0, 0]);

    internal static bool MatchesVersionElevenMatrixSetup(CrystalRecordReader setup, bool grouped) {
        if (setup.Remaining != 93) return false;
        var prefix = PageSetupTail.Take(52).ToArray();
        prefix[13] = prefix[19] = 0;
        return setup.Consume(prefix) && ConsumeCompactSetupMarkers(setup)
            && setup.Matches([0, 0, 0, 0, 0, grouped ? (byte)0 : (byte)1, 0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 1, 0, 0]);
    }

    internal static bool MatchesLegacyDefaultPaperSetup(CrystalRecordReader setup, bool embedded) {
        if (setup.Remaining != 80) return false;
        byte[] prefix = setup.ReadBytes(MailingLabelPrefix.Length);
        if (!embedded) {
            if (prefix[13] is not (0 or 1)) return false;
            prefix[13] = 1;
        }
        return prefix.SequenceEqual(embedded ? LegacyEmbeddedPaperPrefix : MailingLabelPrefix) && ConsumeCompactSetupMarkers(setup)
            && setup.Matches([0, 0, 0, 0, 0, 0]);
    }

    private static bool ConsumeCompactSetupMarkers(CrystalRecordReader setup) =>
        setup.ReadRecord(0x0151, Schema).Remaining == 0
        && setup.Consume([0, 0, 0, 0, 1, 0, 0, 0, 0, 0])
        && setup.ReadRecord(0x0165, Schema).Remaining == 0;

    // The known extended PageSetup payload follows the four margins.
    private static readonly byte[] PageSetupTail = [
            0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
            0, 1, 0, 1, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1,
            0, 0, 0, 0, 0x39, 0x51, 7, 0, 0, 0, 0, 0, 1, 0, 0, 0,
            0, 0, 0xf9, 0x65, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0,
            1, 0, 1, 0, 0, 0, 0
        ];

    private static readonly byte[] UngroupedPageSetupTail = CreateDefaultFormPageSetupTail(option: 3);
    private static readonly byte[] NestedLandscapePageSetupTail = CreateDefaultFormPageSetupTail(alternate: true, option: 10);
    private static readonly byte[] WeeklyPageSetupTail = CreateDefaultFormPageSetupTail(option: 5);
    private static readonly byte[] DefaultFormPageSetupTail = CreateDefaultFormPageSetupTail();
    private static readonly byte[] AlternateDefaultFormPageSetupTail = CreateDefaultFormPageSetupTail(alternate: true);
    private static readonly byte[] MailingLabelPrefix = CreateMailingLabelPrefix();
    private static readonly byte[] VersionElevenDefaultPaperPrefix = CreateVersionElevenDefaultPaperPrefix();
    private static readonly byte[] LegacyEmbeddedPaperPrefix = CreateLegacyEmbeddedPaperPrefix();
    private static readonly byte[] CompactPageSetupTail = CreateCompactPageSetupTail(landscape: false);
    private static readonly byte[] LandscapePageSetupTail = CreateCompactPageSetupTail(landscape: true);

    private static byte[] CreateCompactPageSetupTail(bool landscape) {
        var tail = (byte[])PageSetupTail.Clone();
        tail[19] = 0;
        tail[79] = landscape ? (byte)1 : (byte)0;
        return tail;
    }

    private static byte[] CreateDefaultFormPageSetupTail(bool alternate = false, byte option = 4) {
        var tail = (byte[])PageSetupTail.Clone();
        tail[13] = 0;
        tail[19] = alternate ? (byte)1 : (byte)0;
        tail[23] = option;
        return tail;
    }

    private static byte[] CreateMailingLabelPrefix() {
        var prefix = PageSetupTail.Take(52).ToArray();
        prefix[19] = 0;
        return prefix;
    }

    private static byte[] CreateVersionElevenDefaultPaperPrefix() {
        var prefix = PageSetupTail.Take(52).ToArray();
        prefix[23] = 4;
        return prefix;
    }

    private static byte[] CreateLegacyEmbeddedPaperPrefix() {
        var prefix = (byte[])MailingLabelPrefix.Clone();
        prefix[3] = 0;
        prefix[23] = 2;
        return prefix;
    }

    /// <summary>Checks that the recorded device selection agrees with the authored paper geometry.</summary>
    internal bool MatchesPaperRectangle(int widthTwips, int heightTwips) {
        if (!HasCompatibleDeviceOptions || Orientation is not (1 or 2)) return false;
        var (shortEdge, longEdge) = PaperSize switch {
            Letter when FormName is "" or "Letter" or "8.5x11'' (Letter)" => (12240, 15840),
            A4Small when FormName == "" && Orientation == 2 => (11906, 16838),
            A4 when FormName is "" or "A4" or NamedA4Form or DefaultFormName => (11906, 16838),
            _ => (0, 0)
        };
        if (shortEdge == 0) return false;
        if (Orientation == 2) (widthTwips, heightTwips) = (heightTwips, widthTwips);
        // Drivers in the compact profile differ by up to seven twips around the nominal A4 size.
        // Keep the stored rectangle after this comparison, including the driver's rounding.
        return MatchesRectangle(widthTwips, heightTwips, shortEdge, longEdge);
    }

    private static bool MatchesRectangle(int width, int height, int shortEdge, int longEdge) =>
        Math.Abs((long)width - shortEdge) <= RoundingToleranceTwips &&
        Math.Abs((long)height - longEdge) <= RoundingToleranceTwips;

    private static bool IsCompatibleDeviceOption(int field, int value) => field switch {
        PaperLengthField or PaperWidthField => false,
        ScaleField => value == 100,
        CopiesField or DuplexField => value == 1,
        SourceField => value is 7 or 15, // Automatic or form-selected paper source.
        ColorField => value == 2,
        QualityField => value is > 0 or >= -4 and <= -1,
        YResolutionField => value > 0,
        TrueTypeField => value is >= 1 and <= 4,
        CollateField => value is 0 or 1,
        _ => false
    };
}
