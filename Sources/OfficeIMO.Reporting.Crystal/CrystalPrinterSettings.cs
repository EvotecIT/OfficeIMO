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

    internal (int Fields, int Size, int Source, int Quality, int YResolution, int Fonts, int Collate) ActiveOptions { get; init; }

    internal bool IsPhysicalLandscapeA4(int width, int height) =>
        Orientation == 2 && PaperSize == A4 && FormName == DefaultFormName && MatchesPaperRectangle(height, width);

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
        int source = 0, quality = 0, resolution = 0, fonts = 0, collate = 0;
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
                switch (field) {
                    case SourceField: source = value; break;
                    case QualityField: quality = value; break;
                    case YResolutionField: resolution = value; break;
                    case TrueTypeField: fonts = value; break;
                    case CollateField: collate = value; break;
                }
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
        return new CrystalPrinterSettings(orientation, paperSize, form, compatible, usesDeviceFonts) {
            ActiveOptions = (fields, paperSize, source, quality, resolution, fonts, collate)
        };
    }

    // The compact A4 setup can carry a non-default value in the four-byte field
    // after the 0165 marker. Its effect is unknown. A matching paper rectangle and
    // driver settings are still required, and the caller must accept the loss.
    internal bool HasUnassessedCompactOption(CrystalPageExtension setup, bool versionTwelve, bool versionFourteen) =>
        setup.Style == CrystalPaperStyle.Compact && setup.Option is > 0 and <= 255 and not 100
        && FormName.Length == 0 && HasCompatibleDeviceOptions && !UsesDeviceFonts
        && (Orientation == 1 && PaperSize == A4 || Orientation == 2 && PaperSize is A4 or A4Small)
        && (versionFourteen && setup.Length == 103 || versionTwelve && setup.Length == 101 && Orientation == 1);

    internal bool MatchesPageSetupTail(CrystalPageExtension setup, bool allowAlternateDefaultForm = false,
        bool allowUngroupedDefaultForm = false) {
        if (FormName == DefaultFormName) {
            return setup.Is(CrystalPaperStyle.DefaultForm) || Orientation == 1 && PaperSize == A4 &&
                (allowUngroupedDefaultForm && setup.Is(CrystalPaperStyle.UngroupedForm)
                || allowAlternateDefaultForm && setup.Is(CrystalPaperStyle.AlternateForm));
        }
        if (setup.Style == CrystalPaperStyle.Absent || setup.Is(CrystalPaperStyle.Standard)) return true;

        // Only portrait A4 and landscape Letter use the shorter form with these settings.
        return (Orientation, PaperSize, FormName) switch {
            (1, A4, "") => setup.Is(CrystalPaperStyle.Compact),
            (2, A4Small, "") or (2, A4, "A4") => setup.Length == 103 && setup.Is(CrystalPaperStyle.Compact),
            (2, Letter, "") => setup.Length == 101 && setup.Is(CrystalPaperStyle.Landscape),
            (2, A4, NamedA4Form) => setup.Length == 103 && setup.Is(CrystalPaperStyle.Landscape),
            _ => false
        };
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
