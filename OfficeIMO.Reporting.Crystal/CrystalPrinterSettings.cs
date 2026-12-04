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
    private const int SubstituteDeviceFonts = 3;
    private const int ShortFields = 0xff1f;
    private const int Letter = 1;
    private const int A4 = 9;
    private const ushort Schema = 0x0700;

    internal static CrystalPrinterSettings Read(CrystalRecordReader opening, CrystalRecordReader records,
        Action<bool, string> require, Func<CrystalRecordReader, string> readName) {
        require(opening.ReadUInt16() == 1 && opening.Remaining == 0, "Printer settings count");
        var settings = records.ReadRecord(0x0007, Schema);
        int fields = settings.ReadSignedInt32();
        require(fields != 0 && (fields & ~(ShortFields | FormNameField)) == 0, "Printer settings fields");
        int orientation = 0;
        int paperSize = 0;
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
            } else {
                compatible &= IsCompatibleDeviceOption(field, value);
                usesDeviceFonts |= field == TrueTypeField && value == SubstituteDeviceFonts;
            }
        }

        string form = string.Empty;
        if ((fields & FormNameField) != 0) {
            // Four length bytes and a 32-byte form name, including its terminator.
            require(settings.Remaining is >= 5 and <= 36, "Printer form name");
            form = readName(settings);
        }
        require(settings.Remaining == 0 && records.ReadRecord(0x0006, Schema).Remaining == 0, "Printer settings boundary");
        return new CrystalPrinterSettings(orientation, paperSize, form, compatible, usesDeviceFonts);
    }

    // The known extended PageSetup payload follows the four margins. Keep other extension profiles
    // unqualified until their printer-dependent options can be interpreted.
    internal static bool MatchesPageSetupTail(CrystalRecordReader setup) =>
        setup.Remaining == 0 || setup.Matches([
            0, 0, 0, 1, 0, 1, 0, 1, 0, 0, 0, 0, 0, 1, 0, 0,
            0, 1, 0, 1, 0, 0, 0, 3, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 1, 0, 0, 0, 0, 0, 100, 0, 0, 0, 0, 0, 1, 0, 1,
            0, 0, 0, 0, 0x39, 0x51, 7, 0, 0, 0, 0, 0, 1, 0, 0, 0,
            0, 0, 0xf9, 0x65, 7, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0,
            0, 0, 0, 100, 0, 0, 0, 1, 0, 0, 0, 0, 0, 0, 1, 0,
            1, 0, 1, 0, 0, 0, 0
        ]);

    /// <summary>Checks that the recorded device selection agrees with the authored paper geometry.</summary>
    internal bool MatchesPaperRectangle(int widthTwips, int heightTwips) {
        if (!HasCompatibleDeviceOptions || Orientation is not (1 or 2)) return false;
        var (shortEdge, longEdge) = PaperSize switch {
            Letter when FormName is "" or "Letter" or "8.5x11'' (Letter)" => (12240, 15840),
            A4 when FormName is "" or "A4" or "A4 (210x297mm)" => (11906, 16838),
            _ => (0, 0)
        };
        if (shortEdge == 0) return false;
        if (Orientation == 2) (widthTwips, heightTwips) = (heightTwips, widthTwips);
        // Drivers in the compact profile differ by up to seven twips around the nominal A4 size.
        // Keep the stored rectangle after this comparison, including the driver's rounding.
        const int roundingToleranceTwips = 8;
        return Math.Abs((long)widthTwips - shortEdge) <= roundingToleranceTwips &&
            Math.Abs((long)heightTwips - longEdge) <= roundingToleranceTwips;
    }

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
