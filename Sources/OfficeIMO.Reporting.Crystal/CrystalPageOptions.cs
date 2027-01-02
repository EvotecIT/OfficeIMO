namespace OfficeIMO.Reporting.Crystal;

/// <summary>The page setup header shared by declaration inspection and print layout.</summary>
internal readonly record struct CrystalPageOptions(int Kind, int Mode, int Paper,
    int? Left, int? Right, int? Top, int? Bottom) {
    internal static CrystalPageOptions Read(CrystalRecordReader input) {
        return new CrystalPageOptions(input.ReadNarrow(), input.ReadNarrow(), input.ReadNarrow(),
            Margin(), Margin(), Margin(), Margin());

        int? Margin() {
            int value = input.ReadSignedInt32();
            return value == int.MinValue ? null : value;
        }
    }

    internal bool IsStandard => Kind == 0 && Mode == 0 && Paper == 0;
    internal bool IsMailingLabel => Kind == 2 && Mode == 0 && Paper == 0;
    internal bool AllDefault => Left is null && Right is null && Top is null && Bottom is null;
    internal bool HalfInch => Left == 720 && Right == 720 && Top == 720 && Bottom == 720;

    internal bool HasValidMargins => (Mode != 6 || AllDefault) && Left is not < 0 && Right is not < 0
        && Top is not < 0 && Bottom is not < 0;

    internal bool IsSupported(bool versionEleven, bool versionFourteen, bool child) =>
        Paper == 9 ? versionFourteen && !child && Kind == 0 && Mode == 4
        : Paper == 0 && (IsMailingLabel && versionEleven && !child || Kind == 0 && Mode is 0 or 4 or 6);
}
