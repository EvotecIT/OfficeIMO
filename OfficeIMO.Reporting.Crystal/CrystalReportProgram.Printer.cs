namespace OfficeIMO.Reporting.Crystal;

internal sealed partial class CrystalReportProgram {
    // The compact record stores only the active 16-bit DEVMODE printer fields, followed by the optional form name.
    private const int PrinterOrientation = 0x0001;
    private const int PrinterShortFields = 0xff1f;
    private const int PrinterFormName = 0x10000;

    private void ReadPrinterSettings(CrystalRecordReader opening, CrystalRecordReader records) {
        Require(opening.ReadUInt16() == 1 && opening.Remaining == 0, "Printer settings count");
        var settings = records.ReadRecord(0x0007, Schema);
        int fields = settings.ReadSignedInt32();
        Require(fields != 0 && (fields & ~(PrinterShortFields | PrinterFormName)) == 0, "Printer settings fields");
        for (int field = 1; field < PrinterFormName; field <<= 1) {
            if ((fields & field) == 0) continue;
            int value = settings.ReadUInt16();
            if (field == PrinterOrientation) Require(value is 1 or 2, "Printer orientation");
        }
        if ((fields & PrinterFormName) != 0) {
            // Four length bytes and a 32-byte form name, including its terminator.
            Require(settings.Remaining is >= 5 and <= 36, "Printer form name");
            ReadString(settings);
        }
        Require(settings.Remaining == 0 && records.ReadRecord(0x0006, Schema).Remaining == 0, "Printer settings boundary");
    }
}
