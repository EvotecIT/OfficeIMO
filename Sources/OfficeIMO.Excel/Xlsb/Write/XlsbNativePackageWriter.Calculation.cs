using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.Xlsb.Biff12;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;

namespace OfficeIMO.Excel.Xlsb.Write;

internal static partial class XlsbNativePackageWriter {
    private static byte[] RewriteCalculationProperties(ExcelDocument document, XlsbWorkbook source, byte[] original, long maximumBytes) {
        var properties = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbCalculationPropertiesProjector.ElementName);
        if (XlsbCalculationPropertiesProjector.Matches(properties, source.CalculationProperties)
            || XlsbWriteLoss.Omits(null, XlsbWriteLoss.Codes.Calculation)) return original;
        using var input = new MemoryStream(original); var records = XlsbRecordReader.ReadAll(input);
        using var output = new ExcelMemoryLimitStream(maximumBytes); bool written = false;
        foreach (var record in records) {
            if (record.Type == 157 || record.Type == 132 && !written) {
                if (!written) XlsbCalculationPropertiesWriter.Write(output, properties);
                written = true; if (record.Type == 157) continue;
            }
            XlsbRecordWriter.Write(output, record.Type, record.Data);
        }
        return output.ToArray();
    }

    /// <summary>Replaces the workbook protection when it changed.</summary>
    private static byte[] RewriteWorkbookProtection(ExcelDocument document, XlsbWorkbook source, byte[] original, long maximumBytes) {
        const int BrtBookViews = 135, BrtBeginBundleShs = 143, BrtBookProtection = 534, BrtBookProtectionIso = 677;
        OfficeXmlNode protection = XlsbWorkbookMarkup.Child(XlsbWorkbookMarkup.Root(document), XlsbWorkbookProtectionProjector.ElementName);
        if (XlsbWorkbookProtectionProjector.Matches(protection, source.WorkbookProtection)) return original;
        using var input = new MemoryStream(original); var records = XlsbRecordReader.ReadAll(input);
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        return XlsbWriteLoss.TryWrite(XlsbWriteLoss.Codes.WorkbookProtection, null, () => {
            if (protection.Exists && source.HasUnreadableProtection) throw XlsbWorksheetLayoutRewrite.StrongPassword("the workbook");
            bool written = false;
            foreach (XlsbRecord record in records) {
                bool replaced = record.Type is BrtBookProtection or BrtBookProtectionIso;
                if (!written && (replaced || record.Type is BrtBookViews or BrtBeginBundleShs)) {
                    XlsbWorkbookProtectionWriter.Write(output, protection);
                    written = true;
                }
                if (!replaced) XlsbRecordWriter.Write(output, record.Type, record.Data);
            }
        }) ? output.ToArray() : original;
    }

    /// <summary>Writes the changed workbook properties. Settings that did not change, or that the document model can't show, stay as they were loaded.</summary>
    private static byte[] RewriteWorkbookProperties(ExcelDocument document, XlsbWorkbook source, byte[] original, long maximumBytes) {
        const int BrtFileVersion = 128, BrtBeginBook = 131, BrtWbProp = 153, BrtFileSharing = 548, BrtFileSharingIso = 676;
        OfficeXmlNode workbook = XlsbWorkbookMarkup.Root(document), properties = XlsbWorkbookMarkup.Child(workbook, XlsbWorkbookProperties.ElementName);
        bool uses1904 = document.DateSystem == ExcelDateSystem.NineteenFour, matches = XlsbWorkbookProperties.Matches(properties, source);
        uint themeVersion = XlsbWorkbookMarkup.ReadUInt32(properties, "defaultThemeVersion") ?? 0U;
        if (!matches) {
            foreach (string message in XlsbWorkbookProperties.FindUnsupported(properties)) XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookProperty, null, message);
        }
        string? codeName = null;
        if ((properties.Attribute("codeName") ?? string.Empty) is var name && name != (source.CodeName ?? string.Empty)) {
            // A macro project refers to the workbook by this name.
            bool keepsMacros = !string.IsNullOrEmpty(source.CodeName) && source.VbaProjectPartName != null
                && ExcelPartRef.Workbook(document).FirstPartOfKind(ExcelPartKind.VbaProject) is { Exists: true } macros && document.NativeXlsbPreservation.MatchesCapturedGraph(macros);
            if (!keepsMacros) codeName = name;
            else if (name.Length != 0) XlsbWriteLoss.OmitOrRefuse(XlsbWriteLoss.Codes.WorkbookProperty, null, "Native XLSB rewriting cannot change the code name of a workbook whose macros use it. Save as .xlsx to retain that change.");
        }
        (uint WarnBelow, uint Set)? version = XlsbCompatibilityVersionCodec.Find(workbook);
        bool newVersion = version != source.CompatibilityVersion;
        if (matches && codeName == null && !newVersion && uses1904 == source.Uses1904DateSystem && themeVersion == source.DefaultThemeVersion) return original;

        using var input = new MemoryStream(original); IReadOnlyList<XlsbRecord> records = XlsbRecordReader.ReadAll(input);
        if (newVersion) records = XlsbCompatibilityVersionCodec.Replace(records, version);
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        bool written = false;
        foreach (XlsbRecord record in records) {
            if (!written && record.Type is not (BrtBeginBook or BrtFileVersion or BrtFileSharing or BrtFileSharingIso)) {
                written = true;
                bool exists = record.Type == BrtWbProp;
                XlsbRecordWriter.Write(output, BrtWbProp, exists ? XlsbWorkbookProperties.Rewrite(record.Data, properties, source, uses1904, codeName)
                    : XlsbWorkbookProperties.CreatePayload(properties, uses1904));
                if (exists) continue;
            }
            XlsbRecordWriter.Write(output, record.Type, record.Data);
        }
        return output.ToArray();
    }

    /// <summary>Changes caches and recalc flags without decoding or replacing formula tokens, including opaque native formulas.</summary>
    private static byte[] ApplyFormulaCachePolicy(byte[] original, ExcelNativeCalculationPolicy policy, long maximumBytes) {
        if (!policy.ClearCachedResults && !policy.RecalculateOnOpen) return original;
        using var input = new MemoryStream(original); var records = XlsbRecordReader.ReadAll(input);
        using var output = new ExcelMemoryLimitStream(maximumBytes);
        bool inData = false; int futureDepth = 0;
        foreach (var record in records) {
            byte[] payload = record.Data; int type = record.Type;
            if (type == 145) inData = true;
            if (type == 146) inData = false;
            if (type == 35) futureDepth++;
            if (type == 36) futureDepth--;
            if (inData && futureDepth == 0 && type is >= 8 and <= 11) {
                int formula = type == 8 ? checked(12 + (int)XlsbFormulaTokenScanner.ReadUInt32(payload, 8) * 2) : type == 9 ? 16 : 9;
                if (formula > payload.Length - 6) throw new InvalidDataException("The native XLSB formula cache is truncated.");
                if (policy.ClearCachedResults) {
                    // BIFF12 has no empty-cache formula record. A zero-length string cache plus full recalculation is the native blank representation.
                    byte[] cleared = new byte[checked(12 + payload.Length - formula)];
                    Buffer.BlockCopy(payload, 0, cleared, 0, 8); Buffer.BlockCopy(payload, formula, cleared, 12, payload.Length - formula);
                    payload = cleared; formula = 12; type = 8;
                } else payload = (byte[])payload.Clone();
                if (policy.RecalculateOnOpen) payload[formula] |= 2; // GrbitFmla.fAlwaysCalc (bit 1; bit 0 is reserved)
            }
            XlsbRecordWriter.Write(output, type, payload);
        }
        return output.ToArray();
    }
}
