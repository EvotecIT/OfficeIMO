using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Excel.LegacyXls.Model;

namespace OfficeIMO.Excel.LegacyXls.Write {
    internal static class LegacyXlsWorksheetProtectionFeatureWriter {
        private const ushort FeatHdrRecordType = 0x0867;
        private const ushort IsfProtection = 0x0002;

        internal static bool TryCreatePayload(OfficeXmlNode protection, bool forceDefault, out byte[]? payload) {
            payload = null;
            if ((protection.IsNone || protection.BooleanAttribute("sheet") == false) && !forceDefault) {
                return false;
            }

            LegacyXlsWorksheetProtectionPermissions permissions = protection.IsNone
                ? LegacyXlsWorksheetProtectionPermissions.Default(null, null)
                : ExtractPermissions(protection);
            if (!forceDefault && permissions.Equals(LegacyXlsWorksheetProtectionPermissions.Default(protection.BooleanAttribute("objects"), protection.BooleanAttribute("scenarios")))) {
                return false;
            }

            payload = BuildPayload(permissions);
            return true;
        }

        private static LegacyXlsWorksheetProtectionPermissions ExtractPermissions(OfficeXmlNode protection) {
            return new LegacyXlsWorksheetProtectionPermissions(
                allowEditObjects: !(protection.BooleanAttribute("objects") ?? false),
                allowEditScenarios: !(protection.BooleanAttribute("scenarios") ?? false),
                allowFormatCells: IsProtectionActionAllowed(protection.BooleanAttribute("formatCells"), lockedWhenOmitted: true),
                allowFormatColumns: IsProtectionActionAllowed(protection.BooleanAttribute("formatColumns"), lockedWhenOmitted: true),
                allowFormatRows: IsProtectionActionAllowed(protection.BooleanAttribute("formatRows"), lockedWhenOmitted: true),
                allowInsertColumns: IsProtectionActionAllowed(protection.BooleanAttribute("insertColumns"), lockedWhenOmitted: true),
                allowInsertRows: IsProtectionActionAllowed(protection.BooleanAttribute("insertRows"), lockedWhenOmitted: true),
                allowInsertHyperlinks: IsProtectionActionAllowed(protection.BooleanAttribute("insertHyperlinks"), lockedWhenOmitted: true),
                allowDeleteColumns: IsProtectionActionAllowed(protection.BooleanAttribute("deleteColumns"), lockedWhenOmitted: true),
                allowDeleteRows: IsProtectionActionAllowed(protection.BooleanAttribute("deleteRows"), lockedWhenOmitted: true),
                allowSelectLockedCells: IsProtectionActionAllowed(protection.BooleanAttribute("selectLockedCells"), lockedWhenOmitted: false),
                allowSort: IsProtectionActionAllowed(protection.BooleanAttribute("sort"), lockedWhenOmitted: true),
                allowAutoFilter: IsProtectionActionAllowed(protection.BooleanAttribute("autoFilter"), lockedWhenOmitted: true),
                allowPivotTables: IsProtectionActionAllowed(protection.BooleanAttribute("pivotTables"), lockedWhenOmitted: true),
                allowSelectUnlockedCells: IsProtectionActionAllowed(protection.BooleanAttribute("selectUnlockedCells"), lockedWhenOmitted: false));
        }

        private static byte[] BuildPayload(LegacyXlsWorksheetProtectionPermissions permissions) {
            byte[] payload = new byte[23];
            WriteUInt16(payload, 0, FeatHdrRecordType);
            WriteUInt16(payload, 2, 0);
            WriteUInt16(payload, 12, IsfProtection);
            payload[14] = 1;
            WriteUInt32(payload, 15, 0xffffffff);
            WriteUInt32(payload, 19, BuildEnhancedProtectionFlags(permissions));
            return payload;
        }

        private static uint BuildEnhancedProtectionFlags(LegacyXlsWorksheetProtectionPermissions permissions) {
            uint flags = 0;
            SetBit(ref flags, 2, permissions.AllowEditObjects);
            SetBit(ref flags, 3, permissions.AllowEditScenarios);
            SetBit(ref flags, 4, permissions.AllowFormatCells);
            SetBit(ref flags, 5, permissions.AllowFormatColumns);
            SetBit(ref flags, 6, permissions.AllowFormatRows);
            SetBit(ref flags, 7, permissions.AllowInsertColumns);
            SetBit(ref flags, 8, permissions.AllowInsertRows);
            SetBit(ref flags, 9, permissions.AllowInsertHyperlinks);
            SetBit(ref flags, 10, permissions.AllowDeleteColumns);
            SetBit(ref flags, 11, permissions.AllowDeleteRows);
            SetBit(ref flags, 12, permissions.AllowSelectLockedCells);
            SetBit(ref flags, 13, permissions.AllowSort);
            SetBit(ref flags, 14, permissions.AllowAutoFilter);
            SetBit(ref flags, 15, permissions.AllowPivotTables);
            SetBit(ref flags, 16, permissions.AllowSelectUnlockedCells);
            return flags;
        }

        private static bool IsProtectionActionAllowed(bool? lockFlag, bool lockedWhenOmitted) {
            return !(lockFlag ?? lockedWhenOmitted);
        }

        private static void SetBit(ref uint flags, int bit, bool value) {
            if (value) {
                flags |= 1u << bit;
            }
        }

        private static void WriteUInt16(byte[] buffer, int offset, ushort value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
        }

        private static void WriteUInt32(byte[] buffer, int offset, uint value) {
            buffer[offset] = (byte)(value & 0xff);
            buffer[offset + 1] = (byte)((value >> 8) & 0xff);
            buffer[offset + 2] = (byte)((value >> 16) & 0xff);
            buffer[offset + 3] = (byte)((value >> 24) & 0xff);
        }
    }
}
