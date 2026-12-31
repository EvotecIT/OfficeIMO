using OfficeIMO.Excel.Xlsb.Biff12;

namespace OfficeIMO.Excel.Xlsb.Model {
    /// <summary>Represents the workbook protection passwords and flags.</summary>
    internal sealed class XlsbWorkbookProtection {
        internal XlsbWorkbookProtection(XlsbPasswordHash workbookPassword, XlsbPasswordHash revisionsPassword, ushort flags) {
            WorkbookPassword = workbookPassword;
            RevisionsPassword = revisionsPassword;
            Flags = flags;
        }

        internal XlsbPasswordHash WorkbookPassword { get; }

        internal XlsbPasswordHash RevisionsPassword { get; }

        internal ushort Flags { get; }

        internal bool LockStructure => (Flags & 0x0001) != 0;

        internal bool LockWindows => (Flags & 0x0002) != 0;

        internal bool LockRevision => (Flags & 0x0004) != 0;

        internal bool IsEmpty => WorkbookPassword.IsEmpty && RevisionsPassword.IsEmpty && Flags == 0;
    }
}
