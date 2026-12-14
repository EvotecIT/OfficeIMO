namespace OfficeIMO.Excel.Legacy {
    /// <summary>
    /// Identifies a preserve-only compound container feature discovered outside the Workbook BIFF stream.
    /// </summary>
    public enum XlsCompoundFeatureRecordKind {
        /// <summary>VBA project storage was found in the XLS compound container.</summary>
        VbaProject,

        /// <summary>Embedded OLE object storage was found in the XLS compound container.</summary>
        OleObject,

        /// <summary>Digital signature storage or streams were found in the XLS compound container.</summary>
        DigitalSignature
    }
}
