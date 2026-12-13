namespace OfficeIMO.Excel.Xlsb {
    /// <summary>Identifies the severity of an XLSB import finding.</summary>
    public enum XlsbImportDiagnosticSeverity {
        /// <summary>Informational import or preservation finding.</summary>
        Information,
        /// <summary>Content was preserved but was not fully projected.</summary>
        Warning,
        /// <summary>The workbook could not be imported safely.</summary>
        Error
    }

    /// <summary>Describes one structured XLSB import finding.</summary>
    public sealed class XlsbImportDiagnostic {
        internal XlsbImportDiagnostic(
            string code,
            XlsbImportDiagnosticSeverity severity,
            string message,
            string? partName = null,
            int? recordType = null,
            long? recordOffset = null) {
            Code = code;
            Severity = severity;
            Message = message;
            PartName = partName;
            RecordType = recordType;
            RecordOffset = recordOffset;
        }

        /// <summary>Gets the stable machine-readable finding code.</summary>
        public string Code { get; }

        /// <summary>Gets the finding severity.</summary>
        public XlsbImportDiagnosticSeverity Severity { get; }

        /// <summary>Gets the human-readable finding description.</summary>
        public string Message { get; }

        /// <summary>Gets the related package part, when known.</summary>
        public string? PartName { get; }

        /// <summary>Gets the related BIFF12 record type, when known.</summary>
        public int? RecordType { get; }

        /// <summary>Gets the related record offset within its binary part, when known.</summary>
        public long? RecordOffset { get; }

        /// <inheritdoc />
        public override string ToString() => $"{Severity} {Code}: {Message}";
    }

    /// <summary>Describes one BIFF12 record retained for fidelity but not projected into the normal workbook model.</summary>
    public sealed class XlsbPreservedRecordInfo {
        // Records every workbook carries that hold no workbook content, and ones the reader also shows in the model.
        private static readonly HashSet<int> BookkeepingRecords = new() {
            35, 36, 37, 38,                 // wrappers around records of newer Excel versions; what they wrap is checked itself
            128, 135, 136, 153, 155,        // file version, window list, workbook properties (read into the model), recovery state
            139, 140, 141, 142, 476, 651, 669, // chart sheet view, margins and page settings
            426, 427,                       // array and shared formulas, read into the model with their cells
            508, 509, 1131, 1132, 1142, 1143, 2096, 2097, 2098, 2099, // wrappers around table, slicer and timeline styles
            537, 1024, 1025, 1045,          // phonetic settings, row text height, known-font marker, default row text height
            2071, 2091, 3072, 3073, 5095, 5096, 5097, 5135 // last saved path, revision ids and calculation features
        };

        /// <summary>Whether saving to another file type loses something because of this record.</summary>
        internal bool CarriesContent => !BookkeepingRecords.Contains(RecordType);

        internal XlsbPreservedRecordInfo(string partName, int recordType, long offset, int payloadLength) {
            PartName = partName;
            RecordType = recordType;
            Offset = offset;
            PayloadLength = payloadLength;
        }

        /// <summary>Gets the package part containing the record.</summary>
        public string PartName { get; }

        /// <summary>Gets the BIFF12 record type.</summary>
        public int RecordType { get; }

        /// <summary>Gets the record offset within the binary part.</summary>
        public long Offset { get; }

        /// <summary>Gets the record payload length.</summary>
        public int PayloadLength { get; }
    }
}
