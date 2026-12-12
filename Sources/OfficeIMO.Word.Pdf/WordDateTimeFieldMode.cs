namespace OfficeIMO.Word.Pdf {
    /// <summary>Whether DATE and TIME fields keep their cached results in PDF output or are refreshed first.</summary>
    public enum WordDateTimeFieldMode {
        /// <summary>DATE and TIME fields show the results Word cached in the document.</summary>
        Cached = 0,

        /// <summary>DATE and TIME fields are refreshed on the rendered copy before conversion.</summary>
        Refresh = 1
    }
}
