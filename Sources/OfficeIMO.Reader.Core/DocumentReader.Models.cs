namespace OfficeIMO.Reader;

internal static partial class DocumentReaderEngine {
    private sealed class FolderIngestState {
        public int FilesScanned { get; set; }
        public int FilesParsed { get; set; }
        public int FilesSkipped { get; set; }
        public long BytesRead { get; set; }
        public int ChunksProduced { get; set; }
    }
}
