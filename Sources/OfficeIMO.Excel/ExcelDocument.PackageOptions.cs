using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private static async Task<byte[]> ReadAllBytesCompatAsync(string path, CancellationToken ct,
            ExcelLoadOptions options) {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete, 8192, FileOptions.Asynchronous)) {
                return await ReadAllBytesAsync(fs, ct, options).ConfigureAwait(false);
            }
        }

    }
}
