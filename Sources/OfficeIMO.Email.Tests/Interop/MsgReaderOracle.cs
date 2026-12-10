using System.Text;

namespace OfficeIMO.Email.Tests;

// MsgReader resolves a message's internet code page through Encoding.GetEncoding, so the host running it must register
// the code pages. OfficeIMO.Email resolves them itself and no longer registers a process-wide provider.
internal static class MsgReaderOracle {
    internal static void RegisterCodePages() => Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
}
