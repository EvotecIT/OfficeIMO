using OfficeIMO.Core.Internal;

namespace OfficeIMO.Tool.Commands;

/// <summary>Reads command input from a file or standard input.</summary>
internal static class ToolInput {
    internal static Task<byte[]> ReadBytesAsync(Stream input, long maxBytes, CancellationToken cancellationToken) =>
        OfficeInvalidFile.ReadLimitedAsync("tool", () => OfficeStreamReader.ReadForwardBytesAsync(input, cancellationToken, maxBytes),
            message: "Input exceeds the configured byte limit.");
}
