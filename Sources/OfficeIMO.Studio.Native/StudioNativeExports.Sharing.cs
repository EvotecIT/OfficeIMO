using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeIMO.Studio.Features.Sharing;

namespace OfficeIMO.Studio.Native;

internal sealed record StudioNativeShareReport(int AbiVersion, string Format, StudioShareItem[] Items, bool WholeFileCredentials);
internal sealed record StudioNativeShareResult(int AbiVersion, bool Complete, StudioShareOutcome[] Items);

internal static unsafe partial class StudioNativeExports {
    [UnmanagedCallersOnly(EntryPoint = "officeimo_share_inspect_json")]
    internal static int ShareInspectJson(byte* bytes, nuint length, byte* fileName, nint cancellation, byte** json, byte** error) {
        if (json is null) return Fail(error, new ArgumentNullException(nameof(json)));
        *json = null;
        return Run(error, cancellation, token => {
            StudioShareSnapshot file = InspectShare(bytes, length, fileName, token);
            *json = StudioNativeAbi.ToUtf8(JsonSerializer.Serialize(
                new StudioNativeShareReport(StudioNativeAbi.Version, file.Format, file.Items, file.HasWholeFileCredentials),
                StudioNativeJson.Default.StudioNativeShareReport));
        });
    }

    [UnmanagedCallersOnly(EntryPoint = "officeimo_share_clean")]
    internal static int ShareClean(byte* bytes, nuint length, byte* fileName, byte* categories, nint cancellation,
        byte** output, nuint* size, byte** json, byte** error) {
        if (output is not null) *output = null;
        if (size is not null) *size = 0;
        if (json is not null) *json = null;
        if (output is null || size is null || json is null) return Fail(error, new ArgumentException("Missing output buffer."));
        return Run(error, cancellation, token => {
            StudioShareSnapshot file = InspectShare(bytes, length, fileName, token);
            string[] selected = (StudioNativeAbi.FromUtf8(categories) ?? "").Split(',', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            StudioShareCopy copy = file.Clean(selected, token);
            byte* text = StudioNativeAbi.ToUtf8(JsonSerializer.Serialize(
                new StudioNativeShareResult(StudioNativeAbi.Version, copy.IsComplete, copy.Items), StudioNativeJson.Default.StudioNativeShareResult));
            try { *output = StudioNativeAbi.ToNative(copy.Bytes); }
            catch { NativeMemory.Free(text); throw; }
            *size = (nuint)copy.Bytes.Length;
            *json = text;
        });
    }

    private static StudioShareSnapshot InspectShare(byte* bytes, nuint length, byte* fileName, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (bytes is null || length == 0 || length > StudioShareSnapshot.MaxInputBytes) throw new ArgumentException("The file is empty or too large to clean.");
        string? name = StudioNativeAbi.FromUtf8(fileName);
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Missing file name.");
        return StudioShareSnapshot.Inspect(new ReadOnlySpan<byte>(bytes, checked((int)length)).ToArray(), name, token);
    }
}
