using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeIMO.Project;
using OfficeIMO.Studio.Features.Workflows;

namespace OfficeIMO.Studio.Native;

internal sealed record StudioNativeProjectInfo(int AbiVersion, string Format, string Extension, int Resources,
    int Assignments, int Dependencies, StudioProjectTask[] Tasks, string Notices);

internal static unsafe partial class StudioNativeExports {
    [UnmanagedCallersOnly(EntryPoint = "officeimo_project_inspect_json")]
    internal static int ProjectInspectJson(byte* bytes, nuint length, byte* fileName, nint cancellation, byte** json, byte** error) {
        if (json is null) return Fail(error, new ArgumentNullException(nameof(json)));
        *json = null;
        return Run(error, cancellation, token => {
            var snapshot = InspectProject(bytes, length, fileName, token);
            var info = snapshot.Info;
            var result = new StudioNativeProjectInfo(StudioNativeAbi.Version, info.DefaultSaveFormat.ToString(),
                snapshot.Extension, info.ResourceCount, info.AssignmentCount, info.DependencyCount, snapshot.Tasks, snapshot.Notices);
            *json = StudioNativeAbi.ToUtf8(JsonSerializer.Serialize(result, StudioNativeJson.Default.StudioNativeProjectInfo));
        });
    }

    [UnmanagedCallersOnly(EntryPoint = "officeimo_project_rename")]
    internal static int ProjectRename(byte* bytes, nuint length, byte* fileName, int uid, byte* name, nint cancellation,
        byte** output, nuint* size, byte** error) {
        if (output is not null) *output = null;
        if (size is not null) *size = 0;
        if (output is null || size is null) return Fail(error, new ArgumentException("Missing Project output buffer."));
        return Run(error, cancellation, token => {
            var source = InspectProject(bytes, length, fileName, token);
            var result = source.Rename(uid, StudioNativeAbi.FromUtf8(name) ?? "",
                "The task rename could not be verified.", token);
            token.ThrowIfCancellationRequested();
            *output = StudioNativeAbi.ToNative(result.Bytes);
            *size = (nuint)result.Bytes.Length;
        });
    }

    private static StudioProjectSnapshot InspectProject(byte* bytes, nuint length, byte* fileName, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        if (bytes is null || length == 0 || length > (nuint)ProjectLoadOptions.UntrustedDefaults.MaxInputBytes)
            throw new ArgumentException("Missing or oversized Project input.");
        string? name = StudioNativeAbi.FromUtf8(fileName);
        if (string.IsNullOrWhiteSpace(name)) throw new ArgumentException("Missing Project file name.");
        return StudioProjectSnapshot.Inspect(new ReadOnlySpan<byte>(bytes, checked((int)length)).ToArray(), name, token);
    }
}
