using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeIMO.Project;
using OfficeIMO.Studio.Native;

namespace OfficeIMO.Studio.Core.Tests;

public sealed class StudioNativeProjectTests {
    [Fact]
    public unsafe void InspectAndRenameUseTheCapturedBytesAndNeverReturnAnUnverifiedCopy() {
        delegate* unmanaged<byte*, nuint, byte*, nint, byte**, byte**, int> inspect = &StudioNativeExports.ProjectInspectJson;
        delegate* unmanaged<byte*, nuint, byte*, int, byte*, nint, byte**, nuint*, byte**, int> rename = &StudioNativeExports.ProjectRename;
        delegate* unmanaged<void*, void> free = &StudioNativeExports.Free;
        delegate* unmanaged<nint> create = &StudioNativeExports.CancellationCreate;
        delegate* unmanaged<nint, void> cancel = &StudioNativeExports.CancellationCancel;
        delegate* unmanaged<nint, void> release = &StudioNativeExports.CancellationFree;
        var source = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "delivery.mpp"));
        nuint length = (nuint)source.Length;
        byte* json = null;
        byte* error = null;
        byte* result = null;
        nuint size = 0;
        var handle = create();
        try {
            fixed (byte* bytes = source)
            fixed (byte* file = "delivery.mpp\0"u8)
            fixed (byte* name = "Review Łódź\0"u8) {
                Assert.Equal(0, inspect(bytes, length, file, handle, &json, &error));
                using var info = JsonDocument.Parse(Marshal.PtrToStringUTF8((nint)json)!);
                Assert.Equal(".mpp", info.RootElement.GetProperty("extension").GetString());
                var tasks = info.RootElement.GetProperty("tasks");
                Assert.Equal(4, tasks.GetArrayLength());
                Assert.Equal(2, tasks[1].GetProperty("uid").GetInt32());
                Assert.Equal("Design", tasks[1].GetProperty("name").GetString());
                Assert.Equal(0, rename(bytes, length, file, 2, name, handle, &result, &size, &error));
                using var copy = ProjectDocument.Load(new MemoryStream(new ReadOnlySpan<byte>(result, checked((int)size)).ToArray()));
                Assert.Equal("Review Łódź", copy.Tasks.GetByUid(2).Name);
                Assert.Equal("Build", copy.Tasks.GetByUid(3).Name);
                free(result);
                result = null;
                Assert.NotEqual(0, rename(bytes, length, file, 99, name, handle, &result, &size, &error));
                Assert.True(result == null && size == 0 && error != null);
                free(error);
                error = null;
                cancel(handle);
                Assert.Equal(StudioNativeAbi.Cancelled, rename(bytes, length, file, 2, name, handle, &result, &size, &error));
                Assert.True(result == null && size == 0);
            }
            using var original = ProjectDocument.Load(new MemoryStream(source));
            Assert.Equal("Design", original.Tasks.GetByUid(2).Name);
        } finally {
            free(result);
            free(json);
            free(error);
            release(handle);
        }
    }
}
