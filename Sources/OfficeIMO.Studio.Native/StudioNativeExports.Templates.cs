using System.Runtime.InteropServices;
using OfficeIMO.Studio.Features.Templates;

namespace OfficeIMO.Studio.Native;

internal static unsafe partial class StudioNativeExports {
    /// <summary>Builds a blank document from the template with the given name and returns its bytes.</summary>
    [UnmanagedCallersOnly(EntryPoint = "officeimo_template_create")]
    internal static int TemplateCreate(byte* id, nint cancellation, byte** output, nuint* size, byte** error) {
        if (output is not null) *output = null;
        if (size is not null) *size = 0;
        if (output is null || size is null) return Fail(error, new ArgumentException("Missing template output buffer."));
        return Run(error, cancellation, token => {
            byte[] bytes = DocumentTemplates.Get(StudioNativeAbi.FromUtf8(id) ?? string.Empty).Create(token);
            *output = StudioNativeAbi.ToNative(bytes);
            *size = (nuint)bytes.Length;
        });
    }
}
