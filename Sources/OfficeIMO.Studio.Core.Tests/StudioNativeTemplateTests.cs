using System.Runtime.InteropServices;
using OfficeIMO.Excel;
using OfficeIMO.PowerPoint;
using OfficeIMO.Studio.Features.Templates;
using OfficeIMO.Studio.Native;
using OfficeIMO.Word;

namespace OfficeIMO.Studio.Core.Tests;

public sealed class StudioNativeTemplateTests {
    public static TheoryData<string> Ids => [.. DocumentTemplates.All.Select(template => template.Id)];

    [Theory]
    [MemberData(nameof(Ids))]
    public unsafe void EveryTemplateIsAValidDocumentWithPlacesToFill(string id) {
        delegate* unmanaged<byte*, nint, byte**, nuint*, byte**, int> create = &StudioNativeExports.TemplateCreate;
        delegate* unmanaged<void*, void> free = &StudioNativeExports.Free;
        byte* output = null;
        byte* error = null;
        nuint size = 0;
        nint name = Marshal.StringToCoTaskMemUTF8(id);
        byte[] bytes;
        try {
            Assert.Equal(0, create((byte*)name, 0, &output, &size, &error));
            bytes = new ReadOnlySpan<byte>(output, checked((int)size)).ToArray();
        } finally {
            Marshal.FreeCoTaskMem(name);
            free(output);
            free(error);
        }

        using var stream = new MemoryStream(bytes);
        switch (DocumentTemplates.Get(id).Extension) {
            case ".docx":
                using (WordDocument document = WordDocument.Load(stream)) {
                    // Every field shows its own name, so a person can tell what to type over it.
                    Assert.NotEmpty(document.Fields);
                    // A field marked for update makes Word ask a question each time the file is opened.
                    Assert.DoesNotContain(document.InspectFields(), field => field.IsDirty);
                    Assert.All(document.Fields.Where(field => field.FieldType == WordFieldType.MergeField),
                        field => Assert.Equal("«" + field.FieldInstructions[0].Trim('"') + "»", field.Text));
                }
                break;
            case ".xlsx":
                using (ExcelDocument workbook = ExcelDocument.Load(stream)) {
                    Assert.Empty(workbook.ValidateDocument());
                    Assert.NotEmpty(workbook.InspectTemplate().Markers);
                    // A blank workbook shows zero totals rather than errors before anything is typed.
                    workbook.InspectFormulas().EnsureAllSupported().EnsureAllHaveCachedResults().EnsureNoDependencyIssues();
                }
                break;
            default:
                using (PowerPointDocument deck = PowerPointDocument.Load(stream)) {
                    Assert.Empty(deck.ValidateDocument());
                    Assert.True(deck.ReplaceAll("{{Title}}", "Title") > 0);
                }
                break;
        }
    }

    [Fact]
    public unsafe void AnUnknownTemplateIsAnInvalidArgument() {
        delegate* unmanaged<byte*, nint, byte**, nuint*, byte**, int> create = &StudioNativeExports.TemplateCreate;
        delegate* unmanaged<void*, void> free = &StudioNativeExports.Free;
        byte* output = null;
        byte* error = null;
        nuint size = 0;
        fixed (byte* name = "Nothing\0"u8) Assert.Equal(3, create(name, 0, &output, &size, &error));
        Assert.True(output is null);
        Assert.Contains("Nothing", Marshal.PtrToStringUTF8((nint)error));
        free(error);
    }
}
