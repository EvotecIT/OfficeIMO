namespace OfficeIMO.Notebook.Tests;

public sealed class NotebookStructureTests {
    private const string Malformed = """
        {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
          {"id":"analysis","cell_type":"code","source":["print(1)",42],"metadata":{},"execution_count":1,"outputs":[]}
        ]}
        """;

    [Fact]
    public void DefaultSaveRejectsMalformedKnownFieldsBeforeWritingAndAllowsRepair() {
        using NotebookDocument notebook = NotebookDocument.Load(Encoding.UTF8.GetBytes(Malformed));
        using var destination = new MemoryStream();
        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() => notebook.Save(destination));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].source");
        Assert.Equal(0, destination.Length);

        notebook.Cells[0].Source = "print(2)";
        notebook.Save(destination);
        using JsonDocument saved = JsonDocument.Parse(destination.ToArray());
        Assert.Equal("print(2)", saved.RootElement.GetProperty("cells")[0].GetProperty("source").GetString());
    }

    [Fact]
    public void StrictLoadRejectsMalformedKnownFieldsThatCompatibleLoadReportsAndCanPreserve() {
        byte[] bytes = Encoding.UTF8.GetBytes(Malformed);
        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            NotebookDocument.Load(bytes, new NotebookLoadOptions { RequireValidStructure = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].source");

        using NotebookDocument compatible = NotebookDocument.Load(bytes);
        Assert.Contains(compatible.Diagnostics, finding => finding.Location == "cells[0].source");
        Assert.Throws<OfficeConversionException>(() => compatible.ToBytes(new NotebookSaveOptions { AllowLoss = true }));
        using JsonDocument saved = JsonDocument.Parse(compatible.ToBytes(new NotebookSaveOptions { PreserveMalformedSource = true }));
        Assert.Equal(42, saved.RootElement.GetProperty("cells")[0].GetProperty("source")[1].GetInt32());
    }

    [Fact]
    public void FreshlyAuthoredNonJsonMimeValuesMustHaveValidShapeEvenInPreservationMode() {
        using NotebookDocument notebook = NotebookDocument.Create();
        NotebookCell cell = notebook.AddCodeCell("display(result)");
        cell.AddOutput(NotebookOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement(new { Label = "result" })
        }));

        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            notebook.ToBytes(new NotebookSaveOptions { PreserveMalformedSource = true, AllowLoss = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].outputs[0].data[\"text/plain\"]");

        cell.ClearOutputs();
        cell.AddOutput(NotebookOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement(new[] { "one\n", "two" }),
            ["application/vnd.example+json"] = JsonSerializer.SerializeToElement(new { Label = "result" })
        }));
        using NotebookDocument reopened = NotebookDocument.Load(notebook.ToBytes(),
            new NotebookLoadOptions { RequireValidStructure = true });
        NotebookOutput output = Assert.Single(Assert.Single(reopened.Cells).Outputs);
        Assert.Equal("result", output.Data["application/vnd.example+json"].GetProperty("Label").GetString());
    }

    [Theory]
    [InlineData("kernelspec", "42", "metadata.kernelspec")]
    [InlineData("kernelspec", "{\"name\":\"python3\"}", "metadata.kernelspec.display_name")]
    [InlineData("language_info", "{\"name\":false}", "metadata.language_info.name")]
    [InlineData("language_info", "{\"name\":\"python\",\"codemirror_mode\":false}", "metadata.language_info.codemirror_mode")]
    public void NestedRootMetadataCanBeDiagnosedPreservedOrRepaired(string name, string invalid, string location) {
        string input = "{\"nbformat\":4,\"nbformat_minor\":5,\"cells\":[],\"metadata\":{\"" + name + "\":" + invalid + "}}";
        byte[] bytes = Encoding.UTF8.GetBytes(input);
        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            NotebookDocument.Load(bytes, new NotebookLoadOptions { RequireValidStructure = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == location);

        using NotebookDocument compatible = NotebookDocument.Load(bytes);
        Assert.Contains(compatible.Diagnostics, finding => finding.Location == location);
        compatible.SetMetadata("title", JsonSerializer.SerializeToElement("Edited review"));
        Assert.Throws<OfficeConversionException>(() => compatible.ToBytes());
        using (JsonDocument archival = JsonDocument.Parse(compatible.ToBytes(new NotebookSaveOptions { PreserveMalformedSource = true }))) {
            using JsonDocument original = JsonDocument.Parse(invalid);
            Assert.True(JsonElement.DeepEquals(original.RootElement, archival.RootElement.GetProperty("metadata").GetProperty(name)));
        }

        using JsonDocument replacement = JsonDocument.Parse(name == "kernelspec"
            ? "{\"name\":\"python3\",\"display_name\":\"Python 3\"}"
            : "{\"name\":\"python\",\"codemirror_mode\":{\"name\":\"ipython\"}}");
        compatible.SetMetadata(name, replacement.RootElement);
        using NotebookDocument repaired = NotebookDocument.Load(compatible.ToBytes(),
            new NotebookLoadOptions { RequireValidStructure = true });
        Assert.Equal("Edited review", repaired.Metadata["title"].GetString());
        Assert.Equal(replacement.RootElement.GetProperty("name").GetString(), repaired.Metadata[name].GetProperty("name").GetString());
    }

    [Theory]
    [InlineData("kernelspec", "{\"name\":\"python3\"}", "metadata.kernelspec.display_name")]
    [InlineData("language_info", "{\"name\":\"python\",\"file_extension\":5}", "metadata.language_info.file_extension")]
    public void ArchivalModeCannotSaveAnExplicitlyEditedInvalidKernelOrLanguageValue(string name, string invalid, string location) {
        using NotebookDocument notebook = NotebookDocument.Create();
        using JsonDocument value = JsonDocument.Parse(invalid);
        notebook.SetMetadata(name, value.RootElement);

        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            notebook.ToBytes(new NotebookSaveOptions { PreserveMalformedSource = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == location);
    }

    [Fact]
    public void KnownVersionChecksNonJsonMimeValuesInOutputsAndAttachments() {
        byte[] source = NotebookWithOpaqueMime(5);
        string[] fieldPaths = [
            "cells[0].outputs[0].data[\"application/octet-stream\"]",
            "cells[1].attachments[\"payload.bin\"][\"application/octet-stream\"]"
        ];
        OfficeConversionException strict = Assert.Throws<OfficeConversionException>(() =>
            NotebookDocument.Load(source, new NotebookLoadOptions { RequireValidStructure = true }));
        using NotebookDocument compatible = NotebookDocument.Load(source);
        OfficeConversionException save = Assert.Throws<OfficeConversionException>(() => compatible.ToBytes());
        foreach (string path in fieldPaths) {
            Assert.Contains(strict.Report.Diagnostics, finding => finding.Location == path);
            Assert.Contains(compatible.Diagnostics, finding => finding.Location == path);
            Assert.Contains(save.Report.Diagnostics, finding => finding.Location == path);
        }

        using NotebookDocument archival = NotebookDocument.Load(compatible.ToBytes(
            new NotebookSaveOptions { PreserveMalformedSource = true }));
        AssertOpaqueMimeValues(archival);
    }

    [Fact]
    public void FutureMinorVersionPreservesOpaqueSourceMimeValues() {
        var options = new NotebookLoadOptions { RequireValidStructure = true };
        using NotebookDocument future = NotebookDocument.Load(NotebookWithOpaqueMime(99), options);
        using NotebookDocument reopened = NotebookDocument.Load(future.ToBytes(), options);
        Assert.Equal(99, reopened.NbFormatMinor);
        AssertOpaqueMimeValues(reopened);
    }

    private static byte[] NotebookWithOpaqueMime(int minor) {
        const string cells = """
            [
              {"id":"output","cell_type":"code","source":"","metadata":{},"execution_count":null,
               "outputs":[{"output_type":"display_data","metadata":{},"data":{"application/octet-stream":{"offset":12}}}]},
              {"id":"attachment","cell_type":"markdown","source":"","metadata":{},
               "attachments":{"payload.bin":{"application/octet-stream":{"offset":23}}}}
            ]
            """;
        return Encoding.UTF8.GetBytes(FormattableString.Invariant($"{{\"nbformat\":4,\"nbformat_minor\":{minor},\"metadata\":{{}},\"cells\":{cells}}}"));
    }

    private static void AssertOpaqueMimeValues(NotebookDocument document) {
        Assert.Equal(12, document.Cells[0].Outputs[0].Data["application/octet-stream"].GetProperty("offset").GetInt32());
        Assert.Equal(23, document.Cells[1].Attachments["payload.bin"]["application/octet-stream"].GetProperty("offset").GetInt32());
    }
}
