namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterStructureTests {
    private const string Malformed = """
        {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
          {"id":"analysis","cell_type":"code","source":["print(1)",42],"metadata":{},"execution_count":1,"outputs":[]}
        ]}
        """;

    [Fact]
    public async Task InvalidUtf8InsideAStringIsRejectedWhileLoading() {
        // The bad byte follows a character that crosses the boundary of the decoded blocks.
        byte[] bytes = Encoding.UTF8.GetBytes(Malformed.Replace("print(1)", new string('a', 1931) + "\u20ac#", StringComparison.Ordinal));
        using (JupyterDocument.Load(new MemoryStream(bytes))) { }
        bytes[Array.IndexOf(bytes, (byte)'#')] = 0xEC;

        Assert.Throws<OfficeInvalidFileException>(() => JupyterDocument.Load(bytes));
        Assert.Throws<OfficeInvalidFileException>(() => JupyterDocument.Load(new MemoryStream(bytes)));
        await Assert.ThrowsAsync<OfficeInvalidFileException>(() => JupyterDocument.LoadAsync(new MemoryStream(bytes)));
    }

    [Fact]
    public void EscapedHalfOfASurrogatePairReadsAsAReplacementCharacter() {
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(
            Malformed.Replace("print(1)", @"\ud83d \ud83d\ude00 \\ud83d \ude00", StringComparison.Ordinal)));

        Assert.Equal("\ufffd \ud83d\ude00 \\ud83d \ufffd", notebook.Cells[0].Source);
    }

    [Fact]
    public void DefaultSaveRejectsMalformedKnownFieldsBeforeWritingAndAllowsRepair() {
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(Malformed));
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
            JupyterDocument.Load(bytes, new JupyterLoadOptions { RequireValidStructure = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].source");

        using JupyterDocument compatible = JupyterDocument.Load(bytes);
        Assert.Contains(compatible.Diagnostics, finding => finding.Location == "cells[0].source");
        Assert.Throws<OfficeConversionException>(() => compatible.ToBytes(new JupyterSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        using JsonDocument saved = JsonDocument.Parse(compatible.ToBytes(new JupyterSaveOptions { PreserveMalformedSource = true }));
        Assert.Equal(42, saved.RootElement.GetProperty("cells")[0].GetProperty("source")[1].GetInt32());
    }

    [Fact]
    public void FreshlyAuthoredNonJsonMimeValuesMustHaveValidShapeEvenInPreservationMode() {
        using JupyterDocument notebook = JupyterDocument.Create();
        JupyterCell cell = notebook.AddCodeCell("display(result)");
        cell.AddOutput(JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement(new { Label = "result" })
        }));

        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            notebook.ToBytes(new JupyterSaveOptions { PreserveMalformedSource = true, LossPolicy = OfficeLossPolicy.Report }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].outputs[0].data[\"text/plain\"]");

        cell.ClearOutputs();
        cell.AddOutput(JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement(new[] { "one\n", "two" }),
            ["application/vnd.example+json"] = JsonSerializer.SerializeToElement(new { Label = "result" })
        }));
        using JupyterDocument reopened = JupyterDocument.Load(notebook.ToBytes(),
            new JupyterLoadOptions { RequireValidStructure = true });
        JupyterOutput output = Assert.Single(Assert.Single(reopened.Cells).Outputs);
        Assert.Equal("result", output.Data["application/vnd.example+json"].GetProperty("Label").GetString());
    }

    [Theory]
    [InlineData(5, "text/plain")]
    [InlineData(99, "application/octet-stream")]
    public void AppendingAParsedOutputUsesAuthoredValidationAndRetainsValidRawData(int minor, string mime) {
        string input = FormattableString.Invariant($$$"""
            {"nbformat":4,"nbformat_minor":{{{minor}}},"metadata":{},"cells":[
              {"id":"analysis","cell_type":"code","source":"","metadata":{},"execution_count":null,"outputs":[
                {"output_type":"display_data","metadata":{},"data":{"{{{mime}}}":42}},
                {"output_type":"display_data","metadata":{"vendor":{"caption":"recorded"}},"data":{"text/plain":["one\n","two"]}}
              ]}
            ]}
            """);
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(input));
        JupyterCell cell = Assert.Single(notebook.Cells);
        var archive = new JupyterSaveOptions { PreserveMalformedSource = true };
        cell.AddOutput(cell.Outputs[1]);
        using (JsonDocument saved = JsonDocument.Parse(notebook.ToBytes(archive))) {
            JsonElement outputs = saved.RootElement.GetProperty("cells")[0].GetProperty("outputs");
            Assert.Equal(42, outputs[0].GetProperty("data").GetProperty(mime).GetInt32());
            Assert.Equal("recorded", outputs[2].GetProperty("metadata").GetProperty("vendor").GetProperty("caption").GetString());
            Assert.Equal("two", outputs[2].GetProperty("data").GetProperty("text/plain")[1].GetString());
        }

        cell.AddOutput(cell.Outputs[0]);
        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() => notebook.ToBytes(archive));
        OfficeDiagnostic finding = Assert.Single(failure.Report.Diagnostics);
        Assert.Equal($"cells[0].outputs[3].data[\"{mime}\"]", finding.Location);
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
            JupyterDocument.Load(bytes, new JupyterLoadOptions { RequireValidStructure = true }));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == location);

        using JupyterDocument compatible = JupyterDocument.Load(bytes);
        Assert.Contains(compatible.Diagnostics, finding => finding.Location == location);
        compatible.SetMetadata("title", JsonSerializer.SerializeToElement("Edited review"));
        Assert.Throws<OfficeConversionException>(() => compatible.ToBytes());
        using (JsonDocument archival = JsonDocument.Parse(compatible.ToBytes(new JupyterSaveOptions { PreserveMalformedSource = true }))) {
            using JsonDocument original = JsonDocument.Parse(invalid);
            Assert.True(JsonElement.DeepEquals(original.RootElement, archival.RootElement.GetProperty("metadata").GetProperty(name)));
        }

        using JsonDocument replacement = JsonDocument.Parse(name == "kernelspec"
            ? "{\"name\":\"python3\",\"display_name\":\"Python 3\"}"
            : "{\"name\":\"python\",\"codemirror_mode\":{\"name\":\"ipython\"}}");
        compatible.SetMetadata(name, replacement.RootElement);
        using JupyterDocument repaired = JupyterDocument.Load(compatible.ToBytes(),
            new JupyterLoadOptions { RequireValidStructure = true });
        Assert.Equal("Edited review", repaired.Metadata["title"].GetString());
        Assert.Equal(replacement.RootElement.GetProperty("name").GetString(), repaired.Metadata[name].GetProperty("name").GetString());
    }

    [Theory]
    [InlineData("kernelspec", "{\"name\":\"python3\"}", "metadata.kernelspec.display_name")]
    [InlineData("language_info", "{\"name\":\"python\",\"file_extension\":5}", "metadata.language_info.file_extension")]
    public void ArchivalModeCannotSaveAnExplicitlyEditedInvalidKernelOrLanguageValue(string name, string invalid, string location) {
        using JupyterDocument notebook = JupyterDocument.Create();
        using JsonDocument value = JsonDocument.Parse(invalid);
        notebook.SetMetadata(name, value.RootElement);

        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() =>
            notebook.ToBytes(new JupyterSaveOptions { PreserveMalformedSource = true }));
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
            JupyterDocument.Load(source, new JupyterLoadOptions { RequireValidStructure = true }));
        using JupyterDocument compatible = JupyterDocument.Load(source);
        OfficeConversionException save = Assert.Throws<OfficeConversionException>(() => compatible.ToBytes());
        foreach (string path in fieldPaths) {
            Assert.Contains(strict.Report.Diagnostics, finding => finding.Location == path);
            Assert.Contains(compatible.Diagnostics, finding => finding.Location == path);
            Assert.Contains(save.Report.Diagnostics, finding => finding.Location == path);
        }

        using JupyterDocument archival = JupyterDocument.Load(compatible.ToBytes(
            new JupyterSaveOptions { PreserveMalformedSource = true }));
        AssertOpaqueMimeValues(archival);
    }

    [Fact]
    public void FutureMinorVersionPreservesOpaqueSourceMimeValues() {
        var options = new JupyterLoadOptions { RequireValidStructure = true };
        using JupyterDocument future = JupyterDocument.Load(NotebookWithOpaqueMime(99), options);

        future.Cells[1].SetAttachment("note.txt", new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement("notes")
        });

        using JupyterDocument reopened = JupyterDocument.Load(future.ToBytes(), options);
        Assert.Equal(99, reopened.NbFormatMinor);
        AssertOpaqueMimeValues(reopened);
        Assert.Equal("notes", reopened.Cells[1].Attachments["note.txt"]["text/plain"].GetString());
    }

    [Fact]
    public void ArchivalSaveKeepsUntouchedMalformedAttachmentBundlesWhenAnotherAttachmentIsEdited() {
        const string input = """
            {"nbformat":4,"nbformat_minor":5,"metadata":{},"cells":[
              {"id":"notes","cell_type":"markdown","source":"","metadata":{},
               "attachments":{"note.txt":{"text/plain":"old"},"broken.txt":42}}
            ]}
            """;
        using JupyterDocument notebook = JupyterDocument.Load(Encoding.UTF8.GetBytes(input));
        JupyterCell cell = Assert.Single(notebook.Cells);
        cell.SetAttachment("note.txt", new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement("edited")
        });
        var archive = new JupyterSaveOptions { PreserveMalformedSource = true };

        OfficeConversionException failure = Assert.Throws<OfficeConversionException>(() => notebook.ToBytes());
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Location == "cells[0].attachments[\"broken.txt\"]");
        using JsonDocument saved = JsonDocument.Parse(notebook.ToBytes(archive));
        JsonElement attachments = saved.RootElement.GetProperty("cells")[0].GetProperty("attachments");
        Assert.Equal("edited", attachments.GetProperty("note.txt").GetProperty("text/plain").GetString());
        Assert.Equal(42, attachments.GetProperty("broken.txt").GetInt32());

        cell.SetAttachment("broken.txt", new Dictionary<string, JsonElement> {
            ["text/plain"] = JsonSerializer.SerializeToElement(42)
        });
        OfficeConversionException edited = Assert.Throws<OfficeConversionException>(() => notebook.ToBytes(archive));
        Assert.Contains(edited.Report.Diagnostics, finding => finding.Location == "cells[0].attachments[\"broken.txt\"][\"text/plain\"]");
    }

    [Fact]
    public void DiagnosticLocationKeepsItsCellAndMimePathForALongUnicodeAttachmentName() {
        string attachmentName = new string('\u017c', 96) + ".txt";
        byte[] source = JsonSerializer.SerializeToUtf8Bytes(new {
            nbformat = 4,
            nbformat_minor = 5,
            metadata = new { },
            cells = new[] {
                new {
                    id = "notes",
                    cell_type = "markdown",
                    source = "",
                    metadata = new { },
                    attachments = new Dictionary<string, Dictionary<string, int>> {
                        [attachmentName] = new() { ["text/plain"] = 42 }
                    }
                }
            }
        });

        using JupyterDocument notebook = JupyterDocument.Load(source);
        OfficeDiagnostic finding = Assert.Single(notebook.Diagnostics);
        string location = Assert.IsType<string>(finding.Location);
        Assert.StartsWith("cells[0].attachments[\"", location, StringComparison.Ordinal);
        Assert.EndsWith("[\"text/plain\"]", location, StringComparison.Ordinal);
        Assert.InRange(location.Length, 1, 512);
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

    private static void AssertOpaqueMimeValues(JupyterDocument document) {
        Assert.Equal(12, document.Cells[0].Outputs[0].Data["application/octet-stream"].GetProperty("offset").GetInt32());
        Assert.Equal(23, document.Cells[1].Attachments["payload.bin"]["application/octet-stream"].GetProperty("offset").GetInt32());
    }
}
