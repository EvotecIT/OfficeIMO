using System.Management.Automation;
using OfficeIMO.Json;
using OfficeIMO.Yaml;
using OfficeIMO.Workflows.Configuration;
using PSWriteOffice.Foundation;
using PSWriteOffice.Services;
using PSWriteOffice.Services.Yaml;

namespace PSWriteOffice.Cmdlets.Yaml;

/// <summary>Tests whether YAML files or text load, without changing them, and returns a validation report for each input.</summary>
/// <para>The report's IsValid is true when the input loads and passes any JSON Schema check. Diagnostics holds the error that stopped the
/// load and the warnings the engine recorded, each with Path, Line and Column in Details; JSON Schema findings also carry Document,
/// InstancePath, SchemaPath and Keyword, and the per-document schema results are in NativeReports. -Quiet returns only $true or $false.
/// -Strict applies the specification's exact rules, -Untrusted the engine's limits for files from outside, and -Schema selects how
/// YAML resolves scalar types.</para>
/// <example><summary>Gate a pipeline step on a valid file.</summary>
/// <code>if (-not (Test-OfficeYaml -Path ./values.yaml -Strict -Quiet)) { throw 'values.yaml is not valid YAML.' }</code></example>
/// <example><summary>Report where every broken file fails.</summary>
/// <code>Get-ChildItem ./deploy -Recurse -Filter *.yaml | Test-OfficeYaml |
///     ForEach-Object Diagnostics | Where-Object Severity -eq Error |
///     Select-Object -Property @{ n = 'Path'; e = { $_.Details.Path } }, Location, Code, Message</code></example>
/// <example><summary>Validate a multi-document YAML file with a local JSON Schema.</summary>
/// <code>(Test-OfficeYaml ./release.yaml -JsonSchemaPath ./release.schema.json).NativeReports</code></example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeYaml", DefaultParameterSetName = "Path")]
[OutputType(typeof(OfficeValidationReport), typeof(bool))]
public sealed class TestOfficeYamlCommand : OfficeCmdlet {
    private JsonSchema? _jsonSchema;

    /// <summary>YAML files with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal YAML files, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>YAML text to test.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Native load options or a hashtable of their properties.</summary>
    [Parameter, OfficeOptionsTransformation(typeof(YamlLoadOptions)), ValidateNotNull]
    public YamlLoadOptions? LoadOptions { get; set; }
    /// <summary>Caps every limit at the engine's untrusted defaults.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }
    /// <summary>Applies the YAML specification's exact rules instead of accepting common real-world leniencies.</summary>
    [Parameter]
    public SwitchParameter Strict { get; set; }
    /// <summary>Forces a schema: Failsafe, Json, Core (the default) or Yaml11.</summary>
    [Parameter]
    public YamlSchema? Schema { get; set; }
    /// <summary>A literal FileSystem path to a local JSON Schema file.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? JsonSchemaPath { get; set; }
    /// <summary>Return only $true or $false for each input, as Test-Json does.</summary>
    [Parameter]
    public SwitchParameter Quiet { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() => _jsonSchema = OfficeConfigurationSchema.Load(this, JsonSchemaPath);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        YamlLoadOptions options = OfficeYamlDocuments.BuildLoadOptions(LoadOptions, Untrusted.IsPresent, BoundSwitch(nameof(Strict)), Schema);
        if (ParameterSetName == "Text") {
            Write(null, () => YamlDocument.Parse(Text, options));
            return;
        }
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string source in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal)) {
            Write(source, () => YamlDocument.Load(source, options));
        }
    }

    private void Write(string? path, Func<YamlDocument> load) {
        OfficeValidationReport result;
        try {
            using YamlDocument document = load();
            IReadOnlyList<JsonSchemaValidationResult>? schemaValidation = _jsonSchema == null
                ? null
                : OfficeConfigurationValidation.Validate(document, _jsonSchema);
            result = OfficeConfigurationTestReport.Create(path, "YAML", document.Diagnostics, schemaResults: schemaValidation);
        } catch (YamlException error) {
            result = OfficeConfigurationTestReport.Create(path, "YAML", Array.Empty<OfficeDiagnostic>(), error.ToDiagnostic(), error.Position);
        } catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Yaml) {
            result = OfficeConfigurationTestReport.Create(path, "YAML", Array.Empty<OfficeDiagnostic>(), error.ToDiagnostic(), error.Position ?? default);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            // A file that cannot be read is not a verdict on its YAML; report it and test the rest.
            WriteError(OfficeYamlDocuments.Error(error, path));
            return;
        }
        if (Quiet) WriteObject(result.IsValid);
        else WriteObject(result);
    }
}
