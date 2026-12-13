using System.Management.Automation;
using OfficeIMO.Json;
using OfficeIMO.Toml;
using OfficeIMO.Workflows.Configuration;
using PSWriteOffice.Foundation;
using PSWriteOffice.Models.Toml;
using PSWriteOffice.Services.Toml;

namespace PSWriteOffice.Cmdlets.Toml;

/// <summary>Tests whether TOML files or text load, without changing them.</summary>
/// <para>Returns $true or $false for each input, as Test-Json does. Detailed returns a result with the error's
/// diagnostic code, message, and 1-based line and column. Loading checks all of TOML 1.1, including duplicate keys and
/// the rules for defining tables; Untrusted applies the engine's limits for files from outside.</para>
/// <para>JsonSchemaPath checks the loaded document against the specified local JSON Schema. Use Detailed to inspect
/// positioned schema findings.</para>
/// <example><summary>Gate a pipeline step on a valid file.</summary>
/// <code>if (-not (Test-OfficeToml -Path ./pyproject.toml)) { throw 'pyproject.toml is not valid TOML.' }</code></example>
/// <example><summary>Report where every broken file fails.</summary>
/// <code>Get-ChildItem ./crates -Recurse -Filter *.toml | Test-OfficeToml -Detailed |
///     Where-Object { -not $_.IsValid } |
///     Select-Object -Property Path, Line, Column, Code, Message</code></example>
/// <example><summary>Validate project settings with a local JSON Schema.</summary>
/// <code>Test-OfficeToml ./pyproject.toml -JsonSchemaPath ./pyproject.schema.json -Detailed</code></example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeToml", DefaultParameterSetName = "Path")]
[OutputType(typeof(bool), typeof(OfficeTomlTestResult))]
public sealed class TestOfficeTomlCommand : OfficeCmdlet {
    private JsonSchema? _jsonSchema;

    /// <summary>TOML files with FileSystem wildcard expansion.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true, ParameterSetName = "Path")]
    [SupportsWildcards, ValidateNotNullOrEmpty]
    public string[] Path { get; set; } = Array.Empty<string>();
    /// <summary>Literal TOML files, including FileInfo.FullName and provider PSPath.</summary>
    [Parameter(Mandatory = true, ValueFromPipelineByPropertyName = true, ParameterSetName = "LiteralPath")]
    [Alias("FullName", "PSPath"), ValidateNotNullOrEmpty]
    public string[] LiteralPath { get; set; } = Array.Empty<string>();
    /// <summary>TOML text to test.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Text"), AllowEmptyString]
    public string Text { get; set; } = string.Empty;
    /// <summary>Caps every limit at the engine's untrusted defaults, for files from outside.</summary>
    [Parameter]
    public SwitchParameter Untrusted { get; set; }
    /// <summary>A literal FileSystem path to a local JSON Schema file.</summary>
    [Parameter, ValidateNotNullOrEmpty]
    public string? JsonSchemaPath { get; set; }
    /// <summary>Return a result with error positions and schema findings instead of a Boolean.</summary>
    [Parameter]
    public SwitchParameter Detailed { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() => _jsonSchema = OfficeConfigurationSchema.Load(this, JsonSchemaPath);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        TomlLoadOptions options = OfficeTomlDocuments.LoadOptions(Untrusted.IsPresent, null);
        if (ParameterSetName == "Text") {
            Write(null, () => TomlDocument.Parse(Text, options));
            return;
        }
        bool literal = ParameterSetName == "LiteralPath";
        foreach (string source in OfficePath.ResolveInputs(this, literal ? LiteralPath : Path, literal)) {
            Write(source, () => TomlDocument.Load(source, options));
        }
    }

    private void Write(string? path, Func<TomlDocument> load) {
        OfficeTomlTestResult result;
        try {
            using TomlDocument document = load();
            IReadOnlyList<JsonSchemaValidationResult>? schemaValidation = _jsonSchema == null
                ? null
                : OfficeConfigurationValidation.Validate(document, _jsonSchema);
            result = new OfficeTomlTestResult(path, schemaValidation: schemaValidation);
        } catch (TomlException error) {
            result = new OfficeTomlTestResult(path, error.ToDiagnostic(), error.Position);
        } catch (OfficeLimitExceededException error) when (error.Owner == OfficeLimitOwners.Toml) {
            result = new OfficeTomlTestResult(path, error.ToDiagnostic(), error.Position ?? default);
        } catch (Exception error) when (error is IOException or UnauthorizedAccessException) {
            // A file that cannot be read is not a verdict on its TOML; report it and test the rest.
            WriteError(OfficeTomlDocuments.Error(error, path));
            return;
        }
        if (Detailed) WriteObject(result);
        else WriteObject(result.IsValid);
    }
}
