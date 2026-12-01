using System.Management.Automation;
using OfficeIMO.Json;
using OfficeIMO.Workflows.Configuration;

namespace PSWriteOffice.Foundation;

/// <summary>Loads the optional schema argument shared by the configuration test commands.</summary>
internal static class OfficeConfigurationSchema {
    internal static JsonSchema? Load(PSCmdlet cmdlet, string? path) {
        if (path == null) return null;
        try {
            string schemaPath = OfficePath.ResolveInput(cmdlet.SessionState, path, literal: true)[0];
            return OfficeConfigurationValidation.LoadSchema(schemaPath);
        } catch (Exception error) when (error is IOException or InvalidDataException or UnauthorizedAccessException or ArgumentException or FormatException
            or JsonSchemaException or ItemNotFoundException or System.Management.Automation.DriveNotFoundException or ProviderNotFoundException) {
            cmdlet.ThrowTerminatingError(OfficeError.Create(error, "json-schema-load-failed", path,
                error is JsonSchemaException or InvalidDataException ? ErrorCategory.InvalidData : null));
            throw;
        }
    }
}
