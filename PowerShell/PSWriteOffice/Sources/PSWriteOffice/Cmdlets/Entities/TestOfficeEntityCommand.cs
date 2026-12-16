using System.Management.Automation;
using OfficeIMO.Entities;

namespace PSWriteOffice.Cmdlets.Entities;

/// <summary>Checks an identifier against a local scheme and reports its validation status.</summary>
/// <para>Returns the scheme, validity, status and check digit; -IncludeValue adds the value and its normalized and formatted
/// spellings, and -Quiet returns only whether the value is valid.</para>
/// <example><summary>Check a tax number.</summary><code>Test-OfficeEntity -Scheme PL.NIP -Value '5260001246'</code></example>
/// <example><summary>Keep only valid numbers.</summary><code>$numbers | Where-Object { Test-OfficeEntity -Scheme PL.NIP -Value $_ -Quiet }</code></example>
[Cmdlet(VerbsDiagnostic.Test, "OfficeEntity", DefaultParameterSetName = "Result")]
[OutputType(typeof(PSObject), ParameterSetName = new[] { "Result" })]
[OutputType(typeof(bool), ParameterSetName = new[] { "Quiet" })]
public sealed class TestOfficeEntityCommand : PSCmdlet {
    /// <summary>Scheme identifier from Get-OfficeEntityScheme.</summary>
    [Parameter(Mandatory = true)] public string Scheme { get; set; } = null!;
    /// <summary>Identifier to validate.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [AllowEmptyString] public string Value { get; set; } = null!;
    /// <summary>Return the original value and available normalized and formatted spellings.</summary>
    [Parameter(ParameterSetName = "Result")] public SwitchParameter IncludeValue { get; set; }
    /// <summary>Returns whether the value is valid as a Boolean instead of the result.</summary>
    [Parameter(Mandatory = true, ParameterSetName = "Quiet")] public SwitchParameter Quiet { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var result = EntityCatalog.Default.Validate(Scheme, Value);
        if (Quiet) WriteObject(result.IsValid);
        else WriteObject(EntityCommands.Project(result, IncludeValue ? Value : null));
    }
}
