using System.Management.Automation;
using OfficeIMO.Entities;

namespace PSWriteOffice.Cmdlets.Entities;

/// <summary>Lists registered identifier schemes and their validation rules.</summary>
/// <example><summary>List Polish schemes.</summary><code>Get-OfficeEntityScheme -Country PL</code></example>
/// <example>
///   <summary>Inspect the IBAN scheme.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Get-OfficeEntityScheme -Scheme IBAN</code>
///   <para>Look up a scheme by identifier.</para>
/// </example>
[Cmdlet(VerbsCommon.Get, "OfficeEntityScheme")]
[OutputType(typeof(EntityScheme))]
public sealed class GetOfficeEntitySchemeCommand : PSCmdlet {
    /// <summary>Filter by country code.</summary>
    [Parameter] public string? Country { get; set; }
    /// <summary>Filter by entity kind.</summary>
    [Parameter] public string? Kind { get; set; }
    /// <summary>Filter by scheme identifier.</summary>
    [Parameter(Position = 0)] public string? Scheme { get; set; }

    /// <inheritdoc />
    protected override void ProcessRecord() {
        foreach (var item in EntityCatalog.Default.Schemes) {
            if (Country != null && !Country.Equals(item.Country, StringComparison.OrdinalIgnoreCase)) continue;
            if (Kind != null && !Kind.Equals(item.Kind.ToString(), StringComparison.OrdinalIgnoreCase)) continue;
            if (Scheme != null && !Scheme.Equals(item.Id, StringComparison.OrdinalIgnoreCase)) continue;
            WriteObject(item);
        }
    }
}
