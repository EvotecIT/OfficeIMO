using System.Management.Automation;
using OfficeIMO.Entities;

namespace PSWriteOffice.Cmdlets.Entities;

/// <summary>Masks recognized identifiers in each input string.</summary>
/// <example><summary>Replace email addresses with labels.</summary><code>Protect-OfficeText -Text $text -Entity Email</code></example>
/// <example>
///   <summary>Mask addresses.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>Protect-OfficeText -Text $text -Entity Email -MaskStyle Fixed</code>
///   <para>Use a fixed character for the whole address.</para>
/// </example>
[Cmdlet(VerbsSecurity.Protect, "OfficeText")]
[OutputType(typeof(string))]
public sealed class ProtectOfficeTextCommand : PSCmdlet {
    private EntityFinder _finder = null!;

    /// <summary>Text to mask.</summary>
    [Parameter(Mandatory = true, Position = 0, ValueFromPipeline = true)]
    [AllowEmptyString] public string Text { get; set; } = null!;
    /// <summary>Entity kinds or scheme IDs. Omit to mask all recognized identifiers.</summary>
    [Parameter] [Alias("Kind", "Scheme")] [ValidateNotNullOrEmpty] public string[]? Entity { get; set; }
    /// <summary>Lowest confidence to mask.</summary>
    [Parameter] [ValidateRange(0.0, 1.0)] public double MinimumConfidence { get; set; } = 0.5;
    /// <summary>Replacement style. Partial preserves the part allowed by the scheme.</summary>
    [Parameter] public EntityMaskStyle MaskStyle { get; set; }
    /// <summary>Secret key for deterministic pseudonyms.</summary>
    [Parameter] [ValidateNotNullOrEmpty] public byte[]? PseudonymKey { get; set; }

    /// <inheritdoc />
    protected override void BeginProcessing() => _finder = EntityCommands.Finder(Entity, MinimumConfidence);

    /// <inheritdoc />
    protected override void ProcessRecord() {
        var options = new EntityMaskOptions { Style = MaskStyle, PseudonymKey = PseudonymKey };
        options.Sensitivities.Add(EntitySensitivity.Organizational);
        options.Sensitivities.Add(EntitySensitivity.Public);
        WriteObject(EntityMasker.Mask(Text, EntityCommands.Find(_finder, Text), options));
    }
}
