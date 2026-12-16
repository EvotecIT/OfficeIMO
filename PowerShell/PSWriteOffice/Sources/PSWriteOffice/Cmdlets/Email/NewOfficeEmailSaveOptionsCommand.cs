using System.Management.Automation;
using OfficeIMO;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates deterministic email writer settings through ordinary PowerShell parameters.</summary>
/// <example>
///   <summary>Preserve the original source when possible and keep an existing file.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailSaveOptions -PreserveRawSource -FileConflict Fail
/// $message | Save-OfficeEmail -Path .\Message.eml -SaveOptions $options -ReportVariable report</code>
/// </example>
/// <example>
///   <summary>Convert .msg to .eml with Bcc kept.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailSaveOptions -AllowLoss -IncludeBccHeader
/// $mail = Open-OfficeEmail -Path .\Legal\Hold-0042.msg
/// Save-OfficeEmail -Document $mail -Path .\Legal\Hold-0042.eml -SaveOptions $options</code>
///   <para>Keeps the Bcc header in the archive copy and accepts properties that MIME cannot store.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailSaveOptions", DefaultParameterSetName = "Options")]
[OutputType(typeof(EmailSaveOptions))]
public sealed class NewOfficeEmailSaveOptionsCommand : PSCmdlet {
    /// <summary>Write the message and report known semantic loss instead of blocking it.</summary>
    [Parameter(ParameterSetName = "Options")] public SwitchParameter AllowLoss { get; set; }
    /// <summary>What to do when the destination file exists. Replace is the default; Fail keeps the existing file.</summary>
    [Parameter] [ValidateSet("Replace", "Fail")] public OfficeFileConflictPolicy FileConflict { get; set; } = OfficeFileConflictPolicy.Replace;
    /// <summary>Emit an unchanged preserved source instead of regenerating the artifact when possible.</summary>
    [Parameter] public SwitchParameter PreserveRawSource { get; set; }
    /// <summary>Write Bcc recipients into the message header.</summary>
    [Parameter] public SwitchParameter IncludeBccHeader { get; set; }
    /// <summary>Maximum encoded characters on one Base64 body line.</summary>
    [Parameter] [ValidateRange(4, 996)] public int Base64LineLength { get; set; } = 76;
    /// <summary>Maximum embedded-message write depth.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int MaxNestedMessageDepth { get; set; } = 16;
    /// <summary>Maximum serialized message size in bytes. The default is 1 GiB.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long MaxOutputBytes { get; set; } = OfficeOutputOptions.DefaultMaxOutputBytes;

    /// <inheritdoc />
    protected override void ProcessRecord() {
        if (Base64LineLength % 4 != 0) {
            throw new PSArgumentOutOfRangeException(nameof(Base64LineLength), Base64LineLength, "Base64 line length must be a multiple of four.");
        }

        WriteObject(new EmailSaveOptions {
            LossPolicy = AllowLoss.IsPresent ? OfficeLossPolicy.Report : OfficeLossPolicy.Fail,
            FileConflict = FileConflict,
            PreserveRawSource = PreserveRawSource.IsPresent,
            IncludeBccHeader = IncludeBccHeader.IsPresent,
            Base64LineLength = Base64LineLength,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            MaxOutputBytes = MaxOutputBytes
        });
    }
}
