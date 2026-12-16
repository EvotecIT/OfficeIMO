using System.Management.Automation;
using OfficeIMO.Email;

namespace PSWriteOffice.Cmdlets.Email;

/// <summary>Creates bounded EML, MSG, and TNEF reader settings through ordinary PowerShell parameters.</summary>
/// <example>
///   <summary>Read message diagnostics without retaining attachment payloads.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailLoadOptions -NoAttachmentContent -MaxAttachmentBytes 25MB
/// Open-OfficeEmail -Path .\Message.msg -LoadOptions $options -ReportVariable report</code>
/// </example>
/// <example>
///   <summary>Read untrusted messages with limits.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$options = New-OfficeEmailLoadOptions -MaxInputBytes 25MB -MaxAttachmentBytes 10MB -MaxTotalAttachmentBytes 20MB -MaxMimeDepth 20 -MaxAttachmentCount 50
/// Get-ChildItem -Path .\Quarantine -Filter *.eml | ForEach-Object {
///     $message = Open-OfficeEmail -LiteralPath $_.FullName -LoadOptions $options -ReportVariable report
///     [pscustomobject]@{ Subject = $message.Subject; Diagnostics = $report.NativeDiagnostics }
/// }</code>
///   <para>Caps message size, attachment size and MIME depth before reading quarantined mail.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeEmailLoadOptions", DefaultParameterSetName = "Options")]
[OutputType(typeof(EmailLoadOptions))]
public sealed class NewOfficeEmailLoadOptionsCommand : PSCmdlet {
    /// <summary>Maximum artifact size accepted by the reader.</summary>
    [Parameter(ParameterSetName = "Options")] [ValidateRange(1, long.MaxValue)] public long MaxInputBytes { get; set; } = 256L * 1024L * 1024L;
    /// <summary>Maximum bytes allowed in one MIME header section.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxHeaderBytes { get; set; } = 1024 * 1024;
    /// <summary>Maximum number of header fields in one entity.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxHeaderCount { get; set; } = 10000;
    /// <summary>Maximum MIME entity count.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxPartCount { get; set; } = 10000;
    /// <summary>Maximum nested MIME depth.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxMimeDepth { get; set; } = 64;
    /// <summary>Maximum decoded bytes for one attachment.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long MaxAttachmentBytes { get; set; } = 128L * 1024L * 1024L;
    /// <summary>Maximum aggregate decoded attachment bytes.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long MaxTotalAttachmentBytes { get; set; } = 512L * 1024L * 1024L;
    /// <summary>Maximum embedded-message recursion depth.</summary>
    [Parameter] [ValidateRange(0, int.MaxValue)] public int MaxNestedMessageDepth { get; set; } = 16;
    /// <summary>Do not retain decoded attachment payloads in memory.</summary>
    [Parameter] public SwitchParameter NoAttachmentContent { get; set; }
    /// <summary>Retain original artifact bytes for an explicit lossless write.</summary>
    [Parameter] public SwitchParameter PreserveRawSource { get; set; }
    /// <summary>Maximum CFB directory entries accepted while reading MSG.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxCompoundDirectoryEntries { get; set; } = 65536;
    /// <summary>Maximum aggregate MAPI properties across a message and embedded messages.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxMapiPropertyCount { get; set; } = 100000;
    /// <summary>Maximum aggregate bytes represented by decoded MSG property streams.</summary>
    [Parameter] [ValidateRange(1, long.MaxValue)] public long MaxDecodedPropertyBytes { get; set; } = 512L * 1024L * 1024L;
    /// <summary>Maximum number of TNEF attributes.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxTnefAttributeCount { get; set; } = 100000;
    /// <summary>Maximum aggregate attachment count.</summary>
    [Parameter] [ValidateRange(1, int.MaxValue)] public int MaxAttachmentCount { get; set; } = 10000;

    /// <inheritdoc />
    protected override void ProcessRecord() => WriteObject(new EmailLoadOptions {
        MaxInputBytes = MaxInputBytes,
        MaxHeaderBytes = MaxHeaderBytes,
        MaxHeaderCount = MaxHeaderCount,
        MaxPartCount = MaxPartCount,
        MaxMimeDepth = MaxMimeDepth,
        MaxAttachmentBytes = MaxAttachmentBytes,
        MaxTotalAttachmentBytes = MaxTotalAttachmentBytes,
        MaxNestedMessageDepth = MaxNestedMessageDepth,
        IncludeAttachmentContent = !NoAttachmentContent.IsPresent,
        PreserveRawSource = PreserveRawSource.IsPresent,
        MaxCompoundDirectoryEntries = MaxCompoundDirectoryEntries,
        MaxMapiPropertyCount = MaxMapiPropertyCount,
        MaxDecodedPropertyBytes = MaxDecodedPropertyBytes,
        MaxTnefAttributeCount = MaxTnefAttributeCount,
        MaxAttachmentCount = MaxAttachmentCount
    });
}
