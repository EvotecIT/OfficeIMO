using PSWriteOffice.Foundation;
using System.Management.Automation;
using System.Runtime.InteropServices;
using System.Security;
using OfficeIMO.Confluence;

namespace PSWriteOffice.Cmdlets.Confluence;

/// <summary>Creates an in-memory Confluence Cloud session.</summary>
/// <example>
/// <summary>Create a session using an Atlassian email and API token.</summary>
/// <prefix>PS&gt; </prefix>
/// <code>$session = New-OfficeConfluenceSession -SiteUri 'https://example.atlassian.net/' -UserName 'ada@example.com' -Password (Read-Host -AsSecureString 'API token')</code>
/// <para>Use the Atlassian email as the user name and the API token as the password.</para>
/// </example>
/// <example>
///   <summary>Connect with an OAuth access token.</summary>
///   <prefix>PS&gt; </prefix>
///   <code>$token = Read-Host -Prompt 'OAuth access token' -AsSecureString
/// $session = New-OfficeConfluenceSession -SiteUri 'https://example.atlassian.net/' -AccessToken $token -CloudId $env:CONFLUENCE_CLOUD_ID -ApplicationName 'Status publisher'</code>
///   <para>The Bearer set uses an OAuth 2.0 token and the site's cloud ID.</para>
/// </example>
[Cmdlet(VerbsCommon.New, "OfficeConfluenceSession", DefaultParameterSetName = ParameterSetBasic)]
[OutputType(typeof(ConfluenceSession))]
public sealed class NewOfficeConfluenceSessionCommand : PSCmdlet
{
    private const string ParameterSetBasic = "Basic";
    private const string ParameterSetBearer = "Bearer";

    /// <summary>HTTPS root URI of the Confluence Cloud site.</summary>
    [Parameter(Mandatory = true, Position = 0)]
    public Uri SiteUri { get; set; } = null!;

    /// <summary>Atlassian email for basic authentication.</summary>
    [Parameter(ParameterSetName = ParameterSetBasic)]
    public string? UserName { get; set; }
    /// <summary>API token accepted through the common password binder.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetBasic), OfficePasswordTransformation(PreserveUserName = true)]
    public SecureString Password { get; set; } = null!;

    /// <summary>OAuth access token stored as a secure string.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetBearer)]
    public SecureString AccessToken { get; set; } = null!;

    /// <summary>Atlassian Cloud identifier required for OAuth bearer-token routing.</summary>
    [Parameter(Mandatory = true, ParameterSetName = ParameterSetBearer)]
    [ValidateNotNullOrEmpty]
    public string CloudId { get; set; } = string.Empty;

    /// <summary>Application name sent with requests.</summary>
    [Parameter]
    [ValidateNotNullOrEmpty]
    public string ApplicationName { get; set; } = "PSWriteOffice";

    /// <summary>Per-request timeout in seconds.</summary>
    [Parameter]
    [ValidateRange(1, 3600)]
    public int RequestTimeoutSeconds { get; set; } = 100;

    /// <summary>Maximum retry count for safe read requests. Writes are never retried automatically.</summary>
    [Parameter]
    [ValidateRange(0, 10)]
    public int MaxRetryCount { get; set; } = 3;

    /// <inheritdoc />
    protected override void ProcessRecord()
    {
        if (ParameterSetName == ParameterSetBasic)
            UserName = OfficePasswordTransformationAttribute.ResolveUserName(Password, UserName);
        if (ParameterSetName == ParameterSetBasic && string.IsNullOrWhiteSpace(UserName))
            throw new PSArgumentException("Supply -UserName with the API token for basic authentication.");
        IConfluenceCredentialSource credentialSource = ParameterSetName == ParameterSetBearer
            ? new ConfluenceBearerCredentialSource(ReadSecureString(AccessToken))
            : new ConfluenceBasicCredentialSource(UserName!, Password.ToPlainText()!);
        WriteObject(new ConfluenceSession(credentialSource, new ConfluenceSessionOptions
        {
            SiteUri = SiteUri,
            CloudId = ParameterSetName == ParameterSetBearer ? CloudId : null,
            ApplicationName = ApplicationName,
            RequestTimeout = TimeSpan.FromSeconds(RequestTimeoutSeconds),
            MaxRetryCount = MaxRetryCount
        }));
    }

    private static string ReadSecureString(SecureString value)
    {
        IntPtr pointer = IntPtr.Zero;
        try
        {
            pointer = Marshal.SecureStringToBSTR(value);
            return Marshal.PtrToStringBSTR(pointer);
        }
        finally
        {
            if (pointer != IntPtr.Zero)
            {
                Marshal.ZeroFreeBSTR(pointer);
            }
        }
    }
}
