namespace PSWriteOffice.Models.Confluence;

/// <summary>Result returned by Set-OfficeConfluenceManagedSection.</summary>
public enum OfficeConfluenceManagedSectionOutput {
    /// <summary>The section result with before and after hashes and the updated body.</summary>
    Result,
    /// <summary>Only the updated storage body.</summary>
    Body
}
