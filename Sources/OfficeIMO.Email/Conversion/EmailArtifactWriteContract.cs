namespace OfficeIMO.Email;

/// <summary>Identifies which bytes were selected for an email artifact write.</summary>
public enum EmailArtifactSourceSelection {
    /// <summary>No artifact was produced because policy blocked the operation.</summary>
    None = 0,
    /// <summary>The unchanged source artifact was emitted byte for byte.</summary>
    PreservedSource = 1,
    /// <summary>The artifact was regenerated from the structured <see cref="EmailDocument"/> model.</summary>
    Regenerated = 2,
    /// <summary>The EML Subject was rewritten while untouched source headers and the MIME body were copied.</summary>
    PreservedSourceWithSubjectEdit = 3
}

/// <summary>Describes the final disposition of known semantic loss.</summary>
public enum EmailConversionLossDisposition {
    /// <summary>No known semantic loss was required by the completed operation.</summary>
    None = 0,
    /// <summary>Known semantic loss was explicitly accepted by the configured policy.</summary>
    Accepted = 1,
    /// <summary>Known semantic loss blocked artifact creation.</summary>
    Blocked = 2
}

/// <summary>Describes how attachment content sources participated in one write.</summary>
public enum EmailAttachmentContentLifetime {
    /// <summary>Attachment sources were not opened because preserved source bytes were reused or writing was blocked.</summary>
    NotAccessed = 0,
    /// <summary>
    /// Attachment streams were opened, consumed, and disposed inside the write operation. The result does not retain
    /// store handles, streams, or attachment payloads.
    /// </summary>
    OperationScoped = 1
}

/// <summary>Stable diagnostic identifiers emitted by artifact preservation and conversion.</summary>
public static class EmailArtifactDiagnosticCodes {
    /// <summary>The preserved source was not selected because the structured model changed.</summary>
    public const string PreservedSourceModelChanged = "EMAIL_RAW_SOURCE_SKIPPED_MODEL_CHANGED";
    /// <summary>A protected wrapper would need an invalidating rewrite.</summary>
    public const string ProtectedContentRewrite = "EMAIL_PROTECTED_CONTENT_REWRITE";
    /// <summary>Source-specific metadata cannot be represented in EML.</summary>
    public const string SourceMetadataNotRepresentedInEml = "EMAIL_SOURCE_METADATA_NOT_REPRESENTED_IN_EML";
    /// <summary>Regenerating EML would lose a MIME container or a part's role within it.</summary>
    public const string MimeStructureNotPreserved = "EMAIL_MIME_STRUCTURE_NOT_PRESERVED";
    /// <summary>Regenerating EML would normalize a structured RFC address list to a flat projection.</summary>
    public const string MimeAddressStructureNotPreserved = "EMAIL_MIME_ADDRESS_STRUCTURE_NOT_PRESERVED";
    /// <summary>A recipient role has no equivalent RFC message header.</summary>
    public const string RecipientRoleNotRepresentedInEml = "EMAIL_RECIPIENT_ROLE_NOT_REPRESENTED_IN_EML";
    /// <summary>A native address lacks the portable SMTP mailbox required for its EML header.</summary>
    public const string NativeAddressUnresolvedForEml = "EMAIL_NATIVE_ADDRESS_UNRESOLVED_FOR_EML";
    /// <summary>Bcc recipients were left out of EML because <see cref="EmailSaveOptions.IncludeBccHeader"/> is off.</summary>
    public const string BccRecipientsOmitted = "EMAIL_BCC_RECIPIENTS_OMITTED";
}
