namespace OfficeIMO.Email;

/// <summary>Stable codes of the findings that applications act on most often.</summary>
public static class EmailDiagnosticCodes {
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
    /// <summary>Signer identity evidence was projected.</summary>
    public const string SmimeSignerIdentity = "EMAIL_SMIME_SIGNER_IDENTITY";
    /// <summary>Signer certificate-chain outcome.</summary>
    public const string SmimeChainStatus = "EMAIL_SMIME_CHAIN_STATUS";
    /// <summary>Signer revocation outcome.</summary>
    public const string SmimeRevocationStatus = "EMAIL_SMIME_REVOCATION_STATUS";
    /// <summary>Signer timestamp outcome.</summary>
    public const string SmimeTimestampStatus = "EMAIL_SMIME_TIMESTAMP_STATUS";
    /// <summary>Verification used an offline/no-download trust policy.</summary>
    public const string SmimeOfflinePolicy = "EMAIL_SMIME_OFFLINE_POLICY";
    /// <summary>Decryption completed before signature verification.</summary>
    public const string SmimeDecryptThenVerify = "EMAIL_SMIME_DECRYPT_THEN_VERIFY";
    /// <summary>The decrypted opaque entity was retained because it was not classified as signed-data.</summary>
    public const string SmimeInnerOpaqueNotSigned = "EMAIL_SMIME_INNER_OPAQUE_NOT_SIGNED";
    /// <summary>A field or section of a mail merge template has no supplied value.</summary>
    public const string MergeMissingValue = "EMAIL_MERGE_MISSING_VALUE";
    /// <summary>Braces in a mail merge template could not be read as a field. They stay in the merged messages.</summary>
    public const string MergeMalformedField = "EMAIL_MERGE_MALFORMED_FIELD";
    /// <summary>A section start in a mail merge template has no matching end.</summary>
    public const string MergeUnmatchedSectionStart = "EMAIL_MERGE_UNMATCHED_SECTION_START";
    /// <summary>A section end in a mail merge template has no matching start.</summary>
    public const string MergeUnmatchedSectionEnd = "EMAIL_MERGE_UNMATCHED_SECTION_END";
    /// <summary>A section end in a mail merge template names a different section than the one that is open.</summary>
    public const string MergeMismatchedSectionEnd = "EMAIL_MERGE_MISMATCHED_SECTION_END";
    /// <summary>A mail merge section starts and ends in different HTML elements that also hold other content.</summary>
    public const string MergeSectionCrossesElements = "EMAIL_MERGE_SECTION_CROSSES_ELEMENTS";
    /// <summary>A mail merge field is in a place where a value could run code or change the markup, such as a script or an event attribute.</summary>
    public const string MergeUnsupportedLocation = "EMAIL_MERGE_UNSUPPORTED_LOCATION";
    /// <summary>A mail merge template has a rich-text body. It is left out when a text or HTML body is available, and cannot be merged otherwise.</summary>
    public const string MergeRichTextBody = "EMAIL_MERGE_RICH_TEXT_BODY";
    /// <summary>The item is signed, encrypted, or not a message, so it cannot be used as a mail merge template.</summary>
    public const string MergeUnsupportedMessage = "EMAIL_MERGE_UNSUPPORTED_MESSAGE";
}
