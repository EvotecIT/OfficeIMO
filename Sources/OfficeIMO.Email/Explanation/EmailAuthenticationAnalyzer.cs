namespace OfficeIMO.Email;

/// <summary>Verifies signatures through the existing DKIM and ARC verifiers and compares them with what header fields state.</summary>
internal static class EmailAuthenticationAnalyzer {
    private const EmailExplanationArea Area = EmailExplanationArea.Authentication;

    internal static async Task<EmailAuthenticationSummary> AnalyzeAsync(EmailDocument document, string? fromDomain,
        EmailExplanationOptions options, EmailFindingCollector findings, CancellationToken cancellationToken) {
        List<EmailAuthenticationClaim> claims = ReadClaims(document, options, findings);
        ReportFailingClaims(claims, fromDomain, findings);

        if (options.KeyResolver == null || options.SignatureVerifier == null) {
            findings.Gap(Area, "No signature was verified here because no key resolver and signature verifier were supplied.");
            return new EmailAuthenticationSummary(EmailSignatureVerificationStatus.NotRequested, null, null, claims);
        }
        if (document.Format != EmailFileFormat.Eml || document.RawSource == null) {
            findings.Gap(Area, "No signature was verified here because the original message bytes are not available. " +
                "Load an EML message with PreserveRawSource enabled.");
            return new EmailAuthenticationSummary(EmailSignatureVerificationStatus.SourceUnavailable, null, null, claims);
        }
        if (document.RawSourceModelFingerprint != null && !EmailDocumentStateFingerprint.Matches(document, document.RawSourceModelFingerprint)) {
            findings.Gap(Area, "No signature was verified here because the message was edited after it was loaded.");
            return new EmailAuthenticationSummary(EmailSignatureVerificationStatus.SourceUnavailable, null, null, claims);
        }

        EmailDkimVerificationResult dkim = await EmailDkim.VerifyAsync(document.RawSource, options.KeyResolver, options.SignatureVerifier,
            options.Authentication, cancellationToken).ConfigureAwait(false);
        EmailArcVerificationResult arc = await EmailArc.VerifyAsync(document.RawSource, options.KeyResolver, options.SignatureVerifier,
            options.Authentication, cancellationToken).ConfigureAwait(false);
        foreach (EmailDiagnostic diagnostic in dkim.Diagnostics.Concat(arc.Diagnostics)) {
            if (diagnostic.Severity != OfficeDiagnosticSeverity.Information) findings.Gap(Area, diagnostic.Message);
        }
        ReportDkim(dkim, fromDomain, findings);
        ReportArc(arc, findings);
        ReportConflicts(claims, dkim, findings);
        return new EmailAuthenticationSummary(EmailSignatureVerificationStatus.Performed, dkim, arc, claims);
    }

    private static List<EmailAuthenticationClaim> ReadClaims(EmailDocument document, EmailExplanationOptions options,
        EmailFindingCollector findings) {
        var claims = new List<EmailAuthenticationClaim>();
        for (int index = 0; index < document.Headers.Count; index++) {
            EmailHeader header = document.Headers[index];
            string? name = header.Name.Equals("Authentication-Results", StringComparison.OrdinalIgnoreCase) ? "Authentication-Results"
                : header.Name.Equals("ARC-Authentication-Results", StringComparison.OrdinalIgnoreCase) ? "ARC-Authentication-Results" : null;
            if (name == null) continue;
            if (claims.Count >= options.MaxAuthenticationHeaders) {
                findings.Gap(Area, "The message has more Authentication-Results header fields than the configured limit; the lowest were not read.");
                break;
            }
            EmailAuthenticationClaim claim = EmailAuthenticationResultsParser.Parse(name, index, header.RawValue ?? header.Value);
            if (claim.WasTruncated) findings.Gap(Area, "An Authentication-Results header field is too long to be read completely.");
            else if (claim.IsMalformed) findings.Gap(Area, "An Authentication-Results header field is damaged, so some of it was left out.");
            claims.Add(claim);
        }
        return claims;
    }

    // A forwarder that resends a message fails SPF, and often one of its signatures, while DMARC still passes.
    private static void ReportFailingClaims(List<EmailAuthenticationClaim> claims, string? fromDomain, EmailFindingCollector findings) {
        // The same server states the same result in Authentication-Results and in ARC-Authentication-Results.
        var failures = claims
            .SelectMany(claim => claim.Results.Where(result => result.Result is "fail" or "softfail" or "hardfail")
                .Select(result => (Claim: claim, Result: result, Domain: FindDomain(result))))
            .GroupBy(item => (Server: item.Claim.AuthenticationServer?.ToLowerInvariant(), item.Result.Method, item.Result.Result,
                Domain: item.Domain?.ToLowerInvariant()));
        foreach (var group in failures) {
            (EmailAuthenticationClaim claim, EmailAuthenticationClaimResult result, string? domain) = group.First();
            bool dmarcPassed = result.Method is "spf" or "dkim" && group.All(item => PassedDmarc(claims, item.Claim, fromDomain));
            findings.Add("EMAIL_AUTH_CLAIM_FAILED", Area,
                dmarcPassed ? OfficeDiagnosticSeverity.Information : OfficeDiagnosticSeverity.Warning, EmailFindingBasis.HeaderClaim,
                "A header field states that the " + EmailFindingCollector.Clean(result.Method.ToUpperInvariant()) +
                (dmarcPassed
                    ? " check failed at another server, which also states that DMARC passed. This was not checked here."
                    : " check failed at another server. This was not checked here."),
                Location(claim.HeaderIndex), ("header", claim.HeaderName), ("server", claim.AuthenticationServer),
                ("result", result.Method + "=" + result.Result), ("reason", result.Reason == null ? null : EmailLinkTarget.Redact(result.Reason)),
                ("domain", domain), ("occurrences", group.Count().ToString(CultureInfo.InvariantCulture)));
        }
    }

    /// <summary>True when the server of a claim states that DMARC passed for the author's domain and nowhere that it failed.</summary>
    private static bool PassedDmarc(List<EmailAuthenticationClaim> claims, EmailAuthenticationClaim claim, string? fromDomain) {
        EmailAuthenticationClaimResult[] dmarc = claims
            .Where(other => other == claim || claim.AuthenticationServer != null &&
                string.Equals(other.AuthenticationServer, claim.AuthenticationServer, StringComparison.OrdinalIgnoreCase))
            .SelectMany(other => other.Results).Where(result => result.Method == "dmarc").ToArray();
        return dmarc.Length > 0 && dmarc.All(result => {
            string? domain = result.Properties.FirstOrDefault(property => property.Name == "header.from")?.Value;
            return result.Result == "pass" && (domain == null || fromDomain != null &&
                EmailHost.AreRelated(EmailHost.Normalize(domain.Substring(domain.LastIndexOf('@') + 1)), fromDomain));
        });
    }

    private static void ReportDkim(EmailDkimVerificationResult dkim, string? fromDomain, EmailFindingCollector findings) {
        if (dkim.Signatures.Count == 0) {
            if (dkim.Diagnostics.All(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Information)) {
                findings.Information("EMAIL_AUTH_DKIM_NONE", Area, EmailFindingBasis.MessageContent,
                    "The message has no DKIM signature.", "headers");
            }
            return;
        }
        foreach (EmailDkimSignatureResult signature in dkim.Signatures) {
            string location = Location(signature.HeaderIndex);
            if (signature.Result == EmailDkimResult.Fail) {
                findings.Warning("EMAIL_AUTH_DKIM_FAILED", Area, EmailFindingBasis.VerifiedHere,
                    "A DKIM signature was checked here and does not match. The message was changed after it was signed, the signature expired, or it is not genuine.",
                    location, ("domain", signature.Domain), ("selector", signature.Selector),
                    ("reason", signature.FailureReason.ToString()), ("details", signature.Message));
            } else if (!signature.IsPass) {
                findings.Information("EMAIL_AUTH_DKIM_NOT_VERIFIED", Area, EmailFindingBasis.VerifiedHere,
                    "A DKIM signature could not be verified here, so it says nothing about the message.",
                    location, ("domain", signature.Domain), ("selector", signature.Selector),
                    ("result", signature.Result.ToString()), ("reason", signature.FailureReason.ToString()), ("details", signature.Message));
            } else {
                findings.Information("EMAIL_AUTH_DKIM_PASSED", Area, EmailFindingBasis.VerifiedHere,
                    "A DKIM signature was verified here. It shows that the signing domain sent the signed content, not that the content is trustworthy.",
                    location, ("domain", signature.Domain), ("selector", signature.Selector));
                if (signature.UnsignedBodyBytes > 0) {
                    findings.Warning("EMAIL_AUTH_DKIM_PARTIAL_BODY", Area, EmailFindingBasis.VerifiedHere,
                        "A valid DKIM signature covers only the beginning of the body. Anyone could have added the rest.",
                        location, ("domain", signature.Domain),
                        ("unsignedBytes", signature.UnsignedBodyBytes.ToString(CultureInfo.InvariantCulture)));
                }
            }
        }
        string[] passing = dkim.Signatures.Where(signature => signature.IsPass && signature.Domain != null)
            .Select(signature => signature.Domain!).Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
        if (fromDomain != null && passing.Length > 0 && !passing.Any(domain => EmailHost.AreRelated(EmailHost.Normalize(domain), fromDomain))) {
            findings.Information("EMAIL_AUTH_DKIM_OTHER_DOMAIN", Area, EmailFindingBasis.VerifiedHere,
                "The verified DKIM signatures belong to other domains than the From address, so they do not confirm the author.",
                "headers/from", ("fromDomain", fromDomain), ("signingDomains", string.Join(", ", passing)));
        }
    }

    private static void ReportArc(EmailArcVerificationResult arc, EmailFindingCollector findings) {
        string? newest = arc.Sets.Count == 0 ? null : arc.Sets[arc.Sets.Count - 1].Seal?.Domain;
        if (arc.Status == EmailArcChainStatus.Fail) {
            findings.Warning("EMAIL_AUTH_ARC_FAILED", Area, EmailFindingBasis.VerifiedHere,
                "The ARC chain that records earlier authentication results was checked here and is broken.",
                "headers/arc", ("reason", arc.FailureReason.ToString()), ("details", arc.Message));
        } else if (arc.Status == EmailArcChainStatus.Pass) {
            findings.Information("EMAIL_AUTH_ARC_PASSED", Area, EmailFindingBasis.VerifiedHere,
                "The ARC chain was verified here. The results it records are only as reliable as the servers that sealed it.",
                "headers/arc", ("sealedBy", newest), ("sets", arc.Sets.Count.ToString(CultureInfo.InvariantCulture)));
        } else if (arc.Status == EmailArcChainStatus.NotVerified) {
            findings.Information("EMAIL_AUTH_ARC_NOT_VERIFIED", Area, EmailFindingBasis.VerifiedHere,
                "The ARC chain could not be verified here.", "headers/arc", ("reason", arc.FailureReason.ToString()), ("details", arc.Message));
        }
    }

    // A forwarder can change a message after an honest check, so a conflict is evidence, not proof of a forged field.
    private static void ReportConflicts(List<EmailAuthenticationClaim> claims, EmailDkimVerificationResult dkim, EmailFindingCollector findings) {
        // Authentication-Results and ARC-Authentication-Results of one server repeat the same statement.
        var reported = new HashSet<(string?, string)>();
        foreach (EmailAuthenticationClaim claim in claims) {
            foreach (EmailAuthenticationClaimResult result in claim.Results) {
                if (result.Method != "dkim" || result.Result != "pass") continue;
                string? domain = FindDomain(result);
                if (domain == null) continue;
                string host = EmailHost.Normalize(domain);
                EmailDkimSignatureResult[] same = dkim.Signatures
                    .Where(signature => signature.Domain != null && IsSigner(EmailHost.Normalize(signature.Domain), host, result)).ToArray();
                // Forwarders remove signatures that earlier ARC sets still describe.
                if (same.Length == 0 && claim.ArcInstance != null) continue;
                bool contradicted = same.Length == 0
                    ? dkim.Diagnostics.All(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Information)
                    : same.All(signature => signature.Result == EmailDkimResult.Fail);
                if (!contradicted || !reported.Add((claim.AuthenticationServer?.ToLowerInvariant(), host))) continue;
                findings.Warning("EMAIL_AUTH_CLAIM_CONFLICT", Area, EmailFindingBasis.VerifiedHere,
                    same.Length == 0
                        ? "A header field states that a DKIM signature passed, but the message has no signature from that domain."
                        : "A header field states that a DKIM signature passed, but the same signature failed here.",
                    Location(claim.HeaderIndex), ("header", claim.HeaderName), ("server", claim.AuthenticationServer), ("domain", domain));
            }
        }
    }

    // header.d names the signing domain itself. header.i can name a subdomain of it.
    private static bool IsSigner(string signer, string claimed, EmailAuthenticationClaimResult result) =>
        signer.Equals(claimed, StringComparison.OrdinalIgnoreCase) || result.Properties.All(property => property.Name != "header.d") &&
        claimed.EndsWith("." + signer, StringComparison.OrdinalIgnoreCase);

    private static string? FindDomain(EmailAuthenticationClaimResult result) {
        string[] names = result.Method == "dkim"
            ? new[] { "header.d", "header.i" }
            : new[] { "header.from", "smtp.mailfrom", "smtp.helo", "header.d" };
        foreach (string name in names) {
            string? value = result.Properties.FirstOrDefault(property => property.Name == name)?.Value;
            if (string.IsNullOrEmpty(value)) continue;
            return value!.Substring(value.LastIndexOf('@') + 1);
        }
        return null;
    }

    private static string Location(int headerIndex) => "headers[" + headerIndex.ToString(CultureInfo.InvariantCulture) + "]";
}
