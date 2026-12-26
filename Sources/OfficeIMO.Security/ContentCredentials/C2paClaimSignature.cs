using System.Globalization;
using OfficeIMO.Provenance;
using Org.BouncyCastle.Asn1.Cmp;
using Org.BouncyCastle.Asn1.Ocsp;
using Org.BouncyCastle.Asn1.X509;
using Org.BouncyCastle.Crypto;
using Org.BouncyCastle.Crypto.Digests;
using Org.BouncyCastle.Crypto.Engines;
using Org.BouncyCastle.Crypto.Parameters;
using Org.BouncyCastle.Crypto.Signers;
using Org.BouncyCastle.Math;
using Org.BouncyCastle.Ocsp;
using Org.BouncyCastle.Security;
using Org.BouncyCastle.Tsp;
using Org.BouncyCastle.X509;

namespace OfficeIMO.Security;

/// <summary>
/// Validates the COSE_Sign1 signature over one claim (RFC 9052): the signature itself, the signing certificate, the
/// RFC 3161 timestamp and stapled OCSP responses. Everything is offline.
/// </summary>
internal sealed class C2paClaimSignature {
    private const long CoseSign1Tag = 18;
    private const int MaximumChainCertificates = 32;
    internal const int MaximumOcspResponses = 32;
    private static readonly TimeSpan ClockTolerance = TimeSpan.FromMinutes(5);
    private readonly byte[] _claim;
    private readonly C2paTrust _trust;
    private readonly C2paFindings _findings;
    private readonly C2paWorkBudget _budget;
    private readonly DateTime _now;
    private byte[] _protectedBytes = Array.Empty<byte>();
    private object? _unprotected;
    private byte[] _signature = Array.Empty<byte>();
    // An intact timestamp whose authority is not trusted: it explains an expired certificate but proves nothing.
    private DateTime? _untrustedTime;

    internal C2paClaimSignature(byte[] claim, C2paTrust trust, C2paFindings findings, C2paWorkBudget budget, DateTime now) {
        _claim = claim;
        _trust = trust;
        _findings = findings;
        _budget = budget;
        _now = now;
    }

    /// <summary>Validates the signature box content. Extra tokens and responses come from assertions in later manifests.</summary>
    internal void Validate(object? signatureBox, IReadOnlyList<byte[]> assertedTimestamps, IReadOnlyList<byte[]> assertedOcsp) {
        if (signatureBox is not OfficeCborTag { Tag: CoseSign1Tag, Value: List<object?> { Count: 4 } parts } ||
            parts[0] is not byte[] protectedBytes || parts[1] is not Dictionary<object, object?> unprotected ||
            parts[2] != null || parts[3] is not byte[] signature ||
            !OfficeCborReader.TryDecode(protectedBytes, 0, protectedBytes.Length, out object? decoded) ||
            decoded is not Dictionary<object, object?> protectedHeader) {
            _findings.Failure("claimSignature.mismatch", "The claim signature is not a readable detached COSE signature.");
            return;
        }
        _protectedBytes = protectedBytes;
        _unprotected = unprotected;
        _signature = signature;
        if (protectedHeader.ContainsKey(2L) || unprotected.ContainsKey(2L)) {
            _findings.Unverified("algorithm.unsupported", "The claim signature marks a header as critical that this verifier does not know.");
            return;
        }
        if (IsFilled("pad") || IsFilled("pad2")) {
            _findings.Failure("claimSignature.mismatch", "Other data is hidden in the padding of the claim signature.");
        }

        List<X509Certificate>? chain = ReadChain(protectedHeader, unprotected);
        if (chain == null) return;
        X509Certificate signer = chain[0];
        string name = C2paTrust.Name(signer);

        bool? valid = VerifySignature(C2paCbor.Get(protectedHeader, 1L), signer);
        if (valid == null) {
            _findings.Failure("algorithm.unsupported", "The claim signature uses an algorithm or key that C2PA does not allow.");
            return;
        }
        if (valid == false) _findings.Failure("claimSignature.mismatch", "The signature does not match the claim, so the credential was changed after signing.");
        else _findings.Success("claimSignature.validated", "The signature by " + name + " matches the claim.");

        DateTime? attested = ReadTimestamp(assertedTimestamps);
        IReadOnlyList<X509Certificate> path = CheckSigner(signer, chain, name, attested);
        CheckRevocation(path, chain, name, attested, assertedOcsp);
    }

    /// <summary>Padding is not signed, so anything but zeros in it could be changed unnoticed.</summary>
    private bool IsFilled(string label) =>
        C2paCbor.Get(_unprotected, label) is object padding && (padding is not byte[] bytes || bytes.Any(value => value != 0));

    private List<X509Certificate>? ReadChain(object protectedHeader, object unprotected) {
        object key = C2paCbor.Has(protectedHeader, 33L) || C2paCbor.Has(unprotected, 33L) ? 33L : "x5chain";
        bool isProtected = C2paCbor.Has(protectedHeader, key);
        if (isProtected == C2paCbor.Has(unprotected, key)) {
            _findings.Failure("signingCredential.invalid", isProtected
                ? "The claim signature names its certificate twice." : "The claim signature carries no certificate.");
            return null;
        }
        object? value = C2paCbor.Get(isProtected ? protectedHeader : unprotected, key);
        List<object?> encoded = value as List<object?> ?? new List<object?> { value };
        if (encoded.Count > MaximumChainCertificates) throw new C2paLimitException("The claim signature carries too many certificates.");
        try {
            var chain = encoded.Select(item => _trust.Share(C2paTrust.Parse(item as byte[] ?? throw new InvalidDataException()))).ToList();
            if (chain.Count > 0) return chain;
        } catch (InvalidDataException) { }
        _findings.Failure("signingCredential.invalid", "The claim signature carries a certificate that cannot be read.");
        return null;
    }

    private bool? VerifySignature(object? algorithm, X509Certificate signer) {
        if (algorithm is not long id || C2paTrust.CheckKey(signer) != null) return null;
        byte[] signed = SignatureStructure("Signature1", _claim);
        AsymmetricKeyParameter key = signer.GetPublicKey();
        _budget.Hash(signed.Length);
        _budget.SignatureCheck();
        try {
            switch (id, key) {
                case (-7 or -35 or -36, ECPublicKeyParameters ec): {
                    int size = (ec.Parameters.N.BitLength + 7) / 8;
                    if (_signature.Length != size * 2) return false;
                    var verifier = new ECDsaSigner();
                    verifier.Init(false, ec);
                    return verifier.VerifySignature(Digest(id switch { -7 => 256, -35 => 384, _ => 512 }, signed),
                        new BigInteger(1, _signature, 0, size), new BigInteger(1, _signature, size, size));
                }
                case (-37 or -38 or -39, RsaKeyParameters rsa): {
                    int bits = id switch { -37 => 256, -38 => 384, _ => 512 };
                    var verifier = new PssSigner(new RsaEngine(), CreateDigest(bits), CreateDigest(bits), bits / 8);
                    verifier.Init(false, rsa);
                    verifier.BlockUpdate(signed, 0, signed.Length);
                    return verifier.VerifySignature(_signature);
                }
                case (-8, Ed25519PublicKeyParameters ed): {
                    var verifier = new Ed25519Signer();
                    verifier.Init(false, ed);
                    verifier.BlockUpdate(signed, 0, signed.Length);
                    return verifier.VerifySignature(_signature);
                }
                default: return null;
            }
        } catch (Exception exception) when (exception is ArgumentException or CryptoException or InvalidOperationException or ArithmeticException) {
            return false;
        }
    }

    private static IDigest CreateDigest(int bits) => bits switch { 256 => new Sha256Digest(), 384 => new Sha384Digest(), _ => new Sha512Digest() };

    private static byte[] Digest(int bits, byte[] data) => DigestUtilities.DoFinal(CreateDigest(bits), data);

    /// <summary>Builds the COSE Sig_structure: context, protected header, empty external data, payload.</summary>
    private byte[] SignatureStructure(string context, byte[] payload) {
        using var output = new MemoryStream(payload.Length + _protectedBytes.Length + 40);
        output.WriteByte(0x84);
        output.WriteByte((byte)(0x60 | context.Length));
        output.Write(System.Text.Encoding.ASCII.GetBytes(context), 0, context.Length);
        WriteBytes(output, _protectedBytes);
        output.WriteByte(0x40);
        WriteBytes(output, payload);
        return output.ToArray();
    }

    private static void WriteBytes(Stream output, byte[] value) {
        int length = value.Length;
        if (length < 24) output.WriteByte((byte)(0x40 | length));
        else if (length <= byte.MaxValue) { output.WriteByte(0x58); output.WriteByte((byte)length); }
        else if (length <= ushort.MaxValue) { output.WriteByte(0x59); output.WriteByte((byte)(length >> 8)); output.WriteByte((byte)length); }
        else {
            output.WriteByte(0x5A);
            for (int shift = 24; shift >= 0; shift -= 8) output.WriteByte((byte)(length >> shift));
        }
        output.Write(value, 0, length);
    }

    /// <summary>Returns the time of the first timestamp that is intact, matches this claim and comes from a trusted authority.</summary>
    private DateTime? ReadTimestamp(IReadOnlyList<byte[]> asserted) {
        using var encodedSignature = new MemoryStream();
        WriteBytes(encodedSignature, _signature);
        var candidates = new List<(byte[] Token, bool IsResponse, byte[] Payload)>();
        foreach ((string header, bool isResponse) in new[] { ("sigTst2", false), ("sigTst", true) }) {
            if (!C2paCbor.Has(_unprotected, header)) continue;
            List<object?>? tokens = C2paCbor.List(C2paCbor.Get(_unprotected, header), "tstTokens");
            if (tokens is not { Count: 1 } || C2paCbor.Bytes(tokens[0], "val") is not byte[] value) {
                _findings.Information("timeStamp.malformed", "The credential's timestamp cannot be read, so it is ignored.");
                continue;
            }
            candidates.Add((value, isResponse, isResponse ? _claim : encodedSignature.ToArray()));
        }
        candidates.AddRange(asserted.Select(token => (token, false, encodedSignature.ToArray())));
        foreach ((byte[] token, bool isResponse, byte[] payload) in candidates) {
            DateTime? time = ValidateTimestamp(token, isResponse, SignatureStructure("CounterSignature", payload));
            if (time != null) return time;
        }
        return null;
    }

    private DateTime? ValidateTimestamp(byte[] encoded, bool isResponse, byte[] stamped) {
        TimeStampToken token;
        List<X509Certificate> certificates;
        X509Certificate? authority;
        DateTime time;
        try {
            if (isResponse) {
                TimeStampResponse response = new(encoded);
                if (response.Status is not ((int)PkiStatus.Granted or (int)PkiStatus.GrantedWithMods)) throw new TspException("not granted");
                token = response.TimeStampToken ?? throw new TspException("no token");
            } else {
                token = new TimeStampToken(new Org.BouncyCastle.Cms.CmsSignedData(encoded));
            }
            certificates = token.GetCertificates().EnumerateMatches(null).Select(_trust.Share).ToList();
            authority = token.GetCertificates().EnumerateMatches(token.SignerID).Select(_trust.Share).FirstOrDefault();
            time = DateTime.SpecifyKind(token.TimeStampInfo.GenTime, DateTimeKind.Utc);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            _findings.Information("timeStamp.malformed", "The credential's timestamp cannot be read, so it is ignored.");
            return null;
        }
        if (certificates.Count > MaximumChainCertificates) throw new C2paLimitException("The timestamp carries too many certificates.");
        TimeStampTokenInfo info = token.TimeStampInfo;
        string stampedAt = Format(time);
        if (authority == null || C2paTrust.CheckTimestampAuthority(authority) != null || !C2paTrust.IsAllowedDigest(info.MessageImprintAlgOid) ||
            !C2paTrust.IsAllowedDigest(token.ToCmsSignedData().GetSignerInfos().GetSigners().First().DigestAlgorithmID.Algorithm.Id)) {
            _findings.Information("timeStamp.untrusted", "The timestamp has no usable certificate or uses an algorithm that C2PA does not allow, so it is ignored.");
            return null;
        }
        _budget.Hash(stamped.Length);
        _budget.SignatureCheck();
        if (!C2paStore.Same(DigestUtilities.CalculateDigest(info.MessageImprintAlgOid, stamped), info.GetMessageImprintDigest())) {
            _findings.Information("timeStamp.mismatch", "The timestamp was made for different data, so it is ignored.");
            return null;
        }
        try {
            // Also checks that the certificate is for timestamping only and was valid at the stamped time.
            token.Validate(authority);
        } catch (Exception exception) when (exception is not OutOfMemoryException) {
            bool expired = !C2paTrust.IsValidAt(authority, time);
            _findings.Information(expired ? "timeStamp.outsideValidity" : "timeStamp.mismatch", expired
                ? "The timestamp authority's certificate was not valid when it stamped this claim, so the timestamp is ignored."
                : "The timestamp's own signature or certificate is not valid, so it is ignored.");
            return null;
        }
        if (time > _now + ClockTolerance) {
            _findings.Information("timeStamp.mismatch", "The timestamp is in the future (" + stampedAt + "), so it is ignored.");
            return null;
        }
        C2paPath path = _trust.BuildPath(authority, certificates, time, _budget);
        if (path.Status == C2paPathStatus.Trusted) {
            _findings.Success("timeStamp.trusted", "Signed no later than " + stampedAt + ", as confirmed by " + C2paTrust.Name(authority) + ".");
            return time;
        }
        if (path.Status == C2paPathStatus.OutsideValidity) {
            _findings.Information("timeStamp.outsideValidity", "The timestamp authority's certificates were not valid at " + stampedAt + ", so the timestamp is ignored.");
            return null;
        }
        _untrustedTime ??= time;
        _findings.Information("timeStamp.untrusted", "The timestamp of " + stampedAt + " by " + C2paTrust.Name(authority) +
            " is intact, but no supplied trust anchor covers that authority, so the time is not relied on.");
        return null;
    }

    private IReadOnlyList<X509Certificate> CheckSigner(X509Certificate signer, List<X509Certificate> chain, string name, DateTime? attested) {
        DateTime time = attested ?? _now;
        C2paPath path;
        if (_trust.IsAllowed(signer)) {
            path = new C2paPath(C2paTrust.IsValidAt(signer, time) ? C2paPathStatus.Trusted : C2paPathStatus.OutsideValidity, new[] { signer }, null);
        } else {
            string? problem = _trust.CheckSigner(signer);
            if (problem != null) {
                _findings.Failure("signingCredential.invalid", "The certificate of " + name + " does not follow the C2PA rules: " + problem + ".");
                return new[] { signer };
            }
            path = _trust.BuildPath(signer, chain.Skip(1).ToList(), time, _budget);
        }

        if (path.Status == C2paPathStatus.NotTrusted) {
            _findings.Trust("signingCredential.untrusted", _trust.IsConfigured
                ? "The certificate of " + name + " does not lead to a supplied trust anchor" + (path.Problem == null ? "." : ": " + path.Problem + ".")
                : "No trust anchors were supplied, so it is not known whether " + name + " really is the signer.");
        }
        bool insideValidity = path.Status == C2paPathStatus.NotTrusted ? C2paTrust.IsValidAt(signer, time) : path.Status == C2paPathStatus.Trusted;
        if (insideValidity) {
            if (path.Status == C2paPathStatus.Trusted) {
                _findings.Success("signingCredential.trusted", "The certificate of " + name + (path.Certificates.Count == 1
                    ? " is on the allowed list." : " leads to the trust anchor " + C2paTrust.Name(path.Certificates[path.Certificates.Count - 1]) + "."));
            }
        } else if (attested == null && _untrustedTime is DateTime claimed && C2paTrust.IsValidAt(signer, claimed)) {
            _findings.Trust("timeStamp.untrusted", "The certificate of " + name + " is no longer valid. The timestamp of " + Format(claimed) +
                " would cover it, but its authority is not covered by a supplied trust anchor.");
        } else {
            _findings.Failure("claimSignature.outsideValidity", "The certificate of " + name + " was not valid " +
                (attested == null ? "today, and there is no usable timestamp that proves an earlier signing time." : "when the claim was signed at " + Format(time) + "."));
        }
        return path.Certificates;
    }

    private void CheckRevocation(IReadOnlyList<X509Certificate> path, List<X509Certificate> chain, string name, DateTime? attested, IReadOnlyList<byte[]> asserted) {
        var encoded = new List<byte[]>();
        if (C2paCbor.List(C2paCbor.Get(_unprotected, "rVals"), "ocspVals") is List<object?> stapled) encoded.AddRange(stapled.OfType<byte[]>());
        encoded.AddRange(asserted);
        if (encoded.Count == 0) return;
        if (encoded.Count > MaximumOcspResponses) throw new C2paLimitException("The credential carries too many OCSP responses.");
        var responses = new List<BasicOcspResp>();
        foreach (byte[] value in encoded) {
            try {
                var response = new OcspResp(value);
                if (response.Status == OcspRespStatus.Successful && response.GetResponseObject() is BasicOcspResp basic) responses.Add(basic);
            } catch (Exception exception) when (exception is not OutOfMemoryException) { } // An unreadable response proves nothing.
        }

        // Without a trusted path the issuers come from the signature itself: enough to notice a revocation.
        IReadOnlyList<X509Certificate> certificates = path.Count > 1 ? path : chain;
        for (int index = 0; index + 1 < certificates.Count; index++) {
            if (!C2paTrust.IsIssuer(certificates[index + 1], certificates[index], _budget)) break;
            bool? revoked = FindStatus(responses, certificates[index], certificates[index + 1], attested, isSigner: index == 0);
            if (revoked == true) {
                if (index == 0) _findings.Failure("signingCredential.ocsp.revoked", "The certificate of " + name + " was revoked by its issuer.");
                else _findings.Trust("signingCredential.untrusted", "The issuing certificate '" + C2paTrust.Name(certificates[index]) + "' was revoked.");
            } else if (index == 0) {
                if (revoked == false) _findings.Success("signingCredential.ocsp.notRevoked", "The issuer confirmed that the certificate of " + name + " was not revoked.");
                else _findings.Information("signingCredential.ocsp.skipped", "The included OCSP response does not settle whether the certificate of " + name + " was revoked. No online check was made.");
            }
        }
    }

    private bool? FindStatus(List<BasicOcspResp> responses, X509Certificate certificate, X509Certificate issuer, DateTime? attested, bool isSigner) {
        bool? result = null;
        foreach (BasicOcspResp response in responses) {
            try {
                X509Certificate? responder = CertificateRevocationEvaluator.FindOcspResponder(response, issuer, Array.Empty<X509Certificate>());
                _budget.SignatureCheck();
                DateTime producedAt = response.ProducedAt.ToUniversalTime();
                if (responder == null || !C2paTrust.IsValidAt(responder, producedAt) || !response.Verify(responder.GetPublicKey())) continue;
                foreach (SingleResp single in response.Responses) {
                    CertificateID id = single.GetCertID();
                    if (!id.SerialNumber.Equals(certificate.SerialNumber) || !id.MatchesIssuer(issuer)) continue;
                    DateTime thisUpdate = single.ThisUpdate.ToUniversalTime();
                    if (thisUpdate > _now + ClockTolerance) continue;
                    object? status = single.GetCertStatus();
                    if (status is RevokedStatus revoked) {
                        // An issuer that was revoked after the proven signing time was still good when it counted.
                        if (!isSigner && attested < revoked.RevocationTime.ToUniversalTime()) continue;
                        if (!revoked.HasRevocationReason || revoked.RevocationReason != CrlReason.RemoveFromCrl) return true;
                        status = null;
                    }
                    // "Good" counts only for a proven signing time that the response covers.
                    if (status == null && attested is DateTime time &&
                        time <= (single.NextUpdate?.ToUniversalTime() ?? producedAt.AddHours(24))) result = false;
                }
            } catch (Exception exception) when (exception is not (OutOfMemoryException or OperationCanceledException or C2paLimitException)) { } // Proves nothing either.
        }
        return result;
    }

    private static string Format(DateTime time) => time.ToString("yyyy-MM-dd HH:mm:ss 'UTC'", CultureInfo.InvariantCulture);
}
