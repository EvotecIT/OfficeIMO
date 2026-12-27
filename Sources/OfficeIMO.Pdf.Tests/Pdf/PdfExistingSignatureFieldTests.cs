#if NET8_0_OR_GREATER
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using OfficeIMO.Pdf;
using OfficeIMO.Security;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Signing a signature field that the document already has.</summary>
public sealed class PdfExistingSignatureFieldTests {
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void TwoPeopleSignTheFieldsOfAContractInTurn(bool encrypted) {
        var options = new PdfCreateOptions();
        if (encrypted) options.Encryption(new PdfStandardEncryptionOptions("open") { OwnerPassword = "owner", Algorithm = PdfStandardEncryptionAlgorithm.Aes256 });
        byte[] source = PdfDocument.Create(options).Paragraph(paragraph => paragraph.AddText("Page one")).PageBreak()
            .SignatureField("Contract.Buyer").SignatureField("Contract.Seller").ToBytes();
        PdfLoadOptions? load = encrypted ? new PdfLoadOptions { Password = "owner" } : null;
        PdfFormWidget place = Widget(source, "Contract.Buyer", load);
        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);

        byte[] once = PdfDocument.Load(source, load).Security.SignExternal(signer, new PdfExternalSignatureOptions {
            FieldName = "Contract.Buyer",
            VisibleAppearance = new PdfVisibleSignatureAppearanceOptions { Text = "Signed by the buyer", Font = PdfSignatureTestFonts.LoadAppearanceFont() }
        }).Pdf;
        byte[] twice = PdfDocument.Load(once, load).Security.SignExternal(signer, new PdfExternalSignatureOptions { FieldName = "Contract.Seller" }).Pdf;

        Assert.Equal(source, once.Take(source.Length));
        Assert.Equal(once, twice.Take(once.Length));
        PdfSignatureValidationReport report = PdfSignatureValidator.Validate(twice, Provider(), load);
        Assert.True(report.MathematicalSignaturesVerified);
        Assert.True(report.DigestVerified);
        Assert.Equal(new[] { "Contract.Buyer", "Contract.Seller" }, report.Signatures.Select(item => item.Signature.FieldName).OrderBy(name => name, StringComparer.Ordinal));
        Assert.Equal(2, PdfInspector.Inspect(twice, load).FormFields.Count);

        PdfFormWidget signedPlace = Widget(twice, "Contract.Buyer", load);
        Assert.Equal((2, place.X1, place.Y1, place.X2, place.Y2), (signedPlace.PageNumber, signedPlace.X1, signedPlace.Y1, signedPlace.X2, signedPlace.Y2));
        PdfDictionary box = Assert.Single(PdfSyntax.ParseObjects(once, load ?? new PdfLoadOptions()).Map.Values.Select(item => item.Value).OfType<PdfStream>(),
            stream => stream.Dictionary.Get<PdfDictionary>("Resources")?.Get<PdfDictionary>("Font")?.Get<PdfReference>("F1") is not null).Dictionary;
        Assert.Equal(place.Width, Assert.IsType<PdfNumber>(box.Get<PdfArray>("BBox")!.Items[2]).Value, 2);

        var again = Assert.Throws<ArgumentException>(() => PdfDocument.Load(twice, load).Security.PrepareExternalSignature(new PdfExternalSignatureOptions { FieldName = "Contract.Buyer" }));
        Assert.Contains("already signed", again.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void AFieldOfAnotherKindIsRefused() {
        PdfDocument document = PdfDocument.Load(PdfDocument.Create().TextField("Name").ToBytes());
        Assert.Throws<ArgumentException>(() => document.Security.PrepareExternalSignature(new PdfExternalSignatureOptions { FieldName = "Name" }));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SigningAppliesTheLockOfTheField(bool certify) {
        byte[] source = WithEntry(PdfDocument.Create().TextField("Price").TextField("Note").SignatureField("Sign").ToBytes(), "Lock",
            Dictionary(("Type", new PdfName("SigFieldLock")), ("Action", new PdfName("Include")), ("Fields", Array(new PdfStringObj("Price")))));
        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        byte[] signed = PdfDocument.Load(source).Security.SignExternal(signer, new PdfExternalSignatureOptions {
            FieldName = "Sign",
            Profile = certify ? PdfSignatureProfile.Certification : PdfSignatureProfile.Approval,
            CertificationPermission = PdfCertificationPermissionLevel.FormFillingAndSignatures
        }).Pdf;

        PdfSignatureInfo signature = Assert.Single(PdfSignatureValidator.Validate(signed, Provider()).Signatures).Signature;
        Assert.Equal(certify ? 2 : 1, signature.ReferenceCount);
        Assert.Equal(new[] { "Price" }, signature.FieldLock!.Fields);
        Assert.Contains("/TransformMethod /FieldMDP", PdfEncoding.Latin1GetString(signed), StringComparison.Ordinal);
        // Only a certified document accepts later form values, and then not for the locked field.
        if (!certify) return;
        PdfDocument.Load(signed).Forms.AppendRevision(new Dictionary<string, string> { ["Note"] = "Paid" });
        Assert.ThrowsAny<Exception>(() => PdfDocument.Load(signed).Forms.AppendRevision(new Dictionary<string, string> { ["Price"] = "0" }));
    }

    [Theory]
    [InlineData(PdfCertificationPermissionLevel.FormFillingAndSignatures, "Note", true)]
    [InlineData(PdfCertificationPermissionLevel.FormFillingAndSignatures, "Price", false)]
    [InlineData(PdfCertificationPermissionLevel.NoChanges, "Note", false)]
    public void TheCheckerJudgesALaterChangeByTheLockAndTheCertification(PdfCertificationPermissionLevel level, string changed, bool allowed) {
        PdfDictionary fieldLock = Dictionary(("Type", new PdfName("SigFieldLock")), ("Action", new PdfName("Include")), ("Fields", Array(new PdfStringObj("Price"))));
        byte[] source = WithEntry(PdfDocument.Create().TextField("Price").TextField("Note").SignatureField("Sign").ToBytes(), "Lock", fieldLock);
        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        byte[] signed = PdfDocument.Load(source).Security.SignExternal(signer, new PdfExternalSignatureOptions {
            FieldName = "Sign", Profile = PdfSignatureProfile.Certification, CertificationPermission = level,
            VisibleAppearance = new PdfVisibleSignatureAppearanceOptions { Text = "Certified", Font = PdfSignatureTestFonts.LoadAppearanceFont() }
        }).Pdf;
        Assert.True(PdfSignatureValidator.Validate(signed, Provider()).MathematicalSignaturesVerified);

        // The forbidden change is written as another program would, since our own editing refuses it.
        byte[] later = WithFieldEntry(signed, changed, "V", new PdfStringObj("7"));
        if (allowed) {
            PdfDocument filled = PdfDocument.Load(signed);
            filled.Forms.AppendRevision(new Dictionary<string, string> { [changed] = "7" });
            later = filled.ToBytes();
        }
        PdfSignatureMutationReport report = PdfSignatureMutationAnalyzer.Analyze(signed, later, PdfMutationOperation.FillFormFields, new[] { changed });
        PdfSignatureMutationResult result = Assert.Single(report.Signatures);
        Assert.Equal(allowed ? PdfSignatureMutationPermissionStatus.Permitted : PdfSignatureMutationPermissionStatus.Forbidden, result.PermissionStatus);
        Assert.Equal(allowed, report.IsPreservedAppendOnlyMutation);
        Assert.True(result.IsStructurallyPreserved);
        Assert.True(PdfSignatureValidator.Validate(later, Provider()).MathematicalSignaturesVerified);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void AVeryLongChainOfNestedFieldsIsRefusedByTheReadLimit(bool visible) {
        const int depth = 20_000;
        var pdf = new System.Text.StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] >> >>\nendobj\n")
            .Append("2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n");
        for (int index = 4; index < depth + 4; index++) {
            pdf.Append(index).Append(" 0 obj\n<< /T (a)");
            if (index < depth + 3) pdf.Append(" /Kids [").Append(index + 1).Append(" 0 R]");
            pdf.Append(" >>\nendobj\n");
        }
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(depth + 4).Append(" >>\n%%EOF\n");
        byte[] source = PdfEncoding.Latin1GetBytes(pdf.ToString());
        var options = new PdfExternalSignatureOptions { FieldName = "Sign", VisibleAppearance = visible ? new PdfVisibleSignatureAppearanceOptions { Text = "Signed", Font = PdfSignatureTestFonts.LoadAppearanceFont() } : null };
        var refused = Assert.ThrowsAny<Exception>(() => PdfIncrementalUpdater.PrepareExternalSignature(source, options));
        Assert.Equal(nameof(PdfReadLimits.MaxFormFieldDepth), Assert.IsType<OfficeLimitExceededException>(refused).LimitName);
    }

    [Fact]
    public void AVisibleSignatureUsesTheChildPlaceOfAField() {
        byte[] source = PdfDocument.Create().SignatureField("Sign").ToBytes();
        PdfFormWidget place = Widget(source, "Sign", null);
        source = UnderParent(source, "Sign", null, out int widget);

        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        byte[] signed = PdfDocument.Load(source).Security.SignExternal(signer, new PdfExternalSignatureOptions {
            FieldName = "Sign", VisibleAppearance = new PdfVisibleSignatureAppearanceOptions { Text = "Signed", Font = PdfSignatureTestFonts.LoadAppearanceFont() }
        }).Pdf;
        Assert.True(PdfSignatureValidator.Validate(signed, Provider()).MathematicalSignaturesVerified);
        PdfFormWidget signedPlace = Widget(signed, "Sign", null);
        Assert.Equal((place.X1, place.Y1, place.X2, place.Y2), (signedPlace.X1, signedPlace.Y1, signedPlace.X2, signedPlace.Y2));
        Assert.NotNull(((PdfDictionary)PdfSyntax.ParseObjects(signed).Map[widget].Value).Get<PdfDictionary>("AP"));
    }

    [Fact]
    public void ASignedFieldInAGroupIsReportedByItsFullNameAndTheGroupIsNotAPlaceToSign() {
        byte[] source = UnderParent(PdfDocument.Create().SignatureField("Buyer").ToBytes(), "Contract", "Buyer", out _);
        var refused = Assert.Throws<ArgumentException>(() => PdfDocument.Load(source).Security.PrepareExternalSignature(new PdfExternalSignatureOptions { FieldName = "Contract" }));
        Assert.Contains("not a single signature field", refused.Message, StringComparison.Ordinal);

        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        byte[] signed = PdfDocument.Load(source).Security.SignExternal(signer, new PdfExternalSignatureOptions { FieldName = "Contract.Buyer" }).Pdf;
        Assert.Equal("Contract.Buyer", Assert.Single(PdfSignatureValidator.Validate(signed, Provider()).Signatures).Signature.FieldName);
        Assert.Equal("Contract.Buyer", Assert.Single(PdfInspector.Inspect(signed).Security.Signatures).FieldName);

        // The name is the same when a file has so many objects that most are built only when something reads them.
        var (objects, trailer) = PdfSyntax.ParseObjects(signed);
        int first = objects.Keys.Max() + 1;
        for (int number = first; number < first + 40; number++) objects[number] = new PdfIndirectObject(number, 0, Dictionary(("Note", new PdfNumber(number))));
        byte[] large = PdfIncrementalObjectWriter.Append(signed, objects, PdfSyntax.ReadDocumentSecurityInfo(signed), trailer, Enumerable.Range(first, 40).ToArray());
        PdfReadDocument deferred = PdfReadDocument.OpenOwned(large, null, CancellationToken.None);
        Assert.Contains(deferred.Objects.Values, item => !item.IsValueBuilt);
        Assert.Equal("Contract.Buyer", Assert.Single(PdfSyntax.ReadDocumentSecurityInfo(large).Signatures).FieldName);
        Assert.Equal("Contract.Buyer", Assert.Single(deferred.Security.Signatures).FieldName);
    }

    [Fact]
    public void SignatureFieldsNestedBelowTheReadLimitHaveNoName() {
        const int depth = 20_000;
        var pdf = new System.Text.StringBuilder("%PDF-1.7\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R /AcroForm << /Fields [4 0 R] >> >>\nendobj\n")
            .Append("2 0 obj\n<< /Type /Pages /Count 1 /Kids [3 0 R] >>\nendobj\n3 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] >>\nendobj\n");
        for (int index = 4; index < depth + 4; index++) {
            pdf.Append(index).Append(" 0 obj\n<< /FT /Sig /T (a)");
            if (index > 4) pdf.Append(" /Parent ").Append(index - 1).Append(" 0 R");
            pdf.Append(" >>\nendobj\n");
        }
        pdf.Append("trailer\n<< /Root 1 0 R /Size ").Append(depth + 4).Append(" >>\n%%EOF\n");

        PdfDocumentSecurityInfo security = PdfSyntax.ReadDocumentSecurityInfo(PdfEncoding.Latin1GetBytes(pdf.ToString()));

        Assert.Equal(depth, security.SignatureFieldCount);
        Assert.Equal(new PdfReadLimits().MaxFormFieldDepth, security.SignatureFieldNames.Count);
    }

    [Theory]
    [InlineData(1, false, false)]
    [InlineData(2, true, false)]
    [InlineData(3, true, true)]
    public void LaterChangesFollowWhatTheLockStillAllowsInTheDocument(int permission, bool anotherSignature, bool annotations) {
        byte[] source = WithEntry(PdfDocument.Create().TextField("Price").SignatureField("Sign").ToBytes(), "Lock",
            Dictionary(("Action", new PdfName("Include")), ("Fields", Array(new PdfStringObj("Price"))), ("P", new PdfNumber(permission))));
        using X509Certificate2 certificate = CreateCertificate();
        using var signer = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        PdfDocument signed = PdfDocument.Load(PdfDocument.Load(source).Security.SignExternal(signer, new PdfExternalSignatureOptions { FieldName = "Sign" }).Pdf);

        Assert.Equal(anotherSignature, signed.PlanMutation(PdfMutationOperation.PrepareExternalSignature, new[] { "Second" }).CanExecute);
        Assert.Equal(annotations, signed.PlanMutation(PdfMutationOperation.ModifyAnnotations).CanExecute);
        Assert.False(signed.PlanMutation(PdfMutationOperation.RotatePages).CanExecute);
    }

    [Fact]
    public void ALockThatCannotBeReadIsRefused() {
        byte[] source = WithEntry(PdfDocument.Create().SignatureField("Sign").ToBytes(), "Lock", Dictionary(("Action", new PdfName("Include"))));
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).Security.PrepareExternalSignature(new PdfExternalSignatureOptions { FieldName = "Sign" }));
    }

    [Fact]
    public void RequiredSeedValuesMustBeMetAndSuggestionsMayBeIgnored() {
        AssertSeed(1, "Filter", new PdfName("Other.Handler"), "signature handler Other.Handler", options => options.Filter = "Other.Handler");
        AssertSeed(2, "SubFilter", Array(new PdfName("ETSI.CAdES.detached")), "ETSI.CAdES.detached", options => options.SubFilter = PdfExternalSignatureSubFilter.CadesDetached);
        AssertSeed(8, "Reasons", Array(new PdfStringObj("Approved"), new PdfStringObj("Received")), "Approved; Received", options => options.Reason = "Received");
        AssertSeed(64, "DigestMethod", Array(new PdfStringObj("SHA512")), "digest SHA512", meet: null);
        AssertSeed(null, "Cert", Dictionary(("Ff", new PdfNumber(1))), "signing certificate", meet: null);
        AssertSeed(null, "TimeStamp", Dictionary(("Ff", new PdfNumber(1))), "timestamp", meet: null);
        AssertSeed(null, "MDP", Dictionary(("P", new PdfNumber(2))), "certification signature", options => {
            options.Profile = PdfSignatureProfile.Certification;
            options.CertificationPermission = PdfCertificationPermissionLevel.FormFillingAndSignatures;
        });
    }

    [Fact]
    public void AFinishedSignatureMustUseARequiredDigest() {
        byte[] source = Seeded(64, "DigestMethod", Array(new PdfStringObj("SHA256")));
        using X509Certificate2 certificate = CreateCertificate();
        using var sha512 = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate, signingOptions: new CmsSigningOptions { DigestAlgorithm = HashAlgorithmName.SHA512 });
        using var sha256 = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        var options = new PdfExternalSignatureOptions { FieldName = "Sign" };
        var refused = Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).Security.SignExternal(sha512, options));
        Assert.Contains("SHA512", refused.Message, StringComparison.Ordinal);
        Assert.True(PdfSignatureValidator.Validate(PdfDocument.Load(source).Security.SignExternal(sha256, options).Pdf, Provider()).DigestVerified);

        // A prepared file that is stored and finished later is held to the same digest.
        PdfExternalSignaturePreparation preparation = PdfIncrementalUpdater.PrepareExternalSignature(source, options);
        byte[] Sign(PdfCmsExternalSigner signer) => signer.Sign(new PdfExternalSignatureRequest(preparation));
        Assert.Throws<NotSupportedException>(() => PdfIncrementalUpdater.ApplyExternalSignature(preparation.PreparedPdf, Sign(sha512)));
        Assert.True(PdfSignatureValidator.Validate(PdfIncrementalUpdater.ApplyExternalSignature(preparation.PreparedPdf, Sign(sha256)), Provider()).DigestVerified);
    }

    private static void AssertSeed(int? flag, string key, PdfObject value, string message, Action<PdfExternalSignatureOptions>? meet) {
        PdfExternalSignatureOptions Options() => new() { FieldName = "Sign" };
        Exception refused = Assert.ThrowsAny<Exception>(() => PdfDocument.Load(Seeded(flag, key, value)).Security.PrepareExternalSignature(Options()));
        Assert.True(refused is ArgumentException or NotSupportedException, refused.ToString());
        Assert.Contains(message, refused.Message, StringComparison.Ordinal);
        if (meet is not null) {
            PdfExternalSignatureOptions options = Options();
            meet(options);
            PdfDocument.Load(Seeded(flag, key, value)).Security.PrepareExternalSignature(options);
        }
        if (flag.HasValue) PdfDocument.Load(Seeded(0, key, value)).Security.PrepareExternalSignature(Options());
    }

    private static byte[] Seeded(int? flags, string key, PdfObject value) {
        PdfDictionary seed = Dictionary(("Type", new PdfName("SV")), (key, value));
        if (flags.HasValue) seed.Items["Ff"] = new PdfNumber(flags.Value);
        return WithEntry(PdfDocument.Create().SignatureField("Sign").ToBytes(), "SV", seed);
    }

    /// <summary>Puts the only signature field under a parent that carries its type, as an authoring tool can write it.</summary>
    private static byte[] UnderParent(byte[] pdf, string parentName, string? childName, out int childNumber) {
        var (objects, trailer) = PdfSyntax.ParseObjects(pdf);
        KeyValuePair<int, PdfIndirectObject> field = Assert.Single(objects, item => item.Value.Value is PdfDictionary { } dictionary && dictionary.Get<PdfName>("FT")?.Name == "Sig");
        var child = (PdfDictionary)field.Value.Value;
        childNumber = field.Key;
        int parentNumber = objects.Keys.Max() + 1;
        objects[parentNumber] = new PdfIndirectObject(parentNumber, 0, Dictionary(("FT", new PdfName("Sig")), ("T", new PdfStringObj(parentName)), ("Kids", Array(new PdfReference(field.Key, 0)))));
        child.Items.Remove("FT");
        child.Items.Remove("T");
        if (childName is not null) child.Items["T"] = new PdfStringObj(childName);
        child.Items["Parent"] = new PdfReference(parentNumber, 0);
        var changed = new List<int> { parentNumber, field.Key };
        foreach (KeyValuePair<int, PdfIndirectObject> item in objects) {
            PdfDictionary? form = item.Value.Value is PdfDictionary dictionary ? dictionary.Get<PdfDictionary>("AcroForm") ?? dictionary : null;
            if (form?.Get<PdfArray>("Fields") is not { } fields) continue;
            fields.Items[0] = new PdfReference(parentNumber, 0);
            changed.Add(item.Key);
        }
        return PdfIncrementalObjectWriter.Append(pdf, objects, PdfSyntax.ReadDocumentSecurityInfo(pdf), trailer, changed);
    }

    /// <summary>Adds an entry to the only signature field, as an authoring tool would write it.</summary>
    private static byte[] WithEntry(byte[] pdf, string key, PdfObject value) {
        var (objects, trailer) = PdfSyntax.ParseObjects(pdf);
        KeyValuePair<int, PdfIndirectObject> field = Assert.Single(objects, item => item.Value.Value is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("FT", out PdfObject? type) && type is PdfName { Name: "Sig" });
        ((PdfDictionary)field.Value.Value).Items[key] = value;
        return PdfIncrementalObjectWriter.Append(pdf, objects, PdfSyntax.ReadDocumentSecurityInfo(pdf), trailer, new[] { field.Key });
    }

    private static byte[] WithFieldEntry(byte[] pdf, string field, string key, PdfObject value) {
        var (objects, trailer) = PdfSyntax.ParseObjects(pdf);
        KeyValuePair<int, PdfIndirectObject> target = Assert.Single(objects, item => item.Value.Value is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("T", out PdfObject? name) && name is PdfStringObj text && text.Value == field);
        ((PdfDictionary)target.Value.Value).Items[key] = value;
        return PdfIncrementalObjectWriter.Append(pdf, objects, PdfSyntax.ReadDocumentSecurityInfo(pdf), trailer, new[] { target.Key });
    }

    private static PdfDictionary Dictionary(params (string Key, PdfObject Value)[] entries) {
        var dictionary = new PdfDictionary();
        foreach ((string key, PdfObject value) in entries) dictionary.Items[key] = value;
        return dictionary;
    }

    private static PdfArray Array(params PdfObject[] items) {
        var array = new PdfArray();
        array.Items.AddRange(items);
        return array;
    }

    private static PdfFormWidget Widget(byte[] pdf, string name, PdfLoadOptions? load) =>
        Assert.Single(Assert.Single(PdfInspector.Inspect(pdf, load).FormFields, field => field.Name == name).Widgets);

    private static PdfCmsSignatureCryptographyProvider Provider() {
        var options = new CmsVerificationOptions();
        options.CertificateValidation.ChainEvaluator = (_, _) => true;
        return new PdfCmsSignatureCryptographyProvider(OfficeSecurityProvider.Default, options);
    }

    private static X509Certificate2 CreateCertificate() {
        using RSA rsa = RSA.Create(2048);
        return new CertificateRequest("CN=OfficeIMO signature field test", rsa, HashAlgorithmName.SHA256, RSASignaturePadding.Pkcs1)
            .CreateSelfSigned(DateTimeOffset.UtcNow.AddMinutes(-5), DateTimeOffset.UtcNow.AddDays(1));
    }
}
#endif
