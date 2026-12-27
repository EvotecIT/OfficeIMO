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
    public void TheCmsSignerKeepsToARequiredDigest() {
        byte[] source = Seeded(64, "DigestMethod", Array(new PdfStringObj("SHA256")));
        using X509Certificate2 certificate = CreateCertificate();
        using var sha512 = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate, signingOptions: new CmsSigningOptions { DigestAlgorithm = HashAlgorithmName.SHA512 });
        using var sha256 = new PdfCmsExternalSigner(OfficeSecurityProvider.Default, certificate);
        var options = new PdfExternalSignatureOptions { FieldName = "Sign" };
        Assert.Throws<NotSupportedException>(() => PdfDocument.Load(source).Security.SignExternal(sha512, options));
        Assert.True(PdfSignatureValidator.Validate(PdfDocument.Load(source).Security.SignExternal(sha256, options).Pdf, Provider()).DigestVerified);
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

    /// <summary>Adds an entry to the only signature field, as an authoring tool would write it.</summary>
    private static byte[] WithEntry(byte[] pdf, string key, PdfObject value) {
        var (objects, trailer) = PdfSyntax.ParseObjects(pdf);
        KeyValuePair<int, PdfIndirectObject> field = Assert.Single(objects, item => item.Value.Value is PdfDictionary dictionary &&
            dictionary.Items.TryGetValue("FT", out PdfObject? type) && type is PdfName { Name: "Sig" });
        ((PdfDictionary)field.Value.Value).Items[key] = value;
        return PdfIncrementalObjectWriter.Append(pdf, objects, PdfSyntax.ReadDocumentSecurityInfo(pdf), trailer, new[] { field.Key });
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
