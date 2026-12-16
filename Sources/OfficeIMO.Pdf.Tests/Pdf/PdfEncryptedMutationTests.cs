using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class PdfEncryptedMutationTests {
    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void PageAttributesAppendWithOwnerAuthorizationAndEnforceUserRestrictions(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        var ownerOptions = new PdfLoadOptions { Password = "owner" };
        var (objects, trailer) = PdfSyntax.ParseObjects(source, ownerOptions);
        PdfReadDocument read = PdfReadDocument.Open(source, ownerOptions);
        int pageNumber = read.Pages[0].ObjectNumber;
        var page = Assert.IsType<PdfDictionary>(objects[pageNumber].Value);
        byte[] payload = { 0, 40, 41, 92, 127, 128, 255 };
        page.Items["PrivateLabel"] = new PdfStringObj("Retained page label");
        var nested = new PdfDictionary();
        nested.Items["Payload"] = new PdfStringObj(payload);
        page.Items["PrivateData"] = nested;
        Assert.True(PdfSyntax.TryCreateDecryptor(objects, trailer, ownerOptions, out PdfStandardSecurityHandler? handler));
        source = PdfIncrementalObjectWriter.Append(source, objects, read.Security, trailer, new[] { pageNumber }, encryptionHandler: handler);
        PdfDocument owner = PdfDocument.Load(source, ownerOptions);
        PdfOperationResult<PdfDocument> rotation = owner.Pages.RotateResult(90, "1");
        Assert.Equal(PdfMutationExecutionMode.AppendOnly, rotation.MutationPlan!.ExecutionMode);
        byte[] rotated = rotation.RequireValue().ToBytes();
        Assert.True(rotated.AsSpan(0, source.Length).SequenceEqual(source));
        AssertProtected(source, rotated);
        byte[] cropped = rotation.RequireValue().Edited(copy => copy.Pages.SetCropBox(10, 20, 200, 300, OfficePageSelector.From(1))).ToBytes();
        Assert.True(cropped.AsSpan(0, rotated.Length).SequenceEqual(rotated));
        AssertProtected(source, cropped);
        Assert.Equal(90, PdfReadDocument.Open(cropped, new PdfLoadOptions { Password = "open" }).Pages[0].RotationDegrees);
        var (afterObjects, _) = PdfSyntax.ParseObjects(cropped, ownerOptions);
        var afterPage = Assert.IsType<PdfDictionary>(afterObjects[pageNumber].Value);
        Assert.Equal("Retained page label", Assert.IsType<PdfStringObj>(afterPage.Items["PrivateLabel"]).Value);
        Assert.Equal(payload, Assert.IsType<PdfStringObj>(Assert.IsType<PdfDictionary>(afterPage.Items["PrivateData"]).Items["Payload"]).RawBytes);
        PdfDocument normalized = rotation.RequireValue().Edited(copy => copy.Pages.NormalizeRotation());
        AssertProtected(source, normalized.ToBytes());
        Assert.Equal(0, PdfReadDocument.Open(normalized.ToBytes(), ownerOptions).Pages[0].RotationDegrees);

        PdfDocument user = PdfDocument.Load(source, new PdfLoadOptions { Password = "open" });
        Assert.False(user.PlanMutation(PdfMutationOperation.ModifyPageAttributes).CanExecute);
        Assert.Throws<PdfMutationBlockedException>(() => user.Pages.Rotate(90, OfficePageSelector.From(1)));
        Assert.Throws<PdfMutationBlockedException>(() => user.Pages.SetCropBox(10, 20, 200, 300, OfficePageSelector.From(1)));
        Assert.Throws<PdfMutationBlockedException>(() => user.Pages.NormalizeRotation());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4, false)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128, false)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256, false)]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4, true)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128, true)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256, true)]
    public void ContentPageAndFormRewritesRetainPasswordSecurity(PdfStandardEncryptionAlgorithm algorithm, bool useUserAuthorization) {
        byte[] source = CreateEncryptedSource(algorithm);
        var options = new PdfLoadOptions {
            Password = useUserAuthorization ? "open" : "owner",
            PermissionPolicy = useUserAuthorization ? PdfPermissionPolicy.IgnoreRestrictions : PdfPermissionPolicy.Enforce
        };
        PdfDocument current = PdfDocument.Load(source, options);
        current = current.TextEditor.ReplaceAll("ORIGINAL", "CHANGED").Document;
        AssertProtected(source, current.ToBytes());
        Assert.Contains("CHANGED", current.Reader.Text());
        current = current.Edited(copy => copy.Stamp.Text("Added stamp"));
        AssertProtected(source, current.ToBytes());
        Assert.Contains("Added stamp", current.Reader.Text());
        current = current.Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(1)));
        AssertProtected(source, current.ToBytes());
        Assert.Equal(90, PdfReadDocument.Open(current.ToBytes(), options).Pages[0].RotationDegrees);
        current = current.Forms.Edit(edit => edit.Create(new PdfFormFieldCreateOptions {
            Name = "Entry", Kind = PdfFormFieldCreationKind.Text, PageNumber = 1,
            X = 20, Y = 20, Width = 120, Height = 30
        })).ToDocument();
        AssertProtected(source, current.ToBytes());
        current = current.Edited(copy => copy.Forms.Fill(new Dictionary<string, string> { ["Entry"] = "Protected value" }));
        AssertProtected(source, current.ToBytes());
        Assert.Equal("Protected value", Assert.Single(PdfReadDocument.Open(current.ToBytes(), options).FormFields).Value);
        current = current.Edited(copy => copy.Forms.Flatten());
        AssertProtected(source, current.ToBytes());
        Assert.Empty(PdfReadDocument.Open(current.ToBytes(), options).FormFields);
        Assert.Contains("Protected value", current.Reader.Text());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void MergeRetainsPrimarySecurityAndReportsActualOutput(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Password = "owner" });
        PdfDocument extra = PdfDocument.Create(pdf => pdf.Content(c => c.Paragraph(p => p.AddText("Imported page"))));
        PdfDocument merged = document.Edited(copy => copy.Append(extra));
        AssertProtected(source, merged.ToBytes());
        Assert.Equal(2, PdfReadDocument.Open(merged.ToBytes(), new PdfLoadOptions { Password = "owner" }).Pages.Count);
        Assert.Contains("Imported page", merged.Reader.Text());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void RedactionRetainsEncryptionWithoutRetainingOriginalText(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Password = "owner" });
        PdfTextMatch match = Assert.Single(document.TextEditor.Find("ORIGINAL"));
        PdfDocument output = document.Edited(copy => copy.Redactions.Apply(new[] { new PdfRedactionArea(1, match.X, match.Y, match.Width, match.Height) }));
        AssertProtected(source, output.ToBytes());
        Assert.DoesNotContain("ORIGINAL", output.Reader.Text());
        Assert.Contains("neighbor", output.Reader.Text());
        Assert.False(output.ToBytes().Take(source.Length).SequenceEqual(source));
        PdfSecurityMutationResult plaintext = output.Security.Decrypt("owner");
        Assert.False(plaintext.IsEncrypted);
        Assert.DoesNotContain("ORIGINAL", plaintext.ToDocument().Reader.Text());
        Assert.DoesNotContain("ORIGINAL", System.Text.Encoding.ASCII.GetString(plaintext.ToDocument().ToBytes()));
    }

    [Fact]
    public void UserRestrictionsStillBlockOrdinaryEditing() {
        byte[] source = CreateEncryptedSource(PdfStandardEncryptionAlgorithm.Aes256);
        PdfDocument document = PdfDocument.Load(source, new PdfLoadOptions { Password = "open" });
        Assert.Throws<PdfPermissionDeniedException>(() => document.TextEditor.ReplaceAll("ORIGINAL", "CHANGED"));
        Assert.Equal(source, document.ToBytes());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.LegacyRc4)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void InterleaveRetainsPrimarySecurityAndAuthenticatedReadback(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        byte[] incoming = PdfDocument.Create().Paragraph(p => p.AddText("Incoming")).ToBytes();
        PdfInterleaveResult output = PdfPageInterleaver.Interleave(new[] {
            new PdfInterleaveSource(source, "Protected") { ReadOptions = new PdfLoadOptions { Password = "owner" } },
            new PdfInterleaveSource(incoming, "Incoming")
        });
        AssertProtected(source, output.ToBytes());
        Assert.Equal(2, output.Pages.Count);
        Assert.Contains("Incoming", output.ToDocument().Reader.Text());
        Assert.True(output.MergeReport.OutputHasEncryption);
    }

    [Fact]
    public void EncryptedInterleaveUsesComposedObjectAndPageBudgets() {
        byte[] source = CreateEncryptedSource(PdfStandardEncryptionAlgorithm.Aes256);
        byte[] incoming = PdfDocument.Create().Paragraph(p => p.AddText("Incoming")).ToBytes();
        var primaryOptions = new PdfLoadOptions {
            Password = "owner",
            Limits = new PdfReadLimits { MaxPages = 1, MaxIndirectObjects = PdfReadDocument.Open(source, new PdfLoadOptions { Password = "owner" }).RawStructure().TotalObjectCount }
        };
        var incomingOptions = new PdfLoadOptions {
            Limits = new PdfReadLimits { MaxPages = 1, MaxIndirectObjects = PdfReadDocument.Open(incoming).RawStructure().TotalObjectCount }
        };
        PdfInterleaveResult output = PdfPageInterleaver.Interleave(new[] {
            new PdfInterleaveSource(source) { ReadOptions = primaryOptions },
            new PdfInterleaveSource(incoming) { ReadOptions = incomingOptions }
        });
        AssertProtected(source, output.ToBytes());
        Assert.Equal(2, output.ToDocument().Reader.Pages().Count);
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void MetadataExemptionAndRewriteBudgetsRemainEffective(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = PdfDocument.Create(pdf => pdf.Content(c => c.Paragraph(p => p.AddText("Protected text"))),
            new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("open") {
                OwnerPassword = "owner", Algorithm = algorithm, EncryptMetadata = false
            })).ToBytes();
        var options = new PdfLoadOptions { Password = "owner" };
        PdfDocument output = PdfDocument.Load(source, options).Edited(copy => { copy.UpdateProperties(new PdfDocumentProperties { Title = "Visible XMP" }, new PdfMetadataUpdateOptions { SynchronizeXmp = true }); copy.Pages.Rotate(90, OfficePageSelector.From(1)); });
        Assert.False(PdfReadDocument.Open(output.ToBytes(), options).Security.EncryptMetadata);
        Assert.Contains("Visible XMP", System.Text.Encoding.ASCII.GetString(output.ToBytes()));
        AssertProtected(source, output.ToBytes());
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => PdfDocumentObjectGraphRewriter.Rewrite(source, options, null, maximumOutputBytes: 100)).LimitName);
        using var cancellation = new System.Threading.CancellationTokenSource();
        cancellation.Cancel();
        Assert.Throws<OperationCanceledException>(() => PdfDocumentObjectGraphRewriter.Rewrite(source, options, null, cancellationToken: cancellation.Token));
        Assert.True(PdfReadDocument.Open(source, options).Security.HasEncryption);
    }

    [Theory]
    [InlineData(PdfStandardPermissions.FillForms, false)]
    [InlineData(PdfStandardPermissions.ModifyContents, false)]
    [InlineData(PdfStandardPermissions.ModifyAnnotations, false)]
    [InlineData(PdfStandardPermissions.ModifyContents | PdfStandardPermissions.ModifyAnnotations, true)]
    public void StructuralFormEditsRequireBothUserPermissions(PdfStandardPermissions permissions, bool allowed) {
        PdfDocument source = PdfDocument.Create().Paragraph(p => p.AddText("Form document"));
        source = source.Forms.Edit(edit => edit.Create(new PdfFormFieldCreateOptions {
            Name = "Original", Kind = PdfFormFieldCreationKind.Text, PageNumber = 1,
            X = 20, Y = 20, Width = 100, Height = 20
        })).ToDocument();
        byte[] protectedSource = source.Security.Encrypt(new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner", Algorithm = PdfStandardEncryptionAlgorithm.Aes256, AllowedPermissions = permissions | PdfStandardPermissions.CopyContents
        }).ToDocument().ToBytes();
        Action<PdfAcroFormEditSession>[] edits = {
            edit => edit.Create(new PdfFormFieldCreateOptions { Name = "New", Kind = PdfFormFieldCreationKind.Text, PageNumber = 1, X = 20, Y = 50, Width = 100, Height = 20 }),
            edit => edit.Rename("Original", "Renamed"),
            edit => edit.Remove("Original")
        };
        foreach (Action<PdfAcroFormEditSession> edit in edits) {
            using PdfDocument user = PdfDocument.Load(protectedSource, new PdfLoadOptions { Password = "open" });
            if (allowed) {
                user.Forms.Edit(edit);
                AssertProtected(protectedSource, user.ToBytes());
            } else {
                Assert.Throws<PdfMutationBlockedException>(() => user.Forms.Edit(edit));
                Assert.Equal(protectedSource, user.ToBytes());
            }
        }
        PdfDocument owner = PdfDocument.Load(protectedSource, new PdfLoadOptions { Password = "owner" });
        Assert.Single(owner.Forms.Edit(edit => edit.Rename("Original", "OwnerRenamed")).ToDocument().Reader.FormFields());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptionProtectionAcceptsMeasuredGeneratedObjectGrowth(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        int count = PdfReadDocument.Open(source, new PdfLoadOptions { Password = "owner" }).RawStructure().TotalObjectCount;
        var options = new PdfLoadOptions { Password = "owner", Limits = new PdfReadLimits { MaxIndirectObjects = count } };
        PdfDocument output = PdfDocument.Load(source, options).Edited(copy => copy.Stamp.Text("Generated stamp"));
        AssertProtected(source, output.ToBytes());
        Assert.Contains("Generated stamp", output.Reader.Text());
        Assert.Equal(count, options.Limits.MaxIndirectObjects);
        Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(output.ToBytes(), options));
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedMergeAccountsForCiphertextStreamGrowth(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateEncryptedSource(algorithm);
        byte[] incoming = PdfDocument.Create().Paragraph(p => p.AddText(string.Join(" ", Enumerable.Range(0, 150).Select(index => "item" + index.ToString("X4"))))).ToBytes();
        int largestIncomingStream = PdfReadDocument.Open(incoming).Objects.Values
            .Where(item => item.Value is PdfStream).Max(item => ((PdfStream)item.Value).Data.Length);
        int largestSourceStream = PdfReadDocument.Open(source, new PdfLoadOptions { Password = "owner" }).Objects.Values
            .Where(item => item.Value is PdfStream).Max(item => (int)((PdfStream)item.Value).Dictionary.Get<PdfNumber>("Length")!.Value);
        Assert.True(largestIncomingStream > largestSourceStream);
        PdfInterleaveResult output = PdfPageInterleaver.Interleave(new[] {
            new PdfInterleaveSource(source) { ReadOptions = new PdfLoadOptions { Password = "owner", Limits = new PdfReadLimits { MaxRawStreamBytes = largestSourceStream } } },
            new PdfInterleaveSource(incoming) { ReadOptions = new PdfLoadOptions { Limits = new PdfReadLimits { MaxRawStreamBytes = largestIncomingStream } } }
        });
        AssertProtected(source, output.ToBytes());
        Assert.Equal(2, output.ToDocument().Reader.Pages().Count);
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedRedactionEvidenceUsesGeneratedCiphertextBudget(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateCompactEncryptedSource(algorithm, includeNeighbor: false);
        var options = new PdfLoadOptions { Password = "owner", Limits = new PdfReadLimits { MaxRawStreamBytes = LargestStoredStream(source) } };
        PdfDocument document = PdfDocument.Load(source, options);
        PdfRedactionPlan plan = document.Redactions.Search(new PdfRedactionSearchOptions().AddLiteral("ORIGINAL"));
        PdfRedactionApplyResult output = document.Redactions.Apply(plan,
            verificationOptions: new PdfRedactionVerificationOptions { RequireCompleteStreamInspection = true }.RequireRemovedText("ORIGINAL"));
        Assert.True(output.IsVerified, output.Evidence.Summary);
        AssertProtected(source, output.ToDocument().ToBytes());
        Assert.DoesNotContain("ORIGINAL", output.ToDocument().Reader.Text());
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedStampUsesGeneratedPlaintextAndCiphertextStreamBudgets(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateCompactEncryptedSource(algorithm);
        var options = new PdfLoadOptions { Password = "owner", Limits = new PdfReadLimits { MaxRawStreamBytes = LargestStoredStream(source) } };
        PdfDocument output = PdfDocument.Load(source, options).Edited(copy => copy.Stamp.Text("A longer generated stamp with additional text"));
        AssertProtected(source, output.ToBytes());
        Assert.Contains("A longer generated stamp", output.Reader.Text());
        Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(output.ToBytes(), options));
    }

    [Theory]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes128)]
    [InlineData(PdfStandardEncryptionAlgorithm.Aes256)]
    public void EncryptedMiddleInsertionUsesGeneratedCiphertextStreamBudget(PdfStandardEncryptionAlgorithm algorithm) {
        byte[] source = CreateCompactEncryptedSource(algorithm, twoPages: true);
        byte[] incoming = PdfDocument.Create().Paragraph(p => p.AddText(string.Join(" ", Enumerable.Range(0, 150).Select(index => "item" + index.ToString("X4"))))).ToBytes();
        int incomingLength = LargestStoredStream(incoming, encrypted: false);
        var options = new PdfLoadOptions { Password = "owner", Limits = new PdfReadLimits { MaxRawStreamBytes = incomingLength } };
        PdfDocument output = PdfDocument.Load(source, options).Edited(copy => copy.Pages.Insert(2, incoming));
        AssertProtected(source, output.ToBytes());
        Assert.Equal(3, output.Reader.Pages().Count);
        Assert.Contains("item0000", output.Reader.Text());
        Assert.Throws<OfficeLimitExceededException>(() => PdfReadDocument.Open(output.ToBytes(), options));
    }

    private static int LargestStoredStream(byte[] pdf, bool encrypted = true) =>
        PdfReadDocument.Open(pdf, new PdfLoadOptions { Password = encrypted ? "owner" : null }).Objects.Values
            .Where(item => item.Value is PdfStream).Max(item => (int)((PdfStream)item.Value).Dictionary.Get<PdfNumber>("Length")!.Value);

    private static byte[] CreateCompactEncryptedSource(PdfStandardEncryptionAlgorithm algorithm, bool twoPages = false, bool includeNeighbor = true) {
        PdfDocument plain = PdfDocument.Create().Paragraph(p => p.AddText("ORIGINAL neighbor"));
        if (twoPages) plain.PageBreak().Paragraph(p => p.AddText("Second page"));
        byte[] source = plain.ToBytes();
        PdfReadDocument read = PdfReadDocument.Open(source);
        source = PdfDocumentObjectGraphRewriter.Rewrite(source, null, null, (objects, security) => {
            foreach (PdfIndirectObject item in objects.Values) {
                if (item.Value is PdfDictionary dictionary && dictionary.Get<PdfName>("Subtype")?.Name == "Type1") dictionary.Items.Remove("ToUnicode");
            }
            foreach (PdfReadPage page in read.Pages) {
                string fontName = new PdfFontResourceCache().GetOrCreate(page.GetFontInspectionResources(), read.Objects).Fonts.Keys.First();
                int number = objects.Keys.Max() + 1;
                objects[number] = new PdfIndirectObject(number, 0, new PdfStream(new PdfDictionary(), PdfEncoding.Latin1GetBytes(
                    "BT /" + fontName + " 12 Tf 50 700 Td (ORIGINAL) Tj" + (includeNeighbor ? " 0 -30 Td (neighbor) Tj" : string.Empty) + " ET\n")));
                ((PdfDictionary)objects[page.ObjectNumber].Value).Items["Contents"] = new PdfReference(number, 0);
            }
            return security.InfoObjectNumber;
        });
        return PdfDocument.Load(source).Security.Encrypt(new PdfStandardEncryptionOptions("open") {
            OwnerPassword = "owner", Algorithm = algorithm
        }).ToDocument().ToBytes();
    }

    private static byte[] CreateEncryptedSource(PdfStandardEncryptionAlgorithm algorithm) =>
        PdfDocument.Create(pdf => pdf.Content(c => c.Paragraph(p => p.AddText("ORIGINAL neighbor"))),
            new PdfCreateOptions().Encryption(new PdfStandardEncryptionOptions("open") {
                OwnerPassword = "owner", Algorithm = algorithm, AllowedPermissions = PdfStandardPermissions.Print
            })).ToBytes();

    private static void AssertProtected(byte[] source, byte[] output) {
        PdfReadDocument before = PdfReadDocument.Open(source, new PdfLoadOptions { Password = "owner" });
        PdfReadDocument user = PdfReadDocument.Open(output, new PdfLoadOptions { Password = "open" });
        Assert.True(user.Security.HasEncryption);
        Assert.Equal(before.Security.EncryptionRevision, user.Security.EncryptionRevision);
        Assert.Equal(before.Security.EncryptionLengthBits, user.Security.EncryptionLengthBits);
        Assert.Equal(before.Security.AllowedStandardPermissions, user.Security.AllowedStandardPermissions);
        Assert.Equal(PdfSyntax.ReadPermanentTrailerIdentifier(before.TrailerRaw), PdfSyntax.ReadPermanentTrailerIdentifier(user.TrailerRaw));
        Assert.Equal(PdfPasswordAuthenticationRole.Owner,
            PdfReadDocument.Open(output, new PdfLoadOptions { Password = "owner" }).Security.PasswordAuthenticationRole);
        Assert.Equal(OfficePasswordFailureReason.Required, Assert.Throws<OfficePasswordException>(() => PdfReadDocument.Open(output)).Reason);
        Assert.Equal(OfficePasswordFailureReason.Incorrect, Assert.Throws<OfficePasswordException>(() => PdfReadDocument.Open(output, new PdfLoadOptions { Password = "wrong" })).Reason);
    }
}
