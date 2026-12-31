using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public class OfficeColorSpaceConverterTests {
    [Fact]
    public void MatrixTrcIccProfile_SynthesizesBoundedInverseOutputTransform() {
        Assert.True(OfficeIccColorProfile.TryCreate(
            PdfIccProfiles.SrgbIec6196621,
            out OfficeIccColorProfile? profile));
        OfficeColor source = OfficeColor.FromRgb(42, 117, 203);

        Assert.True(profile!.HasOutputTransform);
        Assert.True(profile.TryConvertToDevice(
            source,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out double[] components));
        Assert.Equal(3, components.Length);
        Assert.True(profile.TrySoftProof(
            source,
            OfficeIccRenderingIntent.RelativeColorimetric,
            out OfficeColor proofed));
        Assert.InRange(Math.Abs(proofed.R - source.R), 0, 2);
        Assert.InRange(Math.Abs(proofed.G - source.G), 0, 2);
        Assert.InRange(Math.Abs(proofed.B - source.B), 0, 2);
    }

    [Fact]
    public void MatrixTrcIccProfile_DoesNotInvertDiscontinuousParametricCurves() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        int curveOffset = FindTagOffset(profileBytes, "rTRC");
        WriteSignature(profileBytes, curveOffset, "para");
        Array.Clear(profileBytes, curveOffset + 4, 8);
        profileBytes[curveOffset + 9] = 4;
        WriteS15Fixed16(profileBytes, curveOffset + 12, 1D);
        WriteS15Fixed16(profileBytes, curveOffset + 16, 1D);
        WriteS15Fixed16(profileBytes, curveOffset + 20, 0D);
        WriteS15Fixed16(profileBytes, curveOffset + 24, 1D);
        WriteS15Fixed16(profileBytes, curveOffset + 28, 0.5D);
        WriteS15Fixed16(profileBytes, curveOffset + 32, 0.1D);
        WriteS15Fixed16(profileBytes, curveOffset + 36, 0D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.False(profile!.HasOutputTransform);
        Assert.False(profile.TryConvertToDevice(OfficeColor.Red, out _));
    }

    [Fact]
    public void CalibratedRgb_AppliesGammaAndColumnMajorMatrix() {
        OfficeColor color = OfficeColorSpaceConverter.FromCalibratedRgb(
            0.5D,
            0.25D,
            0.75D,
            0.95047D,
            1D,
            1.08883D,
            gamma: new[] { 2D, 2D, 2D },
            matrix: new[] {
                0.4124564D, 0.2126729D, 0.0193339D,
                0.3575761D, 0.7151522D, 0.119192D,
                0.1804375D, 0.072175D, 0.9503041D
            });

        Assert.InRange(color.R, 136, 138);
        Assert.InRange(color.G, 70, 72);
        Assert.InRange(color.B, 197, 199);
    }

    [Fact]
    public void LabAndCmyk_ProduceStableSrgbPrimaries() {
        OfficeColor labRed = OfficeColorSpaceConverter.FromLab(53.24D, 80.09D, 67.2D);
        OfficeColor cmykRed = OfficeColorSpaceConverter.FromCmyk(0D, 1D, 1D, 0D);

        Assert.InRange(labRed.R, 245, 255);
        Assert.InRange(labRed.G, 0, 15);
        Assert.InRange(labRed.B, 0, 15);
        // DeviceCMYK follows the SWOP process-solid appearance: magenta plus yellow is press red.
        Assert.Equal(OfficeColor.FromRgb(237, 28, 36), cmykRed);
    }

    [Fact]
    public void IccMatrixProfile_ParsesAndConvertsThroughEmbeddedTrcs() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.Equal(3, profile!.ComponentCount);
        Assert.True(profile.TryConvert(new[] { 0.25D, 0.5D, 0.75D }, out OfficeColor color));
        Assert.InRange(color.R, 65, 75);
        Assert.InRange(color.G, 120, 140);
        Assert.InRange(color.B, 185, 205);
    }

    [Fact]
    public void IccMatrixProfile_RejectsUnsupportedOrMalformedProfiles() {
        byte[] cmykProfile = PdfIccProfiles.SrgbIec6196621;
        cmykProfile[16] = (byte)'C';
        cmykProfile[17] = (byte)'M';
        cmykProfile[18] = (byte)'Y';
        cmykProfile[19] = (byte)'K';
        byte[] badSignature = PdfIccProfiles.SrgbIec6196621;
        badSignature[36] = (byte)'x';
        byte[] authoredLutTransform = PdfIccProfiles.SrgbIec6196621;
        RenameTag(authoredLutTransform, "desc", "A2B0");
        byte[] deviceLinkProfile = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(deviceLinkProfile, 12, "link");

        Assert.False(OfficeIccColorProfile.TryCreate(cmykProfile, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(badSignature, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(authoredLutTransform, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(deviceLinkProfile, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(null!, out _));
    }

    [Fact]
    public void IccMatrixProfile_AcceptsOutputDeviceClass() {
        byte[] outputProfile = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(outputProfile, 12, "prtr");

        Assert.True(OfficeIccColorProfile.TryCreate(outputProfile, out OfficeIccColorProfile? profile));
        Assert.NotNull(profile);
        Assert.True(profile!.TrySoftProof(OfficeColor.CornflowerBlue, out _));
    }

    [Fact]
    public void IccMatrixProfile_AppliesParametricCurves() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        int curveOffset = FindTagOffset(profileBytes, "rTRC");
        WriteSignature(profileBytes, curveOffset, "para");
        Array.Clear(profileBytes, curveOffset + 4, 8);
        WriteS15Fixed16(profileBytes, curveOffset + 12, 2D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(new[] { 0.5D, 0.5D, 0.5D }, out OfficeColor color));
        Assert.InRange(color.R, 130, 145);
        Assert.InRange(color.G, 130, 145);
        Assert.InRange(color.B, 130, 145);
    }

    [Fact]
    public void IccMatrixProfile_RejectsUndefinedOrNonfiniteParametricCurves() {
        for (int functionType = 1; functionType <= 4; functionType++) {
            byte[] undefinedProfile = PdfIccProfiles.SrgbIec6196621;
            int curveOffset = FindTagOffset(undefinedProfile, "rTRC");
            WriteSignature(undefinedProfile, curveOffset, "para");
            Array.Clear(undefinedProfile, curveOffset + 4, 8);
            undefinedProfile[curveOffset + 9] = (byte)functionType;
            double[] parameters = functionType switch {
                1 => new[] { 0.5D, -1D, 0.5D },
                2 => new[] { 0.5D, -1D, 0.5D, 0D },
                3 => new[] { 0.5D, -1D, 0.5D, 1D, 0.5D },
                _ => new[] { 0.5D, -1D, 0.5D, 1D, 0.5D, 0D, 0D }
            };
            for (int index = 0; index < parameters.Length; index++) {
                WriteS15Fixed16(undefinedProfile, curveOffset + 12 + index * 4, parameters[index]);
            }

            Assert.False(OfficeIccColorProfile.TryCreate(undefinedProfile, out _));
        }

        byte[] overflowingProfile = PdfIccProfiles.SrgbIec6196621;
        int overflowingCurveOffset = FindTagOffset(overflowingProfile, "rTRC");
        WriteSignature(overflowingProfile, overflowingCurveOffset, "para");
        Array.Clear(overflowingProfile, overflowingCurveOffset + 4, 8);
        overflowingProfile[overflowingCurveOffset + 9] = 1;
        WriteS15Fixed16(overflowingProfile, overflowingCurveOffset + 12, 32767D);
        WriteS15Fixed16(overflowingProfile, overflowingCurveOffset + 16, 32767D);
        WriteS15Fixed16(overflowingProfile, overflowingCurveOffset + 20, 0D);

        Assert.False(OfficeIccColorProfile.TryCreate(overflowingProfile, out _));
    }

    [Fact]
    public void IccMatrixProfile_InvertsUnevenSampledCurves() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        // A staircase: seven samples close together, then a jump. The neighbouring part of such a curve gives a very different answer.
        foreach (string tag in new[] { "rTRC", "gTRC", "bTRC" }) {
            int curve = FindTagOffset(profileBytes, tag);
            for (int index = 0; index < 1024; index++) {
                int sample = Math.Min(65535, index / 8 * 516 + index % 8 * 5);
                profileBytes[curve + 12 + index * 2] = (byte)(sample >> 8);
                profileBytes[curve + 13 + index * 2] = (byte)sample;
            }
        }
        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));

        for (int level = 0; level < 256; level++) {
            // Inside the profile the color is another one, but it has to come back as the color that went in.
            Assert.True(profile!.TrySoftProof(OfficeColor.FromRgb((byte)level, (byte)level, (byte)level), out OfficeColor proofed));
            Assert.InRange(proofed.R, level - 1, level + 1);
            Assert.InRange(proofed.G, level - 1, level + 1);
            Assert.InRange(proofed.B, level - 1, level + 1);
        }
    }

    [Fact]
    public void IccMatrixProfile_RejectsNegativeLowerBranchSlopeAboveUnitInterval() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        int curveOffset = FindTagOffset(profileBytes, "rTRC");
        WriteSignature(profileBytes, curveOffset, "para");
        Array.Clear(profileBytes, curveOffset + 4, 8);
        profileBytes[curveOffset + 9] = 3;
        double[] parameters = { 1D, 1D, 0D, -1D, 2D };
        for (int index = 0; index < parameters.Length; index++) {
            WriteS15Fixed16(profileBytes, curveOffset + 12 + index * 4, parameters[index]);
        }

        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    [Fact]
    public void IccGrayProfile_UsesGrayTrcAndMediaWhitePoint() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(profileBytes, 16, "GRAY");
        RenameTag(profileBytes, "rTRC", "kTRC");

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.Equal(1, profile!.ComponentCount);
        Assert.True(profile.TryConvert(new[] { 0.5D }, out OfficeColor color));
        Assert.InRange(Math.Abs(color.R - color.G), 0, 2);
        Assert.InRange(Math.Abs(color.G - color.B), 0, 2);
        Assert.InRange(color.R, 120, 140);
    }

    [Fact]
    public void IccLut8Profile_ConvertsCmykThroughMultidimensionalClut() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLut8();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.Equal(4, profile!.ComponentCount);
        Assert.True(profile.TryConvert(new[] { 0D, 1D, 1D, 0D }, out OfficeColor color));
        Assert.InRange(color.R, 245, 255);
        Assert.InRange(color.G, 0, 15);
        Assert.InRange(color.B, 0, 15);
    }

    [Fact]
    public void IccLut8Profile_InterpolatesInteriorCmykClutCoordinates() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLut8();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(new[] { 0.25D, 0.5D, 0.75D, 0.2D }, out OfficeColor color));
        Assert.InRange(color.R, 140, 175);
        Assert.InRange(color.G, 80, 125);
        Assert.InRange(color.B, 25, 80);
    }

    [Fact]
    public void IccLut16Profile_InterpolatesRgbInputAndOutputTables() {
        byte[] profileBytes = IccLutTestProfiles.CreateRgbLut16();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.Equal(3, profile!.ComponentCount);
        Assert.True(profile.TryConvert(new[] { 0.5D, 0.25D, 0.75D }, out OfficeColor color));
        Assert.InRange(color.R, 180, 195);
        Assert.InRange(color.G, 125, 145);
        Assert.InRange(color.B, 220, 235);
    }

    [Fact]
    public void IccLut16Profile_ConvertsLabProfileConnectionSpace() {
        byte[] profileBytes = IccLutTestProfiles.CreateRgbLabLut16();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(new[] { 1D, 0D, 0D }, out OfficeColor color));
        OfficeColor expected = OfficeColorSpaceConverter.FromXyz(
            0.4361D,
            0.2225D,
            0.0139D,
            0.9642D,
            1D,
            0.8249D);
        Assert.InRange(Math.Abs(color.R - expected.R), 0, 1);
        Assert.InRange(Math.Abs(color.G - expected.G), 0, 1);
        Assert.InRange(Math.Abs(color.B - expected.B), 0, 1);
    }

    [Fact]
    public void IccLut8Profile_RejectsUndefinedXyzProfileConnectionEncoding() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykXyzLut8();

        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    [Fact]
    public void IccLutProfile_RejectsNonIdentityDeviceMatrix() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLut8();
        int transformOffset = FindTagOffset(profileBytes, "A2B0");
        WriteS15Fixed16(profileBytes, transformOffset + 16, 0.5D);

        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    [Fact]
    public void IccLutProfile_RejectsNonD50IlluminantAndUnexpectedTagPayload() {
        byte[] nonD50Profile = IccLutTestProfiles.CreateCmykLut8();
        WriteS15Fixed16(nonD50Profile, 68, 0.95D);
        byte[] oversizedTagProfile = IccLutTestProfiles.CreateCmykLut8();
        int tagEntry = FindTagEntryOffset(oversizedTagProfile, "A2B0");
        WriteUInt32(oversizedTagProfile, tagEntry + 8, ReadUInt32(oversizedTagProfile, tagEntry + 8) + 1U);

        Assert.False(OfficeIccColorProfile.TryCreate(nonD50Profile, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(oversizedTagProfile, out _));
    }

    [Fact]
    public void IccLutProfile_SelectsAuthoredIntentTransformsAndFallsBackToPerceptual() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLut8WithDistinctRelativeIntent();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        double[] white = { 0D, 0D, 0D, 0D };
        Assert.True(profile!.TryConvert(white, OfficeIccRenderingIntent.Perceptual, out OfficeColor perceptual));
        Assert.True(profile.TryConvert(white, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor relative));
        Assert.True(profile.TryConvert(white, OfficeIccRenderingIntent.Saturation, out OfficeColor saturationFallback));

        Assert.NotEqual(perceptual, relative);
        Assert.Equal(perceptual, saturationFallback);
        Assert.False(profile.TryConvert(white, (OfficeIccRenderingIntent)99, out _));
    }

    [Fact]
    public void IccLutProfile_AppliesMediaWhitePointForAbsoluteColorimetricIntent() {
        byte[] profileBytes = IccLutTestProfiles.CreateRgbLut16WithMediaWhite(0.75D, 0.8D, 0.6D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        double[] white = { 1D, 1D, 1D };
        Assert.True(profile!.TryConvert(white, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor relative));
        Assert.True(profile.TryConvert(white, OfficeIccRenderingIntent.AbsoluteColorimetric, out OfficeColor absolute));

        Assert.InRange(relative.R, 250, 255);
        Assert.InRange(relative.G, 250, 255);
        Assert.InRange(relative.B, 250, 255);
        Assert.NotEqual(relative, absolute);
        Assert.True(absolute.R < relative.R || absolute.G < relative.G || absolute.B < relative.B);
    }

    [Theory]
    [InlineData(1, 33)]
    [InlineData(2, 37)]
    public void IccLegacyOutputLut_ConvertsPcsToFourDeviceComponents(int precision, int gridPoints) {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLabLutWithOutputTransform(precision, gridPoints);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.HasOutputTransform);
        Assert.True(profile.TryConvertToDevice(
            OfficeColor.FromRgb(208, 64, 32),
            OfficeIccRenderingIntent.Perceptual,
            out double[] components));

        Assert.Equal(4, components.Length);
        Assert.All(components, component => Assert.InRange(component, 0D, 1D));
        Assert.Contains(components, component => component > 0.01D && component < 0.99D);
    }

    [Fact]
    public void IccLegacyOutputLut_RejectsNonIdentityMatrixFailClosed() {
        byte[] profileBytes = IccLutTestProfiles.CreateCmykLabLutWithOutputTransform(precision: 2, outputGridPoints: 37);
        int transformOffset = FindTagOffset(profileBytes, "B2A0");
        WriteS15Fixed16(profileBytes, transformOffset + 16, 0.5D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.False(profile!.HasOutputTransform);
        Assert.False(profile.TryConvertToDevice(OfficeColor.Red, out _));
    }

    [Theory]
    [InlineData(1, 33)]
    [InlineData(2, 37)]
    public void IccLegacyXyzOutputLut_AppliesMatrixBeforeInputTables(int precision, int gridPoints) {
        byte[] identityBytes = IccLutTestProfiles.CreateCmykXyzLutWithOutputTransform(precision, gridPoints);
        byte[] transformedBytes = (byte[])identityBytes.Clone();
        int transformOffset = FindTagOffset(transformedBytes, "B2A0");
        WriteS15Fixed16(transformedBytes, transformOffset + 12, 0.5D);

        Assert.True(OfficeIccColorProfile.TryCreate(identityBytes, out OfficeIccColorProfile? identityProfile));
        Assert.True(OfficeIccColorProfile.TryCreate(transformedBytes, out OfficeIccColorProfile? transformedProfile));
        Assert.True(identityProfile!.HasOutputTransform);
        Assert.True(transformedProfile!.HasOutputTransform);
        Assert.True(identityProfile.TryConvertToDevice(OfficeColor.Red, out double[] identity));
        Assert.True(transformedProfile.TryConvertToDevice(OfficeColor.Red, out double[] transformed));

        Assert.Equal(4, transformed.Length);
        Assert.True(transformed[0] < identity[0]);
        Assert.Equal(identity[1], transformed[1], precision == 1 ? 2 : 4);
        Assert.Equal(identity[2], transformed[2], precision == 1 ? 2 : 4);
    }

    [Fact]
    public void IccMatrixProfile_AppliesMediaWhitePointForAbsoluteColorimetricIntent() {
        byte[] profileBytes = PdfIccProfiles.SrgbIec6196621;
        int mediaWhiteOffset = FindTagOffset(profileBytes, "wtpt") + 8;
        WriteS15Fixed16(profileBytes, mediaWhiteOffset, 0.75D);
        WriteS15Fixed16(profileBytes, mediaWhiteOffset + 4, 0.8D);
        WriteS15Fixed16(profileBytes, mediaWhiteOffset + 8, 0.6D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        double[] white = { 1D, 1D, 1D };
        Assert.True(profile!.TryConvert(white, OfficeIccRenderingIntent.RelativeColorimetric, out OfficeColor relative));
        Assert.True(profile.TryConvert(white, OfficeIccRenderingIntent.AbsoluteColorimetric, out OfficeColor absolute));

        Assert.NotEqual(relative, absolute);
        Assert.True(absolute.R < relative.R || absolute.G < relative.G || absolute.B < relative.B);
    }

    [Fact]
    public void IccLutProfile_RejectsUnsupportedDToBTransformWithoutMatrixFallback() {
        byte[] profileBytes = IccLutTestProfiles.CreateRgbLut16();
        WriteSignature(profileBytes, FindTagEntryOffset(profileBytes, "A2B0"), "D2B0");

        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    [Fact]
    public void IccMabProfile_ConvertsCmykThroughVariableGridClut() {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.Equal(4, profile!.ComponentCount);
        Assert.True(profile.TryConvert(new[] { 0D, 1D, 1D, 0D }, out OfficeColor color));
        Assert.InRange(color.R, 245, 255);
        Assert.InRange(color.G, 0, 15);
        Assert.InRange(color.B, 0, 15);

        Assert.True(profile.TryConvert(new[] { 0.25D, 0.5D, 0.75D, 0.2D }, out OfficeColor interior));
        Assert.InRange(interior.R, 140, 175);
        Assert.InRange(interior.G, 130, 170);
        Assert.InRange(interior.B, 60, 100);
    }

    [Fact]
    public void IccMabProfile_AppliesCurvesClutMatrixAndOffsetsInSpecificationOrder() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16WithTransformedStages();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(new[] { 0.5D, 0.25D, 0.75D }, out OfficeColor color));
        ApplyMabStages(0.5D, 0.25D, 0.75D, out double expectedX, out double expectedY, out double expectedZ);
        OfficeColor expected = OfficeColorSpaceConverter.FromXyz(
            expectedX * (65535D / 32768D),
            expectedY * (65535D / 32768D),
            expectedZ * (65535D / 32768D),
            0.9642D,
            1D,
            0.8249D);
        Assert.InRange(Math.Abs(color.R - expected.R), 0, 1);
        Assert.InRange(Math.Abs(color.G - expected.G), 0, 1);
        Assert.InRange(Math.Abs(color.B - expected.B), 0, 1);
    }

    [Fact]
    public void IccMabProfile_AcceptsAllSpecificationDefinedElementCombinations() {
        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateRgbXyzBOnly(), out _));
        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateRgbXyzMatrixOnly(), out _));
        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateCmykLab8(), out _));
        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateRgbXyz16WithTransformedStages(), out _));
    }

    [Fact]
    public void IccMabProfile_AllowsCurveSharingButRejectsMatrixCurveAliasing() {
        byte[] sharedCurves = IccMabTestProfiles.CreateCmykLab8WithSharedCurves();
        byte[] matrixCurveAlias = IccMabTestProfiles.CreateRgbXyzMatrixOnly();
        int tagOffset = IccMabTestProfiles.FindTransformOffset(matrixCurveAlias);
        int originalMatrixOffset = tagOffset + checked((int)ReadUInt32(matrixCurveAlias, tagOffset + 16));
        Array.Clear(matrixCurveAlias, originalMatrixOffset, 48);
        IccMabTestProfiles.WriteUInt32(
            matrixCurveAlias,
            tagOffset + 16,
            ReadUInt32(matrixCurveAlias, tagOffset + 20));

        Assert.True(OfficeIccColorProfile.TryCreate(sharedCurves, out OfficeIccColorProfile? profile));
        Assert.True(profile!.TryConvert(new[] { 0D, 1D, 1D, 0D }, out OfficeColor color));
        Assert.InRange(color.R, 245, 255);
        Assert.False(OfficeIccColorProfile.TryCreate(matrixCurveAlias, out _));
    }

    [Fact]
    public void IccMabProfile_RejectsMalformedElementLayoutsAndClutMetadata() {
        byte[] reserved = IccMabTestProfiles.CreateCmykLab8();
        byte[] misalignedMatrix = IccMabTestProfiles.CreateCmykLab8();
        byte[] missingClut = IccMabTestProfiles.CreateCmykLab8();
        byte[] unusedGridDimension = IccMabTestProfiles.CreateCmykLab8();
        byte[] unsupportedPrecision = IccMabTestProfiles.CreateCmykLab8();
        int tagOffset = IccMabTestProfiles.FindTransformOffset(reserved);
        reserved[tagOffset + 4] = 1;
        IccMabTestProfiles.WriteUInt32(misalignedMatrix, tagOffset + 16, 81);
        IccMabTestProfiles.WriteUInt32(missingClut, tagOffset + 24, 0);
        int clutOffset = tagOffset + checked((int)ReadUInt32(unusedGridDimension, tagOffset + 24));
        unusedGridDimension[clutOffset + 5] = 2;
        unsupportedPrecision[clutOffset + 16] = 3;

        Assert.False(OfficeIccColorProfile.TryCreate(reserved, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(misalignedMatrix, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(missingClut, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(unusedGridDimension, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(unsupportedPrecision, out _));
    }

    [Fact]
    public void IccMbaProfile_ConvertsSrgbThroughBToAStagesInSpecificationOrder() {
        byte[] profileBytes = IccMabTestProfiles.CreateRgbXyz16BidirectionalWithTransformedOutput();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.HasOutputTransform);
        OfficeColor source = OfficeColor.FromRgb(128, 64, 192);
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.RelativeColorimetric, out double[] components));
        Assert.Equal(3, components.Length);

        OfficeColorSpaceConverter.ConvertRgbToXyz(
            source.R / 255D,
            source.G / 255D,
            source.B / 255D,
            0.9642D,
            1D,
            0.8249D,
            out double x,
            out double y,
            out double z);
        ApplyMbaStages(
            x / (65535D / 32768D),
            y / (65535D / 32768D),
            z / (65535D / 32768D),
            out double expected0,
            out double expected1,
            out double expected2);
        Assert.InRange(Math.Abs(components[0] - expected0), 0D, 0.0001D);
        Assert.InRange(Math.Abs(components[1] - expected1), 0D, 0.0001D);
        Assert.InRange(Math.Abs(components[2] - expected2), 0D, 0.0001D);
    }

    [Fact]
    public void IccMbaProfile_ProjectsFourOutputChannelsAndSoftProofsWithoutLosingAlpha() {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8Bidirectional();

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        OfficeColor source = OfficeColor.FromRgba(220, 80, 40, 123);
        Assert.True(profile!.TryConvertToDevice(source, out double[] components));
        Assert.Equal(4, components.Length);
        Assert.All(components, component => Assert.InRange(component, 0D, 1D));
        Assert.True(profile.TrySoftProof(source, out OfficeColor proofed));
        Assert.Equal(source.A, proofed.A);
        Assert.NotEqual(source, proofed);
    }

    [Fact]
    public void IccOutputProfile_DerivesKOnlyNeutralToneFromItsRoundTripResponse() {
        Assert.True(OfficeIccColorProfile.TryCreate(
            IccMabTestProfiles.CreateCmykLab8Bidirectional(),
            out OfficeIccColorProfile? profile));
        OfficeColor neutral = OfficeColor.FromRgb(128, 128, 128);
        const OfficeIccRenderingIntent intent = OfficeIccRenderingIntent.RelativeColorimetric;

        Assert.True(profile!.TryConvertToDevice(neutral, intent, out double[] profiledComponents));
        Assert.True(profile.TryConvert(profiledComponents, intent, out OfficeColor profiledColor));
        Assert.True(profile.TryDeriveNeutralBlack(neutral, intent, out double black));
        Assert.True(profile.TryConvert(new[] { 0D, 0D, 0D, black }, intent, out OfficeColor blackOnlyColor));

        Assert.InRange(black, 0D, 1D);
        Assert.InRange(Math.Abs(Luminance(profiledColor) - Luminance(blackOnlyColor)), 0D, 2D);

        static double Luminance(OfficeColor color) =>
            0.2126D * color.R + 0.7152D * color.G + 0.0722D * color.B;
    }

    [Fact]
    public void IccMbaProfile_UsesMatrixInputProfileAndInverseMediaWhiteForAbsoluteOutput() {
        byte[] profileBytes = IccMabTestProfiles.AddRgbXyzOutputTransform(PdfIccProfiles.SrgbIec6196621);
        int mediaWhiteOffset = FindTagOffset(profileBytes, "wtpt") + 8;
        WriteS15Fixed16(profileBytes, mediaWhiteOffset, 0.75D);
        WriteS15Fixed16(profileBytes, mediaWhiteOffset + 4, 0.8D);
        WriteS15Fixed16(profileBytes, mediaWhiteOffset + 8, 0.6D);

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out OfficeIccColorProfile? profile));
        Assert.True(profile!.HasOutputTransform);
        OfficeColor source = OfficeColor.FromRgb(90, 120, 150);
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.RelativeColorimetric, out double[] relative));
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.AbsoluteColorimetric, out double[] absolute));
        Assert.True(
            Math.Abs(relative[0] - absolute[0]) > 0.0001D ||
            Math.Abs(relative[1] - absolute[1]) > 0.0001D ||
            Math.Abs(relative[2] - absolute[2]) > 0.0001D);

        OfficeColorSpaceConverter.ConvertRgbToXyz(
            source.R / 255D,
            source.G / 255D,
            source.B / 255D,
            0.9642D,
            1D,
            0.8249D,
            out double x,
            out double y,
            out double z);
        const double pcsXyzScale = 65535D / 32768D;
        Assert.InRange(Math.Abs(absolute[0] - Clamp01(x * (0.9642D / 0.75D) / pcsXyzScale)), 0D, 0.0001D);
        Assert.InRange(Math.Abs(absolute[1] - Clamp01(y * (1D / 0.8D) / pcsXyzScale)), 0D, 0.0001D);
        Assert.InRange(Math.Abs(absolute[2] - Clamp01(z * (0.8249D / 0.6D) / pcsXyzScale)), 0D, 0.0001D);
    }

    [Fact]
    public void IccMbaProfile_SelectsAuthoredOutputIntentAndFallsBackToPerceptual() {
        Assert.True(OfficeIccColorProfile.TryCreate(
            IccMabTestProfiles.CreateRgbXyz16WithDistinctOutputIntents(),
            out OfficeIccColorProfile? profile));
        OfficeColor source = OfficeColor.FromRgb(128, 64, 192);

        Assert.True(profile!.TryConvertToDevice(source, OfficeIccRenderingIntent.Perceptual, out double[] perceptual));
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.RelativeColorimetric, out double[] relative));
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.Saturation, out double[] saturation));
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.AbsoluteColorimetric, out double[] absolute));

        Assert.Equal(perceptual, saturation);
        Assert.Equal(relative, absolute);
        Assert.True(
            Math.Abs(perceptual[0] - relative[0]) > 0.0001D ||
            Math.Abs(perceptual[1] - relative[1]) > 0.0001D ||
            Math.Abs(perceptual[2] - relative[2]) > 0.0001D);
    }

#if NET8_0_OR_GREATER
    [Fact]
#if PDF_PERFORMANCE_EVIDENCE
    [Trait("Category", "ResourcePerformanceEvidence")]
    [Trait("Category", "Performance")]
#endif
    public void IccMbaProfile_OffersAllocationFreeBufferedOutputAndSoftProofPaths() {
        Assert.True(OfficeIccColorProfile.TryCreate(
            IccMabTestProfiles.CreateCmykLab8Bidirectional(),
            out OfficeIccColorProfile? profile));
        OfficeColor source = OfficeColor.FromRgba(80, 120, 160, 200);
        var destination = new double[4];
        Assert.False(profile!.TryConvertToDevice(source, new double[3]));
        Assert.False(profile.TryConvertToDevice(source, null!));
        Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.Saturation, destination));
        Assert.True(profile.TrySoftProof(source, OfficeIccRenderingIntent.Saturation, out _));

#if PDF_PERFORMANCE_EVIDENCE
        // Cross the tiered-compilation threshold before measuring the steady-state
        // caller-owned buffer paths. Runtime/JIT bookkeeping is not conversion allocation.
        for (int index = 0; index < 4096; index++) {
            Assert.True(profile.TryConvertToDevice(source, OfficeIccRenderingIntent.Saturation, destination));
            Assert.True(profile.TrySoftProof(source, OfficeIccRenderingIntent.Saturation, out _));
        }
#endif

        bool succeeded = true;
#if PDF_PERFORMANCE_EVIDENCE
        long allocated = PdfAllocationTestSupport.MeasureMinimumThreadAllocation(() => {
            for (int index = 0; index < 1000; index++) {
                succeeded &= profile.TryConvertToDevice(source, OfficeIccRenderingIntent.Saturation, destination);
                succeeded &= profile.TrySoftProof(source, OfficeIccRenderingIntent.Saturation, out _);
            }
        });
#else
        for (int index = 0; index < 2; index++) {
            succeeded &= profile.TryConvertToDevice(source, OfficeIccRenderingIntent.Saturation, destination);
            succeeded &= profile.TrySoftProof(source, OfficeIccRenderingIntent.Saturation, out _);
        }
#endif

        Assert.True(succeeded);
#if PDF_PERFORMANCE_EVIDENCE
        Assert.Equal(0L, allocated);
#endif
    }
#endif

    [Fact]
    public void IccMbaProfile_FailsOutputConversionClosedWhenAuthoredTransformIsMalformedOrMissing() {
        byte[] malformed = IccMabTestProfiles.CreateCmykLab8Bidirectional();
        int outputTransformOffset = IccMabTestProfiles.FindOutputTransformOffset(malformed);
        malformed[outputTransformOffset + 9] = 3;
        byte[] malformedMatrixProfile = IccMabTestProfiles.AddRgbXyzOutputTransform(PdfIccProfiles.SrgbIec6196621);
        int matrixOutputTransformOffset = FindTagOffset(malformedMatrixProfile, "B2A0");
        malformedMatrixProfile[matrixOutputTransformOffset + 9] = 2;

        Assert.True(OfficeIccColorProfile.TryCreate(malformed, out OfficeIccColorProfile? malformedProfile));
        Assert.False(malformedProfile!.HasOutputTransform);
        Assert.False(malformedProfile.TryConvertToDevice(OfficeColor.Red, out double[] malformedComponents));
        Assert.Empty(malformedComponents);
        Assert.False(malformedProfile.TrySoftProof(OfficeColor.Red, out _));

        Assert.True(OfficeIccColorProfile.TryCreate(malformedMatrixProfile, out OfficeIccColorProfile? malformedMatrix));
        Assert.False(malformedMatrix!.HasOutputTransform);
        Assert.False(malformedMatrix.TryConvertToDevice(OfficeColor.Red, out _));

        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateCmykLab8(), out OfficeIccColorProfile? inputOnlyProfile));
        Assert.False(inputOnlyProfile!.HasOutputTransform);
        Assert.False(inputOnlyProfile.TryConvertToDevice(OfficeColor.Red, out _));

        Assert.True(OfficeIccColorProfile.TryCreate(IccMabTestProfiles.CreateCmykLab8Bidirectional(), out OfficeIccColorProfile? validOutputProfile));
        Assert.False(validOutputProfile!.TryConvertToDevice(OfficeColor.Red, (OfficeIccRenderingIntent)99, out double[] invalidIntentComponents));
        Assert.Empty(invalidIntentComponents);
    }

    [Fact]
    public void IccMabProfile_RejectsTransformDeclaredByPreV4Profile() {
        byte[] profileBytes = IccMabTestProfiles.CreateCmykLab8();
        profileBytes[8] = 3;
        profileBytes[9] = 0x40;

        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    [Fact]
    public void IccMabProfile_AcceptsBoundedZeroPaddingAndRejectsAuthoredTailData() {
        byte[] original = IccMabTestProfiles.CreateCmykLab8();
        const int tailLength = 1024 * 1024;
        var profileBytes = new byte[original.Length + tailLength];
        Buffer.BlockCopy(original, 0, profileBytes, 0, original.Length);
        IccMabTestProfiles.WriteUInt32(profileBytes, 0, (uint)profileBytes.Length);
        IccMabTestProfiles.WriteUInt32(
            profileBytes,
            140,
            checked(ReadUInt32(original, 140) + (uint)tailLength));

        Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out _));

        profileBytes[profileBytes.Length - 1] = 1;
        Assert.False(OfficeIccColorProfile.TryCreate(profileBytes, out _));
    }

    private static void ApplyMabStages(
        double input0,
        double input1,
        double input2,
        out double output0,
        out double output1,
        out double output2) {
        double a0 = Math.Pow(input0, 2D);
        double a1 = Math.Pow(input1, 2.5D);
        double a2 = Math.Pow(input2, 3D);
        double clut0 = a0 * (0.25D + 0.75D * a1);
        double clut1 = a1 * (0.25D + 0.75D * a2);
        double clut2 = a2 * (0.25D + 0.75D * a0);
        double m0 = Math.Pow(clut0, 1.5D);
        double m1 = Math.Pow(clut1, 1.75D);
        double m2 = Math.Pow(clut2, 2D);
        output0 = Math.Pow(Math.Min(1D, 0.5D * m0 + 0.1D), 1.25D);
        output1 = Math.Pow(Math.Min(1D, 0.5D * m1 + 0.1D), 1.5D);
        output2 = Math.Pow(Math.Min(1D, 0.5D * m2 + 0.1D), 1.75D);
    }

    private static void ApplyMbaStages(
        double input0,
        double input1,
        double input2,
        out double output0,
        out double output1,
        out double output2) {
        double b0 = Math.Pow(Clamp01(input0), 1.25D);
        double b1 = Math.Pow(Clamp01(input1), 1.5D);
        double b2 = Math.Pow(Clamp01(input2), 1.75D);
        double matrix0 = Math.Min(1D, 0.5D * b0 + 0.1D);
        double matrix1 = Math.Min(1D, 0.5D * b1 + 0.1D);
        double matrix2 = Math.Min(1D, 0.5D * b2 + 0.1D);
        double m0 = Math.Pow(matrix0, 1.5D);
        double m1 = Math.Pow(matrix1, 1.75D);
        double m2 = Math.Pow(matrix2, 2D);
        output0 = Math.Pow(m0 * (0.25D + 0.75D * m1), 1.1D);
        output1 = Math.Pow(m1 * (0.25D + 0.75D * m2), 1.2D);
        output2 = Math.Pow(m2 * (0.25D + 0.75D * m0), 1.3D);
    }

    private static double Clamp01(double value) => Math.Min(1D, Math.Max(0D, value));

    [Fact]
    public void IccGrayProfile_RequiresValidMediaWhitePoint() {
        byte[] missingWhitePoint = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(missingWhitePoint, 16, "GRAY");
        RenameTag(missingWhitePoint, "rTRC", "kTRC");
        RenameTag(missingWhitePoint, "wtpt", "desc");
        byte[] nonpositiveWhitePoint = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(nonpositiveWhitePoint, 16, "GRAY");
        RenameTag(nonpositiveWhitePoint, "rTRC", "kTRC");
        WriteS15Fixed16(nonpositiveWhitePoint, FindTagOffset(nonpositiveWhitePoint, "wtpt") + 8, 0D);
        byte[] nonnormalizedWhitePoint = PdfIccProfiles.SrgbIec6196621;
        WriteSignature(nonnormalizedWhitePoint, 16, "GRAY");
        RenameTag(nonnormalizedWhitePoint, "rTRC", "kTRC");
        WriteS15Fixed16(nonnormalizedWhitePoint, FindTagOffset(nonnormalizedWhitePoint, "wtpt") + 12, 2D);

        Assert.False(OfficeIccColorProfile.TryCreate(missingWhitePoint, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(nonpositiveWhitePoint, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(nonnormalizedWhitePoint, out _));
    }

    [Fact]
    public void IccRgbProfile_RequiresValidMediaWhitePoint() {
        byte[] missingWhitePoint = PdfIccProfiles.SrgbIec6196621;
        RenameTag(missingWhitePoint, "wtpt", "desc");
        byte[] nonpositiveWhitePoint = PdfIccProfiles.SrgbIec6196621;
        WriteS15Fixed16(nonpositiveWhitePoint, FindTagOffset(nonpositiveWhitePoint, "wtpt") + 8, 0D);
        byte[] nonnormalizedWhitePoint = PdfIccProfiles.SrgbIec6196621;
        WriteS15Fixed16(nonnormalizedWhitePoint, FindTagOffset(nonnormalizedWhitePoint, "wtpt") + 12, 2D);

        Assert.False(OfficeIccColorProfile.TryCreate(missingWhitePoint, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(nonpositiveWhitePoint, out _));
        Assert.False(OfficeIccColorProfile.TryCreate(nonnormalizedWhitePoint, out _));
    }

    [Fact]
    public void IccRgbProfile_ConvertsMatrixPcsFromHeaderD50() {
        byte[] baselineBytes = PdfIccProfiles.SrgbIec6196621;
        byte[] adaptedMediaWhiteBytes = PdfIccProfiles.SrgbIec6196621;
        int mediaWhiteOffset = FindTagOffset(adaptedMediaWhiteBytes, "wtpt");
        WriteS15Fixed16(adaptedMediaWhiteBytes, mediaWhiteOffset + 8, 1D);
        WriteS15Fixed16(adaptedMediaWhiteBytes, mediaWhiteOffset + 12, 1D);
        WriteS15Fixed16(adaptedMediaWhiteBytes, mediaWhiteOffset + 16, 1D);

        Assert.True(OfficeIccColorProfile.TryCreate(baselineBytes, out OfficeIccColorProfile? baseline));
        Assert.True(OfficeIccColorProfile.TryCreate(adaptedMediaWhiteBytes, out OfficeIccColorProfile? adaptedMediaWhite));
        Assert.True(baseline!.TryConvert(new[] { 0.25D, 0.5D, 0.75D }, out OfficeColor expected));
        Assert.True(adaptedMediaWhite!.TryConvert(new[] { 0.25D, 0.5D, 0.75D }, out OfficeColor actual));

        Assert.Equal(expected, actual);
    }

    private static int FindTagOffset(byte[] profile, string signature) {
        int entry = FindTagEntryOffset(profile, signature);
        return checked((int)ReadUInt32(profile, entry + 4));
    }

    private static int FindTagEntryOffset(byte[] profile, string signature) {
        uint target = ToSignature(signature);
        int count = checked((int)ReadUInt32(profile, 128));
        for (int index = 0; index < count; index++) {
            int entry = 132 + index * 12;
            if (ReadUInt32(profile, entry) == target) return entry;
        }
        throw new InvalidOperationException("ICC tag was not found: " + signature + ".");
    }

    private static void RenameTag(byte[] profile, string oldSignature, string newSignature) {
        uint target = ToSignature(oldSignature);
        int count = checked((int)ReadUInt32(profile, 128));
        for (int index = 0; index < count; index++) {
            int entry = 132 + index * 12;
            if (ReadUInt32(profile, entry) != target) continue;
            WriteSignature(profile, entry, newSignature);
            return;
        }
        throw new InvalidOperationException("ICC tag was not found: " + oldSignature + ".");
    }

    private static uint ToSignature(string value) =>
        ((uint)value[0] << 24) | ((uint)value[1] << 16) | ((uint)value[2] << 8) | value[3];

    private static uint ReadUInt32(byte[] bytes, int offset) =>
        unchecked(((uint)bytes[offset] << 24) | ((uint)bytes[offset + 1] << 16) | ((uint)bytes[offset + 2] << 8) | bytes[offset + 3]);

    private static void WriteSignature(byte[] bytes, int offset, string signature) {
        for (int index = 0; index < 4; index++) bytes[offset + index] = (byte)signature[index];
    }

    private static void WriteS15Fixed16(byte[] bytes, int offset, double value) {
        uint encoded = unchecked((uint)(int)Math.Round(value * 65536D));
        bytes[offset] = (byte)(encoded >> 24);
        bytes[offset + 1] = (byte)(encoded >> 16);
        bytes[offset + 2] = (byte)(encoded >> 8);
        bytes[offset + 3] = (byte)encoded;
    }

    private static void WriteUInt32(byte[] bytes, int offset, uint value) {
        bytes[offset] = (byte)(value >> 24);
        bytes[offset + 1] = (byte)(value >> 16);
        bytes[offset + 2] = (byte)(value >> 8);
        bytes[offset + 3] = (byte)value;
    }
}
