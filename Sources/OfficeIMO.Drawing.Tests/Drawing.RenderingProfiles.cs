using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingRenderingProfileTests {
    [Fact]
    public void ManagedProfileReplacesFormatNeutralRenderingSettings() {
        var originalProvider = new DecliningTextShapingProvider();
        var options = new OfficeImageExportOptions {
            TextShapingProvider = originalProvider,
            TextShapingLanguage = "pl"
        };

        OfficeImageExportOptions returned = options.RenderingProfile(OfficeRenderingProfile.Managed);

        Assert.Same(options, returned);
        Assert.Same(OfficeManagedTextShapingProvider.Instance, options.TextShapingProvider);
        Assert.Null(options.TextShapingLanguage);
        Assert.NotSame(OfficeRenderingProfile.Managed.Fonts, options.Fonts);
    }

    [Fact]
    public void OverlayPreservesExistingOptionalServicesWhenProfileDoesNotProvideThem() {
        var provider = new DecliningTextShapingProvider();
        var codec = new DecliningImageCodec();
        var options = new OfficeImageExportOptions {
            TextShapingProvider = provider,
            TextShapingLanguage = "pl",
            ImageCodec = codec
        };
        var profile = new OfficeRenderingProfile("strict");

        options.RenderingProfile(profile, OfficeRenderingProfileApplyMode.Overlay);

        Assert.Same(provider, options.TextShapingProvider);
        Assert.Equal("pl", options.TextShapingLanguage);
        Assert.Same(codec, options.ImageCodec);
    }

    [Fact]
    public void OverlayPreservesCallerOwnedFacesAndAddsNonConflictingProfileFaces() {
        byte[] callerFace = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] profileCollision = ManagedTextShapingTestAssets.CreateFont('B');
        byte[] profileAddition = ManagedTextShapingTestAssets.CreateFont('C');
        var options = new OfficeImageExportOptions {
            Fonts = new OfficeFontFaceCollection()
                .Add("Shared", callerFace)
        };
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", profileCollision)
            .Add("Added", profileAddition);

        options.RenderingProfile(
            new OfficeRenderingProfile("overlay", profileFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(2, options.Fonts.Faces.Count);
        Assert.Equal(callerFace, Assert.Single(options.Fonts.Faces, face => face.FamilyName == "Shared").Bytes);
        Assert.Equal(profileAddition, Assert.Single(options.Fonts.Faces, face => face.FamilyName == "Added").Bytes);
    }

    [Fact]
    public void OverlayKeepsCallerFaceAheadOfProfileRangeVariantForSameFamilyAndStyle() {
        byte[] callerFace = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] profileRangeFace = ManagedTextShapingTestAssets.CreateFont('A');
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var options = new OfficeImageExportOptions {
            Fonts = new OfficeFontFaceCollection()
                .Add("Shared", callerFace)
        };
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", profileRangeFace, OfficeFontFaceDescriptor.Regular, onlyA);

        options.RenderingProfile(
            new OfficeRenderingProfile("overlay-range", profileFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(2, options.Fonts.Faces.Count);
        Assert.Equal(profileRangeFace, options.Fonts.Faces[0].Bytes);
        Assert.Equal(callerFace, options.Fonts.Faces[1].Bytes);
        OfficeFontFallbackRun run = Assert.Single(
            options.Fonts.PlanFallbackRuns("A", "Shared", OfficeFontStyle.Regular));
        Assert.Equal("Shared", run.FamilyName);
    }

    [Fact]
    public void ProfileOwnsDefensiveFontSnapshots() {
        var profile = new OfficeRenderingProfile(" deterministic ");

        Assert.Equal("deterministic", profile.Name);
        Assert.NotSame(profile.Fonts, profile.Fonts);
    }

    [Fact]
    public void RejectsUnknownApplicationMode() {
        var options = new OfficeImageExportOptions();

        Assert.Throws<ArgumentOutOfRangeException>(() =>
            options.RenderingProfile(OfficeRenderingProfile.Managed, (OfficeRenderingProfileApplyMode)42));
    }

    [Fact]
    public void FluentApplicationPreservesDerivedOptionType() {
        ExcelImageExportOptions options = new ExcelImageExportOptions()
            .RenderingProfile(OfficeRenderingProfile.Managed);

        Assert.Same(OfficeManagedTextShapingProvider.Instance, options.TextShapingProvider);
    }

    private sealed class DecliningTextShapingProvider : IOfficeTextShapingProvider {
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) => null;
    }

    private sealed class DecliningImageCodec : IOfficeRasterImageCodec {
        public bool TryDecode(byte[] encodedBytes, string? contentType, out OfficeRasterImage? image) {
            image = null;
            return false;
        }
    }
}
