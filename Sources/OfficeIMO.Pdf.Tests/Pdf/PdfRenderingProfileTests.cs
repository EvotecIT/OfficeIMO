using OfficeIMO.Drawing;
using OfficeIMO.TestAssets;
using Xunit;
using OfficeIMO.Excel;
using OfficeIMO.Pdf;
using static OfficeIMO.Word.Pdf.WordPdfExportOptionsFluent;
using static OfficeIMO.Excel.Pdf.ExcelPdfExportOptionsFluent;
using static OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptionsFluent;
namespace OfficeIMO.Pdf.Tests;

public sealed class PdfRenderingProfileTests {
    [Fact]
    public void SharedRenderingProfileConfiguresGeneratedPdfText() {
        var profile = new OfficeRenderingProfile(
            "managed-arabic",
            textShapingProvider: OfficeManagedTextShapingProvider.Instance,
            textShapingLanguage: " ar ");
        var options = new PdfCreateOptions();

        PdfCreateOptions returned = options.RenderingProfile(profile);

        Assert.Same(options, returned);
        Assert.Same(OfficeManagedTextShapingProvider.Instance, options.TextShapingProvider);
        Assert.Equal("ar", options.Language);
    }

    [Fact]
    public void OverlayPreservesExistingProviderWhenProfileDeclinesToOwnIt() {
        var existing = new DecliningTextShapingProvider();
        var options = new PdfCreateOptions {
            TextShapingProvider = existing,
            Language = "pl"
        };

        options.RenderingProfile(
            new OfficeRenderingProfile("fonts-only"),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Same(existing, options.TextShapingProvider);
        Assert.Equal("pl", options.Language);
    }

    [Fact]
    public void SharedRenderingProfileRegistersDeterministicFontsAndFallbacks() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Profile Sans", ManagedTextShapingTestAssets.CreateFont(' ', 'A'))
            .AddFallbackFamily("Profile Sans");
        var options = new PdfCreateOptions();

        options.RenderingProfile(new OfficeRenderingProfile("portable", fonts));

        Assert.True(options.HasNamedFontFamily("Profile Sans"));
        Assert.Equal(
            new[] { "Profile Sans" },
            options.EmbeddedFontFallbacks?.FontFamilyNames);
    }

    [Fact]
    public void SharedRenderingProfileDoesNotPromoteNamedFontsIntoUndeclaredFallbacks() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Named Only", ManagedTextShapingTestAssets.CreateFont('A'));
        var options = new PdfCreateOptions();

        options.RenderingProfile(new OfficeRenderingProfile("named-only", fonts));

        Assert.True(options.HasNamedFontFamily("Named Only"));
        Assert.Null(options.EmbeddedFontFallbacks);
    }

    [Fact]
    public void SharedRenderingProfilePreservesFallbackOrderAndUnicodeRanges() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "First",
                ManagedTextShapingTestAssets.CreateFont('A', 'B'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add("Second", ManagedTextShapingTestAssets.CreateFont('A', 'B'))
            .AddFallbackFamily("First")
            .AddFallbackFamily("Second");
        var options = new PdfCreateOptions();

        options.RenderingProfile(new OfficeRenderingProfile("ranged", fonts));

        PdfEmbeddedFontFallbackSet fallbacks = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.EmbeddedFontFallbacks);
        Assert.Equal(
            new[] {
                fonts.Faces[0].ResourceFamilyName,
                fonts.Faces[1].ResourceFamilyName
            },
            fallbacks.FontFamilyNames);
        PdfTextFallbackSegment segment = Assert.Single(fallbacks.PlanText("B").Segments);
        Assert.Equal(1, segment.FontIndex);
        Assert.Equal(fonts.Faces[1].ResourceFamilyName, segment.FontName);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void OverlayRetainsOnlyPrivateFontsWhenTheCloneDisablesAutomaticFallbacks(bool declareFallback) {
        var fonts = new OfficeFontFaceCollection().Add("Profile Sans", ManagedTextShapingTestAssets.CreateFont('A'));
        if (declareFallback) fonts.AddFallbackFamily("Profile Sans");
        var options = new PdfCreateOptions().TextFallbacks(PdfTextFallbackFeatures.SymbolAndEmojiFonts)
            .RenderingProfile(new OfficeRenderingProfile("overlay", fonts), OfficeRenderingProfileApplyMode.Overlay);

        var copy = options.Clone().TextFallbacks(PdfTextFallbackFeatures.None);
        Assert.Equal(new[] { "Profile Sans" }, copy.NamedFontFamilies.Keys);
        Assert.Empty(copy.EmbeddedFonts);
        if (declareFallback) Assert.Equal(new[] { "Profile Sans" }, copy.EmbeddedFontFallbacks?.FontFamilyNames);
        else Assert.Null(copy.EmbeddedFontFallbacks);
    }

    [Fact]
    public void OverlayMergesDeclaredProfileFallbacksAfterExplicitPdfFallbacks() {
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate(
                        "Existing Fallback",
                        ManagedTextShapingTestAssets.CreateFont('B'))
                }));
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Profile Sans", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("Profile Sans");

        options.RenderingProfile(
            new OfficeRenderingProfile("overlay", profileFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.HasNamedFontFamily("Profile Sans"));
        Assert.Equal(
            new[] { "Existing Fallback", "Profile Sans" },
            options.EmbeddedFontFallbacks?.FontFamilyNames);

        PdfEmbeddedFontFallbackSet styledFallbacks =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(
                options.GetEffectiveRenderingProfileDeclaredFallbacks(
                    bold: false,
                    italic: false));
        PdfTextFallbackSegment segment = Assert.Single(
            styledFallbacks.PlanText("B").Segments);
        Assert.Equal("Existing Fallback", segment.FontName);
    }

    [Fact]
    public void OverlayPreservesExistingFallbackBytesWhenProfileNameCollides() {
        byte[] existingData = ManagedTextShapingTestAssets.CreateFont('B');
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate("Shared", existingData)
                }));
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("Shared");

        options.RenderingProfile(
            new OfficeRenderingProfile("overlay-collision", profileFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(existingData, options.NamedFontFamilies["Shared"].Regular);
        Assert.Equal(existingData, options.EmbeddedFontFallbacks?.Candidates[0].DataSnapshot);
    }

    [Fact]
    public void OverlayPreservesCallerNamedFamilyWhenProfileNameCollides() {
        byte[] callerData = ManagedTextShapingTestAssets.CreateFont('A');
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Shared", callerData));
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('B'));

        options.RenderingProfile(
            new OfficeRenderingProfile("named-collision", profileFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(callerData, options.NamedFontFamilies["Shared"].Regular);
        Assert.False(options.TryGetRenderingProfileFamilyFallbacks(
            "Shared",
            out _));
        Assert.Null(options.EmbeddedFontFallbacks);
    }

    [Fact]
    public void ReplacingProfileOwnedNamedFamilyRemovesOldActiveFallbackBytes() {
        byte[] profileData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] callerData = ManagedTextShapingTestAssets.CreateFont('B');
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", profileData)
            .AddFallbackFamily("Shared");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("profile", profileFonts));

        options.RegisterNamedFontFamily(
            new PdfEmbeddedFontFamily("Shared", callerData));

        Assert.Equal(callerData, options.NamedFontFamilies["Shared"].Regular);
        Assert.Null(options.EmbeddedFontFallbacks);
        Assert.Null(options.GetEffectiveRenderingProfileDeclaredFallbacks(
            bold: false,
            italic: false));
    }

    [Fact]
    public void ReplacingProfileFallbackSetPreservesTheNewCallerCandidate() {
        byte[] callerData = ManagedTextShapingTestAssets.CreateFont('B');
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("Shared");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "profile-fallback",
                profileFonts));

        options.RegisterEmbeddedFontFallbacks(
            new PdfEmbeddedFontFallbackSet(new[] {
                new PdfEmbeddedFontFallbackCandidate("Shared", callerData)
            }));

        PdfEmbeddedFontFallbackCandidate candidate = Assert.Single(
            options.EmbeddedFontFallbacks!.Candidates);
        Assert.Equal(callerData, candidate.DataSnapshot);
        Assert.Equal(callerData, options.NamedFontFamilies["Shared"].Regular);
        Assert.True(options.EmbeddedFontFallbacks.PlanText("B").IsFullyCovered);
    }

    [Fact]
    public void OverlayRefreshesFallbackBytesOwnedByEarlierProfile() {
        byte[] firstData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] secondData = ManagedTextShapingTestAssets.CreateFont('B');
        var firstFonts = new OfficeFontFaceCollection()
            .Add("Shared", firstData)
            .AddFallbackFamily("Shared");
        var secondFonts = new OfficeFontFaceCollection()
            .Add("Shared", secondData)
            .AddFallbackFamily("Shared");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", firstFonts));

        options.RenderingProfile(
            new OfficeRenderingProfile("second", secondFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(secondData, options.NamedFontFamilies["Shared"].Regular);
        Assert.Equal(
            secondData,
            Assert.Single(options.EmbeddedFontFallbacks!.Candidates).DataSnapshot);
    }

    [Fact]
    public void OverlayPreservesProfileOwnedFacesOmittedByLaterProfile() {
        byte[] firstRegular = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] firstBold = ManagedTextShapingTestAssets.CreateFont('B');
        byte[] secondRegular = ManagedTextShapingTestAssets.CreateFont('C');
        var firstFonts = new OfficeFontFaceCollection()
            .Add("Shared", firstRegular)
            .Add("Shared", firstBold, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        var secondFonts = new OfficeFontFaceCollection()
            .Add("Shared", secondRegular);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", firstFonts));

        options.RenderingProfile(
            new OfficeRenderingProfile("second", secondFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        PdfEmbeddedFontFamily family = options.NamedFontFamilies["Shared"];
        Assert.Equal(secondRegular, family.Regular);
        Assert.Equal(firstBold, family.Bold);
    }

    [Fact]
    public void OverlayRefreshesInheritedFallbackWithoutRedeclaration() {
        byte[] firstData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] secondData = ManagedTextShapingTestAssets.CreateFont('B');
        var firstFonts = new OfficeFontFaceCollection()
            .Add("Shared", firstData)
            .AddFallbackFamily("Shared");
        var secondFonts = new OfficeFontFaceCollection()
            .Add("Shared", secondData);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", firstFonts));

        options.RenderingProfile(
            new OfficeRenderingProfile("second", secondFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(
            secondData,
            Assert.Single(options.EmbeddedFontFallbacks!.Candidates).DataSnapshot);
    }

    [Fact]
    public void OverlayAppendsNewFallbackFamiliesAfterInheritedOrder() {
        var firstFonts = new OfficeFontFaceCollection()
            .Add("First", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("First");
        var secondFonts = new OfficeFontFaceCollection()
            .Add("Second", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("Second");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", firstFonts));

        options.RenderingProfile(
            new OfficeRenderingProfile("second", secondFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(
            new[] { "First", "Second" },
            options.EmbeddedFontFallbacks!.FontFamilyNames);
    }

    [Fact]
    public void ProfileFallbackPlannerDoesNotReplaceStyledNamedFamily() {
        byte[] regular = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] bold = ManagedTextShapingTestAssets.CreateFont('B');
        var fonts = new OfficeFontFaceCollection()
            .Add("Styled", regular)
            .Add("Styled", bold, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Styled");
        var options = new PdfCreateOptions();

        options.RenderingProfile(new OfficeRenderingProfile("styled", fonts));

        PdfEmbeddedFontFamily family = options.NamedFontFamilies["Styled"];
        Assert.Equal(regular, family.Regular);
        Assert.Equal(bold, family.Bold);
    }

    [Fact]
    public void RangeScopedProfileFacesRemainAddressableByAuthoredFamily() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped", fonts));

        Assert.True(options.TryGetRenderingProfileFamilyFallbacks(
            "Scoped",
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackSegment segment = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
                .PlanText("A")
                .Segments);
        Assert.Equal(fonts.Faces[0].ResourceFamilyName, segment.FontName);
        Assert.True(options.HasNamedFontFamily(segment.FontName));
    }

    [Fact]
    public void RangeScopedStyledFallbackUsesRequestedProfileFace() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A', 'B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold),
                onlyA)
            .AddFallbackFamily("Scoped");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-styles", fonts));

        PdfTextFallbackSegment regular = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(
                    options.GetEffectiveRenderingProfileDeclaredFallbacks(
                        bold: false,
                        italic: false))
                .PlanText("A")
                .Segments);
        PdfTextFallbackSegment bold = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(
                    options.GetEffectiveRenderingProfileDeclaredFallbacks(
                        bold: true,
                        italic: false))
                .PlanText("A")
                .Segments);

        Assert.Equal(fonts.Faces[0].ResourceFamilyName, regular.FontName);
        Assert.Equal(fonts.Faces[1].ResourceFamilyName, bold.FontName);
    }

    [Fact]
    public void RegisteringNamedFamilyReplacesReservedRangeScopedPlanner() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Arial",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-system-name", fonts));

        Assert.True(options.HasRenderingProfileFamilyPlanner("Arial"));
        Assert.False(options.HasNamedFontFamily("Arial"));

        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            "Arial",
            ManagedTextShapingTestAssets.CreateFont('B')));

        Assert.False(options.HasRenderingProfileFamilyPlanner("Arial"));
        Assert.True(options.ShouldPreferSelectedCallerFamily("Arial"));
    }

    [Fact]
    public void OverlayPreservesPriorRangeScopedFacesForAuthoredFamily() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var onlyB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('B', 'B')
        });
        var first = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA);
        var second = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.Regular, onlyB);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", first))
            .RenderingProfile(
                new OfficeRenderingProfile("second", second),
                OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackPlan plan = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("AB");

        Assert.True(plan.IsFullyCovered);
        Assert.Equal(2, plan.Segments.Count);
    }

    [Fact]
    public void RangeScopedFamilyPlannerIncludesUnrestrictedCatchAllFace() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A', 'B'));
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-catch-all", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackPlan plan = planner.PlanText("AB");

        Assert.True(plan.IsFullyCovered);
        PdfTextFallbackSegment segment = Assert.Single(plan.Segments);
        Assert.Equal("Scoped", segment.FontName);
        Assert.Equal(
            fonts.Faces[1].Bytes,
            planner.Candidates[segment.FontIndex].DataSnapshot);
    }

    [Fact]
    public void ProfileResourceFamilyBypassesCallerSubstitution() {
        byte[] targetData = ManagedTextShapingTestAssets.CreateFont('B');
        byte[] profileData = ManagedTextShapingTestAssets.CreateFont('A');
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Profile", profileData);
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Target", targetData))
            .RegisterFontFamilySubstitution(
                "Profile",
                "Target",
                PdfFontFamilySubstitutionImpact.Compatible)
            .RenderingProfile(
                new OfficeRenderingProfile("profile-resource", profileFonts),
                OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.TryResolveNamedFontFace(
            "Profile",
            bold: false,
            italic: false,
            out PdfNamedFontFace face));
        Assert.True(options.TryGetNamedFontData(
            face,
            out byte[]? selected,
            out _));
        Assert.Equal(profileData, selected);
    }

    [Fact]
    public void OverlayReplacesMatchingRangeScopedPlannerCandidate()
    {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var first = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA);
        var second = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.Regular, onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", first))
            .RenderingProfile(
                new OfficeRenderingProfile("second", second),
                OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.TryGetRenderingProfileFamilyFallbacks(
            "Scoped",
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackCandidate candidate = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks).Candidates);

        Assert.Equal(second.Faces[0].Bytes, candidate.DataSnapshot);
        Assert.False(Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void OverlayPrependsNewOverlappingRangeScopedPlannerCandidate() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var aThroughB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'B')
        });
        byte[] firstData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] newestData = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        var first = new OfficeFontFaceCollection()
            .Add("Scoped", firstData, OfficeFontFaceDescriptor.Regular, onlyA);
        var second = new OfficeFontFaceCollection()
            .Add("Scoped", newestData, OfficeFontFaceDescriptor.Regular, aThroughB);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", first))
            .RenderingProfile(
                new OfficeRenderingProfile("second", second),
                OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.TryGetRenderingProfileFamilyFallbacks(
            "Scoped",
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackSegment segment = Assert.Single(planner.PlanText("A").Segments);

        Assert.Equal(newestData, planner.Candidates[segment.FontIndex].DataSnapshot);
    }

    [Fact]
    public void RequestedFamilyListCombinesEveryScopedFamily() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var onlyB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('B', 'B')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add("First", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA)
            .Add("Second", ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.Regular, onlyB);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("multiple-scoped", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "First, Second",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackPlan plan = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("AB");

        Assert.True(plan.IsFullyCovered);
        Assert.Equal(2, plan.Segments.Count);
    }

    [Fact]
    public void RequestedFamilyListIncludesUnrestrictedAndScopedFamiliesInOrder() {
        var onlyB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('B', 'B')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add("Primary", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.Regular,
                onlyB);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("mixed-families", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Primary, Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackPlan plan = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("AB");

        Assert.True(plan.IsFullyCovered);
        Assert.Equal(2, plan.Segments.Count);
        Assert.Equal("Primary", plan.Segments[0].FontName);
        Assert.Equal(fonts.Faces[1].ResourceFamilyName, plan.Segments[1].FontName);
    }

    [Fact]
    public void RequestedRangeFamilyListPreservesFamilyPriorityBeforeStyle() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "First",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add(
                "Second",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold),
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("styled-family-list", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "First, Second",
            bold: true,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackSegment segment = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
                .PlanText("A")
                .Segments);

        Assert.Equal(fonts.Faces[0].ResourceFamilyName, segment.FontName);
    }

    [Fact]
    public void UnrestrictedOnlyOverlayRefreshesExistingScopedFamilyPlanner() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var first = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA)
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('B'));
        var second = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('C'));
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("first", first))
            .RenderingProfile(
                new OfficeRenderingProfile("second", second),
                OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);

        Assert.True(planner.PlanText("AC").IsFullyCovered);
        Assert.False(planner.PlanText("B").IsFullyCovered);
        Assert.Equal(
            second.Faces[0].Bytes,
            Assert.Single(planner.Candidates, candidate => candidate.FontName == "Scoped")
                .DataSnapshot);
    }

    [Fact]
    public void RegularFallbackUsesAvailableBoldFaceWhenRegularIsAbsent() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add("Primary", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA)
            .Add("Fallback", ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("bold-only-fallback", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Primary",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));

        Assert.True(Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("B").IsFullyCovered);
    }

    [Fact]
    public void EffectiveProfilePlannerRegistersSlotFallbackAsNamedFamily() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular, onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("slot-fallback", fonts))
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate(
                        "Slot Fallback",
                        ManagedTextShapingTestAssets.CreateFont('B'))
                },
                new[] { PdfStandardFont.Helvetica }));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);

        Assert.True(options.HasNamedFontFamily("Slot Fallback"));
        Assert.True(planner.PlanText("AB").IsFullyCovered);
    }

    [Fact]
    public void LateSlotFallbackCollisionUsesDistinctNamedFallbackBytes() {
        byte[] slotData = ManagedTextShapingTestAssets.CreateFont('A');
        var fonts = new OfficeFontFaceCollection()
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('B'));
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "late-slot-collision",
                fonts))
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate("Shared", slotData)
                },
                new[] { PdfStandardFont.Helvetica }));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Shared",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackSegment segment = Assert.Single(
            planner.PlanText("A").Segments);
        PdfEmbeddedFontFallbackCandidate selected =
            planner.Candidates[segment.FontIndex];

        Assert.NotEqual("Shared", selected.FontName);
        Assert.Equal(slotData, selected.DataSnapshot);
        Assert.Equal(
            slotData,
            options.NamedFontFamilies[selected.FontName].Regular);
    }

    [Fact]
    public void RangeScopedPlannerKeepsWhitespaceWithAdjacentFont()
    {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont(' ', 'A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-whitespace", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackPlan plan = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("A A");

        Assert.True(plan.IsFullyCovered);
        Assert.Single(plan.Segments);
        Assert.Equal("A A", plan.Segments[0].Text);
    }

    [Fact]
    public void RangeScopedPlannerKeepsLeadingWhitespaceOutsideAuthoredFontSegment()
    {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont(' ', 'A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-leading-whitespace", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackPlan plan = planner.PlanText(" \u0301A");

        Assert.True(plan.IsFullyCovered);
        PdfTextFallbackSegment segment = Assert.Single(plan.Segments);
        Assert.Equal(2, segment.StartIndex);
        Assert.Equal("A", segment.Text);
        var styleTemplate = new PdfTextRun(
            string.Empty,
            bold: true,
            underline: true,
            color: global::OfficeIMO.OfficeColor.FromRgb(10, 20, 30),
            italic: true,
            strikethrough: true,
            fontSize: global::OfficeIMO.OfficeLength.Points(13),
            standardFont: PdfStandardFont.Courier,
            baseline: OfficeTextBaseline.Superscript,
            backgroundColor: global::OfficeIMO.OfficeColor.FromRgb(40, 50, 60),
            fontFamily: "Scoped");
        IReadOnlyList<PdfTextRun> runs = plan.ToNamedTextRuns(
            planner.FontFamilyNames,
            styleTemplate);
        Assert.Equal(" \u0301", runs[0].Text);
        Assert.True(runs[0].Bold);
        Assert.True(runs[0].Underline);
        Assert.Equal(styleTemplate.Color, runs[0].Color);
        Assert.True(runs[0].Italic);
        Assert.True(runs[0].Strikethrough);
        Assert.Equal(13, (runs[0].FontSize?.ToPoints()));
        Assert.Equal(PdfStandardFont.Courier, runs[0].StandardFont);
        Assert.Equal(OfficeTextBaseline.Superscript, runs[0].Baseline);
        Assert.Equal(styleTemplate.BackgroundColor, runs[0].BackgroundColor);
        Assert.Null(runs[0].FontFamily);
        Assert.Equal("A", runs[1].Text);
        Assert.Equal(planner.FontFamilyNames[segment.FontIndex], runs[1].FontFamily);
    }

    [Fact]
    public void EncodingPreflightResetsRangeScopedWhitespaceContextAtTextBoundaries() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A', 0x2003), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped-boundary", fonts));

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] { PdfTextRun.Create("A\n\u2003", fontFamily: "Scoped") },
                options,
                PdfStandardFont.Helvetica,
                "profile boundary preflight");

        Assert.Single(diagnostics);
    }

    [Fact]
    public void RangeScopedProfileFacesSelectRequestedRunStyle() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold),
                onlyA)
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("styled-scoped", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: true,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackSegment segment = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
                .PlanText("A")
                .Segments);

        Assert.Equal(
            fonts.Faces.Single(face => face.Style == OfficeFontStyle.Bold).ResourceFamilyName,
            segment.FontName);
    }

    [Fact]
    public void RangeScopedProfileFacesApplyStyleBeforeOverlappingRangeOrder() {
        var aThroughB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'B')
        });
        var aThroughC = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'C')
        });
        byte[] bold = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        byte[] regular = ManagedTextShapingTestAssets.CreateFont('A', 'B', 'C');
        var fonts = new OfficeFontFaceCollection()
            .Add("Scoped", bold, OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold), aThroughB)
            .Add("Scoped", regular, OfficeFontFaceDescriptor.Regular, aThroughC);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "styled-overlap",
                fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: true,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackSegment segment = Assert.Single(
            planner.PlanText("A").Segments);

        Assert.Equal(bold, planner.Candidates[segment.FontIndex].DataSnapshot);
        Assert.Contains(planner.Candidates, candidate =>
            candidate.DataSnapshot.SequenceEqual(regular));
    }

    [Fact]
    public void ReplaceProfileDoesNotExcludeUnrestrictedFaceReusingCallerFamilyName() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "Shared",
                ManagedTextShapingTestAssets.CreateFont('A')));
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Shared",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('B'));

        options.RenderingProfile(new OfficeRenderingProfile("replacement", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Shared",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        Assert.True(Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("B").IsFullyCovered);
    }

    [Fact]
    public void RangeScopedPlannerPreservesStyledUnrestrictedFaces() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add("Scoped", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold));
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("styled-catch-all", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: true,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackSegment segment = Assert.Single(
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
                .PlanText("B")
                .Segments);

        Assert.Equal("Scoped", segment.FontName);
        Assert.Equal(
            OfficeFontStyle.Bold,
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
                .Candidates[segment.FontIndex].Style);
    }

    [Fact]
    public void RangeScopedPlannerPrefersNewestOverlappingFace() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var first = ManagedTextShapingTestAssets.CreateFont('A');
        var newest = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        var fonts = new OfficeFontFaceCollection()
            .Add("Scoped", first, OfficeFontFaceDescriptor.Regular, onlyA)
            .Add("Scoped", newest, OfficeFontFaceDescriptor.Regular, onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("newest-scoped", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);
        PdfTextFallbackSegment segment = Assert.Single(planner.PlanText("A").Segments);

        Assert.Equal(newest, planner.Candidates[segment.FontIndex].DataSnapshot);
    }

    [Fact]
    public void RangeScopedPlannerResolvesOfficeFamilyListsInOrder() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("family-list", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "\"Missing\", \"Scoped\", \"Backup\"",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));

        Assert.True(Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void CallerNamedFamilyWinsBeforeLaterProfileFamilyInOfficeList() {
        var options = new PdfCreateOptions {
            CompressContentStreams = false
        }.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            "Caller",
            ManagedTextShapingTestAssets.CreateFont(' ', 'A')));
        var fonts = new OfficeFontFaceCollection()
            .Add("Profile", ManagedTextShapingTestAssets.CreateFont(' ', 'A', 'B'));
        options.RenderingProfile(
            new OfficeRenderingProfile("caller-priority", fonts),
            OfficeRenderingProfileApplyMode.Overlay);

        byte[] pdf = PdfDocument.Create(options)
            .Paragraph(paragraph => paragraph.AddText("A").FontFamily("Caller, Profile"))
            .ToBytes();
        string raw = System.Text.Encoding.ASCII.GetString(pdf);

        Assert.Matches(OfficeIMO.Tests.Pdf.PdfTestContentText.BaseFontPattern("Caller-Regular"), raw);
        Assert.DoesNotMatch(OfficeIMO.Tests.Pdf.PdfTestContentText.BaseFontPattern("Profile-Regular"), raw);
    }

    [Fact]
    public void EncodingPreflightCombinesCallerAndProfileFamiliesInOfficeList() {
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "Caller",
                ManagedTextShapingTestAssets.CreateFont('A')));
        var fonts = new OfficeFontFaceCollection()
            .Add("Profile", ManagedTextShapingTestAssets.CreateFont('B'));
        options.RenderingProfile(
            new OfficeRenderingProfile("caller-profile-preflight", fonts),
            OfficeRenderingProfileApplyMode.Overlay);

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] {
                    PdfTextRun.Create("AB", fontFamily: "Caller, Profile")
                },
                options,
                PdfStandardFont.Helvetica,
                "mixed family preflight");

        Assert.Empty(diagnostics);
    }

    [Fact]
    public void CallerAndProfileFallbackDoNotSplitCombiningGraphemeAcrossFonts() {
        var options = new PdfCreateOptions()
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "Caller",
                ManagedTextShapingTestAssets.CreateFont(' ', 'a')));
        var markRange = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('\u0301', '\u0301')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Marks",
                ManagedTextShapingTestAssets.CreateFont('\u0301'), OfficeFontFaceDescriptor.Regular,
                markRange)
            .AddFallbackFamily("Marks");
        options.RenderingProfile(
            new OfficeRenderingProfile("mark-fallback", fonts),
            OfficeRenderingProfileApplyMode.Overlay);

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] {
                    PdfTextRun.Create("a\u0301", fontFamily: "Caller, Marks")
                },
                options,
                PdfStandardFont.Helvetica,
                "mixed grapheme preflight");

        Assert.Single(diagnostics);

        PdfTextEncodingPreflightException exception = Assert.Throws<PdfTextEncodingPreflightException>(() =>
            PdfDocument.Create(options)
                .Paragraph(paragraph => paragraph.AddText("a\u0301").FontFamily("Caller"))
                .ToBytes());

        PdfTextEncodingDiagnostic writerDiagnostic = Assert.Single(exception.TextEncodingDiagnostics);
        Assert.Equal(0, writerDiagnostic.Index);
    }

    [Fact]
    public void WinAnsiAndRegisteredFallbackDoNotSplitCombiningGraphemeAcrossFonts() {
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(new[] {
                new PdfEmbeddedFontFallbackCandidate(
                    "Marks",
                    ManagedTextShapingTestAssets.CreateFont('\u0301'))
            }));

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedText(
                "a\u0301",
                options,
                PdfStandardFont.Helvetica,
                "ordinary fallback grapheme preflight");

        PdfTextEncodingDiagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(0, diagnostic.Index);
    }

    [Fact]
    public void RequestedRangeFamilyCombinesWithDeclaredFallbacks() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add("Secondary", ManagedTextShapingTestAssets.CreateFont('B'))
            .AddFallbackFamily("Secondary");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("mixed-scoped", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Scoped",
            bold: false,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfTextFallbackPlan plan = Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks)
            .PlanText("AB");

        Assert.True(plan.IsFullyCovered);
        Assert.Equal(2, plan.Segments.Count);
        Assert.Equal(fonts.Faces[0].ResourceFamilyName, plan.Segments[0].FontName);
        Assert.Equal("Secondary", plan.Segments[1].FontName);
    }

    [Fact]
    public void DeclaredFallbackPlannerUsesRequestedRunStyle()
    {
        var onlyC = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('C', 'C')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Primary",
                ManagedTextShapingTestAssets.CreateFont('C'), OfficeFontFaceDescriptor.Regular,
                onlyC)
            .Add("Fallback", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("styled-fallback", fonts));

        Assert.True(options.TryGetEffectiveRenderingProfileFallbacks(
            "Primary",
            bold: true,
            italic: false,
            out PdfEmbeddedFontFallbackSet? fallbacks));
        PdfEmbeddedFontFallbackSet planner =
            Assert.IsType<PdfEmbeddedFontFallbackSet>(fallbacks);

        Assert.True(planner.PlanText("B").IsFullyCovered);
        Assert.False(planner.PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void GlobalDeclaredFallbackPlannerUsesRequestedRunStyle() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Fallback", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("global-styled-fallback", fonts));

        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: true,
                italic: false));

        Assert.True(planner.PlanText("B").IsFullyCovered);
        Assert.False(planner.PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void RangeScopedFallbackFacesUseAuthoredFamilyForStyleSelection() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold),
                onlyA)
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("range-styled-fallback", fonts));

        PdfEmbeddedFontFallbackSet regularPlanner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: false,
                italic: false));
        PdfEmbeddedFontFallbackSet boldPlanner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: true,
                italic: false));

        Assert.Equal(
            fonts.Faces[0].ResourceFamilyName,
            Assert.Single(regularPlanner.PlanText("A").Segments).FontName);
        Assert.Equal(
            fonts.Faces[1].ResourceFamilyName,
            Assert.Single(boldPlanner.PlanText("A").Segments).FontName);
    }

    [Fact]
    public void DeclaredFallbackPlannerPreservesFamilyPriorityBeforeStyle() {
        var fonts = new OfficeFontFaceCollection()
            .Add("First", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Second",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("First")
            .AddFallbackFamily("Second");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("family-priority", fonts));

        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: true,
                italic: false));
        PdfTextFallbackSegment segment = Assert.Single(planner.PlanText("A").Segments);

        Assert.Equal("First", segment.FontName);
    }

    [Fact]
    public void BoldItalicFallbackUsesRegularBeforePartialStyles() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Fallback", ManagedTextShapingTestAssets.CreateFont('A'))
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("bold-italic", fonts));

        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: true,
                italic: true));

        Assert.True(planner.PlanText("A").IsFullyCovered);
        Assert.False(planner.PlanText("B").IsFullyCovered);
    }

    [Fact]
    public void FallbackWithoutExactOrRegularFaceUsesReverseRegistrationOrder() {
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('B'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Italic))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("registration-order", fonts));

        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: false,
                italic: false));

        Assert.True(planner.PlanText("B").IsFullyCovered);
        Assert.False(planner.PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void DiagnosticsUseStyledGlobalFallbackWhenFamilyPlannerIsUnavailable() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Fallback", ManagedTextShapingTestAssets.CreateFont('\u0416'))
            .Add(
                "Fallback",
                ManagedTextShapingTestAssets.CreateFont('\u0419'), OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold))
            .AddFallbackFamily("Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("diagnostic-style", fonts));

        IReadOnlyList<PdfTextEncodingDiagnostic> covered =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] {
                    PdfTextRun.Create("\u0419", fontFamily: "Missing").Bold()
                },
                options,
                PdfStandardFont.Helvetica,
                "styled global fallback");
        IReadOnlyList<PdfTextEncodingDiagnostic> uncovered =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] {
                    PdfTextRun.Create("\u0416", fontFamily: "Missing").Bold()
                },
                options,
                PdfStandardFont.Helvetica,
                "styled global fallback");

        Assert.Empty(covered);
        Assert.NotEmpty(uncovered);
    }

    [Fact]
    public void ResourceScopedFallbackStaysScopedAcrossOverlay() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var initialFonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        initialFonts.AddFallbackFamily(initialFonts.Faces[0].ResourceFamilyName);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("resource-scoped", initialFonts));
        var onlyC = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('C', 'C')
        });
        var overlayFonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('C'), OfficeFontFaceDescriptor.Regular,
                onlyC);

        options.RenderingProfile(
            new OfficeRenderingProfile("resource-overlay", overlayFonts),
            OfficeRenderingProfileApplyMode.Overlay);

        PdfEmbeddedFontFallbackSet planner = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.GetEffectiveRenderingProfileDeclaredFallbacks(
                bold: false,
                italic: false));
        Assert.True(planner.PlanText("A").IsFullyCovered);
        Assert.False(planner.PlanText("C").IsFullyCovered);
    }

    [Fact]
    public void OverlaySlotFallbackCollisionStillRegistersProfileNamedFamily() {
        byte[] slotData = ManagedTextShapingTestAssets.CreateFont('A');
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate(
                        "Shared",
                        slotData)
                },
                new[] { PdfStandardFont.Helvetica }));
        var fonts = new OfficeFontFaceCollection()
            .Add("Shared", ManagedTextShapingTestAssets.CreateFont('B'));

        options.RenderingProfile(
            new OfficeRenderingProfile("slot-collision", fonts),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.True(options.HasNamedFontFamily("Shared"));
        Assert.True(options.NamedFontFamilies["Shared"].Regular
            .SequenceEqual(fonts.Faces[0].Bytes));
        PdfEmbeddedFontFallbackCandidate preserved = Assert.Single(
            options.EmbeddedFontFallbacks!.Candidates,
            candidate => candidate.FontName != "Shared");
        Assert.Equal(slotData, preserved.DataSnapshot);
        Assert.Equal(slotData, options.NamedFontFamilies[preserved.FontName].Regular);
        Assert.True(options.EmbeddedFontFallbacks.PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void OverlayPromotesSameNamedCompatibilityFallbacksToDistinctFamilies() {
        byte[] sharedData = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var onlyB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('B', 'B')
        });
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate("Shared", sharedData, onlyA),
                    new PdfEmbeddedFontFallbackCandidate("Shared", sharedData, onlyB)
                },
                new[] { PdfStandardFont.Helvetica, PdfStandardFont.TimesRoman }));
        var fonts = new OfficeFontFaceCollection()
            .Add("Profile", ManagedTextShapingTestAssets.CreateFont('C'));

        options.RenderingProfile(
            new OfficeRenderingProfile("same-name-slot-fallbacks", fonts),
            OfficeRenderingProfileApplyMode.Overlay);

        PdfEmbeddedFontFallbackSet promoted = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.EmbeddedFontFallbacks);
        Assert.True(promoted.UsesNamedFontFamilies);
        Assert.Equal(2, promoted.Candidates.Count);
        Assert.False(string.Equals(
            promoted.Candidates[0].FontName,
            promoted.Candidates[1].FontName,
            StringComparison.OrdinalIgnoreCase));
        Assert.True(promoted.PlanText("AB").IsFullyCovered);
    }

    [Fact]
    public void EncodingPreflightUsesRangeScopedAuthoredFamilyPlanner() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("preflight-scoped", fonts));

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] { PdfTextRun.Create("A", fontFamily: "Scoped") },
                options,
                PdfStandardFont.Helvetica,
                "profile preflight");

        Assert.Empty(diagnostics);
    }

    [Fact]
    public void EncodingPreflightFallsBackWhenProfilePlannerIsIncomplete() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .AddFallbackFamily("Scoped");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("incomplete-preflight", fonts));

        IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics =
            PdfTextDiagnostics.AnalyzeGeneratedTextRuns(
                new[] { PdfTextRun.Create("B") },
                options,
                PdfStandardFont.Helvetica,
                "profile fallback preflight");

        Assert.Empty(diagnostics);
    }

    [Fact]
    public void ClearingNamedFamiliesAlsoClearsRangeScopedAuthoredFamilyPlanner() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("clear-scoped", fonts));

        options.ClearNamedFontFamilies();

        Assert.False(options.TryGetRenderingProfileFamilyFallbacks(
            "Scoped",
            out _));
        Assert.Null(options.EmbeddedFontFallbacks);
    }

    [Fact]
    public void ClearingNamedFamiliesPreservesCallerOwnedSlotFallbackPlanner() {
        var slotFallbacks = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate(
                    "Caller slot",
                    ManagedTextShapingTestAssets.CreateFont('A'))
            },
            new[] { PdfStandardFont.Helvetica });
        var options = new PdfCreateOptions()
            .RegisterEmbeddedFontFallbacks(slotFallbacks);

        options.ClearNamedFontFamilies();

        Assert.Equal(
            new[] { PdfStandardFont.Helvetica },
            options.EmbeddedFontFallbacks?.FontSlots);
    }

    [Fact]
    public void LatinLigatureFallbackRangesApplyToSourceCharacters() {
        byte[] font = ManagedTextShapingTestAssets.CreateFont('f', 'i', 0xFB01);
        var latin = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange(0x0000, 0x00FF)
        });
        var presentationOnly = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange(0xFB01, 0xFB01)
        });

        PdfTextFallbackPlan allowed = new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Latin", font, latin) })
            .PlanText("fi", shapingMode: PdfTextShapingMode.LatinLigatures);
        PdfTextFallbackPlan rejected = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate(
                    "Presentation only",
                    font,
                    presentationOnly)
            })
            .PlanText("fi", shapingMode: PdfTextShapingMode.LatinLigatures);

        Assert.True(allowed.IsFullyCovered);
        Assert.False(rejected.IsFullyCovered);
    }

    [Fact]
    public void LatinLigatureDoesNotMoveTextToALaterFont() {
        PdfTextFallbackPlan plan = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Letters", ManagedTextShapingTestAssets.CreateFont('f', 'i')),
            new PdfEmbeddedFontFallbackCandidate("Ligature", ManagedTextShapingTestAssets.CreateFont('f', 'i', 0xFB01))
        }).PlanText("fi", shapingMode: PdfTextShapingMode.LatinLigatures);

        Assert.Equal("Letters", Assert.Single(plan.Segments).FontName);
    }

    [Fact]
    public void FallbackPlannerKeepsCombiningGraphemeWithinOneFont() {
        var baseRange = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('a', 'a')
        });
        var markRange = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange(0x0301, 0x0301)
        });
        PdfTextFallbackPlan splitCandidates = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate(
                    "Base",
                    ManagedTextShapingTestAssets.CreateFont('a'),
                    baseRange),
                new PdfEmbeddedFontFallbackCandidate(
                    "Mark",
                    ManagedTextShapingTestAssets.CreateFont(0x0301),
                    markRange)
            })
            .PlanText("a\u0301");
        PdfTextFallbackPlan completeCandidate = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate(
                    "Complete",
                    ManagedTextShapingTestAssets.CreateFont('a', 0x0301))
            })
            .PlanText("a\u0301");

        Assert.False(splitCandidates.IsFullyCovered);
        Assert.Empty(splitCandidates.Segments);
        Assert.Single(splitCandidates.Diagnostics);
        Assert.True(completeCandidate.IsFullyCovered);
        Assert.Equal("a\u0301", Assert.Single(completeCandidate.Segments).Text);
    }

    [Fact]
    public void FallbackRunExpansionAppliesHorizontalOffsetOnlyOnce() {
        PdfTextFallbackPlan plan = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate("Latin A", ManagedTextShapingTestAssets.CreateFont('A')),
                new PdfEmbeddedFontFallbackCandidate("Latin B", ManagedTextShapingTestAssets.CreateFont('B'))
            })
            .PlanText("AB");
        var template = new PdfTextRun("template").WithHorizontalOffset(24D);

        IReadOnlyList<PdfTextRun> standardRuns = plan.ToTextRuns(
            new[] { PdfStandardFont.Helvetica, PdfStandardFont.TimesRoman }, template);
        IReadOnlyList<PdfTextRun> namedRuns = plan.ToNamedTextRuns(
            new[] { "Latin A", "Latin B" }, template);

        Assert.Equal(2, standardRuns.Count);
        Assert.Equal(24D, standardRuns[0].HorizontalOffset);
        Assert.Equal(0D, standardRuns[1].HorizontalOffset);
        Assert.Equal(2, namedRuns.Count);
        Assert.Equal(24D, namedRuns[0].HorizontalOffset);
        Assert.Equal(0D, namedRuns[1].HorizontalOffset);
    }

    [Fact]
    public void ReplaceClearsPreviouslyRegisteredPdfFontState() {
        var options = new PdfCreateOptions()
            .FontFamily(new PdfEmbeddedFontFamily(
                "Existing Standard",
                ManagedTextShapingTestAssets.CreateFont('C')))
            .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "Existing Family",
                ManagedTextShapingTestAssets.CreateFont('A')))
            .RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate(
                        "Existing Fallback",
                        ManagedTextShapingTestAssets.CreateFont('B'))
                }));

        options.RenderingProfile(new OfficeRenderingProfile("managed-only"));

        Assert.Empty(options.NamedFontFamilies);
        Assert.Empty(options.EmbeddedFonts);
        Assert.Null(options.EmbeddedFontFallbacks);
    }

    [Fact]
    public void RenderingProfileFamilyCapacityIsValidatedBeforeOptionsAreMutated() {
        var originalProvider = new DecliningTextShapingProvider();
        var replacementProvider = OfficeManagedTextShapingProvider.Instance;
        var options = new PdfCreateOptions {
            TextShapingProvider = originalProvider,
            Language = "en"
        }.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            "Existing",
            ManagedTextShapingTestAssets.CreateFont('A')));
        var fonts = new OfficeFontFaceCollection();
        for (int index = 0; index <= PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            fonts.Add(
                $"Family {index}",
                ManagedTextShapingTestAssets.CreateFont('A'));
        }

        Assert.Throws<InvalidOperationException>(() =>
            options.RenderingProfile(new OfficeRenderingProfile(
                "too-many-families",
                fonts,
                replacementProvider,
                "pl")));

        Assert.Same(originalProvider, options.TextShapingProvider);
        Assert.Equal("en", options.Language);
        Assert.True(options.HasNamedFontFamily("Existing"));
        Assert.Single(options.NamedFontFamilies);
    }

    [Fact]
    public void InvalidRenderingProfileLanguageIsRejectedBeforeOptionsAreMutated() {
        var originalProvider = new DecliningTextShapingProvider();
        var replacementProvider = OfficeManagedTextShapingProvider.Instance;
        var options = new PdfCreateOptions {
            TextShapingProvider = originalProvider,
            Language = "en"
        };
        var profile = new OfficeRenderingProfile(
            "invalid-language",
            textShapingProvider: replacementProvider,
            textShapingLanguage: "pl\u0001");

        Assert.Throws<ArgumentException>(() =>
            options.RenderingProfile(profile));

        Assert.Same(originalProvider, options.TextShapingProvider);
        Assert.Equal("en", options.Language);
    }

    [Fact]
    public void RenderingProfileCapacityIncludesPromotedCompatibilityFallbacks() {
        var originalProvider = new DecliningTextShapingProvider();
        var options = new PdfCreateOptions {
            TextShapingProvider = originalProvider,
            Language = "en"
        };
        byte[] data = ManagedTextShapingTestAssets.CreateFont('A');
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies - 1; index++) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                $"Existing {index}",
                data));
        }
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Slot", data) },
            new[] { PdfStandardFont.Helvetica }));
        var fonts = new OfficeFontFaceCollection().Add("Profile", data);

        Assert.Throws<InvalidOperationException>(() =>
            options.RenderingProfile(
                new OfficeRenderingProfile(
                    "slot-capacity",
                    fonts,
                    OfficeManagedTextShapingProvider.Instance,
                    "pl"),
                OfficeRenderingProfileApplyMode.Overlay));

        Assert.Same(originalProvider, options.TextShapingProvider);
        Assert.Equal("en", options.Language);
        Assert.Equal(
            PdfCreateOptions.MaximumNamedFontFamilies - 1,
            options.NamedFontFamilies.Count);
        Assert.False(options.EmbeddedFontFallbacks!.UsesNamedFontFamilies);
    }

    [Fact]
    public void FontlessOverlayDoesNotPromoteCompatibilityFallbacks() {
        byte[] data = ManagedTextShapingTestAssets.CreateFont('A');
        var options = new PdfCreateOptions();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                $"Existing {index}",
                data));
        }
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Slot", data) },
            new[] { PdfStandardFont.Helvetica }));

        options.RenderingProfile(
            new OfficeRenderingProfile(
                "shaping-only",
                textShapingProvider: OfficeManagedTextShapingProvider.Instance),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(
            PdfCreateOptions.MaximumNamedFontFamilies,
            options.NamedFontFamilies.Count);
        Assert.False(options.EmbeddedFontFallbacks!.UsesNamedFontFamilies);
        Assert.Equal(
            new[] { PdfStandardFont.Helvetica },
            options.EmbeddedFontFallbacks.FontSlots);
    }

    [Fact]
    public void FullyShadowedOverlayDoesNotPromoteOrReserveFallbackFamilies() {
        byte[] data = ManagedTextShapingTestAssets.CreateFont('A');
        var options = new PdfCreateOptions();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                $"Existing {index}",
                data));
        }
        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Slot", data) },
            new[] { PdfStandardFont.Helvetica }));
        var fonts = new OfficeFontFaceCollection()
            .Add("Existing 0", data)
            .AddFallbackFamily("Existing 0");

        options.RenderingProfile(
            new OfficeRenderingProfile(
                "shadowed",
                fonts,
                OfficeManagedTextShapingProvider.Instance,
                "pl"),
            OfficeRenderingProfileApplyMode.Overlay);

        Assert.Equal(
            PdfCreateOptions.MaximumNamedFontFamilies,
            options.NamedFontFamilies.Count);
        Assert.False(options.EmbeddedFontFallbacks!.UsesNamedFontFamilies);
        Assert.Equal(
            new[] { PdfStandardFont.Helvetica },
            options.EmbeddedFontFallbacks.FontSlots);
        Assert.Same(
            OfficeManagedTextShapingProvider.Instance,
            options.TextShapingProvider);
        Assert.Equal("pl", options.Language);
    }

    [Fact]
    public void CallerNamedFallbackCapacityFailureIsAtomic() {
        byte[] profileData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] callerData = ManagedTextShapingTestAssets.CreateFont('B');
        var fonts = new OfficeFontFaceCollection();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            fonts.Add($"Profile {index}", profileData);
        }
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "full-profile",
                fonts));
        var callerFallbacks = new PdfEmbeddedFontFallbackSet(new[] {
            new PdfEmbeddedFontFallbackCandidate("Profile 0", callerData),
            new PdfEmbeddedFontFallbackCandidate("Caller New", callerData)
        });

        Assert.Throws<InvalidOperationException>(() =>
            options.RegisterEmbeddedFontFallbacks(callerFallbacks));

        Assert.Equal(
            PdfCreateOptions.MaximumNamedFontFamilies,
            options.NamedFontFamilies.Count);
        Assert.Null(options.EmbeddedFontFallbacks);
        Assert.False(options.ShouldPreferSelectedCallerFamily("Profile 0"));
        Assert.False(options.HasNamedFontFamily("Caller New"));
    }

    [Fact]
    public void CallerFallbackRetainsPromotedProfileFamilyWithIdenticalBytes() {
        byte[] data = ManagedTextShapingTestAssets.CreateFont('A');
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", data)
            .AddFallbackFamily("Shared");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "shared-profile",
                profileFonts));

        options.RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(
            new[] { new PdfEmbeddedFontFallbackCandidate("Shared", data) },
            new[] { PdfStandardFont.Helvetica }));

        PdfEmbeddedFontFallbackSet fallback = Assert.IsType<PdfEmbeddedFontFallbackSet>(
            options.EmbeddedFontFallbacks);
        Assert.True(fallback.UsesNamedFontFamilies);
        Assert.True(fallback.PlanText("A").IsFullyCovered);
    }

    [Fact]
    public void ReplacingPromotedCompatibilityFallbackReusesItsNamedAlias() {
        byte[] profileData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] firstFallbackData = ManagedTextShapingTestAssets.CreateFont('B');
        byte[] secondFallbackData = ManagedTextShapingTestAssets.CreateFont('C');
        var profileFonts = new OfficeFontFaceCollection()
            .Add("Shared", profileData);
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "shared-profile",
                profileFonts));
        string? promotedFamilyName = null;

        for (int index = 0;
             index < PdfCreateOptions.MaximumNamedFontFamilies + 2;
             index++) {
            byte[] data = index % 2 == 0
                ? firstFallbackData
                : secondFallbackData;
            options.RegisterEmbeddedFontFallbacks(
                new PdfEmbeddedFontFallbackSet(
                    new[] {
                        new PdfEmbeddedFontFallbackCandidate("Shared", data)
                    },
                    new[] { PdfStandardFont.Helvetica }));

            PdfEmbeddedFontFallbackCandidate active = Assert.Single(
                options.EmbeddedFontFallbacks!.Candidates);
            promotedFamilyName ??= active.FontName;
            Assert.Equal(promotedFamilyName, active.FontName);
            Assert.Equal(data, options.NamedFontFamilies[active.FontName].Regular);
        }

        Assert.Equal(2, options.NamedFontFamilies.Count);
    }

    [Fact]
    public void FontConfigurationStateIncludesFallbackUnicodeRanges() {
        byte[] data = ManagedTextShapingTestAssets.CreateFont('A', 'B');
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var onlyB = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('B', 'B')
        });
        var options = new PdfCreateOptions {
            EmbeddedFontFallbacks = new PdfEmbeddedFontFallbackSet(
                new[] {
                    new PdfEmbeddedFontFallbackCandidate("Scoped", data, onlyA)
                },
                new[] { PdfStandardFont.Helvetica })
        };
        long first = options.FontConfigurationState;

        options.EmbeddedFontFallbacks = new PdfEmbeddedFontFallbackSet(
            new[] {
                new PdfEmbeddedFontFallbackCandidate("Scoped", data, onlyB)
            },
            new[] { PdfStandardFont.Helvetica });

        Assert.NotEqual(first, options.FontConfigurationState);
    }

    [Fact]
    public void FontConfigurationStateIncludesSyntheticItalicChoice() {
        byte[] regular = ManagedTextShapingTestAssets.CreateFont('A');
        var options = new PdfCreateOptions()
            .RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("State", regular));
        long syntheticState = options.FontConfigurationState;

        options.RegisterFontFamily(PdfStandardFont.Helvetica, new PdfEmbeddedFontFamily("State", regular, italic: regular));

        Assert.NotEqual(syntheticState, options.FontConfigurationState);
    }

    [Fact]
    public void AssigningEmbeddedFallbacksReleasesProfileDeclaredFallbacks() {
        var fonts = new OfficeFontFaceCollection()
            .Add("Profile Fallback", ManagedTextShapingTestAssets.CreateFont('A'))
            .AddFallbackFamily("Profile Fallback");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("profile", fonts));

        options.EmbeddedFontFallbacks = null;

        Assert.Null(options.EmbeddedFontFallbacks);
        Assert.Null(options.GetEffectiveRenderingProfileDeclaredFallbacks(
            bold: false,
            italic: false));
    }

    [Fact]
    public void RegisteringAuthoredFamilyReleasesScopedProfileResources() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "Scoped",
                ManagedTextShapingTestAssets.CreateFont('A'), OfficeFontFaceDescriptor.Regular,
                onlyA)
            .AddFallbackFamily("Scoped");
        string resourceFamilyName = fonts.Faces[0].ResourceFamilyName;
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile("scoped", fonts));
        Assert.True(options.HasNamedFontFamily(resourceFamilyName));

        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
            "Scoped",
            ManagedTextShapingTestAssets.CreateFont('B')));

        Assert.True(options.HasNamedFontFamily("Scoped"));
        Assert.False(options.HasNamedFontFamily(resourceFamilyName));
        Assert.False(options.TryGetRenderingProfileFamilyFallbacks(
            "Scoped",
            out _));
        Assert.Null(options.GetEffectiveRenderingProfileDeclaredFallbacks(
            bold: false,
            italic: false));
    }

    [Fact]
    public void SharedRenderingProfileFlowsThroughFirstPartyOfficePdfAdapters() {
        var profile = new OfficeRenderingProfile(
            "managed-polish",
            textShapingProvider: OfficeManagedTextShapingProvider.Instance,
            textShapingLanguage: "pl");

        var word = new OfficeIMO.Word.Pdf.WordPdfExportOptions().RenderingProfile(profile);
        var excel = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions().RenderingProfile(profile);
        var powerPoint = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(profile);

        Assert.Same(OfficeManagedTextShapingProvider.Instance, word.PdfOptions?.TextShapingProvider);
        Assert.Same(OfficeManagedTextShapingProvider.Instance, excel.PdfOptions?.TextShapingProvider);
        Assert.Same(OfficeManagedTextShapingProvider.Instance, powerPoint.PdfOptions?.TextShapingProvider);
        Assert.Equal("pl", word.PdfOptions?.Language);
        Assert.Equal("pl", excel.PdfOptions?.Language);
        Assert.Equal("pl", powerPoint.PdfOptions?.Language);
        var explicitlyConfiguredExcel = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions {
            PdfOptions = new PdfCreateOptions()
        }.RenderingProfile(profile);
        Assert.True(ReadExplicitPdfFontConfiguration(explicitlyConfiguredExcel));

        var explicitlyConfiguredPowerPoint =
            new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions {
                PdfOptions = new PdfCreateOptions()
            }.RenderingProfile(profile);
        Assert.True(
            explicitlyConfiguredPowerPoint.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void OfficePdfAdaptersRejectInvalidProfilesWithoutChangingPdfFonts() {
        var excel = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions();
        var word = new OfficeIMO.Word.Pdf.WordPdfExportOptions();
        var profile = new OfficeRenderingProfile("invalid-mode");
        var invalidMode = (OfficeRenderingProfileApplyMode)int.MaxValue;

        Assert.Throws<ArgumentNullException>(() => excel.RenderingProfile(null!));
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            excel.RenderingProfile(profile, invalidMode));
        Assert.Empty(excel.PdfOptions.NamedFontFamilies);

        Assert.Throws<ArgumentNullException>(() => word.RenderingProfile(null!));
        Assert.Throws<ArgumentOutOfRangeException>(() =>
            word.RenderingProfile(profile, invalidMode));
        Assert.Empty(word.PdfOptions.NamedFontFamilies);
    }

    [Fact]
    public void ExcelShapingOnlyProfileDoesNotBecomeExplicitFontConfiguration() {
        var options = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
            .RenderingProfile(new OfficeRenderingProfile("shaping-only"));
        System.Reflection.PropertyInfo state = typeof(OfficeIMO.Excel.Pdf.ExcelPdfExportOptions)
            .GetProperty(
                "HasExplicitPdfFontConfiguration",
                System.Reflection.BindingFlags.Instance
                | System.Reflection.BindingFlags.NonPublic)!;

        Assert.False(Assert.IsType<bool>(state.GetValue(options)));

        options.PdfOptions!.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(13);

        Assert.True(Assert.IsType<bool>(state.GetValue(options)));
    }

    [Fact]
    public void RepeatedExcelFontlessReplacementPreservesCallerAssignment() {
        var fontless = new OfficeRenderingProfile("shaping-only");
        var options = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
            .RenderingProfile(fontless);
        options.PdfOptions!.DefaultFont = PdfStandardFont.Courier;

        options.RenderingProfile(
            fontless,
            OfficeRenderingProfileApplyMode.Replace);

        System.Reflection.PropertyInfo state = typeof(OfficeIMO.Excel.Pdf.ExcelPdfExportOptions)
            .GetProperty(
                "HasExplicitPdfFontConfiguration",
                System.Reflection.BindingFlags.Instance
                | System.Reflection.BindingFlags.NonPublic)!;
        Assert.True(Assert.IsType<bool>(state.GetValue(options)));
        Assert.Equal(PdfStandardFont.Courier, options.PdfOptions.DefaultFont);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ExcelRenderingProfilePreservesWorksheetPageSizeUntilCallerOverridesIt(bool cloneOptions) {
        using var workbook = OfficeIMO.Excel.ExcelDocument.Create(new MemoryStream());
        OfficeIMO.Excel.ExcelSheet sheet = workbook.AddSheet("Profile");
        sheet.Cell(1, 1).Value("Profile page size");
        sheet.PageSetup.PaperSize = OfficeIMO.Excel.ExcelPaperSize.A3;
        var options = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
            .RenderingProfile(OfficeRenderingProfile.Managed);
        if (cloneOptions) options = options.Clone();

        byte[] worksheetSized = (OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.ToPdf(
            workbook,
            options)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using (var pdf = UglyToad.PdfPig.PdfDocument.Open(worksheetSized)) {
            UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
            Assert.InRange((double)page.Width, 841D, 843D);
            Assert.InRange((double)page.Height, 1190D, 1192D);
        }

        options.PdfOptions!.PageSetup.Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(300),OfficeIMO.OfficeLength.Points(400));
        byte[] explicitlySized = (OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.ToPdf(
            workbook,
            options)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        using var explicitPdf = UglyToad.PdfPig.PdfDocument.Open(explicitlySized);
        UglyToad.PdfPig.Content.Page explicitPage = explicitPdf.GetPage(1);
        Assert.InRange((double)explicitPage.Width, 299.9D, 300.1D);
        Assert.InRange((double)explicitPage.Height, 399.9D, 400.1D);
    }

    [Fact]
    public void FontlessReplacementRestoresOfficeAdapterFontDiscovery() {
        static bool HasExplicitFontConfiguration(object options) =>
            (bool)(options.GetType().GetProperty(
                    "HasExplicitPdfFontConfiguration",
                    System.Reflection.BindingFlags.Instance
                    | System.Reflection.BindingFlags.NonPublic)
                ?.GetValue(options)
                ?? throw new InvalidOperationException(
                    "The PDF adapter font-configuration state was not found."));

        var configuredFonts = new OfficeFontFaceCollection()
            .Add("Configured", ManagedTextShapingTestAssets.CreateFont('A'));
        var configured = new OfficeRenderingProfile("configured", configuredFonts);
        var fontless = new OfficeRenderingProfile("fontless");

        var word = new OfficeIMO.Word.Pdf.WordPdfExportOptions()
            .RenderingProfile(configured)
            .RenderingProfile(fontless);
        var excel = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
            .RenderingProfile(configured)
            .RenderingProfile(fontless);
        var powerPoint = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(configured)
            .RenderingProfile(fontless);

        Assert.False(HasExplicitFontConfiguration(word));
        Assert.False(HasExplicitFontConfiguration(excel));
        Assert.False(HasExplicitFontConfiguration(powerPoint));
    }

    [Fact]
    public void ClearingPdfFontsRestoresOfficeAdapterFontDiscovery() {
        static bool HasExplicitFontConfiguration(object options) =>
            (bool)(options.GetType().GetProperty(
                    "HasExplicitPdfFontConfiguration",
                    System.Reflection.BindingFlags.Instance
                    | System.Reflection.BindingFlags.NonPublic)
                ?.GetValue(options)
                ?? throw new InvalidOperationException(
                    "The PDF adapter font-configuration state was not found."));

        var fontless = new OfficeRenderingProfile("fontless");
        var adapters = new object[] {
            new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions().RenderingProfile(fontless),
            new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions().RenderingProfile(fontless)
        };

        foreach (object adapter in adapters) {
            PdfCreateOptions pdfOptions = adapter switch {
                OfficeIMO.Excel.Pdf.ExcelPdfExportOptions excel => excel.PdfOptions!,
                OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions powerPoint =>
                    powerPoint.PdfOptions!,
                _ => throw new InvalidOperationException("Unknown PDF adapter.")
            };

            pdfOptions.RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                "Temporary Named",
                ManagedTextShapingTestAssets.CreateFont('A')));
            Assert.True(HasExplicitFontConfiguration(adapter));
            pdfOptions.ClearNamedFontFamilies();
            Assert.False(HasExplicitFontConfiguration(adapter));

            pdfOptions.RegisterFontFamily(
                PdfStandardFont.Helvetica,
                new PdfEmbeddedFontFamily(
                    "Temporary Standard",
                    ManagedTextShapingTestAssets.CreateFont('B')));
            Assert.True(HasExplicitFontConfiguration(adapter));
            pdfOptions.ClearEmbeddedStandardFonts();
            Assert.False(HasExplicitFontConfiguration(adapter));
        }
    }

    [Fact]
    public void ExcelRenderingProfileHonorsEqualValueLetterPageSizeAssignment() {
        using var workbook = OfficeIMO.Excel.ExcelDocument.Create(new MemoryStream());
        OfficeIMO.Excel.ExcelSheet sheet = workbook.AddSheet("Profile");
        sheet.Cell(1, 1).Value("Explicit Letter page size");
        sheet.PageSetup.PaperSize = OfficeIMO.Excel.ExcelPaperSize.A3;
        var options = new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
            .RenderingProfile(OfficeRenderingProfile.Managed);

        options.PdfOptions!.PageSetup.Size = new OfficePageSize(OfficeIMO.OfficeLength.Points(612),OfficeIMO.OfficeLength.Points(792));
        byte[] explicitlySized = (OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.ToPdf(
            workbook,
            options)).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        using var pdf = UglyToad.PdfPig.PdfDocument.Open(explicitlySized);
        UglyToad.PdfPig.Content.Page page = pdf.GetPage(1);
        Assert.InRange((double)page.Width, 611.9D, 612.1D);
        Assert.InRange((double)page.Height, 791.9D, 792.1D);
    }

    [Fact]
    public void SharedRenderingProfileSurvivesOfficeAdapterCloningAndPdfGeneration() {
        OfficeRenderingProfile profile = OfficeRenderingProfile.Managed;
        byte[] wordPdf;
        using (var wordStream = new MemoryStream())
        using (OfficeIMO.Word.WordDocument word = OfficeIMO.Word.WordDocument.Create(wordStream)) {
            word.AddParagraph("Word profile proof");
            wordPdf = (OfficeIMO.Word.Pdf.WordPdfConverterExtensions.ToPdf(
                word,
                new OfficeIMO.Word.Pdf.WordPdfExportOptions().RenderingProfile(profile))).ToBytes();
        }

        byte[] excelPdf;
        using (OfficeIMO.Excel.ExcelDocument excel =
            OfficeIMO.Excel.ExcelDocument.Create(new MemoryStream())) {
            excel.AddSheet("Profile").Cell(1, 1).Value("Excel profile proof");
            excelPdf = (OfficeIMO.Excel.Pdf.ExcelPdfConverterExtensions.ToPdf(
                excel,
                new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions().RenderingProfile(profile))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        }

        byte[] powerPointPdf;
        using (OfficeIMO.PowerPoint.PowerPointDocument powerPoint =
            OfficeIMO.PowerPoint.PowerPointDocument.Create(new MemoryStream())) {
            powerPoint.AddSlide().AddTextBox(
                "PowerPoint profile proof",                global::OfficeIMO.OfficeLength.Points(24),                global::OfficeIMO.OfficeLength.Points(24),                global::OfficeIMO.OfficeLength.Points(240),                global::OfficeIMO.OfficeLength.Points(40));
            powerPointPdf = (OfficeIMO.PowerPoint.Pdf.PowerPointPdfConverterExtensions.ToPdf(
                powerPoint,
                new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
                    .RenderingProfile(profile))).ToBytes(options:new global::OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        }

        Assert.Contains("Word profile proof", PdfReadDocument.Open(wordPdf).ExtractText());
        Assert.Contains("Excel profile proof", PdfReadDocument.Open(excelPdf).ExtractText());
        Assert.Contains("PowerPoint profile proof", PdfReadDocument.Open(powerPointPdf).ExtractText());
    }

    [Fact]
    public void WordNativeConversionUsesRangeScopedProfileFamily() {
        var onlyA = new OfficeFontUnicodeRangeSet(new[] {
            new OfficeFontUnicodeRange('A', 'A')
        });
        var fonts = new OfficeFontFaceCollection()
            .Add(
                "ScopedWord",
                ManagedTextShapingTestAssets.CreateFont(' ', 'A'), OfficeFontFaceDescriptor.Regular,
                onlyA);
        byte[] pdf;
        var saveOptions = new OfficeIMO.Word.Pdf.WordPdfExportOptions {
            PdfOptions = new PdfCreateOptions()
                .RegisterNamedFontFamily(new PdfEmbeddedFontFamily(
                    "SubstitutionTarget",
                    ManagedTextShapingTestAssets.CreateFont(' ', 'A', 'B')))
                .RegisterFontFamilySubstitution(
                    "ScopedWord",
                    "SubstitutionTarget",
                    PdfFontFamilySubstitutionImpact.Compatible)
        };
        saveOptions.RenderingProfile(
            new OfficeRenderingProfile("word-scoped", fonts),
            OfficeRenderingProfileApplyMode.Overlay);
        using (var stream = new MemoryStream())
        using (OfficeIMO.Word.WordDocument document =
            OfficeIMO.Word.WordDocument.Create(stream)) {
            document.AddParagraph("A").FontFamily("ScopedWord");
            pdf = (OfficeIMO.Word.Pdf.WordPdfConverterExtensions.ToPdf(
                document,
                saveOptions)).ToBytes();
        }

        using var parsed = UglyToad.PdfPig.PdfDocument.Open(pdf);
        string? selectedFont = Assert.Single(parsed.GetPage(1).Letters).FontName;
        Assert.NotNull(selectedFont);
        Assert.Contains(
            fonts.Faces[0].ResourceFamilyName,
            selectedFont,
            StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void PowerPointShapingOnlyProfileDoesNotBecomeExplicitFontConfiguration() {
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(new OfficeRenderingProfile("shaping-only"));

        Assert.False(options.HasExplicitPdfFontConfiguration);

        options.PdfOptions!.DefaultFont = PdfStandardFont.Courier;

        Assert.True(options.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void PowerPointFontProfileRemainsExplicitFontConfiguration() {
        var profile = new OfficeRenderingProfile(
            "font-profile",
            new OfficeFontFaceCollection()
                .Add("Profile", ManagedTextShapingTestAssets.CreateFont('A')));
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(profile);

        Assert.True(options.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void FreshFontlessOverlayDoesNotBecomeExplicitFontConfiguration() {
        var profile = new OfficeRenderingProfile("fontless-overlay");
        var word = new OfficeIMO.Word.Pdf.WordPdfExportOptions()
            .RenderingProfile(profile, OfficeRenderingProfileApplyMode.Overlay);
        var powerPoint = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(profile, OfficeRenderingProfileApplyMode.Overlay);

        Assert.False(word.HasExplicitPdfFontConfiguration);
        Assert.False(powerPoint.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void FontlessOverlayPreservesDirectCallerFontConfiguration() {
        var fontless = new OfficeRenderingProfile("fontless-overlay");
        var adapters = new object[] {
            new OfficeIMO.Word.Pdf.WordPdfExportOptions()
                .RenderingProfile(fontless),
            new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions()
                .RenderingProfile(fontless),
            new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
                .RenderingProfile(fontless)
        };

        foreach (object adapter in adapters) {
            PdfCreateOptions pdfOptions = adapter switch {
                OfficeIMO.Word.Pdf.WordPdfExportOptions word =>
                    word.PdfOptions!,
                OfficeIMO.Excel.Pdf.ExcelPdfExportOptions excel =>
                    excel.PdfOptions!,
                OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions powerPoint =>
                    powerPoint.PdfOptions!,
                _ => throw new InvalidOperationException()
            };
            pdfOptions.DefaultFont = PdfStandardFont.Courier;
            switch (adapter) {
                case OfficeIMO.Word.Pdf.WordPdfExportOptions word:
                    word.RenderingProfile(
                        fontless,
                        OfficeRenderingProfileApplyMode.Overlay);
                    break;
                case OfficeIMO.Excel.Pdf.ExcelPdfExportOptions excel:
                    excel.RenderingProfile(
                        fontless,
                        OfficeRenderingProfileApplyMode.Overlay);
                    break;
                case OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions powerPoint:
                    powerPoint.RenderingProfile(
                        fontless,
                        OfficeRenderingProfileApplyMode.Overlay);
                    break;
            }

            Assert.True(ReadExplicitPdfFontConfiguration(adapter));
            Assert.Equal(PdfStandardFont.Courier, pdfOptions.DefaultFont);
        }
    }

    [Fact]
    public void RejectedProfileLeavesAdapterPdfFontsUnchanged() {
        var fonts = new OfficeFontFaceCollection();
        for (int index = 0; index <= PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            fonts.Add(
                "Family" + index.ToString(
                    System.Globalization.CultureInfo.InvariantCulture),
                ManagedTextShapingTestAssets.CreateFont('A'));
        }
        var oversized = new OfficeRenderingProfile("oversized", fonts);
        var adapters = new object[] {
            new OfficeIMO.Word.Pdf.WordPdfExportOptions(),
            new OfficeIMO.Excel.Pdf.ExcelPdfExportOptions(),
            new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
        };

        foreach (object adapter in adapters) {
            Assert.Throws<InvalidOperationException>(() => {
                switch (adapter) {
                    case OfficeIMO.Word.Pdf.WordPdfExportOptions word:
                        word.RenderingProfile(oversized);
                        break;
                    case OfficeIMO.Excel.Pdf.ExcelPdfExportOptions excel:
                        excel.RenderingProfile(oversized);
                        break;
                    case OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions powerPoint:
                        powerPoint.RenderingProfile(oversized);
                        break;
                }
            });
            Assert.Empty(adapter switch {
                OfficeIMO.Word.Pdf.WordPdfExportOptions word =>
                    word.PdfOptions.NamedFontFamilies,
                OfficeIMO.Excel.Pdf.ExcelPdfExportOptions excel =>
                    excel.PdfOptions.NamedFontFamilies,
                OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions powerPoint =>
                    powerPoint.PdfOptions.NamedFontFamilies,
                _ => throw new InvalidOperationException()
            });
        }
    }

    private static bool ReadExplicitPdfFontConfiguration(object options) =>
        (bool)(options.GetType().GetProperty(
                "HasExplicitPdfFontConfiguration",
                System.Reflection.BindingFlags.Instance
                | System.Reflection.BindingFlags.NonPublic)
            ?.GetValue(options)
            ?? throw new InvalidOperationException(
                "The PDF adapter font-configuration state was not found."));

    [Fact]
    public void PowerPointFailedProfileLeavesPdfFontsUnchanged() {
        var fonts = new OfficeFontFaceCollection();
        for (int index = 0; index <= PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            fonts.Add(
                $"Family {index}",
                ManagedTextShapingTestAssets.CreateFont('A'));
        }
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions();

        Assert.Throws<InvalidOperationException>(() =>
            options.RenderingProfile(new OfficeRenderingProfile(
                "too-many-families",
                fonts)));

        Assert.Empty(options.PdfOptions.NamedFontFamilies);
        Assert.False(options.HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void PowerPointFontProfileCanBeReplacedByShapingOnlyProfile() {
        var fontProfile = new OfficeRenderingProfile(
            "font-profile",
            new OfficeFontFaceCollection()
                .Add("Profile", ManagedTextShapingTestAssets.CreateFont('A')));
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(fontProfile);

        options.RenderingProfile(
            new OfficeRenderingProfile("shaping-only"),
            OfficeRenderingProfileApplyMode.Replace);

        Assert.False(options.HasExplicitPdfFontConfiguration);
        Assert.False(options.Clone().HasExplicitPdfFontConfiguration);
    }

    [Fact]
    public void WordCallerFontMutationSurvivesShapingOnlyProfileReplacement() {
        var fontProfile = new OfficeRenderingProfile(
            "word-font-profile",
            new OfficeFontFaceCollection()
                .Add("Profile", ManagedTextShapingTestAssets.CreateFont('A')));
        var options = new OfficeIMO.Word.Pdf.WordPdfExportOptions()
            .RenderingProfile(fontProfile);
        options.PdfOptions!.DefaultFont = PdfStandardFont.Courier;

        options.RenderingProfile(
            new OfficeRenderingProfile("shaping-only"),
            OfficeRenderingProfileApplyMode.Replace);

        Assert.True(options.HasExplicitPdfFontConfiguration);
        Assert.True(options.Clone().HasExplicitPdfFontConfiguration);
        Assert.Empty(options.PdfOptions!.NamedFontFamilies);
    }

    [Fact]
    public void PowerPointCallerFontMutationSurvivesShapingOnlyProfileReplacement() {
        var fontProfile = new OfficeRenderingProfile(
            "powerpoint-font-profile",
            new OfficeFontFaceCollection()
                .Add("Profile", ManagedTextShapingTestAssets.CreateFont('A')));
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(fontProfile);
        options.PdfOptions!.DefaultFont = PdfStandardFont.Courier;

        options.RenderingProfile(
            new OfficeRenderingProfile("shaping-only"),
            OfficeRenderingProfileApplyMode.Replace);

        Assert.True(options.HasExplicitPdfFontConfiguration);
        Assert.True(options.Clone().HasExplicitPdfFontConfiguration);
        Assert.Empty(options.PdfOptions!.NamedFontFamilies);
        Assert.Equal(PdfStandardFont.Courier, options.PdfOptions.DefaultFont);
    }

    [Fact]
    public void RepeatedPowerPointFontlessReplacementPreservesCallerAssignment() {
        var fontless = new OfficeRenderingProfile("shaping-only");
        var options = new OfficeIMO.PowerPoint.Pdf.PowerPointPdfExportOptions()
            .RenderingProfile(fontless);
        options.PdfOptions!.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(13);

        options.RenderingProfile(
            fontless,
            OfficeRenderingProfileApplyMode.Replace);

        Assert.True(options.HasExplicitPdfFontConfiguration);
        Assert.True(options.Clone().HasExplicitPdfFontConfiguration);
        Assert.Equal(13, options.PdfOptions.DefaultFontSize.ToPoints());
    }

    [Fact]
    public void CallerFallbackCanReplaceFullProfileOwnedScopedFamily() {
        byte[] profileData = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] callerData = ManagedTextShapingTestAssets.CreateFont('B');
        var fonts = new OfficeFontFaceCollection();
        for (int index = 0; index < PdfCreateOptions.MaximumNamedFontFamilies; index++) {
            fonts.Add(
                "Scoped",
                profileData, OfficeFontFaceDescriptor.Regular,
                new OfficeFontUnicodeRangeSet(new[] {
                    new OfficeFontUnicodeRange(index + 1, index + 1)
                }));
        }
        fonts.AddFallbackFamily("Scoped");
        var options = new PdfCreateOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "full-scoped-profile",
                fonts));

        options.RegisterEmbeddedFontFallbacks(
            new PdfEmbeddedFontFallbackSet(new[] {
                new PdfEmbeddedFontFallbackCandidate("Scoped", callerData)
            }));

        PdfEmbeddedFontFallbackCandidate active = Assert.Single(
            options.EmbeddedFontFallbacks!.Candidates);
        Assert.Equal("Scoped", active.FontName);
        PdfEmbeddedFontFamily family = Assert.Single(options.NamedFontFamilies).Value;
        Assert.Equal("Scoped", family.FamilyName);
        Assert.Equal(callerData, family.Regular);
    }

    [Fact]
    public void WordFontProfilePreservesDocumentDefaultFontSize() {
        using var stream = new MemoryStream();
        using OfficeIMO.Word.WordDocument document =
            OfficeIMO.Word.WordDocument.Create(stream);
        document.Settings.FontSize = global::OfficeIMO.OfficeLength.Points(18);
        document.AddParagraph("A");
        var options = new OfficeIMO.Word.Pdf.WordPdfExportOptions()
            .RenderingProfile(new OfficeRenderingProfile(
                "word-font-profile",
                new OfficeFontFaceCollection()
                    .Add(
                        "Profile",
                        ManagedTextShapingTestAssets.CreateFont('A'))));

        byte[] pdf = (OfficeIMO.Word.Pdf.WordPdfConverterExtensions.ToPdf(
            document,
            options)).ToBytes();

        Assert.False(options.HasExplicitPdfDefaultFontSizeConfiguration);
        Assert.False(
            options.Clone()
                .HasExplicitPdfDefaultFontSizeConfiguration);
        using var parsed = UglyToad.PdfPig.PdfDocument.Open(pdf);
        double pointSize = Assert.Single(
            parsed.GetPage(1).Letters,
            letter => letter.Value == "A").PointSize;
        Assert.InRange(pointSize, 17.9D, 18.1D);

        options.PdfOptions!.DefaultFontSize = global::OfficeIMO.OfficeLength.Points(13D);
        Assert.True(options.HasExplicitPdfDefaultFontSizeConfiguration);
        Assert.True(
            options.Clone()
                .HasExplicitPdfDefaultFontSizeConfiguration);
    }

    private sealed class DecliningTextShapingProvider : IOfficeTextShapingProvider {
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) => null;
    }
}
