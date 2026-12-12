using System.Text.Json;
using OfficeIMO.Pdf;
using OfficeIMO.Workflows;

namespace OfficeIMO.Workflows.Tests {
    public sealed partial class PdfRedactionWorkflowTests {
        [Fact]
        public async Task EntityApprovalKeepsRejectedAddressOnTheSamePage() {
            using var scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf"), output = scope.PathFor("reviewed.pdf");
            PdfDocument.Create().Paragraph(p => p.AddText("one@example.org and two@example.org")).Save(input);
            var recipe = CreateRecipe("EMAIL");
            recipe.Rules[0].Kind = PdfRedactionRuleKind.Entity;
            recipe.Rules[0].TextSelection = PdfRedactionTextSelection.MatchedGlyphs;
            var runner = new OfficeWorkflowRunner();
            var plan = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe
            });
            Assert.True(plan.Succeeded, plan.Summary);
            var ordered = plan.Candidates.OrderBy(candidate => candidate.X).ToArray();
            var result = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.ApplyAndVerify, InputPath = input, OutputPath = output,
                Recipe = recipe, Decisions = new PdfRedactionDecisionManifest {
                    SourceSha256 = plan.SourceSha256, RecipeSha256 = plan.RecipeSha256,
                    ApprovedCandidateIds = { ordered[0].Id }, RejectedCandidateIds = { ordered[1].Id }
                }
            });
            Assert.True(result.Succeeded, result.Summary);
            var remaining = PdfDocument.Load(output).Read().ExtractMarkdown();
            Assert.DoesNotContain("one@example.org", remaining);
            Assert.Contains("two@example.org", remaining);
        }

        [Theory]
        [InlineData(PdfRedactionTextSelection.LogicalBlocks)]
        [InlineData(PdfRedactionTextSelection.MatchedGlyphs)]
        public async Task EntityReviewKeepsSchemeAndConfidenceWithoutDisclosingText(PdfRedactionTextSelection selection) {
            using var scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf");
            PdfDocument.Create().Paragraph(p => p.AddText("PESEL: 44051401359")).Save(input);
            var recipe = CreateRecipe("PL.PESEL");
            recipe.Rules[0].Kind = PdfRedactionRuleKind.Entity;
            recipe.Rules[0].TextSelection = selection;
            var runner = new OfficeWorkflowRunner();
            var plan = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe
            });
            Assert.True(plan.Succeeded, plan.Summary);
            var candidate = Assert.Single(plan.Candidates);
            Assert.True(candidate.Confidence >= 0.5);
            Assert.Equal("PL.PESEL", Assert.Single(candidate.Entities).Scheme);
            Assert.DoesNotContain("44051401359", JsonSerializer.Serialize(plan));
            var result = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.ApplyAndVerify, InputPath = input, OutputPath = scope.PathFor("out.pdf"),
                Recipe = recipe, Decisions = new PdfRedactionDecisionManifest {
                    SourceSha256 = plan.SourceSha256, RecipeSha256 = plan.RecipeSha256, ApprovedCandidateIds = { candidate.Id }
                }
            });
            Assert.True(result.Succeeded, result.Summary);
            Assert.Contains("PL.PESEL", JsonSerializer.Serialize(result.Evidence));
            Assert.DoesNotContain("44051401359", JsonSerializer.Serialize(result.Evidence));
        }

        [Theory]
        [InlineData(PdfRedactionTextSelection.LogicalBlocks)]
        [InlineData(PdfRedactionTextSelection.MatchedGlyphs)]
        public async Task TextOnlyApplyAndVerifyReportTheSameRemovalCount(PdfRedactionTextSelection selection) {
            using RedactionTestDirectory scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf"), output = scope.PathFor("redacted.pdf");
            OfficeIMO.Drawing.OfficeShape background = OfficeIMO.Drawing.OfficeShape.Rectangle(300D, 60D);
            background.FillColor = OfficeIMO.OfficeColor.Blue;
            PdfDocument.Create(pdf => pdf.Page(page => page.Canvas(canvas => {
                canvas.Shape(background, global::OfficeIMO.OfficeLength.Points(60D), global::OfficeIMO.OfficeLength.Points(50D));
                canvas.Text("Alpha secret Omega", global::OfficeIMO.OfficeLength.Points(72D), global::OfficeIMO.OfficeLength.Points(65D), global::OfficeIMO.OfficeLength.Points(260D), global::OfficeIMO.OfficeLength.Points(25D), fontSize: global::OfficeIMO.OfficeLength.Points(20D));
            }))).Save(input);
            PdfRedactionRecipe recipe = CreateRecipe("secret");
            recipe.Rules[0].TextSelection = selection;
            recipe.Rules[0].ContentScope = PdfRedactionContentScope.TextOnly;
            PdfRedactionPlan nativePlan = PdfDocument.Load(input).Redactions.Search(new PdfRedactionSearchOptions {
                TextSelection = selection, ContentScope = PdfRedactionContentScope.TextOnly
            }.AddLiteral("secret"));
            Assert.Contains(nativePlan.Matches, match => match.Kind == PdfRedactionMatchKind.VectorPath);
            OfficeWorkflowRunner runner = new OfficeWorkflowRunner();
            PdfRedactionWorkflowResult planned = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe
            });
            Assert.True(planned.Succeeded, planned.Summary);
            PdfRedactionDecisionManifest decisions = new PdfRedactionDecisionManifest {
                SourceSha256 = planned.SourceSha256, RecipeSha256 = planned.RecipeSha256,
                ApprovedCandidateIds = { Assert.Single(planned.Candidates).Id }
            };
            PdfRedactionWorkflowResult applied = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.ApplyAndVerify, InputPath = input, OutputPath = output,
                Recipe = recipe, Decisions = decisions
            });
            Assert.True(applied.Succeeded, applied.Summary);
            PdfRedactionWorkflowResult verified = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.VerifyExistingOutput, InputPath = input, OutputPath = output,
                Recipe = recipe, Decisions = decisions, ExpectedOutputSha256 = applied.Evidence!.OutputSha256
            });
            Assert.True(verified.Succeeded, verified.Summary);
            Assert.True(applied.Evidence!.VerifiedAbsentCount >= 1);
            Assert.Equal(applied.Evidence.VerifiedAbsentCount, verified.Evidence!.VerifiedAbsentCount);
            Assert.Equal(applied.Evidence.ResidualCount, verified.Evidence.ResidualCount);
            Assert.Equal(applied.Evidence.InconclusiveCount, verified.Evidence.InconclusiveCount);
            using PdfDocument redacted = PdfDocument.Load(output);
            string text = redacted.Reader.Text();
            if (selection == PdfRedactionTextSelection.MatchedGlyphs) {
                Assert.Contains("Alpha", text, StringComparison.Ordinal);
                Assert.Contains("Omega", text, StringComparison.Ordinal);
            } else {
                Assert.DoesNotContain("Alpha", text, StringComparison.Ordinal);
                Assert.DoesNotContain("Omega", text, StringComparison.Ordinal);
            }
            Assert.DoesNotContain("secret", text, StringComparison.Ordinal);
        }

        [Fact]
        public async Task PreciseRecipeRoundTripPreservesNeighboursAndBindsDecisionsToSelectionPolicy() {
            using RedactionTestDirectory scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf");
            string output = scope.PathFor("redacted.pdf");
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("Alpha secret Omega")).Save(input);
            PdfRedactionRecipe recipe = JsonSerializer.Deserialize("""
                { "rules": [{ "name": "sensitive-word", "kind": "Literal", "value": "secret",
                              "textSelection": "MatchedGlyphs", "contentScope": "TextOnly" }] }
                """, PdfRedactionWorkflowJsonContext.Default.PdfRedactionRecipe)!;
            OfficeWorkflowRunner runner = new OfficeWorkflowRunner();
            PdfRedactionWorkflowResult planned = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe
            });
            Assert.True(planned.Succeeded, planned.Summary);
            PdfRedactionWorkflowCandidate candidate = Assert.Single(planned.Candidates);
            PdfRedactionDecisionManifest decisions = new PdfRedactionDecisionManifest {
                SourceSha256 = planned.SourceSha256, RecipeSha256 = planned.RecipeSha256,
                ApprovedCandidateIds = { candidate.Id }
            };
            PdfRedactionWorkflowResult applied = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.ApplyAndVerify, InputPath = input, OutputPath = output,
                Recipe = recipe, Decisions = decisions
            });
            Assert.True(applied.Succeeded, applied.Summary);
            Assert.True(applied.Evidence?.Verified);
            string text = PdfDocument.Load(output).Reader.Text();
            Assert.Contains("Alpha", text, StringComparison.Ordinal);
            Assert.Contains("Omega", text, StringComparison.Ordinal);
            Assert.DoesNotContain("secret", text, StringComparison.Ordinal);

            recipe.Rules[0].TextSelection = PdfRedactionTextSelection.LogicalBlocks;
            PdfRedactionWorkflowResult stale = await runner.RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.ApplyAndVerify, InputPath = input,
                OutputPath = scope.PathFor("stale.pdf"), Recipe = recipe, Decisions = decisions
            });
            Assert.False(stale.Succeeded);
            Assert.Contains(stale.Diagnostics, diagnostic => diagnostic.Message.Contains("different recipe revision", StringComparison.Ordinal));
            Assert.False(File.Exists(scope.PathFor("stale.pdf")));
        }

        [Fact]
        public async Task PreciseWorkflowBlocksUnsafeNativeSearchBeforePublishingCandidates() {
            using RedactionTestDirectory scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf");
            string evidence = scope.PathFor("plan.json");
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("AB").CharacterSpacing(global::OfficeIMO.OfficeLength.Points(-3))).Save(input);
            PdfRedactionRecipe recipe = CreateRecipe("A");
            recipe.Rules[0].TextSelection = PdfRedactionTextSelection.MatchedGlyphs;
            PdfRedactionWorkflowResult result = await new OfficeWorkflowRunner().RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe, EvidencePath = evidence
            });
            Assert.False(result.Succeeded);
            Assert.Empty(result.Candidates);
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Message.Contains("redaction-search-unselected-text-intersection", StringComparison.Ordinal));
            Assert.False(File.Exists(evidence));
            Assert.Contains("AB", PdfDocument.Load(input).Reader.Text(), StringComparison.Ordinal);
        }

        [Theory]
        [InlineData(PdfRedactionDetectionMode.NativeAndOcr, PdfRedactionRuleKind.Literal)]
        [InlineData(PdfRedactionDetectionMode.NativeOnly, PdfRedactionRuleKind.LogicalKind)]
        public async Task PreciseRecipeRejectsUnsupportedDetectionOrRuleCombinations(PdfRedactionDetectionMode detection, PdfRedactionRuleKind kind) {
            using RedactionTestDirectory scope = new RedactionTestDirectory();
            string input = scope.PathFor("source.pdf");
            PdfDocument.Create().Paragraph(paragraph => paragraph.AddText("secret")).Save(input);
            PdfRedactionRecipe recipe = CreateRecipe("secret");
            recipe.DetectionMode = detection;
            recipe.Rules[0].Kind = kind;
            recipe.Rules[0].TextSelection = PdfRedactionTextSelection.MatchedGlyphs;
            PdfRedactionWorkflowResult result = await new OfficeWorkflowRunner().RunRedactionAsync(new PdfRedactionWorkflowRequest {
                Mode = PdfRedactionWorkflowMode.PlanOnly, InputPath = input, Recipe = recipe
            });
            Assert.False(result.Succeeded);
            Assert.Empty(result.Candidates);
            Assert.Contains(result.Diagnostics, diagnostic => diagnostic.Code == "RedactionWorkflowFailed" &&
                diagnostic.Details?["exceptionType"] == nameof(ArgumentException));
        }
    }
}
