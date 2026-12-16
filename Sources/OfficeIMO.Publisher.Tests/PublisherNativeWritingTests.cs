using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;
using OfficeIMO.Publisher.Internal;

namespace OfficeIMO.Publisher.Tests;

public sealed class PublisherNativeWritingTests {
    private const long MaxBytes = 64L * 1024 * 1024;

    [Fact]
    public void Unchanged_native_content_and_semantic_noops_return_exact_original_bytes_with_owned_results() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("native-authored.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared); Assert.False(prepared.HasLoss); prepared.ThrowIfLoss();
        Assert.Equal(source, prepared.CopyBytes());
        byte[] detached = prepared.CopyBytes(); detached[0] ^= 0xFF;
        Assert.Equal(source, prepared.CopyBytes());

        byte[] text = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Text/native-text.pub"));
        PublisherDocument unchanged = PublisherDocument.Load(text);
        PublisherTextStory story = Assert.Single(unchanged.TextStories);
        unchanged.ReplaceStoryParagraphs(story.Id, story.Paragraphs);
        PublisherTextFrame frame = Assert.Single(unchanged.Pages[0].TextFrames);
        unchanged.SetTextFrameBounds(frame.Id, OfficeLength.Points(frame.XPoints), OfficeLength.Points(frame.YPoints), OfficeLength.Points(frame.WidthPoints), OfficeLength.Points(frame.HeightPoints));
        unchanged.SetTextFrameLayout(frame.Id, frame.ColumnCount, OfficeLength.Points(frame.ColumnSpacing), frame.Padding, frame.VerticalAlignment);
        Assert.Equal(text, unchanged.PrepareNativeBytes(MaxBytes).CopyBytes());
    }

    [Fact]
    public void Edited_native_content_invalidates_only_the_cached_summary_thumbnail() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        Assert.Equal(source, document.PrepareNativeBytes(MaxBytes).CopyBytes());
        PublisherShape shape = Assert.Single(document.Pages[0].Shapes);
        document.SetShapeBounds(shape.Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared);
        string name = OfficeOlePropertySetWriter.SummaryInformationStreamName;
        byte[] before = Compound(source).Streams[name], after = Compound(prepared.CopyBytes()).Streams[name];
        Assert.DoesNotContain(OfficeOlePropertySetReader.ReadSections(after, CancellationToken.None), section =>
            section.FormatId == OfficeOlePropertySetWriter.SummaryInformationFormatId && section.Properties.ContainsKey(17));
        Assert.Contains(prepared.Diagnostics, item => item.Code == "PUB_NATIVE_PREVIEW_INVALIDATED"
            && item.LossKind == OfficeConversionLossKind.None);
        AssertSummaryPreviewInvalidated(before, after);
    }

    [Fact]
    public void Invalid_preview_metadata_refuses_edits_but_does_not_change_inert_source_copying() {
        byte[] source = PublisherInputContractTests.Mutate(OfficeOlePropertySetWriter.SummaryInformationStreamName,
            bytes => bytes[0] = 0, "NativeComparison/Rectangle/native-rectangle.pub");
        PublisherDocument document = PublisherDocument.Load(source);
        Assert.Equal(source, document.PrepareNativeBytes(MaxBytes).CopyBytes());
        PublisherShape shape = Assert.Single(document.Pages[0].Shapes);
        document.SetShapeBounds(shape.Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.False(prepared.IsPrepared);
        Assert.Contains(prepared.Diagnostics, item => item.Location == OfficeOlePropertySetWriter.SummaryInformationStreamName
            && item.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal((36D, 48D, 120D, 84D), (document.Pages[0].Shapes[0].XPoints, document.Pages[0].Shapes[0].YPoints,
            document.Pages[0].Shapes[0].WidthPoints, document.Pages[0].Shapes[0].HeightPoints));
    }

    [Fact]
    public void Rectangle_bounds_and_existing_fill_slot_change_one_native_object_and_preserve_other_streams_and_metadata() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherShape original = Assert.Single(document.Pages[0].Shapes);
        OfficeShape paint = original.CreateShape();
        document.SetShapeBounds(original.Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        document.SetShapePaint(original.Id, OfficeColor.Blue, paint.StrokeColor, OfficeLength.Points(paint.StrokeWidth),
            paint.FillOpacity ?? 1, paint.StrokeOpacity ?? 1);
        var pages = document.Pages; var report = document.SourceReadReport;
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        Assert.Contains(prepared.Diagnostics, item => item.Code == "PUB_NATIVE_FIXED_PATCH_UNQUALIFIED"
            && item.LossKind == OfficeConversionLossKind.Unassessed);
        Assert.Throws<OfficeConversionException>(prepared.ThrowIfLoss);
        byte[] output = prepared.CopyBytes();
        AssertPreservedStorage(source, output);
        OfficeCompoundFile before = Compound(source), after = Compound(output);
        PublisherEscherData raw = Artwork(before);
        PublisherNativeShapeBinding binding = raw.Shapes.Single(shape => shape.Id == original.Id).NativeBinding!;
        // These offsets and identities come from the independent raw control
        // inspection of the existing native-rectangle.pub fixture.
        Assert.Equal(293U, binding.Id); Assert.Equal(1025U, binding.Spid);
        Assert.Equal(new[] { 1534, 1540, 1546, 1552 }, binding.Anchor.Select(slot => slot.Offset));
        var permitted = new HashSet<int>(new[] { 1258, 1534, 1540, 1546, 1552 }.SelectMany(offset => Enumerable.Range(offset, 4)));
        PublisherNativePropertySlot color = Assert.Single(binding.Properties, slot => slot.Id == 0x0181);
        Assert.Equal(1258, color.Value.Offset); Assert.Equal((ushort)0x0181, color.RawOperationId);
        int[] changed = before.Streams["Escher/EscherStm"].Select((value, index) => (value, index))
            .Where(item => item.value != after.Streams["Escher/EscherStm"][item.index]).Select(item => item.index).ToArray();
        Assert.NotEmpty(changed); Assert.All(changed, offset => Assert.Contains(offset, permitted));
        PublisherDocument reopened = PublisherDocument.Load(output);
        PublisherShape shape = Assert.Single(reopened.Pages[0].Shapes);
        PublisherTextFrame frame = Assert.Single(reopened.Pages[0].TextFrames);
        Assert.Equal(original.Id, shape.Id);
        Assert.Equal((36D, 48D, 120D, 84D), (shape.XPoints, shape.YPoints, shape.WidthPoints, shape.HeightPoints));
        Assert.Equal((shape.XPoints, shape.YPoints, shape.WidthPoints, shape.HeightPoints), (frame.XPoints, frame.YPoints, frame.WidthPoints, frame.HeightPoints));
        Assert.Equal(OfficeColor.Blue, shape.CreateShape().FillColor);
        PublisherNativeShapeBinding saved = Artwork(after).Shapes.Single(item => item.Id == shape.Id).NativeBinding!;
        Assert.Equal(binding.Spid, saved.Spid); Assert.Equal(binding.BodyOffset, saved.BodyOffset); Assert.Equal(binding.BodyLength, saved.BodyLength);
        Assert.Same(pages, document.Pages); Assert.Same(report, document.SourceReadReport);
    }

    [Fact]
    public void Centered_and_paired_master_anchors_use_their_native_registration_and_keep_other_content() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TwoPageMaster/native-twopagemaster.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherTextFrame[] originals = document.MasterPages.SelectMany(page => page.TextFrames)
            .Concat(document.Pages[0].TextFrames).ToArray();
        Assert.Equal(4, originals.Length);
        foreach (PublisherTextFrame frame in originals)
            document.SetTextFrameBounds(frame.Id, OfficeLength.Points(frame.XPoints + 6), OfficeLength.Points(frame.YPoints + 12), OfficeLength.Points(frame.WidthPoints), OfficeLength.Points(frame.HeightPoints));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        byte[] output = prepared.CopyBytes(); AssertPreservedStorage(source, output);
        PublisherDocument reopened = PublisherDocument.Load(output);
        var frames = reopened.MasterPages.Concat(reopened.Pages).SelectMany(page => page.TextFrames).ToDictionary(frame => frame.Id);
        foreach (PublisherTextFrame frame in originals) {
            Assert.Equal(frame.XPoints + 6, frames[frame.Id].XPoints, 6); Assert.Equal(frame.YPoints + 12, frames[frame.Id].YPoints, 6);
            Assert.Equal(frame.WidthPoints, frames[frame.Id].WidthPoints, 6); Assert.Equal(frame.HeightPoints, frames[frame.Id].HeightPoints, 6);
        }
        Assert.Equal(document.TextStories.Select(story => story.Text), reopened.TextStories.Select(story => story.Text));
    }

    [Fact]
    public void Picture_bounds_keep_shared_asset_bindings_and_other_placements_unchanged() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/PictureOwnership/native-pictureownership.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherPicture original = document.Pages[0].Pictures[0], sibling = document.Pages[0].Pictures[1];
        document.SetPictureBounds(original.Id, OfficeLength.Points(84), OfficeLength.Points(168), OfficeLength.Points(120), OfficeLength.Points(72));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        byte[] output = prepared.CopyBytes(); AssertPreservedStorage(source, output);
        PublisherDocument reopened = PublisherDocument.Load(output);
        PublisherPicture current = reopened.Pages[0].Pictures.Single(picture => picture.Id == original.Id);
        PublisherPicture retained = reopened.Pages[0].Pictures.Single(picture => picture.Id == sibling.Id);
        Assert.Equal((84D, 168D, 120D, 72D), (current.XPoints, current.YPoints, current.WidthPoints, current.HeightPoints));
        Assert.Equal(original.ImageId, current.ImageId); Assert.Equal(sibling.ImageId, retained.ImageId);
        Assert.Equal((sibling.XPoints, sibling.YPoints, sibling.WidthPoints, sibling.HeightPoints), (retained.XPoints, retained.YPoints, retained.WidthPoints, retained.HeightPoints));
        Assert.Equal(document.ImageAssets.Select(image => image.Id), reopened.ImageAssets.Select(image => image.Id));
        foreach (PublisherImage image in document.ImageAssets) Assert.Equal(image.ToBytes(), reopened.ImageAssets.Single(item => item.Id == image.Id).ToBytes());
    }

    [Theory]
    [InlineData("8.2", true, 8.2, 104140U)]
    [InlineData("0.00001", true, 0D, 0U)]
    [InlineData("400000", false, 0D, 0U)]
    public void Typed_stroke_widths_keep_native_values_and_refuse_out_of_range_values(string widthText, bool representable, double expectedWidth, uint expectedNativeWidth) {
        double width = double.Parse(widthText, System.Globalization.CultureInfo.InvariantCulture);
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherShape shape = Assert.Single(document.Pages[0].Shapes);
        PublisherNativeShapeBinding binding = Artwork(Compound(source)).Shapes.Single(item => item.Id == shape.Id).NativeBinding!;
        Assert.Single(binding.Properties, slot => slot.Id == 0x01CB && (slot.RawOperationId & 0xC000) == 0);
        OfficeShape prior = shape.CreateShape();
        document.SetShapePaint(shape.Id, prior.FillColor, prior.StrokeColor, OfficeLength.Points(width), prior.FillOpacity ?? 1, prior.StrokeOpacity ?? 1);
        if (!representable) {
            Assert.Throws<OfficeConversionException>(() => document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
            return;
        }
        byte[] output = document.ToBytes(new PublisherSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        AssertPreservedStorage(source, output);
        PublisherShape saved = Assert.Single(PublisherDocument.Load(output).Pages[0].Shapes);
        Assert.Equal(expectedWidth, saved.CreateShape().StrokeWidth);
        Assert.Equal((prior.FillColor, prior.StrokeColor, prior.FillOpacity, prior.StrokeOpacity),
            (saved.CreateShape().FillColor, saved.CreateShape().StrokeColor, saved.CreateShape().FillOpacity, saved.CreateShape().StrokeOpacity));
        PublisherNativePropertySlot slot = Assert.Single(Artwork(Compound(output)).Shapes.Single(item => item.Id == shape.Id).NativeBinding!.Properties, value => value.Id == 0x01CB);
        Assert.Equal(expectedNativeWidth, slot.Value.Original);
    }

    [Theory]
    [InlineData("missing-opacity")]
    [InlineData("visibility")]
    [InlineData("alpha")]
    public void Paint_changes_outside_existing_scalar_slots_refuse_the_whole_candidate(string change) {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub"));
        PublisherShape shape = document.Pages[0].Shapes[0]; OfficeShape prior = shape.CreateShape();
        OfficeColor? fill = change == "visibility" ? null : change == "alpha" ? OfficeColor.FromRgba(255, 0, 0, 128) : prior.FillColor;
        document.SetShapePaint(shape.Id, fill, prior.StrokeColor, OfficeLength.Points(prior.StrokeWidth),
            change == "missing-opacity" ? 0.5 : prior.FillOpacity ?? 1, prior.StrokeOpacity ?? 1);
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.False(prepared.IsPrepared);
        Assert.Contains(prepared.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Failure
            && item.Message.Contains(change == "missing-opacity" ? "0x0182" : "visibility or alpha"));
    }

    [Theory]
    [InlineData("background-format")]
    [InlineData("page")]
    [InlineData("master")]
    [InlineData("continuation")]
    [InlineData("text-frame")]
    [InlineData("shape")]
    [InlineData("picture")]
    [InlineData("table")]
    [InlineData("source-free")]
    public void Unsupported_current_mutation_families_refuse_output_instead_of_copying_the_unchanged_source(string mutation) {
        const string file = "NativeComparison/Text/native-text.pub";
        PublisherDocument document = mutation == "source-free" ? PublisherDocument.Create(new PublisherCreateOptions { Width = OfficeLength.Points(612), Height = OfficeLength.Points(792) })
            : PublisherDocument.Load(PublisherNativeTests.Fixture(file));
        PublisherPage page = document.Pages[0];
        switch (mutation) {
            case "background-format":
                OfficeRichTextParagraph originalParagraph = document.TextStories[0].Paragraphs[0];
                OfficeRichTextRun run = originalParagraph.Runs[0];
                document.ReplaceStoryParagraphs(document.TextStories[0].Id, new[] { new OfficeRichTextParagraph(new[] {
                    new OfficeRichTextRun(run.Text, run.FontSize, run.Color, run.Bold, run.Italic, run.Underline, run.FontFamily,
                        backgroundColor: OfficeColor.Yellow)
                }, originalParagraph.Alignment, originalParagraph.LineSpacing, originalParagraph.Margins,
                    originalParagraph.Indent).WithTabStops(originalParagraph.TabStops) }); break;
            case "page": document.AddPage(); break;
            case "master": document.AddMasterPage("New master"); break;
            case "continuation": document.AddLinkedTextFrame(page.TextFrames[0].Id, page.Id, OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(200), OfficeLength.Points(60)); break;
            case "text-frame": document.AddTextFrame(page.Id, OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(200), OfficeLength.Points(60), Paragraphs("New story")); break;
            case "shape": document.AddShape(page.Id, OfficeShape.Rectangle(40, 30), OfficeLength.Points(40), OfficeLength.Points(300)); break;
            case "picture": document.AddImage(page.Id, PictureBytes(), OfficeLength.Points(40), OfficeLength.Points(300), OfficeLength.Points(40), OfficeLength.Points(30)); break;
            case "table": document.AddTable(page.Id, OfficeLength.Points(40), OfficeLength.Points(300), new OfficeLength[] { OfficeLength.Points(60D) }, new OfficeLength[] { OfficeLength.Points(30D) }); break;
        }
        var pages = document.Pages; var stories = document.TextStories; var images = document.ImageAssets;
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.False(prepared.IsPrepared); Assert.Equal(0, prepared.ByteLength); Assert.True(prepared.HasLoss);
        Assert.Contains(prepared.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Failure);
        Assert.Throws<NotSupportedException>(() => prepared.CopyBytes());
        Assert.Same(pages, document.Pages); Assert.Same(stories, document.TextStories); Assert.Same(images, document.ImageAssets);
    }

    [Fact]
    public void Nonrepresentable_anchor_and_opaque_active_carrier_refuse_edited_output_but_leave_exact_copy_available() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub"));
        PublisherDocument outOfRange = PublisherDocument.Load(source);
        PublisherShape shape = outOfRange.Pages[0].Shapes[0];
        Assert.Throws<ArgumentOutOfRangeException>(() => outOfRange.SetShapeBounds(shape.Id,
            OfficeLength.Emus(2L * int.MaxValue), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84)));
        Assert.Equal(source, outOfRange.PrepareNativeBytes(MaxBytes).CopyBytes());

        byte[] carrier = OfficeCompoundFileWriter.Rewrite(Compound(source), new Dictionary<string, byte[]> { ["Objects/opaque"] = new byte[] { 1, 2, 3 } });
        PublisherDocument active = PublisherDocument.Load(carrier);
        Assert.Equal(carrier, active.PrepareNativeBytes(MaxBytes).CopyBytes());
        active.SetShapeBounds(active.Pages[0].Shapes[0].Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        PublisherNativePreparation refused = active.PrepareNativeBytes(MaxBytes);
        Assert.False(refused.IsPrepared);
        Assert.Contains(refused.Diagnostics, item => item.Message.Contains("active-content"));
        Assert.Throws<OperationCanceledException>(() => active.PrepareNativeBytes(MaxBytes, new CancellationToken(true)));
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => PublisherDocument.Load(source).PrepareNativeBytes(source.Length - 1)).LimitName);
    }

    [Fact]
    public void Unreachable_directory_storage_keeps_exact_copy_available_but_refuses_edited_output() {
        OfficeCompoundFile original = Compound(File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Rectangle/native-rectangle.pub")));
        var entries = original.Entries.Where(entry => !entry.IsFallback).Concat(new[] {
            new OfficeCompoundFileEntry("Detached", "Proof/Detached", 1, 0)
        }).ToArray();
        var fixture = new OfficeCompoundFile(original.Streams, entries, original.RootEntry);
        var streams = fixture.Streams.Select(pair => new OfficeCompoundStream(pair.Key, pair.Value)).ToArray();
        OfficeCompoundWriterLayout layout = OfficeCompoundWriterLayout.Create(streams, fixture);
        OfficeCompoundWriterEntry parent = layout.Entries.Single(entry => entry.Path == "Proof");
        byte[] bytes = OfficeCompoundFileWriter.Rewrite(fixture, new Dictionary<string, byte[]>(), maxOutputBytes: MaxBytes);
        // Core's version-3 writer emits its directory contiguously. Removing
        // this sole child leaves a real active entry outside the reachable tree.
        int directory = checked(((int)BitConverter.ToUInt32(bytes, 48) + 1) * 512);
        int childLink = checked(directory + parent.DirectoryIndex * 128 + 76);
        Assert.NotEqual(uint.MaxValue, BitConverter.ToUInt32(bytes, childLink));
        BitConverter.GetBytes(uint.MaxValue).CopyTo(bytes, childLink);
        using (var input = new MemoryStream(bytes, writable: false))
        using (var index = new OfficeCompoundFileReader.ReadSession(input,
            new OfficeCompoundReadOptions(maxStreamBytes: MaxBytes, maxTotalStreamBytes: MaxBytes), leaveOpen: true, CancellationToken.None)) {
            Assert.True(index.HasCanonicalRootDirectory); Assert.True(index.HasInvalidDirectoryTree);
        }
        PublisherDocument document = PublisherDocument.Load(bytes);
        Assert.Equal(bytes, document.PrepareNativeBytes(MaxBytes).CopyBytes());
        document.SetShapeBounds(document.Pages[0].Shapes[0].Id, OfficeLength.Points(36), OfficeLength.Points(48), OfficeLength.Points(120), OfficeLength.Points(84));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.False(prepared.IsPrepared);
        Assert.Contains(prepared.Diagnostics, item => item.LossKind == OfficeConversionLossKind.Failure
            && item.Message.Contains("invalid directory tree"));
    }

    [Theory]
    [InlineData("Text", "Publisher text with a longer replacement", 19456, 19968, false)]
    [InlineData("TextLong", "Publisher text", 18944, 19456, false)]
    [InlineData("Text", "Changed string", 18944, 19456, false)]
    [InlineData("Text", "Text and frame changed together", 19456, 19968, true)]
    public void Plain_story_text_replacement_rewrites_native_ranges_and_preserves_other_storage(
        string fixture, string replacement, int expectedParagraphPage, int expectedCharacterPage, bool moveFrame) {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture($"NativeComparison/{fixture}/native-{fixture.ToLowerInvariant()}.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        PublisherTextStory story = Assert.Single(document.TextStories);
        OfficeRichTextParagraph paragraph = Assert.Single(story.Paragraphs);
        OfficeRichTextRun run = Assert.Single(paragraph.Runs);
        document.ReplaceStoryParagraphs(story.Id, new[] { new OfficeRichTextParagraph(new[] {
            new OfficeRichTextRun(replacement, run.FontSize, run.Color, run.Bold, run.Italic, run.Underline, run.FontFamily)
        }, paragraph.Alignment, paragraph.LineSpacing, paragraph.Margins, paragraph.Indent).WithTabStops(paragraph.TabStops) });
        if (moveFrame) {
            PublisherTextFrame frame = document.Pages[0].TextFrames[0];
            document.SetTextFrameBounds(frame.Id, OfficeLength.Points(frame.XPoints + 6), OfficeLength.Points(frame.YPoints + 12), OfficeLength.Points(frame.WidthPoints), OfficeLength.Points(frame.HeightPoints));
        }
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        Assert.Contains(prepared.Diagnostics, item => item.Code == "PUB_NATIVE_QUILL_TEXT_UNQUALIFIED"
            && item.LossKind == OfficeConversionLossKind.Unassessed);
        Assert.Throws<OfficeConversionException>(() => prepared.ThrowIfLoss());
        Assert.Equal(story.Id, Assert.Single(prepared.StyleDependencies).StoryId);
        byte[] output = prepared.CopyBytes();
        AssertPreservedStorage(source, output, "Quill/QuillSub/CONTENTS", moveFrame ? new[] { "Escher/EscherStm" } : Array.Empty<string>());
        PublisherDocument reopened = PublisherDocument.Load(output);
        PublisherTextStory current = Assert.Single(reopened.TextStories);
        Assert.Equal(replacement + "\n", current.Text);
        OfficeRichTextRun actual = Assert.Single(Assert.Single(current.Paragraphs).Runs);
        Assert.Equal((run.FontFamily, run.FontSize, run.Color, run.Bold, run.Italic, run.Underline),
            (actual.FontFamily, actual.FontSize, actual.Color, actual.Bold, actual.Italic, actual.Underline));
        Assert.Equal(document.Pages[0].TextFrames[0].XPoints, reopened.Pages[0].TextFrames[0].XPoints);
        Assert.Equal(document.Pages[0].TextFrames[0].YPoints, reopened.Pages[0].TextFrames[0].YPoints);
        if (moveFrame) {
            Assert.Equal((78D, 84D), (reopened.Pages[0].TextFrames[0].XPoints, reopened.Pages[0].TextFrames[0].YPoints));
            Assert.Contains(prepared.Diagnostics, item => item.Code == "PUB_NATIVE_FIXED_PATCH_UNQUALIFIED");
        }
        byte[] q = Compound(output).Streams["Quill/QuillSub/CONTENTS"];
        var context = new PublisherParseContext(new PublisherLoadOptions(), CancellationToken.None);
        var chunks = PublisherQuillDirectory.Read(new PublisherBinaryData(q, "Quill"), context);
        PublisherQuillChunk Find(string tag) => Assert.Single(chunks, item => item.Tag == tag);
        // The native Text/TextLong controls independently establish the TEXT
        // origin and FDPP/FDPC endpoints, including the final CR's own range.
        Assert.Equal(512, Find("TEXT").Offset);
        Assert.Equal(System.Text.Encoding.Unicode.GetBytes(replacement + "\r"),
            q.Skip(512).Take((replacement.Length + 1) * 2).ToArray());
        Assert.Equal((expectedParagraphPage, expectedCharacterPage), (Find("FDPP").Offset, Find("FDPC").Offset));
        uint contentEnd = (uint)(512 + replacement.Length * 2), finalEnd = contentEnd + 2;
        Assert.Equal(finalEnd, BitConverter.ToUInt32(q, Find("FDPP").Offset + 8));
        Assert.Equal(contentEnd, BitConverter.ToUInt32(q, Find("FDPC").Offset + 8));
        Assert.Equal(finalEnd, BitConverter.ToUInt32(q, Find("FDPC").Offset + 12));
        Assert.Equal((uint)(replacement.Length + 1), BitConverter.ToUInt32(q, Find("STRS").Offset + 12));
        Assert.Equal(finalEnd, BitConverter.ToUInt32(q, Find("BTEP").Offset + 16));
        Assert.Equal((uint)expectedParagraphPage, BitConverter.ToUInt32(q, Find("BTEP").Offset + 20));
        Assert.Equal(finalEnd, BitConverter.ToUInt32(q, Find("BTEC").Offset + 16));
        Assert.Equal((uint)expectedCharacterPage, BitConverter.ToUInt32(q, Find("BTEC").Offset + 20));
        if (fixture == "TextLong") Assert.All(q.Skip((int)finalEnd).Take(82 - (replacement.Length + 1) * 2), value => Assert.Equal(0, value));
        byte[] old = Compound(source).Streams["Quill/QuillSub/CONTENTS"];
        var oldChunks = PublisherQuillDirectory.Read(new PublisherBinaryData(old, "Quill"), context);
        foreach (PublisherQuillChunk chunk in chunks.Where(item => item.Tag is "STSH" or "FONT" or "MCLD" or "PL  " or "SGP " or "INK ")) {
            PublisherQuillChunk original = oldChunks.Single(item => item.Tag == chunk.Tag && item.Id == chunk.Id);
            Assert.Equal(old.Skip(original.Offset).Take(original.Length), q.Skip(chunk.Offset).Take(chunk.Length));
        }
        Assert.Equal(source, PublisherDocument.Load(source).PrepareNativeBytes(MaxBytes).CopyBytes());
        Assert.Equal("MaxOutputBytes", Assert.Throws<OfficeLimitExceededException>(() => document.PrepareNativeBytes(1)).LimitName);
    }

    [Fact]
    public void Contradictory_native_formatting_index_refuses_text_replacement_but_allows_exact_copy() {
        byte[] source = PublisherInputContractTests.Mutate("Quill/QuillSub/CONTENTS", bytes => {
            // The original Text control's BTEC is [20018,20042), with the
            // character formatting page's absolute position at its final DWORD.
            Assert.Equal(19456U, BitConverter.ToUInt32(bytes, 20038));
            PublisherInputContractTests.WriteUInt32(bytes, 20038, 18944);
        }, "NativeComparison/Text/native-text.pub");
        PublisherDocument document = PublisherDocument.Load(source);
        Assert.Equal(source, document.PrepareNativeBytes(MaxBytes).CopyBytes());
        document.ReplaceStoryParagraphs(document.TextStories[0].Id, Paragraphs("Replacement text"));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.False(prepared.IsPrepared);
        Assert.Throws<NotSupportedException>(() => prepared.CopyBytes());
        Assert.Contains(prepared.Diagnostics, item => item.Location == "Quill" && item.LossKind == OfficeConversionLossKind.Failure);
        Assert.Equal(2U, Assert.Single(prepared.StyleDependencies).StoryId);
    }

    [Theory]
    [InlineData(18D, false, 228600U)]
    [InlineData(12D, true, 152400U)]
    public void Character_format_edits_write_native_size_and_bold_without_replacing_text(double size, bool bold, uint nativeSize) {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Text/native-text.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        OfficeRichTextRun original = document.TextStories[0].Paragraphs[0].Runs[0];
        ReplaceRuns(document, new OfficeRichTextRun(original.Text, OfficeLength.Points(size), original.Color, bold, fontFamily: original.FontFamily));
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        byte[] output = prepared.CopyBytes(); AssertPreservedStorage(source, output, "Quill/QuillSub/CONTENTS");
        PublisherDocument reopened = PublisherDocument.Load(output);
        Assert.Equal("Publisher text\n", reopened.TextStories[0].Text);
        OfficeRichTextRun run = Assert.Single(reopened.TextStories[0].Paragraphs[0].Runs);
        Assert.Equal((size, bold, "Arial"), (run.FontSize.ToPoints(), run.Bold, run.FontFamily));
        byte[] q = Compound(output).Streams["Quill/QuillSub/CONTENTS"];
        PublisherQuillStyleUse use = reopened.SourceStyleCatalog.Stories[0].Uses.First(item => item.Tag == "FDPC");
        var context = new PublisherParseContext(new PublisherLoadOptions(), CancellationToken.None);
        var fields = new PublisherBlockReader(new PublisherBinaryData(q, "Quill"), context)
            .Chunk(use.DirectDefinition.Offset, use.DirectDefinition.Offset + use.DirectDefinition.Length);
        Assert.Equal(nativeSize, Assert.Single(fields, field => field.Id == 0x0C).Value);
        if (bold) Assert.Equal(0x0A, Assert.Single(fields, field => field.Id == 2).Type);
        Assert.Throws<OfficeConversionException>(() => prepared.ThrowIfLoss());
    }

    [Fact]
    public void Styled_story_text_and_formatting_survive_native_preparation_and_a_second_edit() {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Text/native-text.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        ReplaceRuns(document, new OfficeRichTextRun("Plain 12 | ", OfficeLength.Points(12), OfficeColor.Black, fontFamily: "Arial"),
            new OfficeRichTextRun("Bold 18", OfficeLength.Points(18), OfficeColor.Black, bold: true, fontFamily: "Arial"),
            new OfficeRichTextRun(" | Plain 12", OfficeLength.Points(12), OfficeColor.Black, fontFamily: "Arial"));
        PublisherNativePreparation first = document.PrepareNativeBytes(MaxBytes);
        Assert.True(first.IsPrepared, string.Join("; ", first.Diagnostics.Select(item => item.Message)));
        byte[] output = first.CopyBytes(); AssertPreservedStorage(source, output, "Quill/QuillSub/CONTENTS");
        PublisherDocument reopened = PublisherDocument.Load(output);
        Assert.Equal("Plain 12 | Bold 18 | Plain 12\n", reopened.TextStories[0].Text);
        Assert.Equal(new[] { 12D, 18D, 12D }, reopened.TextStories[0].Paragraphs[0].Runs.Select(run => run.FontSize.ToPoints()));
        Assert.Equal(new[] { false, true, false }, reopened.TextStories[0].Paragraphs[0].Runs.Select(run => run.Bold));
        ReplaceRuns(reopened, reopened.TextStories[0].Paragraphs[0].Runs[0],
            new OfficeRichTextRun("Re-edited", OfficeLength.Points(20), OfficeColor.Black, fontFamily: "Arial"), reopened.TextStories[0].Paragraphs[0].Runs[2]);
        PublisherNativePreparation second = reopened.PrepareNativeBytes(MaxBytes);
        Assert.True(second.IsPrepared, string.Join("; ", second.Diagnostics.Select(item => item.Message)));
        byte[] final = second.CopyBytes(); AssertPreservedStorage(output, final, "Quill/QuillSub/CONTENTS");
        PublisherTextStory story = PublisherDocument.Load(final).TextStories[0];
        Assert.Equal("Plain 12 | Re-edited | Plain 12\n", story.Text);
        Assert.Equal((20D, false), (story.Paragraphs[0].Runs[1].FontSize.ToPoints(), story.Paragraphs[0].Runs[1].Bold));
        Assert.Equal(final, reopened.PrepareNativeBytes(MaxBytes).CopyBytes());
    }

    [Fact]
    public void Distinct_character_styles_allocate_an_additional_native_page_and_keep_each_run() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/Text/native-text.pub"));
        ReplaceRuns(document, Enumerable.Range(0, 4).Select(index =>
            new OfficeRichTextRun("Part " + index, OfficeLength.Points(12 + index * 2), OfficeColor.Black, fontFamily: "Arial")).ToArray());
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared);
        PublisherDocument saved = PublisherDocument.Load(prepared.CopyBytes());
        Assert.Equal("Part 0Part 1Part 2Part 3\n", saved.TextStories[0].Text);
        Assert.Equal(new[] { 12D, 14D, 16D, 18D }, saved.TextStories[0].Paragraphs[0].Runs.Select(run => run.FontSize.ToPoints()));
        Assert.True(saved.SourceStyleCatalog.Stories[0].Uses.Where(use => use.Tag == "FDPC").Select(use => use.ChunkId).Distinct().Count() > 1);
    }

    [Theory]
    [InlineData("growth")]
    [InlineData("shrink")]
    [InlineData("fill-empty")]
    [InlineData("style")]
    public void Multiple_paragraphs_retain_native_boundaries_empty_formatting_and_unaffected_storage(string variant) {
        byte[] source = File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/TextParagraphs/native-textparagraphs.pub"));
        PublisherDocument document = PublisherDocument.Load(source);
        string[] text = variant == "growth" ? new[] { new string('i', 300), "", "Longer last paragraph" }
            : variant == "shrink" ? new[] { "A", "", "Z" }
            : variant == "fill-empty" ? new[] { "First changed", "Middle now has text", "Last changed" }
            : new[] { "First style", "", "Last style" };
        double[] sizes = variant == "style" ? new[] { 18D, 18D, 12D } : new[] { 12D, 12D, 12D };
        ReplaceParagraphs(document, text, sizes, new[] { false, variant == "style", false });
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared, string.Join("; ", prepared.Diagnostics.Select(item => item.Message)));
        byte[] output = prepared.CopyBytes();
        AssertPreservedStorage(source, output, "Quill/QuillSub/CONTENTS");
        PublisherDocument reopened = PublisherDocument.Load(output);
        PublisherTextStory story = Assert.Single(reopened.TextStories);
        Assert.Equal(string.Join("\n", text) + "\n", story.Text);
        Assert.Equal(3, story.Paragraphs.Count);
        for (int index = 0; index < 3; index++) {
            OfficeRichTextRun run = Assert.Single(story.Paragraphs[index].Runs);
            Assert.Equal(text[index], run.Text);
            Assert.Equal(sizes[index], run.FontSize.ToPoints());
            Assert.Equal(index == 1 && variant == "style", run.Bold);
            Assert.Equal("Arial", run.FontFamily);
        }
        int start = 0;
        var expectedRanges = text.Select(value => { int from = start; start += value.Length + 1; return (from, start - from); }).ToArray();
        Assert.Equal(expectedRanges, reopened.SourceStyleCatalog.Stories[0].Uses.Where(use => use.Tag == "FDPP")
            .Select(use => (use.NativeStart, use.NativeLength)));
    }

    [Fact]
    public void Making_a_paragraph_empty_preserves_requested_typing_style_and_native_boundaries() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/TextParagraphs/native-textparagraphs.pub"));
        ReplaceParagraphs(document, new[] { "First paragraph", "", "" }, new[] { 12D, 12D, 12D }, new[] { false, false, false });
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared);
        PublisherDocument saved = PublisherDocument.Load(prepared.CopyBytes());
        Assert.Equal("First paragraph\n\n\n", saved.TextStories[0].Text);
        Assert.Equal(3, saved.TextStories[0].Paragraphs.Count);
        Assert.All(saved.TextStories[0].Paragraphs, paragraph => {
            OfficeRichTextRun run = Assert.Single(paragraph.Runs);
            Assert.Equal(12, run.FontSize.ToPoints()); Assert.False(run.Bold);
        });
    }

    [Fact]
    public void Multiple_styled_paragraphs_save_through_shared_native_definitions() {
        PublisherDocument document = PublisherDocument.Load(PublisherNativeTests.Fixture("NativeComparison/TextParagraphs/native-textparagraphs.pub"));
        PublisherTextStory story = document.TextStories[0];
        document.ReplaceStoryParagraphs(story.Id, story.Paragraphs.Select(paragraph => {
            OfficeRichTextRun original = paragraph.Runs[0];
            return new OfficeRichTextParagraph(new[] {
                new OfficeRichTextRun("Plain ", OfficeLength.Points(12), original.Color, fontFamily: original.FontFamily),
                new OfficeRichTextRun("Bold", OfficeLength.Points(18), original.Color, bold: true, fontFamily: original.FontFamily)
            }, paragraph.Alignment, paragraph.LineSpacing, paragraph.Margins, paragraph.Indent).WithTabStops(paragraph.TabStops);
        }).ToArray());
        PublisherNativePreparation prepared = document.PrepareNativeBytes(MaxBytes);
        Assert.True(prepared.IsPrepared);
        PublisherDocument saved = PublisherDocument.Load(prepared.CopyBytes());
        Assert.Equal("Plain Bold\nPlain Bold\nPlain Bold\n", saved.TextStories[0].Text);
        Assert.All(saved.TextStories[0].Paragraphs, paragraph => {
            Assert.Equal(new[] { 12D, 18D }, paragraph.Runs.Select(run => run.FontSize.ToPoints()));
            Assert.Equal(new[] { false, true }, paragraph.Runs.Select(run => run.Bold));
        });
    }

    private static void ReplaceParagraphs(PublisherDocument document, string[] text, double[] sizes, bool[] bold) {
        PublisherTextStory story = Assert.Single(document.TextStories);
        document.ReplaceStoryParagraphs(story.Id, story.Paragraphs.Select((paragraph, index) => {
            OfficeRichTextRun run = paragraph.Runs[0];
            return new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(text[index], OfficeLength.Points(sizes[index]), run.Color, bold[index],
                run.Italic, run.Underline, run.FontFamily) }, paragraph.Alignment, paragraph.LineSpacing,
                paragraph.Margins, paragraph.Indent).WithTabStops(paragraph.TabStops);
        }).ToArray());
    }

    private static void ReplaceRuns(PublisherDocument document, params OfficeRichTextRun[] runs) {
        PublisherTextStory story = Assert.Single(document.TextStories);
        OfficeRichTextParagraph original = Assert.Single(story.Paragraphs);
        document.ReplaceStoryParagraphs(story.Id, new[] { new OfficeRichTextParagraph(runs, original.Alignment,
            original.LineSpacing, original.Margins, original.Indent).WithTabStops(original.TabStops) });
    }

    private static IReadOnlyList<OfficeRichTextParagraph> Paragraphs(string text) =>
        new[] { new OfficeRichTextParagraph(new[] { new OfficeRichTextRun(text, OfficeLength.Points(12), OfficeColor.Black, fontFamily: "Arial") }) };
    private static byte[] PictureBytes() => File.ReadAllBytes(PublisherNativeTests.Fixture("NativeComparison/Image/native-image.png"));
    private static OfficeCompoundFile Compound(byte[] bytes) {
        Assert.True(OfficeCompoundFileReader.TryRead(bytes, out OfficeCompoundFile? compound, out string? error), error); return compound!;
    }
    private static PublisherEscherData Artwork(OfficeCompoundFile compound) => new PublisherEscherReader(
        new PublisherBinaryData(compound.Streams["Escher/EscherStm"], "Escher/EscherStm"),
        compound.Streams.TryGetValue("Escher/EscherDelayStm", out byte[]? delay) ? new PublisherBinaryData(delay, "Escher/EscherDelayStm") : null,
        new PublisherParseContext(new PublisherLoadOptions(), CancellationToken.None)).Read();
    internal static void AssertPreservedStorage(byte[] source, byte[] output, string changedStream = "Escher/EscherStm", params string[] additionalChangedStreams) {
        OfficeCompoundFile before = Compound(source), after = Compound(output);
        Assert.Equal(before.Streams.Keys.OrderBy(path => path), after.Streams.Keys.OrderBy(path => path));
        foreach (var stream in before.Streams.Where(item => item.Key != changedStream && !additionalChangedStreams.Contains(item.Key))) {
            if (stream.Key == OfficeOlePropertySetWriter.SummaryInformationStreamName
                && RawProperties(stream.Value).ContainsKey((OfficeOlePropertySetWriter.SummaryInformationFormatId, 17U)))
                AssertSummaryPreviewInvalidated(stream.Value, after.Streams[stream.Key]);
            else Assert.Equal(stream.Value, after.Streams[stream.Key]);
        }
        var metadata = before.Entries.ToDictionary(entry => entry.Path);
        Assert.Equal(metadata.Count, after.Entries.Count);
        foreach (OfficeCompoundFileEntry entry in after.Entries) {
            OfficeCompoundFileEntry original = metadata[entry.Path];
            Assert.Equal((original.ObjectType, original.ClassId, original.StateBits, original.CreationTime, original.ModifiedTime),
                (entry.ObjectType, entry.ClassId, entry.StateBits, entry.CreationTime, entry.ModifiedTime));
        }
    }

    private static void AssertSummaryPreviewInvalidated(byte[] before, byte[] after) {
        Assert.Equal(before.Take(24), after.Take(24));
        var original = RawProperties(before);
        var current = RawProperties(after);
        var thumbnail = (OfficeOlePropertySetWriter.SummaryInformationFormatId, 17U);
        Assert.True(original.ContainsKey(thumbnail));
        Assert.False(current.ContainsKey(thumbnail));
        Assert.Equal(original.Count - 1, current.Count);
        foreach (var value in original.Where(item => item.Key != thumbnail)) {
            Assert.True(current.ContainsKey(value.Key));
            Assert.Equal(value.Value, current[value.Key]);
        }
    }

    private static Dictionary<(Guid Section, uint Id), byte[]> RawProperties(byte[] bytes) {
        var result = new Dictionary<(Guid, uint), byte[]>();
        for (int section = 0; section < BitConverter.ToInt32(bytes, 24); section++) {
            int slot = 28 + section * 20, offset = BitConverter.ToInt32(bytes, slot + 16);
            Guid id = new Guid(bytes.Skip(slot).Take(16).ToArray());
            int length = BitConverter.ToInt32(bytes, offset), count = BitConverter.ToInt32(bytes, offset + 4);
            var entries = Enumerable.Range(0, count).Select(index => (
                Id: BitConverter.ToUInt32(bytes, offset + 8 + index * 8),
                Offset: BitConverter.ToInt32(bytes, offset + 12 + index * 8))).OrderBy(item => item.Offset).ToArray();
            for (int index = 0; index < entries.Length; index++) {
                int end = index + 1 == entries.Length ? length : entries[index + 1].Offset;
                result.Add((id, entries[index].Id), bytes.Skip(offset + entries[index].Offset).Take(end - entries[index].Offset).ToArray());
            }
        }
        return result;
    }
}
