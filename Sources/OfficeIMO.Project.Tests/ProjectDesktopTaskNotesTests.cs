namespace OfficeIMO.Project.Tests;

public sealed class ProjectDesktopTaskNotesTests {
    private sealed class CommitStream : MemoryStream {
        internal Action? OnFlush;
        public override Task FlushAsync(CancellationToken cancellationToken) {
            OnFlush?.Invoke();
            return base.FlushAsync(cancellationToken);
        }
    }

    [Fact]
    public async Task PendingSaveDoesNotReplaceNewFormattingOnTheSameText() {
        using var output = new CommitStream();
        using (var original = ProjectNativeAuthoringTests.Create())
            original.Save(output, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp14 });
        output.Position = 0;
        using var project = ProjectDocument.Load(output);
        var task = project.Tasks.GetByUid(2);
        task.Notes = "Review";
        using var rich = OfficeIMO.Rtf.RtfDocument.Create();
        rich.AddParagraph().AddText("Review").Bold = true;
        output.OnFlush = () => throw new IOException("Commit failed");
        await Assert.ThrowsAsync<IOException>(() => project.SaveAsync(output));
        Assert.True(project.IsModified);
        Assert.Null(task.ReadRichNotes());
        output.OnFlush = () => task.RichNotes(rich);
        await project.SaveAsync(output);
        Assert.True(project.IsModified);
        using var after = task.ReadRichNotes();
        Assert.True(Assert.IsType<OfficeIMO.Rtf.RtfRun>(Assert.Single(after!.Paragraphs[0].Inlines)).Bold);
        output.OnFlush = null;
        await project.SaveAsync(output);
        using var saved = ProjectDocument.Load(new MemoryStream(output.ToArray()));
        using var note = saved.Tasks.GetByUid(2).ReadRichNotes();
        Assert.True(Assert.IsType<OfficeIMO.Rtf.RtfRun>(Assert.Single(note!.Paragraphs[0].Inlines)).Bold);
        task.Notes = null;
        task.Notes = "Review";
        Assert.Null(task.ReadRichNotes());
    }

    [Theory]
    [InlineData(ProjectFileFormat.Mpp12)]
    [InlineData(ProjectFileFormat.Mpp14)]
    public void StrictCreationKeepsEachNoteWithItsOwner(ProjectFileFormat format) {
        using var project = ProjectNativeAuthoringTests.Create();
        var job = project.Assignments.Single();
        job.Notes = "New assignment";
        job.Resource!.Notes = "New resource";
        job.Task!.Notes = "New task";
        using var output = new MemoryStream();
        project.Save(output, new ProjectSaveOptions { Format = format });
        output.Position = 0;
        using var copy = ProjectDocument.Load(output);
        var saved = Assert.Single(copy.Assignments);
        Assert.Equal("New assignment", saved.Notes);
        Assert.Equal("New resource", saved.Resource!.Notes);
        Assert.Equal("New task", saved.Task!.Notes);
    }

    [Theory]
    [InlineData("Notes")]
    [InlineData("Notes12")]
    public void ResourceAndAssignmentNotesSurviveIndependentEditsAndClears(string name) {
        var path = ProjectNativeTests.Fixture(name + ".mpp", "DesktopTaskNotes");
        using var native = ProjectDocument.Load(path);
        using var xml = ProjectDocument.Load(ProjectNativeTests.Fixture(name + ".xml", "DesktopTaskNotes"));
        var engineer = native.Resources.GetByUid(1);
        var job = native.Assignments.GetByUid(2);
        Assert.Equal("Engineer notes", engineer.Notes);
        Assert.Equal("Assignment notes", job.Notes);
        Assert.Equal(xml.Resources.GetByUid(1).Notes, engineer.Notes);
        Assert.Equal(xml.Assignments.GetByUid(2).Notes, job.Notes);
        using var original = new MemoryStream();
        native.Save(original);
        Assert.Equal(File.ReadAllBytes(path), original.ToArray());

        engineer.Notes = "Reviewed resource Łódź";
        job.Notes = "Reviewed assignment";
        native.Resources.GetByUid(2).Notes = "New resource";
        native.Assignments.GetByUid(4).Notes = "New assignment";
        using var changed = native.Clone();
        Assert.Equal(engineer.Notes, changed.Resources.GetByUid(1).Notes);
        Assert.Equal(job.Notes, changed.Assignments.GetByUid(2).Notes);
        changed.Resources.GetByUid(1).Notes = null;
        changed.Assignments.GetByUid(2).Notes = null;
        using var cleared = changed.Clone();
        Assert.Null(cleared.Resources.GetByUid(1).Notes);
        Assert.Null(cleared.Assignments.GetByUid(2).Notes);
        Assert.Equal("New resource", cleared.Resources.GetByUid(2).Notes);
        Assert.Equal("New assignment", cleared.Assignments.GetByUid(4).Notes);
    }

    [Fact]
    public void FormattingOnlyChangesOnResourceAndAssignmentHaveSeparateIdentity() {
        var path = ProjectNativeTests.Fixture("Notes.mpp", "DesktopTaskNotes");
        using var native = ProjectDocument.Load(path);
        var resource = native.Resources.GetByUid(1);
        var assignment = native.Assignments.GetByUid(2);
        using var first = resource.ReadRichNotes()!;
        using var second = assignment.ReadRichNotes()!;
        first.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>().First().Bold = true;
        second.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>().First().Italic = true;
        resource.RichNotes(first);
        assignment.RichNotes(second);
        using var changed = native.Clone();
        using var bold = changed.Resources.GetByUid(1).ReadRichNotes()!;
        using var italic = changed.Assignments.GetByUid(2).ReadRichNotes()!;
        Assert.Contains(bold.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>(), run => run.Bold);
        Assert.Contains(italic.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>(), run => run.Italic);
        var warnings = changed.AssessSave("copy.xml").Diagnostics.Where(d => d.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING");
        Assert.Contains(warnings, d => d.Location == "/Resource[UID=1]/Notes");
        Assert.Contains(warnings, d => d.Location == "/Assignment[UID=2]/Notes");
    }

    [Fact]
    public void HiddenNativeRtfIsPreservedWithoutExposingItAsTaskText() {
        var path = ProjectNativeTests.Fixture("Hidden.mpp", "DesktopTaskNotes");
        using var document = ProjectDocument.Load(path);
        var task = document.Tasks.GetByUid(1);
        Assert.Null(task.Notes);
        Assert.Null(task.ReadRichNotes());
        Assert.Equal("Verify stock: Łódź, 木材 {42}", document.Tasks.GetByUid(2).Notes);
        using var output = new MemoryStream();
        document.Save(output);
        Assert.Equal(File.ReadAllBytes(path), output.ToArray());
        using var xml = ProjectDocument.Parse(document.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Null(xml.Tasks.GetByUid(1).Notes);
    }

    [Fact]
    public async Task OnlySuccessfulAssociatedSavesAdvanceTheRichNoteSource() {
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".mpp");
        try {
            using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Workshop.mpp", "DesktopTaskNotes"));
            var task = document.Tasks.GetByUid(2);
            task.Notes = null;
            using var export = new MemoryStream();
            document.Save(export);
            task.Notes = "One\nTwo";
            Assert.Contains(document.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
            task.Notes = null;
            await document.SaveAsync(path);
            task.Notes = "One\nTwo";
            document.Save();
            using var rich = task.ReadRichNotes();
            Assert.Equal(new[] { "One", "Two" }, rich!.Paragraphs.Select(p => p.ToPlainText()));
            using var reopened = ProjectDocument.Load(path);
            Assert.Equal(task.Notes, reopened.Tasks.GetByUid(2).Notes);
            task.Notes = "Collapsed";
            Assert.Contains(document.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        } finally {
            if (File.Exists(path)) File.Delete(path);
        }
    }

    [Fact]
    public void FormattingOnlyReplacementIsDetachedAndReportsTextExportLoss() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Mixed.mpp", "DesktopTaskNotes"));
        var task = document.Tasks.GetByUid(1);
        using var rich = task.ReadRichNotes()!;
        var word = rich.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>().Single(r => r.Bold);
        word.Bold = false;
        word.Italic = true;
        task.RichNotes(rich);
        word.Text = "Unrelated change";
        Assert.Equal("Stock: Maple pending\nSign off", task.Notes);
        Assert.Contains(document.AssessSave("project.xml").Diagnostics, d => d.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING");
        using var updated = document.Clone();
        using var saved = updated.Tasks.GetByUid(1).ReadRichNotes()!;
        var italic = Assert.Single(saved.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>(), r => r.Italic);
        Assert.Equal("Maple", italic.Text);
        Assert.False(italic.Bold);
        using var invalid = OfficeIMO.Rtf.RtfDocument.Create();
        invalid.AddParagraph();
        Assert.Throws<NotSupportedException>(() => task.RichNotes(invalid));
        Assert.Throws<OperationCanceledException>(() => task.RichNotes(rich, new CancellationToken(true)));
        Assert.Equal("Stock: Maple pending\nSign off", task.Notes);
    }

    [Fact]
    public void MixedNotesKeepRunFormattingAcrossTextAndParagraphEdits() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Mixed.mpp", "DesktopTaskNotes"));
        var task = document.Tasks.GetByUid(1);
        Assert.Equal("Stock: Maple pending\nSign off", task.Notes);
        task.Notes = "New status\nSign off";
        Assert.Contains(document.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
        task.Notes = "Stock: Birch pending\nSign off";
        using var edited = document.Clone();
        var updated = edited.Tasks.GetByUid(1);
        updated.Notes = "Stock: Birch pending\nCheck Łódź\nSign off";
        using var inserted = edited.Clone();
        var longer = inserted.Tasks.GetByUid(1);
        Assert.Equal(updated.Notes, longer.Notes);
        longer.Notes = "Stock: Birch pending\nCheck Łódź";
        using var shorter = inserted.Clone();
        using var rich = shorter.Tasks.GetByUid(1).ReadRichNotes();
        Assert.Equal(new[] { "Stock: Birch pending", "Check Łódź" }, rich!.Paragraphs.Select(p => p.ToPlainText()));
        var runs = rich.Paragraphs[0].Inlines.Cast<OfficeIMO.Rtf.RtfRun>().ToArray();
        Assert.Equal("Birch", Assert.Single(runs, r => r.Bold).Text);
        Assert.False(runs.First().Bold);
        Assert.False(runs.Last().Bold);
    }

    [Fact]
    public void MultipleParagraphsRemainDistinctAfterNativeEditing() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Workshop.mpp", "DesktopTaskNotes"));
        document.Tasks.GetByUid(1).Notes = "First line\nSecond line Łódź";
        using var copy = document.Clone();
        var task = copy.Tasks.GetByUid(1);
        Assert.Equal("First line\nSecond line Łódź", task.Notes);
        task.Notes = "Birch\n木材";
        using var updated = copy.Clone();
        using var rich = updated.Tasks.GetByUid(1).ReadRichNotes();
        Assert.Equal(new[] { "Birch", "木材" }, rich!.Paragraphs.Select(p => p.ToPlainText()));
        task.Notes = "Collapsed";
        Assert.Contains(copy.AssessSave().Diagnostics, d => d.Code == "PROJECT_NATIVE_EDIT_UNSUPPORTED");
    }

    [Fact]
    public void StrictNativeNotesAddReplaceAndClearPreserveUniformFormatting() {
        using var document = ProjectDocument.Load(ProjectNativeTests.Fixture("Workshop.mpp", "DesktopTaskNotes"));
        document.Tasks.GetByUid(1).Notes = "New note";
        document.Tasks.GetByUid(2).Notes = "Verify stock: Łódź, 木材 {42}";
        using var output = new MemoryStream();
        document.Save(output);
        using var copy = ProjectDocument.Load(output);
        Assert.Equal("New note", copy.Tasks.GetByUid(1).Notes);
        var task = copy.Tasks.GetByUid(2);
        Assert.Equal("Verify stock: Łódź, 木材 {42}", task.Notes);
        using var note = task.ReadRichNotes();
        var paragraph = Assert.Single(note!.Paragraphs);
        Assert.Equal(task.Notes, paragraph.ToPlainText());
        Assert.All(paragraph.Inlines, inline => Assert.Equal(OfficeLength.Points(10), Assert.IsType<OfficeIMO.Rtf.RtfRun>(inline).FontSize));
        task.Notes = "Second edit";
        using var edited = copy.Clone();
        Assert.Equal("Second edit", edited.Tasks.GetByUid(2).Notes);
        task.Notes = null;
        using var cleared = copy.Clone();
        Assert.Null(cleared.Tasks.GetByUid(2).Notes);
        Assert.Equal("New note", cleared.Tasks.GetByUid(1).Notes);
    }

    [Theory]
    [InlineData(@"{\rtf1\ansi\trowd\cellx1200\cellx2400\intbl Birch\cell Maple\cell\row}", "Birch\tMaple")]
    [InlineData(@"{\rtf1\ansi\qc Centered}", "Centered")]
    [InlineData(@"{\rtf1\ansi\fs40 Large}", "Large")]
    [InlineData(@"{\rtf1\ansi\fs24 Birch \fs40 Maple}", "Birch Maple")]
    [InlineData(@"{\rtf1\ansi\super Elevated}", "Elevated")]
    [InlineData(@"{\rtf1\ansi\sub Lowered}", "Lowered")]
    [InlineData(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1 Courier New;}}\f1 Courier}", "Courier")]
    [InlineData(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1 Courier New;}}\f0 Birch \f1 Maple}", "Birch Maple")]
    public void InterchangeKeepsNoteContentsAndReportsFormattingLoss(string rtf, string expected) {
        using var project = ProjectDocument.Create();
        var task = project.Tasks.Add("Stock review");
        byte[] bytes = System.Text.Encoding.ASCII.GetBytes(rtf);
        ProjectNativeNotes.Read(project, task, new ProjectNativeValue(bytes, 0, bytes.Length), default);

        Assert.Equal(expected, task.Notes);
        var findings = new List<OfficeDiagnostic>();
        ProjectNativeNotes.AssessPlainText(project, findings, default);
        Assert.Equal("PROJECT_NATIVE_RTF_NOTES_FORMATTING", Assert.Single(findings).Code);
        using var converted = ProjectDocument.Parse(project.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(expected, Assert.Single(converted.AllTasks).Notes);
    }

    [Fact]
    public void TaskNoteReportsUnreadableWhenShallowRtfCreatesTooManyNestedTables() {
        int maxDepth = OfficeIMO.Rtf.RtfReadLimits.DefaultMaxDepth;
        var rtf = new StringBuilder(@"{\rtf1\ansi\trowd\cellx1200\intbl");
        for (int level = 2; level <= maxDepth + 1; level++)
            rtf.Append(@"\itap").Append(level);
        rtf.Append(@" Leaf\nestcell");
        for (int level = 2; level <= maxDepth + 1; level++)
            rtf.Append(@"{\*\nesttableprops\trowd\cellx1200\nestrow}");
        rtf.Append(@"\cell\row}");

        using var project = ProjectDocument.Create();
        var task = project.Tasks.Add("Stock review");
        byte[] bytes = Encoding.ASCII.GetBytes(rtf.ToString());
        ProjectNativeNotes.Read(project, task, new ProjectNativeValue(bytes, 0, bytes.Length), default);

        Assert.Null(task.Notes);
        const string unreadableCode = "PROJECT_NATIVE_RTF_NOTES_UNREADABLE";
        Assert.Equal(unreadableCode, Assert.Single(project.ReadDiagnostics).Code);
        var findings = new List<OfficeDiagnostic>();
        ProjectNativeNotes.AssessPlainText(project, findings, default);
        Assert.Equal(unreadableCode, Assert.Single(findings).Code);
    }

    [Fact]
    public void TaskNotesFromMicrosoftProjectAgreeWithNativeXmlAndMpxText() {
        string path = Path.Combine(AppContext.BaseDirectory, "Fixtures", "DesktopTaskNotes");
        using var native = ProjectDocument.Load(Path.Combine(path, "Workshop.mpp"));
        using var oracle = ProjectDocument.Load(Path.Combine(path, "Workshop.xml"));
        string expected = Assert.IsType<string>(oracle.AllTasks.Single(task => task.Uid == 2).Notes);
        Assert.Equal("Check birch and maple separately.", expected);
        Assert.Equal(expected, native.AllTasks.Single(task => task.Uid == 2).Notes);
        Assert.Null(native.AllTasks.Single(task => task.Uid == 1).Notes);

        using var xml = ProjectDocument.Parse(native.ToXml(new ProjectSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(expected, xml.AllTasks.Single(task => task.Uid == 2).Notes);

        var notes = native.AllTasks.Single(task => task.Uid == 2);
        Assert.Equal(expected, Assert.Single(notes.ReadRichNotes()!.Paragraphs).ToPlainText());

        using var legacyStream = new MemoryStream();
        native.Save(legacyStream, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp12, LossPolicy = OfficeLossPolicy.Report });
        legacyStream.Position = 0;
        using var mpp12 = ProjectDocument.Load(legacyStream);
        Assert.Equal(expected, mpp12.AllTasks.Single(task => task.Uid == 2).Notes);

        // MPX cannot store the producer's localized currency symbol or its unassigned task rows.
        native.Settings.CurrencySymbol = "PLN";
        foreach (var unassigned in native.Assignments.Where(assignment => assignment.Resource == null).ToArray())
            native.Assignments.Remove(unassigned);
        using var stream = new MemoryStream();
        native.Save(stream, new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4, LossPolicy = OfficeLossPolicy.Report });
        stream.Position = 0;
        using var mpx = ProjectDocument.Load(stream);
        Assert.Equal(expected, mpx.AllTasks.Single(task => task.Uid == 2).Notes);
    }

    [Theory]
    [InlineData(ProjectFileFormat.Xml)]
    [InlineData(ProjectFileFormat.Mpx4)]
    [InlineData(ProjectFileFormat.Xml, true)]
    public void CharacterFormattingRequiresLossConsentOnTextExport(ProjectFileFormat format, bool scale = false) {
        using var project = ProjectDocument.Create();
        using var note = OfficeIMO.Rtf.RtfDocument.Create();
        var run = note.AddParagraph().AddText("Maple");
        if (scale) run.CharacterScalePercent = 150;
        else run.CharacterSpacing = OfficeLength.Points(1);
        project.Tasks.Add("Review").RichNotes(note);
        var options = new ProjectSaveOptions { Format = format };
        Assert.Contains(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING");
        using var output = new MemoryStream();
        Assert.ThrowsAny<InvalidOperationException>(() => project.Save(output, options));
        Assert.Empty(output.ToArray());
    }

    [Theory]
    [InlineData(ProjectFileFormat.Xml)]
    [InlineData(ProjectFileFormat.Mpx4)]
    public void EditedRichNoteStillReportsFormattingLossOnTextExport(ProjectFileFormat format) {
        using var project = ProjectDocument.Create();
        var task = project.Tasks.Add("Stock review");
        using var note = OfficeIMO.Rtf.RtfDocument.Create();
        note.AddParagraph().AddText("Maple").Bold = true;
        task.RichNotes(note);
        task.Notes = "Birch";
        var options = new ProjectSaveOptions { Format = format };
        Assert.Contains(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING");
        task.Notes = null;
        Assert.DoesNotContain(project.AssessSave(options).Diagnostics, d => d.Code == "PROJECT_NATIVE_RTF_NOTES_FORMATTING");
    }
}
