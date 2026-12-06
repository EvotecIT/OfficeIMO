namespace OfficeIMO.Project.Tests;

public sealed class ProjectDesktopTaskNotesTests {
    [Theory]
    [InlineData(@"{\rtf1\ansi\trowd\cellx1200\cellx2400\intbl Birch\cell Maple\cell\row}", "Birch\tMaple")]
    [InlineData(@"{\rtf1\ansi\qc Centered}", "Centered")]
    [InlineData(@"{\rtf1\ansi\fs40 Large}", "Large")]
    [InlineData(@"{\rtf1\ansi\super Elevated}", "Elevated")]
    [InlineData(@"{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}{\f1 Courier New;}}\f1 Courier}", "Courier")]
    public void InterchangeKeepsNoteContentsAndReportsFormattingLoss(string rtf, string expected) {
        using var project = ProjectDocument.Create();
        var task = project.Tasks.Add("Stock review");
        byte[] bytes = System.Text.Encoding.ASCII.GetBytes(rtf);
        ProjectNativeTaskNotes.Read(project, task, new ProjectNativeValue(bytes, 0, bytes.Length), default);

        Assert.Equal(expected, task.Notes);
        var findings = new List<ProjectDiagnostic>();
        ProjectNativeTaskNotes.AssessPlainText(project, findings, default);
        Assert.Equal("PROJECT_NATIVE_RTF_NOTES_FORMATTING", Assert.Single(findings).Code);
        using var converted = ProjectDocument.Parse(project.ToXml(new ProjectSaveOptions { AllowLoss = true }));
        Assert.Equal(expected, Assert.Single(converted.AllTasks).Notes);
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

        using var xml = ProjectDocument.Parse(native.ToXml(new ProjectSaveOptions { AllowLoss = true }));
        Assert.Equal(expected, xml.AllTasks.Single(task => task.Uid == 2).Notes);

        var notes = native.AllTasks.Single(task => task.Uid == 2);
        Assert.Equal(expected, Assert.Single(notes.ReadRichNotes()!.Paragraphs).ToPlainText());

        using var legacyStream = new MemoryStream();
        native.Save(legacyStream, new ProjectSaveOptions { Format = ProjectFileFormat.Mpp12, AllowLoss = true });
        legacyStream.Position = 0;
        using var mpp12 = ProjectDocument.Load(legacyStream);
        Assert.Equal(expected, mpp12.AllTasks.Single(task => task.Uid == 2).Notes);

        // MPX cannot store the producer's localized currency symbol or its unassigned task rows.
        native.Settings.CurrencySymbol = "PLN";
        foreach (var unassigned in native.Assignments.Where(assignment => assignment.Resource == null).ToArray())
            native.Assignments.Remove(unassigned);
        using var stream = new MemoryStream();
        native.Save(stream, new ProjectSaveOptions { Format = ProjectFileFormat.Mpx4, AllowLoss = true });
        stream.Position = 0;
        using var mpx = ProjectDocument.Load(stream);
        Assert.Equal(expected, mpx.AllTasks.Single(task => task.Uid == 2).Notes);
    }
}
