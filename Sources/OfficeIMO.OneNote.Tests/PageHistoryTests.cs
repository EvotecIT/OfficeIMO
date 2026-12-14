namespace OfficeIMO.OneNote.Tests;

public sealed class PageHistoryTests {
    [Fact]
    public void ListsRetainedRevisionsInCommitOrderAndReadsEachOne() {
        OneNoteSection section = OneNoteSection.Load(Fixture("testOneNote.one"));
        OneNotePage page = Assert.Single(section.Pages);

        IReadOnlyList<OneNoteRevision> revisions = section.GetPageRevisions(page);

        Assert.Equal(5, revisions.Count);
        Assert.True(revisions[revisions.Count - 1].IsCurrent);
        Assert.Single(revisions, revision => revision.IsCurrent);
        for (int index = 2; index < revisions.Count; index++) Assert.Equal(revisions[index - 1].Id, revisions[index].BaseRevisionId);
        string[] titles = revisions.Skip(1).Select(revision => section.LoadPageRevision(page, revision).Title).ToArray();
        Assert.Equal(new[] { "", "Note-ccn-t", "Note-ccn-test-mmmm", "Note-ssn-test-mmmm" }, titles);
        OneNotePage earlier = section.LoadPageRevision(page, revisions[2]);
        Assert.Empty(earlier.Outlines);
        Assert.Equal(revisions[2].Id, earlier.Revisions[earlier.Revisions.Count - 1].Id);
        Assert.Equal("Note-ssn-test-mmmm", page.Title);
    }

    [Fact]
    public void ARevisionKeepsTheUnknownObjectsOfItsPage() {
        OneNoteSection section = OneNoteSection.Load(Fixture("testOneNoteFromOffice365-2.one"));
        OneNotePage page = section.Pages[0];
        Assert.NotEmpty(page.UnknownObjects);

        OneNotePage current = section.LoadPageRevision(page, section.GetPageRevisions(page).Single(revision => revision.IsCurrent));

        Assert.Equal(page.UnknownObjects.Select(item => item.Id), current.UnknownObjects.Select(item => item.Id));
    }

    [Fact]
    public void RevisionsWithoutAPageAndForeignRevisionsAreRefused() {
        OneNoteSection section = OneNoteSection.Load(Fixture("testOneNote.one"));
        OneNotePage page = Assert.Single(section.Pages);
        OneNoteRevision first = section.GetPageRevisions(page)[0];
        OneNoteSection other = OneNoteSection.Load(Fixture("testOneNote2016.one"));

        OfficeInvalidFileException missing = Assert.Throws<OfficeInvalidFileException>(() => section.LoadPageRevision(page, first));
        Assert.Equal("ONENOTE_PAGE_REVISION_UNAVAILABLE", missing.Code);
        Assert.Throws<ArgumentException>(() => section.LoadPageRevision(page, other.GetPageRevisions(other.Pages[0]).Last()));
    }

    [Fact]
    public void NewSectionsHaveNoRetainedRevisions() {
        var section = new OneNoteSection { Name = "New" };
        var page = new OneNotePage { Title = "Draft" };
        section.Pages.Add(page);

        Assert.Empty(section.GetPageRevisions(page));
        Assert.Throws<InvalidOperationException>(() => section.LoadPageRevision(page, new OneNoteRevision()));
    }

    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Fixtures", name);
}
