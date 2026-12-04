using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Edits saved Word packages on disk the way another producer would, for tests.</summary>
internal static class WordTestPackages {
    /// <summary>Rewrites the text of <paramref name="partName"/>; the rewrite must change it.</summary>
    internal static void RewritePart(string path, string partName, Func<string, string> rewrite) =>
        RewritePart(path, name => name == partName, rewrite);

    /// <summary>Rewrites the text of the one entry <paramref name="match"/> selects; the rewrite must change it.</summary>
    internal static void RewritePart(string path, Func<string, bool> match, Func<string, string> rewrite) =>
        PackageEntries.Rewrite(path, Assert.Single(PackageEntries.Names(path), name => match(name)), xml => {
            string updated = rewrite(xml);
            Assert.NotEqual(xml, updated);
            return updated;
        });
}
