using System.Text;
using OfficeIMO.Core.Internal.OpenXml;
using Xunit;

namespace OfficeIMO.Tests {
    public class ExcelNamespaceTableConcurrency {
        // Readers of one package share its namespace table: worksheet snapshots taken under a read lock register the
        // URIs and names they write. Threads that register the same new entries at once must agree on every id.
        [Fact]
        public async Task ThreadsRegisteringTheSameUrisAndNamesAtOnceGetTheSameIds() {
            const int threads = 8;
            const int entries = 300;
            string[] uris = Enumerable.Range(0, entries).Select(index => "urn:officeimo:test:" + index).ToArray();
            for (int round = 0; round < 20; round++) {
                var table = new OfficeXmlNamespaces.Table();
                using var start = new Barrier(threads);
                Task<(int[] UriIds, int[] NameIds)>[] workers = Enumerable.Range(0, threads).Select(worker => Task.Run(() => {
                    var uriIds = new int[entries];
                    var nameIds = new int[entries];
                    start.SignalAndWait();
                    // Half the threads walk backwards, so the same entries are new to several threads at once.
                    for (int step = 0; step < entries; step++) {
                        int index = worker % 2 == 0 ? step : entries - 1 - step;
                        byte[] uri = Encoding.UTF8.GetBytes(uris[index]);
                        uriIds[index] = table.GetId(uri, 0, uri.Length);
                        nameIds[index] = table.GetNameId("name" + index, "p", uriIds[index], uriIds[index]);
                    }
                    return (uriIds, nameIds);
                })).ToArray();

                (int[] UriIds, int[] NameIds)[] results = await Task.WhenAll(workers);

                foreach ((int[] uriIds, int[] nameIds) in results) {
                    Assert.Equal(results[0].UriIds, uriIds);
                    Assert.Equal(results[0].NameIds, nameIds);
                }
                Assert.Equal(entries, results[0].UriIds.Distinct().Count());
                Assert.Equal(entries, results[0].NameIds.Distinct().Count());
                for (int index = 0; index < entries; index++) {
                    Assert.Equal(uris[index], table.GetUri(results[0].UriIds[index]));
                    Assert.Equal("name" + index, table.GetName(results[0].NameIds[index]).LocalName);
                    Assert.Equal("name" + index, Encoding.UTF8.GetString(table.GetLocalNameUtf8(results[0].NameIds[index])));
                }
            }
        }
    }
}
