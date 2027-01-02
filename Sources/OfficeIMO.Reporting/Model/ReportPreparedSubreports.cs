using System.Data;

namespace OfficeIMO.Reporting.Model;

/// <summary>Holds the prepared placements for the evaluated parent records.</summary>
internal sealed class ReportPreparedSubreports(IEnumerable<ReportSubreportSite> sites, DataTable? detailTable,
    IReadOnlyDictionary<(ReportSubreportSite Site, DataRow? Row), ReportBand> bands, (string Header, double Total)? linkedNumber = null) {
    internal (string Header, double Total)? LinkedNumber { get; } = linkedNumber;
    private readonly HashSet<ReportSubreportSite> _sites = new(sites);

    internal bool TryGetBand(ReportSubreportSite site, DataRow? row, out ReportBand? band) {
        band = null;
        if (!_sites.Contains(site)) return false;
        if (site.Band == ReportBandKind.Detail) {
            if (row is null || !ReferenceEquals(row.Table, detailTable)) return false;
        } else {
            row = null;
        }
        bands.TryGetValue((site, row), out band);
        return true;
    }
}
