using System.Globalization;

namespace OfficeIMO.Visio;

public partial class VisioDocument {
    private const double DefaultPageWidthInches = 8.26771653543307;
    private const double DefaultPageHeightInches = 11.69291338582677;

    /// <summary>Adds a foreground page. The page is A4 portrait unless a size is given; set <see cref="VisioPage.ScaleMeasurementUnit"/> for another drawing-scale unit.</summary>
    /// <param name="name">Page name, or null for the next free <c>Page-N</c> name.</param>
    /// <param name="width">Page width, or null for A4 width.</param>
    /// <param name="height">Page height, or null for A4 height.</param>
    /// <param name="id">Page id, or null for the next free id.</param>
    public VisioPage AddPage(string? name = null, OfficeLength? width = null, OfficeLength? height = null, int? id = null) {
        return AddPageInches(name ?? NextPageName(), width?.ToInches() ?? DefaultPageWidthInches, height?.ToInches() ?? DefaultPageHeightInches, VisioMeasurementUnit.Inches, id);
    }

    /// <summary>Adds a background page. The page is A4 portrait unless a size is given.</summary>
    /// <param name="name">Page name, or null for the next free <c>Page-N</c> name.</param>
    /// <param name="width">Page width, or null for A4 width.</param>
    /// <param name="height">Page height, or null for A4 height.</param>
    /// <param name="id">Page id, or null for the next free id.</param>
    public VisioPage AddBackgroundPage(string? name = null, OfficeLength? width = null, OfficeLength? height = null, int? id = null) {
        return AddBackgroundPageInches(name ?? NextPageName(), width?.ToInches() ?? DefaultPageWidthInches, height?.ToInches() ?? DefaultPageHeightInches, VisioMeasurementUnit.Inches, id);
    }

    private string NextPageName() {
        for (int number = _pages.Count + 1; ; number++) {
            string candidate = "Page-" + number.ToString(CultureInfo.InvariantCulture);
            if (!_pages.Any(page => string.Equals(page.Name, candidate, StringComparison.OrdinalIgnoreCase))) return candidate;
        }
    }
}
