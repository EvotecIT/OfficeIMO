using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordDocument {
        private (int Pages, OfficeOpcEditablePackage.EditState State)? _layoutPageCount;

        /// <summary>The page count of the last layout, while the document is as that layout saw it; otherwise null.</summary>
        internal int? LayoutPageCount =>
            _layoutPageCount is { } layout && _ownedModel is { } model && model.Package.MatchesEditState(layout.State) ? layout.Pages : null;

        /// <summary>Records the page count of a layout of the current content, and saves it in the extended properties as Word does.</summary>
        internal void RememberLayoutPageCount(int pages) {
            if (_ownedModel is not { } model || IsOwnedReadOnly) return;
            ApplicationProperties.Pages = pages.ToString(CultureInfo.InvariantCulture);
            _layoutPageCount = (pages, model.Package.CaptureEditState());
        }
    }
}
