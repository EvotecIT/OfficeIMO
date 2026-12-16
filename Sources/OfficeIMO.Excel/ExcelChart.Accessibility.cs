using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public sealed partial class ExcelChart {
        /// <summary>Gets or sets the chart's alternative text (the drawing description), or an empty string. Setting text clears the decorative flag.</summary>
        public string AltText {
            get => DrawingProperties.Attribute("descr") ?? string.Empty;
            set => ApplyAltText(value ?? string.Empty, null);
        }

        /// <summary>Gets or sets the chart's accessible title, or an empty string. The visible chart title is <see cref="Title"/>.</summary>
        public string AltTextTitle {
            get => DrawingProperties.Attribute("title") ?? string.Empty;
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (properties.IsNone) return;
                properties.SetAttribute("title", value ?? string.Empty);
                if (!string.IsNullOrEmpty(value)) ExcelDrawingAccessibility.ClearDecorative(properties);
                SaveDrawing();
            }
        }

        /// <summary>
        /// Gets or sets whether the chart is decorative, so screen readers and accessibility checks skip it. Setting it
        /// clears the alternative text and title.
        /// </summary>
        public bool Decorative {
            get => ExcelDrawingAccessibility.IsDecorative(DrawingProperties);
            set {
                OfficeXmlNode properties = DrawingProperties;
                if (properties.IsNone) return;
                if (value) ExcelDrawingAccessibility.MarkDecorative(properties);
                else ExcelDrawingAccessibility.ClearDecorative(properties);
                SaveDrawing();
            }
        }

        // Sets the description and, when given, the title, and clears any decorative flag.
        internal ExcelChart ApplyAltText(string description, string? title) {
            OfficeXmlNode properties = DrawingProperties;
            if (properties.Exists) {
                properties.SetAttribute("descr", description ?? string.Empty);
                if (!string.IsNullOrEmpty(description) || !string.IsNullOrEmpty(title)) ExcelDrawingAccessibility.ClearDecorative(properties);
                if (title != null) properties.SetAttribute("title", title);
                SaveDrawing();
            }
            return this;
        }

        /// <summary>The frame's <c>xdr:cNvPr</c>, or none.</summary>
        private OfficeXmlNode DrawingProperties => FrameNode.Child(Xdr, "nvGraphicFramePr").Child(Xdr, "cNvPr");

        private void SaveDrawing() {
            DrawingsPartRef.SaveRoot();
            _document.MarkPackageDirty();
        }
    }
}
