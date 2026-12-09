using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    /// <summary>
    /// A shape, picture, connector or group on a worksheet drawing: the drawings that can be grouped with
    /// <see cref="ExcelSheet.GroupDrawings"/>.
    /// </summary>
    public abstract class ExcelDrawingObject {
        private protected ExcelDrawingObject() {
        }

        /// <summary>The live drawing element and its part.</summary>
        internal abstract ExcelDrawingHandle DrawingHandle { get; }

        /// <summary>Gets or sets the drawing name shown in Excel's selection pane.</summary>
        public abstract string Name { get; set; }

        /// <summary>Gets the group that holds this drawing, or null when it sits directly on the worksheet.</summary>
        public ExcelGroupShape? ParentGroup {
            get {
                ExcelDrawingHandle handle = DrawingHandle;
                return Locking.ExecuteRead(handle.Sheet.Document.EnsureLock(), () => {
                    OfficeXmlNode parent = handle.Element.Parent;
                    return parent.Is(Xdr, "grpSp") ? new ExcelGroupShape(parent, handle.Part, handle.Sheet) : null;
                });
            }
        }

        /// <summary>Removes the drawing from the worksheet; a group goes with everything in it. The object cannot be used afterwards.</summary>
        public abstract void Remove();

        /// <summary>Creates the typed object for a drawing element: a shape, picture, connector or group; null for other content.</summary>
        internal static ExcelDrawingObject? Create(OfficeXmlNode element, ExcelPartRef drawingPart, ExcelSheet sheet) {
            if (element.Is(Xdr, "sp")) return new ExcelShape(element, drawingPart, sheet);
            if (element.Is(Xdr, "cxnSp")) return new ExcelConnector(element, drawingPart, sheet);
            if (element.Is(Xdr, "grpSp")) return new ExcelGroupShape(element, drawingPart, sheet);
            if (element.Is(Xdr, "pic")) return new ExcelImage(element, ExcelDrawingAnchorGeometry.FindAnchor(element), drawingPart, sheet);
            return null;
        }

        /// <summary>Throws when the drawing sits in a group, whose anchor belongs to the group.</summary>
        private protected static void RequireUngrouped(OfficeXmlNode element, string action) {
            if (element.Parent.Is(Xdr, "grpSp")) {
                throw new InvalidOperationException("This drawing is in a group: " + action + " the group, or ungroup it first.");
            }
        }
    }
}
