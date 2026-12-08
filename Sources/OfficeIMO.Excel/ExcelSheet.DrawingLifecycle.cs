using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using static OfficeIMO.Excel.OpenXml.ExcelChartXml;

namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Removes a picture or shape from the worksheet drawing. Its anchor goes with it unless the drawing sits in a
        /// group; media and hyperlinks are released only when nothing left in the drawing still references them, and a
        /// drawing part left empty is removed from the worksheet.
        /// </summary>
        internal void RemoveDrawingContent(Func<(OfficeXmlNode Content, ExcelPartRef Part)> resolve) {
            WriteLock(() => {
                (OfficeXmlNode content, ExcelPartRef drawingPart) = resolve();
                var relationshipIds = new HashSet<string>(StringComparer.Ordinal);
                ExcelDrawingXml.CollectRelationshipAttributeValues(content, relationshipIds);
                OfficeXmlNode anchor = ExcelDrawingAnchorGeometry.FindAnchor(content);
                // A group left without drawings goes too, up to the anchor when the outermost group empties.
                OfficeXmlNode removed = content;
                while (removed.Parent != anchor && removed.Parent.Is(Xdr, "grpSp") && CountGroupMembers(removed.Parent) == 1) {
                    removed = removed.Parent;
                }
                if (removed.Parent == anchor) anchor.Remove();
                else removed.Remove();

                RemoveUnreferencedDrawingRelationships(drawingPart, relationshipIds);
                OfficeXmlNode root = drawingPart.Root;
                if (root.Exists && root.FirstChild.Exists) {
                    drawingPart.SaveRoot();
                } else {
                    OfficeXmlNode drawing = ExcelPartRef.WorksheetDrawingElement(this);
                    if (drawing.Exists) drawing.Remove();
                    ExcelPartRef.WorksheetForMetadata(this).DeletePart(drawingPart);
                    ExcelPartRef.SaveWorksheetElement(this);
                }
                _excelDocument.MarkPackageDirty();
            });
        }

        /// <summary>
        /// Points a picture at new image bytes. The blip keeps its other settings (transparency, extensions), and the
        /// anchor, size, crop, alternative text and hyperlink are untouched. Media the picture no longer uses is
        /// released when no other drawing in the part shares it.
        /// </summary>
        internal void ReplacePictureImage(Func<(OfficeXmlNode Picture, ExcelPartRef Part)> resolve, byte[] bytes, string contentType) {
            WriteLock(() => {
                (OfficeXmlNode picture, ExcelPartRef drawingPart) = resolve();
                OfficeXmlNode blipFill = picture.Child(Xdr, "blipFill");
                if (blipFill.IsNone) throw new InvalidOperationException("The picture has no image fill to replace.");

                OfficeXmlNode blip = blipFill.Child(A, "blip");
                var previousIds = new HashSet<string>(StringComparer.Ordinal);
                if (blip.Exists) ExcelDrawingXml.CollectRelationshipAttributeValues(blip, previousIds);
                OfficeXmlNode replacement = CreatePictureBlip(drawingPart, blipFill, bytes, contentType, deduplicate: false);
                if (blip.IsNone) {
                    blipFill.InsertBefore(replacement, blipFill.FirstChild);
                } else {
                    blip.SetAttribute(R, "embed", replacement.RelationshipAttribute("embed"));
                    blip.SetAttribute(R, "link", null);
                    OfficeXmlNode extensions = blip.Child(A, "extLst");
                    foreach (OfficeXmlNode extension in extensions.Children(A, "ext").ToList()) {
                        if (string.Equals(extension.Attribute("uri"), OfficeSvgPictureFallback.BlipExtensionUri, StringComparison.OrdinalIgnoreCase)) {
                            extension.Remove();
                        }
                    }

                    OfficeXmlNode svgExtension = replacement.Child(A, "extLst").Child(A, "ext");
                    if (svgExtension.Exists) {
                        svgExtension.Remove();
                        if (extensions.IsNone) extensions = blip.Append(blip.New(A, "extLst"));
                        extensions.InsertBefore(svgExtension, extensions.FirstChild);
                    } else if (extensions.Exists && extensions.FirstChild.IsNone) {
                        extensions.Remove();
                    }
                }

                RemoveUnreferencedDrawingRelationships(drawingPart, previousIds);
                drawingPart.SaveRoot();
                _excelDocument.MarkPackageDirty();
            });
        }

        /// <summary>The drawings directly in a group: shapes, groups, frames, connectors, pictures and content parts.</summary>
        internal static int CountGroupMembers(OfficeXmlNode group) {
            int count = 0;
            foreach (OfficeXmlNode child in group.Children()) {
                if (child.NamespaceId == Xdr && child.LocalName is "sp" or "grpSp" or "graphicFrame" or "cxnSp" or "pic" or "contentPart") count++;
            }
            return count;
        }

        private static void RemoveUnreferencedDrawingRelationships(ExcelPartRef drawingPart, ISet<string> relationshipIds) {
            if (relationshipIds.Count == 0) return;
            var stillReferenced = new HashSet<string>(StringComparer.Ordinal);
            OfficeXmlNode root = drawingPart.Root;
            if (root.Exists) ExcelDrawingXml.CollectRelationshipAttributeValues(root, stillReferenced);
            foreach (string id in relationshipIds) {
                if (stillReferenced.Contains(id)) continue;
                if (drawingPart.GetPartById(id).Exists) drawingPart.DeletePart(id);
                else drawingPart.RemoveHyperlink(id);
            }
        }

        /// <summary>Validates replacement bytes as <c>AddImage</c> validates loaded sources, and resolves their content type.</summary>
        internal static (byte[] Bytes, string ContentType) PrepareReplacementImage(byte[] bytes, string? contentType, string? name, string parameterName) {
            if (bytes == null || bytes.Length == 0) throw new ArgumentException("Image bytes are required.", parameterName);
            ImageSource source = string.IsNullOrWhiteSpace(contentType)
                ? ValidatedImageSource(bytes, name, parameterName)
                : CreateByteImageSource(bytes, new ExcelImageOptions { ContentType = contentType! });
            _ = ToImagePartContentType(source.ContentType);
            return (source.Bytes, source.ContentType);
        }

        internal static (byte[] Bytes, string ContentType) LoadReplacementImage(string path) {
            ImageSource source = LoadImageSource(path);
            _ = ToImagePartContentType(source.ContentType);
            return (source.Bytes, source.ContentType);
        }

        internal static (byte[] Bytes, string ContentType) LoadReplacementImage(Stream stream) {
            ImageSource source = LoadImageSource(stream, leaveOpen: true);
            _ = ToImagePartContentType(source.ContentType);
            return (source.Bytes, source.ContentType);
        }
    }
}
