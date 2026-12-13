using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Html;
using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// A copy of the document with the tracked-change policy applied to the stories the export reads, or null when the
        /// document has no revisions.
        /// </summary>
        private static WordDocument? CreateTrackedChangeProjection(WordDocument document, WordHtmlExportOptions options, bool hasRevisions) {
            if (!hasRevisions) return null;
            WordDocument snapshot = document.CreateWritableSnapshot();
            try {
                snapshot.FilePath = document.FilePath;
                var roots = new List<OfficeXmlNode> { snapshot.BodyNode() };
                if (options.IncludeHeadersAndFooters) roots.AddRange(snapshot.HeaderFooterRootNodes());
                if (options.IncludeFootnotes) roots.Add(snapshot.FootnotesNode());
                if (options.IncludeEndnotes) roots.Add(snapshot.EndnotesNode());
                if (options.IncludeComments) roots.Add(snapshot.CommentsNode());
                foreach (OfficeXmlNode root in roots) {
                    if (root.Exists) ApplyTrackedChangePolicy(root, options.TrackedChangePolicy);
                }
                return snapshot;
            } catch {
                snapshot.Dispose();
                throw;
            }
        }

        private static void ApplyTrackedChangePolicy(OfficeXmlNode root, WordTrackedChangeExportPolicy policy) {
            OfficeXmlNode[] revisions = root.DescendantElements()
                .Where(element => element.LocalName is "ins" or "del" or "moveFrom" or "moveTo")
                .Reverse()
                .ToArray();
            foreach (OfficeXmlNode revision in revisions) {
                bool insertedView = revision.LocalName is "ins" or "moveTo";
                bool include = policy switch {
                    WordTrackedChangeExportPolicy.Final => insertedView,
                    WordTrackedChangeExportPolicy.Original => !insertedView,
                    WordTrackedChangeExportPolicy.Markup => true,
                    _ => throw new ArgumentOutOfRangeException(nameof(policy), policy, "Word tracked-change policy is not supported.")
                };
                if (!include) {
                    revision.Remove();
                    continue;
                }

                string? styleId = policy == WordTrackedChangeExportPolicy.Markup
                    ? insertedView ? HtmlSemanticStyleIds.InsertedText : HtmlSemanticStyleIds.DeletedText
                    : null;
                ReplaceRevisionContainer(revision, styleId);
            }

            foreach (OfficeXmlNode formattingChange in root.DescendantElements()
                         .Where(element => element.LocalName.EndsWith("PrChange", StringComparison.Ordinal))
                         .ToArray()) {
                formattingChange.Remove();
            }
        }

        private static void ReplaceRevisionContainer(OfficeXmlNode revision, string? styleId) {
            OfficeXmlNode parent = revision.Parent;
            if (parent.IsNone) return;
            foreach (OfficeXmlNode source in revision.Elements().ToArray()) {
                OfficeXmlNode child = source.Clone();
                RestoreDeletedText(child);
                if (styleId != null) {
                    foreach (OfficeXmlNode run in EnumerateRuns(child).ToArray()) ApplyReviewStyle(run, styleId);
                }
                parent.InsertBefore(child, revision);
            }
            revision.Remove();
        }

        private static IEnumerable<OfficeXmlNode> EnumerateRuns(OfficeXmlNode element) {
            if (element.IsW("r") && element.IsModelElement()) yield return element;
            foreach (OfficeXmlNode descendant in element.ModelDescendants("r")) yield return descendant;
        }

        private static void RestoreDeletedText(OfficeXmlNode element) {
            foreach (OfficeXmlNode deleted in element.ModelDescendants("delText").ToArray()) {
                // Created under the run, where w:t is a model element: a detached mc:Choice or mc:Fallback parent has no type
                // for it, and the text reader skips an untyped w:t.
                OfficeXmlNode run = deleted.Ancestors().FirstOrDefault(ancestor => ancestor.IsW("r") && ancestor.IsModelElement());
                OfficeXmlNode text = (run.Exists ? run : deleted.Parent).CreateElement(WordXml.W, "t");
                text.SetInnerText(deleted.InnerText);
                if (deleted.Attribute(WordXml.Xml, "space") is { } space) text.SetAttribute(WordXml.Xml, "space", space);
                deleted.InsertAfterSelf(text);
                deleted.Remove();
            }
            if (element.IsW("delText") && element.IsModelElement()) {
                // DeletedText is normally nested in a run; this guard keeps malformed producer input deterministic.
                element.SetInnerText(element.InnerText);
            }
        }

        private static void ApplyReviewStyle(OfficeXmlNode run, string styleId) {
            OfficeXmlNode properties = run.GetOrPrependChild(WordXml.W, "rPr");
            OfficeXmlNode style = properties.GetOrPrependChild(WordXml.W, "rStyle");
            style.SetAttribute(WordXml.W, "val", styleId);
        }

        private static bool IsSelectedFieldLocation(WordFieldLocationKind location, WordHtmlExportOptions options) => location switch {
            WordFieldLocationKind.Header or WordFieldLocationKind.Footer => options.IncludeHeadersAndFooters,
            WordFieldLocationKind.Footnote => options.IncludeFootnotes,
            WordFieldLocationKind.Endnote => options.IncludeEndnotes,
            _ => true
        };

        private static bool IsSelectedReviewLocation(WordReviewLocationKind location, WordHtmlExportOptions options) => location switch {
            WordReviewLocationKind.Header or WordReviewLocationKind.Footer => options.IncludeHeadersAndFooters,
            WordReviewLocationKind.Footnote => options.IncludeFootnotes,
            WordReviewLocationKind.Endnote => options.IncludeEndnotes,
            _ => true
        };

        private static void AppendReviewInventories(IHtmlDocument htmlDoc, IElement body,
            IReadOnlyList<WordRevisionInfo>? reviewInfo, IReadOnlyList<WordFieldInfo>? fields, WordHtmlExportOptions options) {
            if (reviewInfo?.Count > 0) AppendRevisionInventory(htmlDoc, body, reviewInfo);
            if (fields?.Count > 0) AppendFieldInventory(htmlDoc, body, fields);
        }

        private static void AppendRevisionInventory(IHtmlDocument document, IElement body,
            IReadOnlyList<WordRevisionInfo> revisions) {
            IElement section = CreateOutputElement(document, "section");
            SetOutputAttribute(document, section, "class", "officeimo-feature officeimo-revisions", "RevisionInventory:class");
            SetOutputAttribute(document, section, "data-officeimo-review-policy", "markup", "RevisionInventory:policy");
            IElement heading = CreateOutputElement(document, "h2");
            SetOutputText(document, heading, "Tracked changes", "RevisionInventory:heading");
            section.AppendChild(heading);
            IElement note = CreateOutputElement(document, "p");
            SetOutputAttribute(document, note, "class", "officeimo-diagnostic", "RevisionInventory:diagnostic-class");
            SetOutputAttribute(document, note, "data-officeimo-loss", "review-only", "RevisionInventory:loss");
            SetOutputText(document, note, "Revision content is static review markup; accept, reject, and authoring behavior remain in Word.", "RevisionInventory:diagnostic");
            section.AppendChild(note);
            IElement list = CreateOutputElement(document, "ul");
            foreach (WordRevisionInfo revision in revisions) {
                IElement item = CreateOutputElement(document, "li");
                SetOutputAttribute(document, item, "data-officeimo-revision-type", revision.RevisionType.ToString(), "RevisionInventory:type");
                if (!string.IsNullOrWhiteSpace(revision.Author)) {
                    SetOutputAttribute(document, item, "data-officeimo-author", revision.Author!, "RevisionInventory:author");
                }
                SetOutputText(document, item, revision.RevisionType + ": " + revision.AffectedText, "RevisionInventory:text");
                list.AppendChild(item);
            }
            section.AppendChild(list);
            body.AppendChild(section);
        }

        private static void AppendFieldInventory(IHtmlDocument document, IElement body,
            IReadOnlyList<WordFieldInfo> fields) {
            IElement section = CreateOutputElement(document, "section");
            SetOutputAttribute(document, section, "class", "officeimo-feature officeimo-fields", "FieldInventory:class");
            IElement heading = CreateOutputElement(document, "h2");
            SetOutputText(document, heading, "Fields", "FieldInventory:heading");
            section.AppendChild(heading);
            IElement note = CreateOutputElement(document, "p");
            SetOutputAttribute(document, note, "class", "officeimo-diagnostic", "FieldInventory:diagnostic-class");
            SetOutputAttribute(document, note, "data-officeimo-loss", "review-only", "FieldInventory:loss");
            SetOutputText(document, note, "Field instructions are inert metadata; HTML shows stored results and never evaluates Word fields.", "FieldInventory:diagnostic");
            section.AppendChild(note);
            IElement list = CreateOutputElement(document, "dl");
            foreach (WordFieldInfo field in fields) {
                IElement term = CreateOutputElement(document, "dt");
                SetOutputAttribute(document, term, "data-officeimo-field-type", field.FieldType?.ToString() ?? "Unknown", "FieldInventory:type");
                SetOutputText(document, term, field.FieldType?.ToString() ?? "Field", "FieldInventory:label");
                list.AppendChild(term);
                IElement value = CreateOutputElement(document, "dd");
                SetOutputAttribute(document, value, "data-officeimo-field-instruction", field.InstructionText, "FieldInventory:instruction");
                SetOutputAttribute(document, value, "data-officeimo-field-location", field.LocationKind.ToString(), "FieldInventory:location");
                SetOutputText(document, value, field.ResultText, "FieldInventory:result");
                list.AppendChild(value);
            }
            section.AppendChild(list);
            body.AppendChild(section);
        }
    }
}
