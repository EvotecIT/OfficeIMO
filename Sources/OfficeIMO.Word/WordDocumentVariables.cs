using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    /// <summary>Loads or writes the variables in a document's settings part.</summary>
    internal sealed class WordDocumentVariables {
        private const int W = OfficeXmlNamespaces.WordprocessingML;
        private static readonly OfficeXmlChildOrder VariableOrder = new(new[] { W }, new[] { "docVar" });

        /// <summary>Loads the document variables or writes the current variables to its settings.</summary>
        /// <param name="document">Parent document.</param>
        /// <param name="create">Whether to write the current variables.</param>
        internal WordDocumentVariables(WordDocument document, bool? create = null) {
            ArgumentNullException.ThrowIfNull(document);
            if (create == true) {
                Write(document, ensureSettings: true);
            } else {
                ReadInto(document.GetSettingsRoot(), document.DocumentVariableValues);
            }
        }

        internal static void ReadInto(OfficeXmlNode settings, IDictionary<string, string> values) {
            foreach (OfficeXmlNode variable in settings.WChild("docVars").Children(W, "docVar")) {
                string? name = variable.WAttr("name");
                if (!string.IsNullOrEmpty(name)) values[name!] = variable.WVal() ?? string.Empty;
            }
        }

        internal static void Write(WordDocument document, bool ensureSettings = false) {
            IDictionary<string, string> values = document.DocumentVariableValues;
            OfficeXmlNode settings = document.GetSettingsRoot();
            if (settings.IsNone) {
                if (!ensureSettings && values.Count == 0) return;
                if (document.FileOpenAccess == FileAccess.Read) throw new ArgumentException("Document is read only!");
                settings = document.GetSettingsRoot(create: true);
                if (settings.IsNone) throw new InvalidOperationException("Main document part is missing.");
            }

            OfficeXmlNode variables = settings.WChild("docVars");
            if (variables.IsNone && values.Count == 0) return;

            bool changed = false;
            if (variables.IsNone) {
                variables = WordSettingsXml.AddChild(settings, "docVars", WordSettingsXml.SettingsOrder);
                changed = true;
            }
            var existing = new Dictionary<string, OfficeXmlNode>(StringComparer.Ordinal);
            for (OfficeXmlNode node = variables.FirstChild; node.Exists;) {
                OfficeXmlNode next = node.NextSibling;
                if (node.Is(W, "docVar")) {
                    string? name = node.WAttr("name");
                    if (string.IsNullOrEmpty(name) || !values.ContainsKey(name!)) {
                        node.Remove();
                        changed = true;
                    } else if (!existing.ContainsKey(name!)) {
                        existing.Add(name!, node);
                    }
                }
                node = next;
            }

            foreach (KeyValuePair<string, string> pair in values) {
                if (!existing.TryGetValue(pair.Key, out OfficeXmlNode node)) {
                    node = WordSettingsXml.AddChild(variables, "docVar", VariableOrder);
                    node.SetAttribute(W, "name", pair.Key);
                    changed = true;
                }
                if (!string.Equals(node.WVal(), pair.Value, StringComparison.Ordinal)) {
                    node.SetAttribute(W, "val", pair.Value);
                    changed = true;
                }
            }
            if (values.Count == 0 && variables.FirstChild.IsNone && !variables.HasAttributes && variables.InnerText.Length == 0) {
                variables.Remove();
                changed = true;
            }
            if (changed) document._ownedModel?.MarkChanged();
        }
    }
}
