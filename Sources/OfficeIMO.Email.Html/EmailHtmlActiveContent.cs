using AngleSharp.Dom;

namespace OfficeIMO.Email;

/// <summary>Single owner of the email body projection's active-element and event-handler policy.</summary>
internal static class EmailHtmlActiveContent {
    private const string Selector = "script,iframe,object,embed,form,meta[http-equiv],frame,frameset,applet,portal,fencedframe,animate,set";

    // Content that shows nothing in a message but could act on the page or the message around it.
    private const string RemovedSelector = Selector + ",base,meta,template,noembed,noframes";

    // Addresses a browser or an older engine requests without the element being shown as a link or an image.
    private static readonly string[] RemovedAttributes = { "ping", "formaction", "dynsrc", "lowsrc", "longdesc" };

    private static readonly string[] NoscriptAttributes = { "hidden", "style", "class", "id", "dir", "lang" };

    internal static (int Elements, int Attributes) Inspect(IDocument document) =>
        (document.QuerySelectorAll(Selector).Length,
            document.All.Sum(element => element.Attributes.Count(IsEventHandler)));

    internal static void Remove(IDocument document) {
        foreach (IElement element in document.QuerySelectorAll(RemovedSelector).ToArray()) element.Remove();
        foreach (IElement element in document.All) {
            foreach (IAttr attribute in element.Attributes.Where(IsEventHandler).ToArray())
                element.RemoveAttribute(attribute.Name);
            foreach (string name in RemovedAttributes) element.RemoveAttribute(name);
        }
        // Where scripts can run, the inside of a noscript element is text up to the first closing tag, also one in
        // an attribute. The message runs no scripts, so what the element would show stays without it.
        foreach (IElement element in document.QuerySelectorAll("noscript").ToArray()) {
            if (!NoscriptAttributes.Any(element.HasAttribute)) {
                element.Replace(element.ChildNodes.ToArray());
                continue;
            }
            // Its own attributes can hide or style what it holds.
            IElement span = document.CreateElement("span");
            foreach (string name in NoscriptAttributes.Where(element.HasAttribute)) span.SetAttribute(name, element.GetAttribute(name));
            span.Append(element.ChildNodes.ToArray());
            element.Replace(span);
        }
        // Outlook and older engines read the markup in these comments, which no address or script check reaches.
        foreach (IComment comment in document.Descendants<IComment>().Where(IsConditionalMarkup).ToArray()) comment.Remove();
    }

    /// <summary>Elements that change how the markup around and inside them is parsed.</summary>
    private const string ReparsedSelector = "svg,math,select";

    internal static bool CanReparseDifferently(IDocument document) => document.QuerySelector(ReparsedSelector) != null;

    internal static void RemoveReparsedContent(IDocument document) {
        foreach (IElement element in document.QuerySelectorAll(ReparsedSelector).ToArray()) element.Remove();
    }

    private static bool IsConditionalMarkup(IComment comment) {
        string text = comment.Data.Trim();
        return text.StartsWith("[if", StringComparison.OrdinalIgnoreCase) && text.EndsWith("<![endif]", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsEventHandler(IAttr attribute) => attribute.Name.StartsWith("on", StringComparison.OrdinalIgnoreCase);
}
