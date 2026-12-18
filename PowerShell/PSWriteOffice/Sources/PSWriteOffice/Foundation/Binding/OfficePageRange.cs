using System.Management.Automation;
namespace PSWriteOffice.Foundation;

/// <summary>Caller-ordered one-based pages using the native page-selection grammar.</summary>
public sealed class OfficePageRange {
    private OfficePageRange(OfficePageSelector selection) { Selection = selection; }
    /// <summary>Gets the immutable native selection, including caller order and repeated pages.</summary>
    public OfficePageSelector Selection { get; }

    /// <summary>Binds native selections, range strings, integers or arrays without a second range parser.</summary>
    public static OfficePageRange From(object value) {
        value = OfficeArgumentValue.Unwrap(value) ?? throw OfficeArgumentValue.Invalid("A page selection is required.");
        if (value is OfficePageRange pages) return pages;
        if (value is OfficePageSelector selection) return new(selection);
        if (value is string ranges) return new(ParsePages(ranges));
        if (value is Array items) {
            var combined = new List<string>();
            foreach (object item in items) combined.Add(From(item).Selection.Expression);
            if (combined.Count == 0) throw OfficeArgumentValue.Invalid("A page selection is required.");
            return new(ParsePages(string.Join(",", combined)));
        }
        if (value is byte or sbyte or short or ushort or int or uint or long or ulong) {
            try { return new(OfficePageSelector.From(checked(Convert.ToInt32(value, System.Globalization.CultureInfo.InvariantCulture)))); }
            catch (OverflowException) { throw OfficeArgumentValue.Invalid("Page positions must fit an Int32."); }
        }
        throw OfficeArgumentValue.Invalid("Expected one-based page numbers, a range such as 1-3,5 or a native page selection.");
    }

    // Pages are numbered, so a selector term that names a part (such as a worksheet) is not a page.
    private static OfficePageSelector ParsePages(string expression) {
        OfficePageSelector selector = OfficePageSelector.Parse(expression);
        try {
            selector.Resolve(1, 1);
        } catch (ArgumentOutOfRangeException) {
        } catch (InvalidOperationException) {
        } catch (ArgumentException) {
            throw OfficeArgumentValue.Invalid("Page numbers must be one-based numbers or ranges such as 1-3,5; '" + expression + "' names a part instead.");
        }
        return selector;
    }

    /// <inheritdoc />
    public override string ToString() => Selection.ToString();
}

/// <summary>Binds the shared page selection on page-selecting commands.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field)]
public sealed class OfficePageRangeTransformationAttribute : ArgumentTransformationAttribute {
    /// <summary>Binds each array item as its own selection, for parameters typed as OfficePageRange[].</summary>
    public bool Each { get; set; }

    /// <inheritdoc />
    public override object Transform(EngineIntrinsics engineIntrinsics, object inputData) {
        if (!Each) return OfficePageRange.From(inputData);
        object? value = OfficeArgumentValue.Unwrap(inputData);
        return value is Array items
            ? items.Cast<object>().Select(OfficePageRange.From).ToArray()
            : new[] { OfficePageRange.From(inputData) };
    }
}
