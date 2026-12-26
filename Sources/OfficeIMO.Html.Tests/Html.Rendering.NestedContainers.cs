using System.Reflection;
using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;
using OfficeIMO.Html;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class HtmlRenderingTests {
    // Each of these reaches the default operation limit when every level measures its content twice.
    [Theory]
    [InlineData("<div style='display:flex;padding:1px'>", "</div>")]
    [InlineData("<div style='display:flex;flex-wrap:wrap;padding:1px'>", "</div>")]
    [InlineData("<div style='display:inline-flex;padding:1px'>", "</div>")]
    [InlineData("<div style='display:flex;flex-direction:column;height:400px;padding:1px'>", "</div>")]
    [InlineData("<div style='display:grid;grid-template-columns:auto 1fr;padding:1px'>", "</div>")]
    [InlineData("<div style='display:flex;padding:1px'><table cellspacing='0' cellpadding='0' style='border-spacing:0'><tr><td style='padding:0'>", "</td></tr></table></div>")]
    public void DeeplyNestedContainers_LayOutWithinTheDefaultOperationLimit(string open, string close) {
        const int depth = 25;
        string html = "<style>body{margin:0;font:10px/10px Arial}</style>"
            + string.Concat(Enumerable.Repeat(open, depth)) + "<span>inner</span>"
            + string.Concat(Enumerable.Repeat(close, depth)) + "<p style='margin:0'>after</p>";

        HtmlRenderDocument rendered = RenderFlex(html, 400D);

        HtmlRenderText inner = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "inner");
        HtmlRenderText after = Assert.Single(rendered.Pages[0].Visuals.OfType<HtmlRenderText>(), text => text.Text == "after");
        Assert.Equal(depth, inner.X, 3);
        Assert.Equal(depth, inner.LayoutY, 3);
        Assert.True(after.LayoutY >= inner.LayoutY + 10D + depth);
    }

    // Without reuse the work doubles at every level, so the same limit holds inside columns only when sizes are kept.
    [Theory]
    [InlineData("")]
    [InlineData("<h2 style='column-span:all;margin:0'>Heading</h2>")]
    public void DeeplyNestedFlexboxesInColumns_LayOutWithinTheDefaultOperationLimit(string spanner) {
        const int depth = 25;
        string html = "<style>body{margin:0;font:10px/10px Arial}</style><div style='columns:2;column-gap:0'>" + spanner
            + string.Concat(Enumerable.Repeat("<div style='display:flex;padding:1px'>", depth)) + "<span>inner</span>"
            + string.Concat(Enumerable.Repeat("</div>", depth)) + "</div>";

        HtmlRenderDocument rendered = RenderFlex(html, 400D);

        HtmlRenderText inner = Assert.Single(EnumerateRenderVisuals(rendered.Pages[0].Scene).OfType<HtmlRenderText>(), text => text.Text == "inner");
        Assert.Equal(depth, inner.X, 3);
    }

    /// <summary>Nested measurements are reused between equal styles, so no computed value may be left out of the comparison.</summary>
    [Fact]
    public void BoxStyleComparison_NoticesEveryComputedValue() {
        const BindingFlags members = BindingFlags.Instance | BindingFlags.NonPublic | BindingFlags.Public;
        var original = new HtmlRenderBoxStyle();
        Assert.True(original.HasSameValues(original.Clone()));

        var missed = new List<string>();
        foreach (FieldInfo field in typeof(HtmlRenderBoxStyle).GetFields(members)
                     // Origin records the declarations behind the values.
                     .Where(field => !field.Name.StartsWith("_", StringComparison.Ordinal) && field.Name != nameof(HtmlRenderBoxStyle.Origin))) {
            HtmlRenderBoxStyle changed = original.Clone();
            field.SetValue(changed, Different(field.FieldType, field.GetValue(changed)));
            if (original.HasSameValues(changed)) missed.Add(field.Name);
        }
        foreach (PropertyInfo property in typeof(HtmlRenderBoxStyle).GetProperties(members).Where(property => property.CanWrite)) {
            HtmlRenderBoxStyle changed = original.Clone();
            property.SetValue(changed, Different(property.PropertyType, property.GetValue(changed)));
            if (original.HasSameValues(changed)) missed.Add(property.Name);
        }
        Assert.Empty(missed);

        static object Different(Type type, object? value) {
            Type? underlying = Nullable.GetUnderlyingType(type);
            if (underlying != null && value == null) return Uninitialized(underlying);
            type = underlying ?? type;
            if (type == typeof(string)) return value + "changed";
            if (type == typeof(bool)) return !(bool)value!;
            if (type == typeof(int)) return (int)value! + 1;
            if (type == typeof(double)) return double.IsNaN((double)value!) ? 1D : (double)value! + 1D;
            if (type.IsEnum) return Enum.GetValues(type).Cast<object>().First(candidate => !candidate.Equals(value));
            if (type == typeof(OfficeColor)) return OfficeColor.FromRgb(1, 2, 3);
            if (type == typeof(HtmlRenderBorderEdges)) return HtmlRenderBorderEdges.Uniform(3D, "solid", OfficeColor.Black);
            if (type == typeof(OfficeFontInfo)) return new OfficeFontInfo("Changed", 7D);
            if (type == typeof(OfficeFontFaceDescriptor)) return OfficeFontFaceDescriptor.FromStyle(OfficeFontStyle.Bold);
            if (type.IsArray) return Array.CreateInstance(type.GetElementType()!, 1);
            if (type.IsGenericType) return Array.CreateInstance(type.GetGenericArguments()[0], 1);
            return Uninitialized(type);
        }

        static object Uninitialized(Type type) =>
#if NETFRAMEWORK
            System.Runtime.Serialization.FormatterServices.GetUninitializedObject(type);
#else
            RuntimeHelpers.GetUninitializedObject(type);
#endif
    }
}
