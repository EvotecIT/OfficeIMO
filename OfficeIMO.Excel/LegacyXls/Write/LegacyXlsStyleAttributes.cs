using OfficeIMO.OpenXml.Internal;
using System.Xml;

namespace OfficeIMO.Excel.LegacyXls.Write;

/// <summary>Optional XLS export attributes whose malformed values must fail conversion instead of using a missing-value default.</summary>
internal static class LegacyXlsStyleAttributes {
    internal static bool? ReadBooleanAttribute(this OfficeXmlNode node, string name) =>
        node.Attribute(name) is string value ? XmlConvert.ToBoolean(value) : null;

    internal static uint? ReadUInt32Attribute(this OfficeXmlNode node, string name) =>
        node.Attribute(name) is string value ? XmlConvert.ToUInt32(value) : null;

    internal static double? ReadDoubleAttribute(this OfficeXmlNode node, string name) =>
        node.Attribute(name) is string value ? XmlConvert.ToDouble(value) : null;
}
