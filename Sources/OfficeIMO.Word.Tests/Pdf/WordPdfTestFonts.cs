using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;

namespace OfficeIMO.Tests;

/// <summary>
/// Generated fonts with the line height, letter widths and underline of the fonts Word used for the expected positions, so that
/// tests that compare with Word's own PDF do not need those fonts to be installed.
/// </summary>
internal static class WordPdfTestFonts {
    /// <summary>Options that find these fonts and none of the computer.</summary>
    internal static PdfCreateOptions CreateOptions() {
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", Create(1854, 434, 67, -217, 150, Arial)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Times New Roman", Create(1825, 443, 87, -223, 100, Times),
            Create(1825, 443, 87, -223, 195, TimesBold), Create(1825, 443, 87, -223, 100, TimesItalic)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Segoe UI", Create(2210, 514, 0, -178, 119, Segoe), Create(2210, 514, 0, -178, 119, SegoeBold)));
        return options;
    }

    private static byte[] Create(short ascent, short descent, short lineGap, short underlinePosition, short underlineThickness, ushort[] widths) =>
        ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(2048, ascent, (short)-descent, (ushort)ascent, (ushort)descent,
            widths.Select((width, index) => (Character: ' ' + index, Width: width)).ToDictionary(item => item.Character, item => item.Width),
            lineGap, (underlinePosition, underlineThickness));

    // The widths of the characters from space to tilde, in 2048ths of the font size.
    private static readonly ushort[] Arial = {
        569, 569, 727, 1139, 1139, 1821, 1366, 391, 682, 682, 797, 1196, 569, 682, 569, 569, 1139, 1139, 1139,
        1139, 1139, 1139, 1139, 1139, 1139, 1139, 569, 569, 1196, 1196, 1196, 1139, 2079, 1366, 1366, 1479, 1479, 1366,
        1251, 1593, 1479, 569, 1024, 1366, 1139, 1706, 1479, 1593, 1366, 1593, 1479, 1366, 1251, 1479, 1366, 1933, 1366,
        1366, 1251, 569, 569, 569, 961, 1139, 682, 1139, 1139, 1024, 1139, 1139, 569, 1139, 1139, 455, 455, 1024,
        455, 1706, 1139, 1139, 1139, 1139, 682, 1024, 569, 1139, 1024, 1479, 1024, 1024, 1024, 684, 532, 684, 1196
    };

    private static readonly ushort[] Times = {
        512, 682, 836, 1024, 1024, 1706, 1593, 369, 682, 682, 1024, 1155, 512, 682, 512, 569, 1024, 1024, 1024,
        1024, 1024, 1024, 1024, 1024, 1024, 1024, 569, 569, 1155, 1155, 1155, 909, 1886, 1479, 1366, 1366, 1479, 1251,
        1139, 1479, 1479, 682, 797, 1479, 1251, 1821, 1479, 1479, 1139, 1479, 1366, 1139, 1251, 1479, 1479, 1933, 1479,
        1479, 1251, 682, 569, 682, 961, 1024, 682, 909, 1024, 909, 1024, 909, 682, 1024, 1024, 569, 569, 1024,
        569, 1593, 1024, 1024, 1024, 1024, 682, 797, 569, 1024, 1024, 1479, 1024, 1024, 909, 983, 410, 983, 1108
    };

    private static readonly ushort[] TimesBold = {
        512, 682, 1137, 1024, 1024, 2048, 1706, 569, 682, 682, 1024, 1167, 512, 682, 512, 569, 1024, 1024, 1024,
        1024, 1024, 1024, 1024, 1024, 1024, 1024, 682, 682, 1167, 1167, 1167, 1024, 1905, 1479, 1366, 1479, 1479, 1366,
        1251, 1593, 1593, 797, 1024, 1593, 1366, 1933, 1479, 1593, 1251, 1593, 1479, 1139, 1366, 1479, 1479, 2048, 1479,
        1479, 1366, 682, 569, 682, 1190, 1024, 682, 1024, 1139, 909, 1139, 909, 682, 1024, 1139, 569, 682, 1139,
        569, 1706, 1139, 1024, 1139, 1139, 909, 797, 682, 1139, 1024, 1479, 1024, 1024, 909, 807, 451, 807, 1065
    };

    private static readonly ushort[] TimesItalic = {
        512, 682, 860, 1024, 1024, 1706, 1593, 438, 682, 682, 1024, 1382, 512, 682, 512, 569, 1024, 1024, 1024,
        1024, 1024, 1024, 1024, 1024, 1024, 1024, 682, 682, 1382, 1382, 1382, 1024, 1884, 1251, 1251, 1366, 1479, 1251,
        1251, 1479, 1479, 682, 909, 1366, 1139, 1706, 1366, 1479, 1251, 1479, 1251, 1024, 1139, 1479, 1251, 1706, 1251,
        1139, 1139, 797, 569, 797, 864, 1024, 682, 1024, 1024, 909, 1024, 909, 569, 1024, 1024, 569, 569, 909,
        569, 1479, 1024, 1024, 1024, 1024, 797, 797, 569, 1024, 909, 1366, 909, 909, 797, 819, 563, 819, 1108
    };

    private static readonly ushort[] Segoe = {
        561, 582, 803, 1210, 1104, 1676, 1639, 471, 618, 618, 854, 1401, 444, 819, 444, 798, 1104, 1104, 1104,
        1104, 1104, 1104, 1104, 1104, 1104, 1104, 444, 444, 1401, 1401, 1401, 918, 1956, 1321, 1174, 1268, 1436, 1036,
        1000, 1405, 1454, 545, 731, 1188, 964, 1839, 1532, 1544, 1147, 1544, 1225, 1088, 1073, 1407, 1272, 1913, 1208,
        1132, 1168, 618, 776, 618, 1401, 850, 549, 1042, 1204, 946, 1206, 1071, 641, 1206, 1159, 496, 496, 1018,
        496, 1764, 1159, 1200, 1204, 1206, 712, 869, 694, 1159, 981, 1480, 940, 991, 926, 618, 490, 618, 1401
    };

    private static readonly ushort[] SegoeBold = {
        565, 670, 1010, 1213, 1178, 1776, 1740, 600, 756, 756, 932, 1448, 555, 828, 555, 908, 1178, 1178, 1178,
        1178, 1178, 1178, 1178, 1178, 1178, 1178, 555, 555, 1448, 1448, 1448, 897, 1954, 1440, 1313, 1278, 1510, 1090,
        1065, 1456, 1569, 649, 912, 1329, 1047, 1960, 1618, 1553, 1258, 1553, 1337, 1148, 1200, 1481, 1366, 2058, 1342,
        1243, 1243, 756, 893, 756, 1448, 850, 643, 1102, 1270, 983, 1268, 1108, 785, 1268, 1233, 582, 582, 1145,
        582, 1876, 1239, 1252, 1270, 1268, 815, 901, 797, 1239, 1110, 1633, 1131, 1102, 981, 756, 668, 756, 1448
    };
}
