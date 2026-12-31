namespace OfficeIMO.Excel.Xlsb.Package {
    internal sealed class XlsbPackageRelationship {
        internal XlsbPackageRelationship(string id, string type, string target, bool isExternal) {
            Id = id;
            Type = type;
            Target = target;
            IsExternal = isExternal;
        }

        internal string Id { get; }

        internal string Type { get; }

        internal string Target { get; }

        internal bool IsExternal { get; }

        /// <summary>Whether the target is a part of the package. A shape can link to a place in the workbook, such as <c>#Sheet1!A1</c>.</summary>
        internal bool IsPart => !IsExternal && !IsPlace(Target);

        internal static bool IsPlace(string target) => target.StartsWith("#", StringComparison.Ordinal);
    }
}
