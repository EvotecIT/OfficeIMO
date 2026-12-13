namespace OfficeIMO.Project;

internal static partial class ProjectXmlFields {
    internal static readonly ProjectXmlField<ProjectLookupTable>[] LookupTable = {
        new ProjectXmlField<ProjectLookupTable>("Guid", (m, d) => ProjectXmlValue.Identifier(m.Guid), (m, v, d, e) => m.Guid = ProjectXmlValue.ReadGuid(v, d, e)),
        new ProjectXmlField<ProjectLookupTable>("FieldID", (m, d) => ProjectXmlValue.Text(m.FieldId), (m, v, d, e) => m.FieldId = v),
        new ProjectXmlField<ProjectLookupTable>("FieldName", (m, d) => ProjectXmlValue.Text(m.FieldName), (m, v, d, e) => m.FieldName = v),
        new ProjectXmlField<ProjectLookupTable>("Alias", (m, d) => ProjectXmlValue.Text(m.Alias), (m, v, d, e) => m.Alias = v),
        new ProjectXmlField<ProjectLookupTable>("LeafOnly", (m, d) => ProjectXmlValue.Boolean(m.LeafOnly), (m, v, d, e) => m.LeafOnly = ProjectXmlValue.ParseBool(v)),
        new ProjectXmlField<ProjectLookupTable>("AllLevelsRequired", (m, d) => ProjectXmlValue.Boolean(m.AllLevelsRequired), (m, v, d, e) => m.AllLevelsRequired = ProjectXmlValue.ParseBool(v)),
        new ProjectXmlField<ProjectLookupTable>("OnlyTableValuesAllowed", (m, d) => ProjectXmlValue.Boolean(m.OnlyTableValuesAllowed), (m, v, d, e) => m.OnlyTableValuesAllowed = ProjectXmlValue.ParseBool(v)),
    };
    internal static readonly ProjectXmlField<ProjectLookupMask>[] LookupMask = {
        new ProjectXmlField<ProjectLookupMask>("Level", (m, d) => ProjectXmlValue.Integer(m.Level), (m, v, d, e) => m.Level = ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupMask>("Type", (m, d) => ProjectXmlValue.Integer((int?)m.Type), (m, v, d, e) => m.Type = (ProjectLookupMaskType)ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupMask>("Length", (m, d) => ProjectXmlValue.Integer(m.Length), (m, v, d, e) => m.Length = ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupMask>("Separator", (m, d) => ProjectXmlValue.Text(m.Separator), (m, v, d, e) => m.Separator = v),
    };
    internal static readonly ProjectXmlField<ProjectLookupValue>[] LookupTableValue = {
        new ProjectXmlField<ProjectLookupValue>("ValueID", (m, d) => ProjectXmlValue.Integer(m.Id), (m, v, d, e) => m.Id = ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupValue>("FieldGUID", (m, d) => ProjectXmlValue.Identifier(m.Guid), (m, v, d, e) => m.Guid = ProjectXmlValue.ReadGuid(v, d, e)),
        new ProjectXmlField<ProjectLookupValue>("ParentValueID", (m, d) => ProjectXmlValue.Integer(m.ParentId), (m, v, d, e) => m.ParentId = ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupValue>("Type", (m, d) => ProjectXmlValue.Integer((int?)m.Type), (m, v, d, e) => m.Type = (ProjectLookupValueType)ProjectXmlValue.ParseInt(v)),
        new ProjectXmlField<ProjectLookupValue>("Value", (m, d) => ProjectXmlValue.Text(m.Value), (m, v, d, e) => m.Value = v),
        new ProjectXmlField<ProjectLookupValue>("Description", (m, d) => ProjectXmlValue.Text(m.Description), (m, v, d, e) => m.Description = v),
    };
}
