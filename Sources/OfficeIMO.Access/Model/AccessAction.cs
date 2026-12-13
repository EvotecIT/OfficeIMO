namespace OfficeIMO.Access {
    /// <summary>A parameterized change to one local table. Only its definition is saved.</summary>
    public sealed class AccessAction : AccessQuery {
        internal readonly AccessColumn Match;
        internal readonly AccessColumn? Target;
        internal readonly AccessQueryParameter Key;
        internal readonly AccessQueryParameter? Value;

        private AccessAction(AccessColumn match, string matchParameter, AccessColumn? target, string? valueParameter) {
            Match = match ?? throw new ArgumentNullException(nameof(match));
            Target = target;
            Key = AccessQueryParameter.ForField(match, matchParameter);
            if (target != null) {
                if (target.Table != Match.Table || target.IsAutoNumber || target == match)
                    throw new ArgumentException("Update a different, writable field on the same table.", nameof(target));
                if (StringComparer.OrdinalIgnoreCase.Equals(matchParameter, valueParameter))
                    throw new ArgumentException("Use distinct parameter names.", nameof(valueParameter));
                Value = AccessQueryParameter.ForField(target, valueParameter!);
            }
        }

        /// <summary>Defines a DELETE restricted by one equality parameter.</summary>
        public static AccessAction DeleteWhereEqual(AccessColumn field, string parameterName) =>
            new AccessAction(field, parameterName, null, null);

        /// <summary>Defines an UPDATE that assigns one parameter to matching rows.</summary>
        public static AccessAction UpdateWhereEqual(AccessColumn field, string parameterName,
            AccessColumn target, string valueParameter) =>
            new AccessAction(field, parameterName, target ?? throw new ArgumentNullException(nameof(target)), valueParameter);

        internal override IEnumerable<AccessQueryParameter> Parameters {
            get {
                yield return Key;
                if (Value != null) yield return Value;
            }
        }

        internal override void Validate(AccessDocument document) {
            Match.Table.EnsureAttached();
            if (Match.Document != document || !document.Tables.Contains(Match.Table))
                throw new ArgumentException("Choose a local table in this document.");
            Key.Validate(Match);
            if (Target != null) Value!.Validate(Target);
        }

        internal override int Flags => Target == null ? 0x20 : 0x30;
        internal override bool References(AccessTable table) => Match.Table == table;
        internal override bool References(AccessColumn field) => field == Match || field == Target;
        internal override bool Shadows(AccessTable table, string name) =>
            References(table) && Parameters.Any(p => StringComparer.OrdinalIgnoreCase.Equals(p.Name, name));
        internal string Condition => $"[{Match.Table.Name}].[{Match.Name}] = [{Key.Name}]";
        internal override string Sql => AccessQueryParameter.Declare(Parameters) +
            (Target == null ? $"DELETE FROM [{Match.Table.Name}]" :
                $"UPDATE [{Match.Table.Name}] SET [{Target.Name}] = [{Value!.Name}]") + "\nWHERE " + Condition + ";";
    }
}
