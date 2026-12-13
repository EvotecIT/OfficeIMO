namespace OfficeIMO.Access.Verification {
    internal static class JoinKeyProbe {
        private static readonly AccessDataType[] Types = {
            AccessDataType.Byte, AccessDataType.Int16, AccessDataType.Int32, AccessDataType.Single,
            AccessDataType.Double, AccessDataType.Currency, AccessDataType.DateTime, AccessDataType.Boolean,
            AccessDataType.Guid, AccessDataType.ShortText
        };

        internal static void Run(string directory, bool verify) {
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                string path = Path.Combine(directory, format == AccessFileFormat.Mdb ? "keys.mdb" : "keys.accdb");
                if (verify) {
                    using var saved = AccessDocument.Load(path);
                    foreach (var type in Types) {
                        foreach (var kind in new[] { "Inner", "Left", "Right" }) {
                            var query = saved.Queries[kind + type];
                            string expected = $"[Parents] {kind.ToUpperInvariant()} JOIN [Children] ON [Parents].[A{type}] = [Children].[B{type}]";
                            if (!query.Sql.Contains(expected, StringComparison.Ordinal))
                                throw new InvalidDataException(query.Sql);
                            new AccessDesign("Example").Bind(query);
                        }
                    }
                    var composite = saved.Queries["Combined"];
                    var conditions = composite.NativeRecords.Where(r => r.Attribute == 7).Select(r => r.Expression);
                    var pairs = Types.Select(type => $"[Parents].[A{type}] = [Children].[B{type}]");
                    if (!conditions.SequenceEqual(pairs.Reverse()) || !composite.Sql.Contains("LEFT JOIN", StringComparison.Ordinal))
                        throw new InvalidDataException(composite.Sql);
                    new AccessDesign("Example").Bind(composite);
                    continue;
                }

                using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var parents = model.Tables.Add("Parents").Columns;
                var children = model.Tables.Add("Children").Columns;
                foreach (var type in Types) {
                    var x = type == AccessDataType.ShortText ? parents.Add("A" + type, type, 32) : parents.Add("A" + type, type);
                    var y = type == AccessDataType.ShortText ? children.Add("B" + type, type, 80) : children.Add("B" + type, type);
                    model.Queries.Add("Inner" + type, AccessJoin.Inner(x, y, x, y));
                    model.Queries.Add("Left" + type, AccessJoin.Left(x, y, x, y));
                    model.Queries.Add("Right" + type, AccessJoin.Right(x, y, x, y));
                }
                var first = parents["AByte"];
                var second = children["BByte"];
                var combined = AccessJoin.Left(first, second, first, second);
                foreach (var type in Types.Skip(1))
                    combined = combined.AndOn(parents["A" + type], children["B" + type]);
                model.Queries.Add("Combined", combined);
                model.Save(path);
            }
        }
    }
}
