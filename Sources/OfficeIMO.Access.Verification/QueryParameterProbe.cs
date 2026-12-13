namespace OfficeIMO.Access.Verification {
    internal static class QueryParameterProbe {
        private static readonly AccessDataType[] Types = {
            AccessDataType.Boolean, AccessDataType.Byte, AccessDataType.Int16, AccessDataType.Int32,
            AccessDataType.Currency, AccessDataType.Single, AccessDataType.Double, AccessDataType.DateTime,
            AccessDataType.ShortText, AccessDataType.Guid
        };

        internal static void Run(string directory, bool verify) {
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                string path = Path.Combine(directory, format == AccessFileFormat.Mdb ? "parameters.mdb" : "parameters.accdb");
                using var model = verify ? AccessDocument.Load(path) : AccessDocument.Create(new AccessCreateOptions { Format = format });
                if (!verify) {
                    var items = model.Tables.Add("Items").Columns;
                    var other = model.Tables.Add("Other").Columns;
                    foreach (var type in Types) {
                        items.Add("Key" + type, type);
                        items.Add("Value" + type, type);
                        other.Add("Other" + type, type);
                        other.Add("Target" + type, type);
                    }
                }
                var parameter = verify ? "MatchKey" : "Pick";
                var fields = model.Tables["Items"].Columns;
                foreach (var type in Types) {
                    var key = fields["Key" + type];
                    var other = model.Tables["Other"].Columns["Other" + type];
                    Check("Find" + type, new AccessSelect(key).WhereEqual(key, parameter), type);
                    Check("Join" + type, AccessJoin.Left(key, other, key).WhereEqual(other, parameter), type);
                    Check("Remove" + type, AccessAction.DeleteWhereEqual(key, parameter), type);
                    foreach (var value in Types)
                        Check("Set" + type + value, AccessAction.UpdateWhereEqual(key, parameter, fields["Value" + value], "AssignValue"), type, value);
                }
                if (verify) {
                    model.Save(Path.Combine(directory, "edited-" + Path.GetFileName(path)));
                    var remove = model.Queries["RemoveShortText"];
                    remove.Replace(AccessAction.DeleteWhereEqual(fields["KeyGuid"], "MatchKey"));
                    if (remove.NativeRecords.Any(r => r.Extra != null) || remove.NativeRecords.Single(r => r.Attribute == 3).Flag != 1)
                        throw new InvalidDataException("A Guid DELETE retained text metadata or lost its wildcard.");
                    var destination = model.Tables["Other"].Columns;
                    foreach (var type in Types) {
                        foreach (var value in Types) {
                            var update = model.Queries["Set" + type + value];
                            update.Replace(AccessAction.UpdateWhereEqual(destination["Other" + value], "LookupKey",
                                destination["Target" + type], "AssignValue"));
                        }
                    }
                    model.Save(Path.Combine(directory, "changed-" + Path.GetFileName(path)));
                } else model.Save(path);

                void Check(string name, AccessQuery definition, params AccessDataType[] expected) {
                    if (!verify) {
                        model.Queries.Add(name, definition);
                        return;
                    }
                    var saved = model.Queries[name];
                    if (!saved.Parameters.Select(p => p.DataType).SequenceEqual(expected))
                        throw new InvalidDataException($"Unexpected parameter types for {name}.");
                    if (definition is AccessSelect or AccessJoin) new AccessDesign("Example").Bind(saved);
                    int? marker = name == "RemoveShortText"
                        ? saved.NativeRecords.Single(r => r.Attribute == 8).Extra : null;
                    saved.Replace(definition);
                    if (name == "RemoveShortText" && (marker is not > 0 ||
                        saved.NativeRecords.Single(r => r.Attribute == 3).Extra != marker ||
                        saved.NativeRecords.Single(r => r.Attribute == 8).Extra != marker ||
                        saved.NativeRecords.Single(r => r.Attribute == 2).Extra != 255))
                        throw new InvalidDataException("A text DELETE lost its DAO predicate or wildcard metadata.");
                }
            }
        }
    }
}
