namespace OfficeIMO.Access.Verification {
    internal static class QueryProbe {
        internal static bool TryRun(string[] args) {
            if (args.Length == 0) return false;
            switch ((args[0], args.Length)) {
                case ("--edit-dao-totals", 3): EditDaoTotals(args[1], args[2]); return true;
                case ("--edit-navigation", 3): EditNavigation(args[1], args[2]); return true;
                case ("--add-select", 3): AddSelect(args[1], args[2]); return true;
                case ("--add-pass-through", 3): AddPassThrough(args[1], args[2]); return true;
                case ("--revise-pass-through", 3): RevisePassThrough(args[1], args[2]); return true;
                case ("--verify-pass-through", 2): VerifyPassThrough(args[1]); return true;
                case ("--verify-dao-union", 2): VerifyDaoUnion(args[1]); return true;
                case ("--ordered-union", 2): OrderedUnion(args[1], false); return true;
                case ("--replace-ordered-union", 2): OrderedUnion(args[1], true); return true;
                case ("--add-union", 3): AddUnion(args[1], args[2]); return true;
                case ("--revise-union", 3): ReviseUnion(args[1], args[2]); return true;
                case ("--verify-union", 2): VerifyUnion(args[1]); return true;
                case ("--verify-local-queries", 3): VerifyLocalQueries(args[1], args[2]); return true;
                case ("--edit-local-queries", 3): EditLocalQueries(args[1], args[2]); return true;
                case ("--change-query-catalog", 3): ChangeQueryCatalog(args[1], args[2]); return true;
                case ("--replace-resaved-select", 3): ReplaceResavedSelect(args[1], args[2]); return true;
                case ("--check-queries", 2): CheckQueries(args[1]); return true;
                case ("--create-queries", 2): CreateQueries(args[1]); return true;
                default: return false;
            }
        }

        private static void ExpectUnsupported(Action action) {
            try { action(); }
            catch (NotSupportedException) { return; }
            throw new InvalidDataException("A saved query edit with unresolved dependencies unexpectedly succeeded.");
        }

        private static void EditDaoTotals(string inputPath, string outputPath) {
            using var db = AccessDocument.Load(inputPath);
            var query = db.Queries["MonthlyRevenue"];
            if (query.Sql != "SELECT [Orders].[SalesMonth], Sum([Orders].[Amount]) AS [Gross], Count([Orders].[Amount]) AS [Priced]\nFROM [Orders]\nGROUP BY [Orders].[SalesMonth];")
                throw new InvalidDataException("Unexpected DAO grouped projection.");
            var fields = db.Tables["Orders"].Columns;
            query.Replace(AccessTotals.GroupBy(fields["SalesMonth"]).Sum(fields["Amount"], "Revenue").Count(fields["OrderId"], "OrderCount").Count(fields["Amount"], "PricedCount"));
            db.Save(outputPath);
        }

        private static void EditNavigation(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var retained = document.Queries["AddedLookup"];
            int id = document.Catalog[retained.Name].NativeId;
            retained.Rename("RenamedLookup");
            document.Queries.Remove("LookupItem");
            var fields = document.Tables["Customers"].Columns;
            document.Queries.Add("CustomerIds", new AccessSelect(fields["CustomerId"]));
            document.Save(outputPath);
            using var copy = AccessDocument.Load(outputPath);
            if (copy.Queries.Count != 2 || copy.Queries["RenamedLookup"].Sql != retained.Sql ||
                copy.Catalog["RenamedLookup"].NativeId != id || copy.Queries["CustomerIds"].Sql != document.Queries["CustomerIds"].Sql)
                throw new InvalidDataException("Custom navigation edits changed saved definitions or identity.");
        }

        private static void AddSelect(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var fields = document.Tables["Customers"].Columns;
            var added = document.Queries.Add("AddedLookup", new AccessSelect(fields["CustomerId"], fields["Last Name"])
                .WhereEqual(fields["CustomerId"], "CustomerKey").OrderBy(fields["Last Name"]));
            int id = document.Catalog[added.Name].NativeId;
            document.Save(outputPath);
            using var copy = AccessDocument.Load(outputPath);
            if (copy.Queries.Count != 2 || copy.Queries[added.Name].Sql != added.Sql || copy.Catalog[added.Name].NativeId != id ||
                copy.Queries["LookupItem"].Sql != document.Queries["LookupItem"].Sql)
                throw new InvalidDataException("A saved SELECT changed on reopen.");
            using (var grants = copy.SystemTables["MSysACEs"].OpenDataReader()) {
                int count = 0;
                while (grants.Read()) {
                    if ((int)grants.GetValue(0)! != id) continue;
                    if ((int)grants.GetValue(2)! != 1048319 || (bool)grants.GetValue(3)!)
                        throw new InvalidDataException("Unexpected grant on the new desktop query.");
                    count++;
                }
                if (count != 2) throw new InvalidDataException("Missing desktop query grants.");
            }
            foreach (string table in new[] { "MSysNavPaneObjectIDs", "MSysNavPaneGroupToObjects" }) {
                using var rows = copy.SystemTables[table].OpenDataReader();
                int seen = 0;
                while (rows.Read()) {
                    if ((int)rows.GetValue(table == "MSysNavPaneGroupToObjects" ? 1 : 0)! != id) continue;
                    if (table == "MSysNavPaneObjectIDs" ? (string?)rows.GetValue(1) != added.Name : (int)rows.GetValue(2)! != 3)
                        throw new InvalidDataException("Invalid query navigation entry.");
                    seen++;
                }
                if (seen != 1) throw new InvalidDataException($"Missing or duplicate entry in {table}.");
            }
        }

        private static void AddPassThrough(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            document.Queries.Add("RemoteQuery", new AccessPassThrough("SELECT 1 AS Example"));
            document.Save(outputPath);
        }

        private static void RevisePassThrough(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            ExpectUnsupported(() => document.Queries.Remove("UniqueIds"));
            var query = document.Queries["RemoteQuery"];
            query.Replace(new AccessPassThrough("SELECT 2 AS Example"));
            query.Rename("RevisedRemote");
            document.Save(outputPath);
        }

        private static void VerifyPassThrough(string inputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["RevisedRemote"];
            if (query.Sql != "SELECT 2 AS Example" || document.Dependencies.Any(d => d.SourceObjectId == query.Id))
                throw new InvalidDataException("Pass-through SQL or dependencies changed on design save.");
            document.Queries.Remove(query.Name);
            document.Queries["UniqueIds"].Rename("RenamedUnion");
        }

        private static void VerifyDaoUnion(string directory) {
            foreach (string extension in new[] { "mdb", "accdb" }) {
                foreach (string kind in new[] { "native", "application" }) {
                    using var database = AccessDocument.Load(Path.Combine(directory, $"{kind}.{extension}"));
                    if (database.Queries.Count != 33 || database.Tables.Count != 2 ||
                        !database.Queries["ByPosition"].Sql.EndsWith("ORDER BY 2 DESC, 1;", StringComparison.Ordinal) ||
                        !database.Queries["ByTitle"].Sql.EndsWith("ORDER BY [Item label] DESC, [Code];", StringComparison.Ordinal) ||
                        !database.Queries["AddedByDao"].Sql.EndsWith("ORDER BY [Item label], [Code] DESC;", StringComparison.Ordinal))
                        throw new InvalidDataException($"Missing or changed definitions in {kind}.{extension} after DAO save.");
                    if (kind == "native") {
                        var items = database.Tables["Items"].Columns;
                        var archive = database.Tables["Archive"].Columns;
                        var select = new AccessSelect(items["Item label"], items["Code"]);
                        var union = new AccessUnion(select, new AccessSelect(archive["Title"], archive["RefId"]));
                        database.Queries["AddedByDao"].Replace(union.OrderBy(items["Code"], true).ThenBy(items["Item label"]));
                        SetScalarOrdering(database, replace: true);
                        database.Queries.Add("Listing", select.OrderBy(items["Code"]).ThenBy(items["Item label"], true));
                        database.Save(Path.Combine(directory, $"edited.{extension}"));
                    }
                }
            }
        }

        private static void SetScalarOrdering(AccessDocument document, bool replace) {
            var fields = document.Tables["Items"].Columns;
            var archive = document.Tables["Archive"].Columns;
            if (!replace) {
                fields.Add("OffsetValue", AccessDataType.Int32);
                fields.Add("Recorded", AccessDataType.DateTime);
                fields.Add("Price", AccessDataType.Currency);
                fields.Add("Sold", AccessDataType.Boolean);
                fields.Add("Token", AccessDataType.Guid);
                fields.Add("LevelId", AccessDataType.Byte);
                fields.Add("Weight", AccessDataType.Int16);
                fields.Add("Rate", AccessDataType.Single);
                fields.Add("Distance", AccessDataType.Double);
                fields.AddDecimal("Quantity", 12, 3);
            }
            var named = new AccessSelect(fields["Item label"], fields["Code"])
                .As(fields["Code"], "Output Code", AccessExpression.Parse(replace ? @"=[Code]\3-[OffsetValue]+[Weight]-[LevelId]" : "=[Code]*[OffsetValue] Mod 10+1+[LevelId]-[Weight]"));
            var namedUnion = new AccessUnion(named, new AccessSelect(archive["Title"], archive["RefId"]), all: true)
                .OrderBy(fields["Code"], replace).ThenBy(fields["Item label"]);
            var price = fields["Price"];
            var distance = fields["Distance"];
            var measures = new AccessSelect(price, distance)
                .As(price, "Amount", AccessExpression.Parse(replace ? "=[Price]*[Rate]-[Price]" : "=[Price]+[Code]/2"))
                .As(distance, "Length", AccessExpression.Parse(replace ? "=[Distance]*[Price]-[LevelId]" : "=[Distance]+[Price]*[Rate]"));
            var combined = new AccessUnion(measures, new AccessSelect(price, distance), all: true)
                .OrderBy(price, replace).ThenBy(distance);
            var rate = fields["Rate"];
            var basis = replace ? fields["Code"] : price;
            var scaled = new AccessSelect(rate)
                .As(rate, "Scaled", AccessExpression.Parse(replace ? "=[Rate]+[Distance]" : "=[Rate]*2"));
            var divided = new AccessSelect(basis).As(basis, "Ratio", AccessExpression.Parse(replace ? "=[Code]/2" : "=[Price]/1000"));
            var ratios = new AccessUnion(divided, new AccessSelect(distance), all: true).OrderBy(basis, replace);
            var weight = fields["Weight"];
            var sold = fields["Sold"];
            var functions = new AccessSelect(price, sold)
                .As(price, "Magnitude", AccessExpression.Parse(replace ? "=Abs(Fix([Price]))" : "=Abs([Price]-[Code])"))
                .As(sold, "DirectionValue", AccessExpression.Parse(replace ? "=Int([Sold])" : "=Sgn([Sold])"));
            var signs = new AccessUnion(functions, new AccessSelect(distance, weight), all: true)
                .OrderBy(price, replace).ThenBy(sold);
            var label = fields["Item label"];
            var recorded = fields["Recorded"];
            var parts = new AccessSelect(label, recorded)
                .As(label, "LabelSize", AccessExpression.Parse(replace ? "=Len(Right(Mid(UCase([Item label]),2),4))" : "=Len(Mid(Left(Trim([Item label]),8),2,3))"))
                .As(recorded, "PeriodId", AccessExpression.Parse(replace ? "=Minute([Recorded])" : "=Year([Recorded])"));
            var periods = new AccessUnion(parts, new AccessSelect(fields["Code"], weight), all: true)
                .OrderBy(recorded, replace).ThenBy(label);
            var buckets = new AccessSelect(weight, sold)
                .As(weight, "Bucket", AccessExpression.Parse(replace ? @"=[Weight]+[Rate]\3" : "=[Weight]*[Price] Mod 10"))
                .As(sold, "Adjusted", AccessExpression.Parse(replace ? "=[Sold]+[Price] Mod 4+[Distance]" : @"=[Sold]*[LevelId]+[Distance]/2"));
            var grouped = new AccessUnion(buckets, new AccessSelect(fields["Code"], distance), all: true)
                .OrderBy(weight, replace).ThenBy(sold);
            if (replace) {
                document.Queries["DaoPartsSelect"].Replace(parts.OrderBy(recorded, true));
                document.Queries["DaoPartsUnion"].Replace(periods);
                document.Queries["DaoFunctionSelect"].Replace(functions.OrderBy(price, true));
                document.Queries["DaoFunctionUnion"].Replace(signs);
                document.Queries["DaoBucketSelect"].Replace(buckets.OrderBy(weight, true));
                document.Queries["DaoBucketUnion"].Replace(grouped);
                document.Queries["DaoScaledSelect"].Replace(scaled.OrderBy(rate, true));
                document.Queries["DaoRatioUnion"].Replace(ratios);
                document.Queries["DaoMeasureSelect"].Replace(measures.OrderBy(price, true));
                document.Queries["DaoMeasureUnion"].Replace(combined);
                document.Queries["DaoNamedSelect"].Replace(named.OrderBy(fields["Code"], true));
                document.Queries["DaoNamedUnion"].Replace(namedUnion);
            } else {
                document.Queries.Add("ScaledSelect", scaled.OrderBy(rate));
                document.Queries.Add("RatioUnion", ratios);
                document.Queries.Add("PartsSelect", parts.OrderBy(recorded));
                document.Queries.Add("PartsUnion", periods);
                document.Queries.Add("FunctionSelect", functions.OrderBy(price));
                document.Queries.Add("FunctionUnion", signs);
                document.Queries.Add("BucketSelect", buckets.OrderBy(weight));
                document.Queries.Add("BucketUnion", grouped);
                document.Queries.Add("MeasureSelect", measures.OrderBy(price));
                document.Queries.Add("MeasureUnion", combined);
                document.Queries.Add("NamedSelect", named.OrderBy(fields["Code"]));
                document.Queries.Add("NamedUnion", namedUnion);
            }
            var keys = new[] { "Recorded", "Price", "Sold", "Token", "LevelId", "Weight", "Rate", "Distance", "Quantity" }
                .Select(name => fields[name]).ToArray();
            var projection = new AccessSelect(keys);
            var select = projection.OrderBy(keys[0], descending: replace);
            var union = new AccessUnion(projection, projection, all: true).OrderByOrdinal(1, descending: replace);
            for (int i = 1; i < keys.Length; i++) {
                select = select.ThenBy(keys[i], descending: replace);
                union = union.ThenBy(keys[i], descending: replace);
            }
            if (replace) {
                document.Queries["DaoScalarSelect"].Replace(select);
                document.Queries["DaoScalarUnion"].Replace(union);
            } else {
                document.Queries.Add("ScalarSelect", select);
                document.Queries.Add("ScalarUnion", union);
            }
        }

        private static void OrderedUnion(string directory, bool replace) {
            foreach (string extension in new[] { "mdb", "accdb" }) {
                using var document = replace
                    ? AccessDocument.Load(Path.Combine(directory, "producer." + extension))
                    : AccessDocument.Create(new AccessCreateOptions { Format = extension == "mdb" ? AccessFileFormat.Mdb : AccessFileFormat.Accdb });
                if (!replace) {
                    document.Tables.Add("Items").Columns.Add("Item label", AccessDataType.ShortText, 40);
                    document.Tables["Items"].Columns.Add("Code", AccessDataType.Int32);
                    document.Tables.Add("Archive").Columns.Add("Title", AccessDataType.ShortText, 40);
                    document.Tables["Archive"].Columns.Add("RefId", AccessDataType.Int32);
                }
                var item = document.Tables["Items"].Columns["Item label"];
                var title = document.Tables["Archive"].Columns["Title"];
                var code = document.Tables["Items"].Columns["Code"];
                var union = new AccessUnion(new AccessSelect(item, code),
                    new AccessSelect(title, document.Tables["Archive"].Columns["RefId"]), all: !replace);
                if (replace) {
                    document.Queries["AllRows"].Replace(new AccessUnion(AccessSelect.All(item.Table),
                        AccessSelect.All(title.Table), all: true).OrderByOrdinal(2));
                    document.Queries["AllItems"].Replace(new AccessSelect(item));
                    document.Queries["BracketedItems"].Replace(AccessSelect.All(item.Table).OrderBy(code, true));
                    document.Queries["QualifiedItems"].Replace(AccessSelect.All(title.Table));
                    document.Queries["ByPosition"].Replace(union.OrderBy(item).ThenByOrdinal(2, descending: true));
                    document.Queries["NativeOrder"].Replace(union.Union(new AccessSelect(item, code), all: true).OrderBy(code).ThenBy(item, descending: true));
                    document.Queries["ByTitle"].Replace(union.OrderBy(item));
                } else {
                    SetScalarOrdering(document, replace: false);
                    document.Queries.Add("AllRows", new AccessUnion(AccessSelect.All(item.Table),
                        AccessSelect.All(item.Table), all: true).OrderBy(code));
                    document.Queries.Add("AllItems", AccessSelect.All(item.Table).OrderBy(code));
                    document.Queries.Add("ByPosition", union.OrderByOrdinal(2, descending: true).ThenByOrdinal(1));
                    document.Queries.Add("ByTitle", union.Union(new AccessSelect(item, code)).OrderBy(item, descending: true).ThenBy(code));
                    using var application = document.BuildApplication();
                    application.Save(Path.Combine(directory, "application." + extension));
                }
                document.Save(Path.Combine(directory, (replace ? "replaced." : "native.") + extension));
            }
        }

        private static void AddUnion(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var left = new AccessSelect(document.Tables["Customers"].Columns["CustomerId"]);
            var right = new AccessSelect(document.Tables["Other"].Columns["ItemId"]);
            document.Queries.Add("Combined", new AccessUnion(left, right, all: true));
            document.Save(outputPath);
        }

        private static void ReviseUnion(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["Combined"];
            var left = new AccessSelect(document.Tables["Other"].Columns["ItemId"]);
            var right = new AccessSelect(document.Tables["Customers"].Columns["CustomerId"]);
            query.Replace(new AccessUnion(left, right));
            query.Rename("UniqueIds");
            document.Save(outputPath);
        }

        private static void VerifyUnion(string inputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["UniqueIds"];
            var sources = document.Dependencies.Where(d => d.SourceObjectId == query.Id && d.Kind == "query-table");
            if (!sources.Select(d => d.TargetObjectId).SequenceEqual(new Guid?[] { document.Tables["Other"].Id, document.Tables["Customers"].Id }))
                throw new InvalidDataException("UNION dependencies changed on design save.");
            document.Queries.Remove(query.Name);
            if (document.Queries.Count != 2 || document.Dependencies.Any(d => d.SourceObjectId == query.Id))
                throw new InvalidDataException("Stale UNION dependencies.");
        }

        private static void VerifyLocalQueries(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            if (document.Queries.Count != 5 ||
                !document.Queries["ChangeById"].Sql.Contains("SET [Last Name] = [NewName]", StringComparison.Ordinal) ||
                !document.Queries["RemoveById"].Sql.Contains("DELETE FROM [Customers]", StringComparison.Ordinal) ||
                !document.Queries["ByName"].Sql.Contains("GROUP BY [Last Name]\nPIVOT [CustomerId]", StringComparison.Ordinal))
                throw new InvalidDataException("Local definitions changed on design save.");
            var update = document.Queries["ChangeById"];
            var delete = document.Queries["RemoveById"];
            var fields = document.Tables["Customers"].Columns;
            var id = fields["CustomerId"];
            var name = fields["Last Name"];
            var predicate = update.NativeRecords.Single(r => r.Attribute == 8);
            var retained = update.NativeRecords.Where(r => r.Attribute is not (2 or 6 or 8))
                .Concat(delete.NativeRecords.Where(r => r.Attribute == 3)).ToArray();
            update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", name, "RevisedName"));
            if (predicate.Extra != null && !predicate.NativeBytes.GetBytes().SequenceEqual(
                update.NativeRecords.Single(r => r.Attribute == 8).NativeBytes.GetBytes()))
                throw new InvalidDataException("An assignment-only edit changed the native UPDATE filter.");
            update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", fields["Price"], "NewPrice"));
            var assignment = update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes();
            update.Replace(AccessAction.UpdateWhereEqual(name, "MatchName", fields["Price"], "NewPrice"));
            if (predicate.Extra != null && !assignment.SequenceEqual(update.NativeRecords.Single(r => r.Attribute == 6).NativeBytes.GetBytes()))
                throw new InvalidDataException("A filter-only edit changed the native UPDATE assignment.");
            delete.Replace(AccessAction.DeleteWhereEqual(id, "RemoveId"));
            document.Save(outputPath);
            using var copy = AccessDocument.Load(outputPath);
            var revised = copy.Queries["ChangeById"].NativeRecords.Single(r => r.Attribute == 8);
            if (revised.Extra != predicate.Extra || revised.Expression != "[Customers].[Last Name] = [MatchName]")
                throw new InvalidDataException("Unexpected UPDATE predicate or native argument after replacement.");
            foreach (var record in retained) {
                var query = copy.Queries[record.Attribute == 3 ? "RemoveById" : "ChangeById"];
                if (!query.NativeRecords.Any(r => r.NativeBytes.GetBytes().SequenceEqual(record.NativeBytes.GetBytes())))
                    throw new InvalidDataException("An untouched native action record changed.");
            }
        }

        private static void EditLocalQueries(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var fields = document.Tables["Customers"].Columns;
            var id = fields["CustomerId"];
            var name = fields["Last Name"];
            var update = document.Queries.Add("OldName", AccessAction.UpdateWhereEqual(id, "OldKey", name, "OldValue"));
            var delete = document.Queries.Add("RemoveById", AccessAction.DeleteWhereEqual(id, "OldKey"));
            var pivot = document.Queries.Add("ByName", new AccessCrosstab(name, id, name));
            document.Queries.Add("Discard", AccessAction.DeleteWhereEqual(id, "OldKey"));
            document.Queries.Remove("Discard");
            update.Rename("ChangeById");
            update.Replace(AccessAction.UpdateWhereEqual(id, "MatchId", name, "NewName"));
            delete.Replace(AccessAction.DeleteWhereEqual(id, "MatchId"));
            pivot.Replace(new AccessCrosstab(name, id, id));
            document.Save(outputPath);
        }

        private static void ChangeQueryCatalog(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["MatchCustomer"];
            int kept = document.Catalog[query.Name].NativeId;
            int removed = document.Catalog["AllCustomers"].NativeId;
            query.Rename("LookupItem");
            document.Queries.Remove("AllCustomers");
            document.Save(outputPath);
            using var copy = AccessDocument.Load(outputPath);
            if (copy.Queries.Single().Name != "LookupItem" || copy.Queries["LookupItem"].Sql != query.Sql ||
                copy.Catalog["LookupItem"].NativeId != kept || copy.Catalog.Any(e => e.NativeId == removed))
                throw new InvalidDataException("Unexpected query catalog after rename and removal.");
            foreach (string table in new[] { "MSysNavPaneObjectIDs", "MSysNavPaneGroupToObjects", "MSysACEs", "MSysQueries" }) {
                using var rows = copy.SystemTables[table].OpenDataReader();
                int seen = 0;
                while (rows.Read()) {
                    int id = (int)rows.GetValue(table == "MSysNavPaneGroupToObjects" ? 1 : 0)!;
                    if (id == removed) throw new InvalidDataException($"Orphaned query in {table}.");
                    if (id != kept) continue;
                    if (table == "MSysNavPaneObjectIDs" && (string?)rows.GetValue(1) != "LookupItem")
                        throw new InvalidDataException("The navigation pane lost the renamed query.");
                    seen++;
                }
                if (seen != (table == "MSysACEs" ? 2 : table == "MSysQueries" ? query.NativeRecords.Count : 1))
                    throw new InvalidDataException($"Unexpected retained references in {table}.");
            }
        }

        private static void ReplaceResavedSelect(string inputPath, string outputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["MatchCustomer"];
            if (document.ApplicationStreams.Count == 0 || !query.Sql.Contains("[FilterName] Text(255)", StringComparison.Ordinal))
                throw new InvalidDataException("The input does not contain the Access-resaved query.");
            var field = document.Tables["Other"].Columns["ItemId"];
            query.Replace(new AccessSelect(field).WhereEqual(field, "LookupId"));
            document.Save(outputPath);
            using var reopened = AccessDocument.Load(outputPath);
            if (reopened.Queries[query.Name].Sql != query.Sql ||
                reopened.ApplicationStreams.Count != document.ApplicationStreams.Count ||
                document.ApplicationStreams.Any(stream => !stream.Payload.GetBytes().SequenceEqual(
                    reopened.ApplicationStreams.Single(other => other.Path == stream.Path).Payload.GetBytes())))
                throw new InvalidDataException("Edited query or retained streams differ on reopen.");
        }

        private static void CheckQueries(string inputPath) {
            using var document = AccessDocument.Load(inputPath);
            var query = document.Queries["MatchCustomer"];
            if (!document.Queries["ChangeById"].Sql.Contains("SET [Last Name] = [NewName]", StringComparison.Ordinal) ||
                !document.Queries["RemoveById"].Sql.Contains("DELETE FROM [Customers]", StringComparison.Ordinal) ||
                !document.Queries["ByName"].Sql.Contains("GROUP BY [Last Name]\nPIVOT [CustomerId]", StringComparison.Ordinal) ||
                document.Queries["RemoteQuery"].Sql != "SELECT 1 AS Example" ||
                !document.Queries["Combined"].Sql.Contains("\nUNION ALL\n", StringComparison.Ordinal) ||
                !document.Queries["UniqueIds"].Sql.Contains("\nUNION\n", StringComparison.Ordinal) ||
                !query.Sql.EndsWith("ORDER BY [Customers].[Last Name] DESC;", StringComparison.Ordinal) ||
                !query.Sql.Contains("[FilterName] Text(255)", StringComparison.Ordinal) ||
                !query.Parameters.Select(p => p.NativeType).SequenceEqual(new[] { 4, 10, 8, 5 }) ||
                !document.Queries["AllCustomers"].Sql.EndsWith("ORDER BY [Customers].[CustomerId];", StringComparison.Ordinal))
                throw new InvalidDataException("Access resave changed the saved query.");
        }

        private static void CreateQueries(string directory) {
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                using var document = AccessDocument.Create(new AccessCreateOptions { Format = format });
                var table = document.Tables.Add("Clients");
                var id = table.Columns.Add("CustomerId", AccessDataType.Int32);
                var name = table.Columns.Add("Surname", AccessDataType.ShortText);
                var date = table.Columns.Add("CreatedOn", AccessDataType.DateTime);
                var price = table.Columns.Add("Price", AccessDataType.Currency);
                var select = new AccessSelect(name, id);
                var match = document.Queries.Add("InitialLookup", new AccessSelect(id));
                document.Queries.Add("Obsolete", select);
                document.Queries.Remove("Obsolete");
                match.Rename("MatchCustomer");
                var filtered = select.WhereEqual(id, "FilterId").WhereEqual(name, "FilterName")
                    .WhereEqual(date, "FilterDate").WhereEqual(price, "FilterPrice").OrderBy(name, descending: true);
                document.Queries.Add("AllCustomers", select.OrderBy(id));
                var other = document.Tables.Add("Other").Columns.Add("ItemId", AccessDataType.Int32);
                name.Rename("Last Name");
                table.Rename("Customers");
                var extension = format == AccessFileFormat.Mdb ? "mdb" : "accdb";
                using (var original = new MemoryStream()) {
                    match.Replace(new AccessSelect(other));
                    document.Save(original);
                    using var loaded = AccessDocument.Load(original);
                    var fields = loaded.Tables["Customers"].Columns;
                    loaded.Queries["MatchCustomer"].Replace(new AccessSelect(fields["Last Name"], fields["CustomerId"])
                        .WhereEqual(fields["CustomerId"], "FilterId").WhereEqual(fields["Last Name"], "FilterName")
                        .WhereEqual(fields["CreatedOn"], "FilterDate").WhereEqual(fields["Price"], "FilterPrice")
                        .OrderBy(fields["Last Name"], descending: true));
                    loaded.Save(Path.Combine(directory, "replaced." + extension));
                }
                match.Replace(filtered);
                document.Queries.Add("Combined", new AccessUnion(new AccessSelect(id), new AccessSelect(other), all: true));
                document.Queries.Add("UniqueIds", new AccessUnion(new AccessSelect(id), new AccessSelect(other)));
                document.Queries.Add("RemoveById", AccessAction.DeleteWhereEqual(id, "MatchId"));
                document.Queries.Add("ChangeById", AccessAction.UpdateWhereEqual(id, "MatchId", name, "NewName"));
                document.Queries.Add("ByName", new AccessCrosstab(name, id, id));
                document.Queries.Add("RemoteQuery", new AccessPassThrough("SELECT 1 AS Example"));
                document.Save(Path.Combine(directory, format == AccessFileFormat.Mdb ? "queries.mdb" : "queries.accdb"));
            }
        }
    }
}
