using System.Text;
namespace OfficeIMO.Access {
    internal sealed partial class AccessNativeWriter {
        private static object?[][] PermissionRows(IEnumerable<int> tableIds, IEnumerable<int> relationshipIds, int storage = 0, int complexColumns = 0, ResourceCatalog? resources = null) {
            object?[] Permission(int id, int sid, int rights, bool inherited = false) => new object?[] { id, new byte[] { (byte)sid, (byte)(sid >> 8) }, rights, inherited };
            List<object?[]> rows = new List<object?[]> {
                // Plain built-in IDs observed by decoding two independently produced synthetic databases.
                Permission(2,0x0103,393216),Permission(3,0x0103,393216),Permission(4,0x0103,393216),Permission(5,0x0103,917504),
                Permission(0x0f000001,0x0402,983294,true),Permission(0x0f000001,0x0103,393217),
                Permission(0x0f000003,0x0402,983294,true),Permission(0x0f000003,0x0103,393217),
                Permission(0x0f000002,0x0103,393216),Permission(0x10000000,0x0103,393230),Permission(0x10000000,0x0102,14),
                Permission(4,0x0102,20),Permission(5,0x0102,20),Permission(2,0x0102,20),
                Permission(0x0f000001,0x0102,1048319,true),Permission(0x0f000003,0x0102,1048575,true),
            };
            if (complexColumns != 0 && (storage == 0 || resources != null)) {
                rows.Add(Permission(complexColumns, 0x0103, 393216));
                rows.Add(Permission(complexColumns, 0x0102, 20));
            }
            if (resources != null) {
                rows.Add(Permission(resources.Type, 0x0103, 393216));
                rows.Add(Permission(resources.Type, 0x0102, 20));
                foreach (int sid in new[] { 0x0103, 0x0102 }) {
                    rows.Add(Permission(resources.Parent, sid, 1048319));
                    rows.Add(Permission(resources.Flat, sid, 1048319, true));
                }
            }
            if (storage != 0) {
                rows.Add(Permission(storage, 0x0103, 1048575));
                rows.Add(Permission(storage, 0x0102, 1048575));
                for (int i = 0; i < ApplicationGroups.Length; i++) {
                    int id = int.MinValue + 2 + i;
                    foreach (int sid in new[] { 0x0102, 0x0103, 0x0402 }) rows.Add(Permission(id, sid, 1048575, true));
                }
            }
            foreach (int id in tableIds) { rows.Add(Permission(id,0x0103,983294)); rows.Add(Permission(id,0x0102,1048319)); }
            foreach (int id in relationshipIds) { rows.Add(Permission(id,0x0103,983294)); rows.Add(Permission(id,0x0102,1048575)); }
            return rows.ToArray();
        }
        private void CreateSystemTables(AccessDocument document, List<Table> users, object?[][] relationships, AccessApplicationOptions? application) {
            Column[] catalogColumns = new[] {
                    new Column("Id", 4, 4), new Column("ParentId", 4, 4), new Column("Name", 10, 510, true),
                    new Column("Type", 3, 2), new Column("DateCreate", 8, 8), new Column("DateUpdate", 8, 8),
                    new Column("Owner", 9, 255, true) { IsSystemSid = true }, new Column("Flags", 4, 4),
                    new Column("Database", 12, 0, true), new Column("Connect", 12, 0, true), new Column("ForeignName", 10, 510, true),
                    new Column("RmtInfoShort", 9, 255, true), new Column("RmtInfoLong", 11, 0, true), new Column("Lv", 11, 0, true),
                    new Column("LvProp", 11, 0, true), new Column("LvModule", 11, 0, true), new Column("LvExtra", 11, 0, true)
                };
                object?[] CatalogRow(int id, int parent, string name, short type) =>
                    new object?[] { id, parent, name, type, document.CreatedAt.ToOADate(), document.CreatedAt.ToOADate(), new byte[] { 3, 1 }, 0, null, null, null, null, null, null, null, null, null };
            List<object?[]> catalogRows = new List<object?[]> {
                CatalogRow(0x0f000001,0x0f000000,"Tables",3), CatalogRow(0x0f000002,0x0f000000,"Databases",3),
                CatalogRow(0x0f000003,0x0f000000,"Relationships",3), CatalogRow(0x10000000,0x0f000002,"MSysDb",2),
                CatalogRow(2,0x0f000001,"MSysObjects",1), CatalogRow(3,0x0f000001,"MSysACEs",1),
                CatalogRow(4,0x0f000001,"MSysQueries",1), CatalogRow(5,0x0f000001,"MSysRelationships",1)
            };
            foreach (var row in catalogRows) row[7] = int.MinValue;
            ResourceCatalog? resources = null;
            int complexColumns = 0;
            if (document.Format == AccessFileFormat.Accdb) {
                complexColumns = Allocate();
                var metadata = CatalogRow(complexColumns, 0x0f000001, "MSysComplexColumns", 1);
                metadata[6] = null;
                metadata[7] = int.MinValue;
                catalogRows.Add(metadata);
                if (application?.IncludeSharedResources == true) {
                    resources = CreateResourceCatalog(document.CreatedAt);
                    foreach (var entry in resources.Entries()) {
                        var row = CatalogRow(entry.Id, 0x0f000001, entry.Name, 1);
                        if (entry.Id == resources.Type) row[6] = null;
                        row[7] = entry.Flags;
                        catalogRows.Add(row);
                    }
                }
                CreateComplexColumns(complexColumns, resources);
            }
            var properties = document.Properties.ToDictionary(x => x.Key, x => x.Value);
            if (application != null) properties.Add("AccessVersion", "09.50");
            catalogRows[3][14] = Properties(properties);
            foreach (Table table in users) {
                object?[] row = CatalogRow(table.DefinitionPage,0x0f000001,table.Name,1);
                row[14] = ColumnProperties(table); catalogRows.Add(row);
            }
            int storage = 0, firstRelationship = int.MinValue;
            if (application != null) {
                storage = Allocate();
                var carrier = CatalogRow(storage, 0x0f000001, "MSysAccessStorage", 1);
                carrier[7] = 10;
                catalogRows.Add(carrier);
                catalogRows.Add(CatalogRow(firstRelationship++, 0x0f000002, "SummaryInfo", -32757));
                catalogRows.Add(CatalogRow(firstRelationship++, 0x0f000002, "UserDefined", -32757));
                foreach (string group in ApplicationGroups) catalogRows.Add(CatalogRow(firstRelationship++, 0x0f000000, group, 3));
                CreateApplicationStorage(storage, document.CreatedAt);
            }
            for(int i=0;i<relationships.Length;i++) catalogRows.Add(CatalogRow(firstRelationship+i,0x0f000003,(string)relationships[i][0]!,8));
            int firstQuery = firstRelationship + relationships.Length;
            var queryRows = new List<object?[]>();
            for (int i = 0; i < document.Queries.Count; i++) {
                var query = document.Queries[i];
                ValidateName(query.Name);
                if (document.Tables.Any(t => StringComparer.OrdinalIgnoreCase.Equals(t.Name, query.Name)))
                    throw new NotSupportedException("A table and query cannot share a name.");
                var model = query.Model!;
                model.Validate(document);
                var row = CatalogRow(firstQuery + i, 0x0f000001, query.Name, 5);
                row[7] = model.Flags;
                catalogRows.Add(row);
                queryRows.AddRange(QueryRows(firstQuery + i, model));
            }
            AddSystem(new Table(2,"MSysObjects",catalogColumns,catalogRows.ToArray()),new[] { new Index("ParentIdName",new[]{1,2},129),new Index("Id",new[]{0},129,1) });
            AddSystem(new Table(3, "MSysACEs", new[] { new Column("ObjectId",4,4), new Column("SID",9,510,true) { IsSystemSid = true }, new Column("ACM",4,4), new Column("FInheritable",1,1) }, PermissionRows(users.Select(user => user.DefinitionPage).Concat(Enumerable.Range(firstQuery, document.Queries.Count)), Enumerable.Range(firstRelationship, relationships.Length), storage, complexColumns, resources)), new[] {new Index("ObjectId",new[]{0},136)});
            AddSystem(new Table(4, "MSysQueries", new[] { new Column("ObjectId",4,4), new Column("Attribute",2,1), new Column("Order",9,510,true), new Column("Name1",10,510,true), new Column("Name2",10,510,true), new Column("Expression",12,0,true), new Column("Flag",3,2), new Column("LvExtra",4,4) }, queryRows.ToArray()), new[] {new Index("ObjectIdAttribute",new[]{0,1,2},129,1)});
            AddSystem(new Table(5, "MSysRelationships", new[] { new Column("szRelationship",10,510,true), new Column("grbit",4,4), new Column("ccolumn",4,4), new Column("icolumn",4,4), new Column("szObject",10,510,true), new Column("szColumn",10,510,true), new Column("szReferencedObject",10,510,true), new Column("szReferencedColumn",10,510,true) }, relationships), new[] {new Index("szRelationship",new[]{0},130),new Index("szObject",new[]{4},130),new Index("szReferencedObject",new[]{6},130)});
            byte[] mask=SidMask(_pages[0]);
            foreach(Table table in _tables) foreach(object?[] row in table.Rows) for(int c=0;c<table.Columns.Length;c++) {
                if(table.Columns[c].IsSystemSid && row[c] is byte[] sid)
                    row[c]=sid.Select((value,i)=>(byte)(value^mask[i])).ToArray();
            }
        }
        // ACE consults the complex column catalog when adding a QueryDef, even
        // when all modeled fields are scalar. An empty table declares no bindings.
        private void CreateComplexColumns(int definition, ResourceCatalog? resources) {
            var columns = new[] {
                new Column("ColumnName", 10, 510, true),
                new Column("ComplexTypeObjectID", 4, 4),
                new Column("FlatTableID", 4, 4),
                new Column("ConceptualTableID", 4, 4),
                new Column("ComplexID", 4, 4) { AutoNumber = true }
            };
            var rows = resources == null ? Array.Empty<object?[]>() :
                new[] { new object?[] { "Data", resources.Type, resources.Flat, resources.Parent, 1 } };
            AddSystem(new Table(definition, "MSysComplexColumns", columns, rows) { AutoNumberLast = rows.Length }, new[] {
                new Index("IdxID", new[] { 4 }, 139, 1),
                new Index("IdxConceptualTableID", new[] { 3 }, 138),
                new Index("IdxFlatTableID", new[] { 2 }, 138)
            });
        }

        private void AddSystem(Table table, Index[] indexes) {
            table.MapPage=Allocate();
            foreach(Index index in indexes) { index.RootPage=Allocate(); table.Indexes.Add(index); }
            _tables.Add(table);
        }
    }
}
