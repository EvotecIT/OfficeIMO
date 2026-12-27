namespace OfficeIMO.BrowserData.Tests;

/// <summary>Invented history in databases with the tables and columns of the real browsers. Columns nothing here reads are left out.</summary>
internal static class HistoryFiles {
    // 2026-02-03T04:05:06.123456Z in each browser's own form.
    internal const long Unix = 1_770_091_506_123_456, Chromium = 13_414_565_106_123_456, Hour = 3_600_000_000;
    internal const double Safari = 791_784_306.123456;

    internal static BrowserProfile Profile(TemporaryFolder folder, BrowserKind browser, Action<SqliteEngine>? change = null) {
        string root = folder.At(browser.ToString());
        string path = browser switch {
            BrowserKind.Firefox => folder.Write("Firefox/prefs.js", ""),
            BrowserKind.Safari => folder.Write("Safari/Bookmarks.plist", File.ReadAllBytes(BrowserTestFiles.Fixture("safari.plist"))),
            _ => folder.Write(browser + "/Default/Preferences", "{}")
        };
        if (browser is not (BrowserKind.Firefox or BrowserKind.Safari)) {
            folder.Write(browser + "/Local State", "{}");
            root = folder.At(browser + "/Default");
        }
        string name = browser switch { BrowserKind.Firefox => "places.sqlite", BrowserKind.Safari => "History.db", _ => "History" };
        using (var engine = new SqliteEngine(Path.Combine(root, name))) {
            Fill(engine, browser);
            change?.Invoke(engine);
        }
        return BrowserProfile.Find(root).Single();
    }

    internal static void Fill(SqliteEngine engine, BrowserKind browser) {
        if (browser == BrowserKind.Firefox) FillFirefox(engine);
        else if (browser == BrowserKind.Safari) FillSafari(engine);
        else FillChromium(engine);
    }

    private static void FillChromium(SqliteEngine engine) => engine
        .Run("CREATE TABLE urls(id INTEGER PRIMARY KEY AUTOINCREMENT,url LONGVARCHAR,title LONGVARCHAR,visit_count INTEGER DEFAULT 0 NOT NULL,typed_count INTEGER DEFAULT 0 NOT NULL,last_visit_time INTEGER NOT NULL,hidden INTEGER DEFAULT 0 NOT NULL)")
        .Run("CREATE TABLE visits(id INTEGER PRIMARY KEY AUTOINCREMENT,url INTEGER NOT NULL,visit_time INTEGER NOT NULL,from_visit INTEGER,transition INTEGER DEFAULT 0 NOT NULL,segment_id INTEGER,visit_duration INTEGER DEFAULT 0 NOT NULL,originator_cache_guid TEXT)")
        .Run("CREATE TABLE visit_source(id INTEGER PRIMARY KEY,source INTEGER NOT NULL)")
        .Run("CREATE TABLE downloads(id INTEGER PRIMARY KEY,guid VARCHAR NOT NULL,current_path LONGVARCHAR NOT NULL,target_path LONGVARCHAR NOT NULL,start_time INTEGER NOT NULL,received_bytes INTEGER NOT NULL,total_bytes INTEGER NOT NULL,state INTEGER NOT NULL,end_time INTEGER NOT NULL)")
        .Run("CREATE TABLE downloads_url_chains(id INTEGER NOT NULL,chain_index INTEGER NOT NULL,url LONGVARCHAR NOT NULL,PRIMARY KEY(id,chain_index))")
        .Run("INSERT INTO urls VALUES(1,'https://example.com/a?token=secret#part','Start',3,1,0,0),(2,'https://www.example.org/','Redirect',1,0,0,1),(3,'https://example.com/b','=1+1 <b>',2,0,0,0)")
        // Typed; the first half of a redirect; a reload that came from another device; a page that is gone.
        .Run($"INSERT INTO visits VALUES(1,1,{Chromium},0,{0x30000001},0,900000,NULL),(2,2,{Chromium + Hour},0,{0x10000000},0,0,NULL),(3,3,{Chromium + 24 * Hour},0,{0x30000008},0,2000000,'device'),(4,9,{Chromium},0,{0x30000000},0,0,NULL),(5,3,{Chromium + 25 * Hour},0,{0x30000002},0,0,NULL)")
        .Run("INSERT INTO visit_source VALUES(5,0)")
        .Run($"INSERT INTO downloads VALUES(1,'a','C:\\Users\\me\\x.part','C:\\Users\\me\\report.pdf',{Chromium},100,100,1,{Chromium + 1_500_000}),(2,'b','/home/me/b.zip','',{Chromium + Hour},7,0,2,0),(3,'c','','',{Chromium},5,50,4,{Chromium})")
        .Run("INSERT INTO downloads_url_chains VALUES(1,1,'https://files.example.com/report.pdf?key=secret'),(1,0,'https://example.com/get'),(2,0,'https://example.org/b.zip')");

    private static void FillFirefox(SqliteEngine engine) => engine
        .Run("CREATE TABLE moz_places(id INTEGER PRIMARY KEY,url LONGVARCHAR,title LONGVARCHAR,rev_host LONGVARCHAR,visit_count INTEGER DEFAULT 0,hidden INTEGER DEFAULT 0 NOT NULL,typed INTEGER DEFAULT 0 NOT NULL,last_visit_date INTEGER,guid TEXT)")
        .Run("CREATE TABLE moz_historyvisits(id INTEGER PRIMARY KEY,from_visit INTEGER,place_id INTEGER,visit_date INTEGER,visit_type INTEGER,session INTEGER)")
        .Run("CREATE TABLE moz_anno_attributes(id INTEGER PRIMARY KEY,name VARCHAR(32) UNIQUE NOT NULL)")
        .Run("CREATE TABLE moz_annos(id INTEGER PRIMARY KEY,place_id INTEGER NOT NULL,anno_attribute_id INTEGER,content LONGVARCHAR,flags INTEGER DEFAULT 0,expiration INTEGER DEFAULT 0,type INTEGER DEFAULT 0,dateAdded INTEGER DEFAULT 0,lastModified INTEGER DEFAULT 0)")
        .Run("CREATE TABLE moz_bookmarks(id INTEGER PRIMARY KEY,type INTEGER,fk INTEGER DEFAULT NULL,parent INTEGER,position INTEGER,title LONGVARCHAR,keyword_id INTEGER,folder_type TEXT,dateAdded INTEGER,lastModified INTEGER,guid TEXT)")
        .Run("CREATE TABLE moz_keywords(id INTEGER PRIMARY KEY AUTOINCREMENT,keyword TEXT UNIQUE,place_id INTEGER,post_data TEXT)")
        .Run("INSERT INTO moz_places VALUES(1,'https://example.com/a','Start',NULL,3,0,1,NULL,'p1'),(2,'https://ads.example.net/','',NULL,1,1,0,NULL,'p2'),(3,'https://files.example.com/r%20x.pdf',NULL,NULL,0,0,0,NULL,'p3')")
        .Run($"INSERT INTO moz_historyvisits VALUES(1,0,1,{Unix},2,0),(2,1,2,{Unix + Hour},4,0),(3,1,1,{Unix + 24 * Hour},9,0),(4,1,3,{Unix},7,0)")
        .Run("INSERT INTO moz_anno_attributes VALUES(1,'other/note'),(2,'downloads/destinationFileURI'),(3,'downloads/metaData')")
        .Run($"INSERT INTO moz_annos VALUES(1,3,2,'file:///C:/Users/me/r%20x.pdf',0,4,3,{Unix + Hour},0),(2,3,3,'{{\"state\":1,\"endTime\":1770091507623,\"fileSize\":2048}}',0,4,3,0,0),(3,1,1,'nothing',0,4,3,0,0)")
        .Run("INSERT INTO moz_bookmarks(id,type,parent,position,title,guid) VALUES(1,2,0,0,'','root________'),(2,2,1,0,'menu','menu________'),(3,2,1,1,'toolbar','toolbar_____'),(4,2,1,2,'tags','tags________'),(5,2,1,3,'unfiled','unfiled_____'),(6,2,1,4,'mobile','mobile______')")
        // The rows of the toolbar aren't in the order of their positions.
        .Run($"INSERT INTO moz_bookmarks VALUES(7,1,1,3,2,'Last',NULL,NULL,{Unix},{Unix + Hour},'bookmark0001'),(8,2,NULL,3,0,'Folder',NULL,NULL,{Unix},0,'folder000001'),(9,3,NULL,3,1,NULL,NULL,NULL,{Unix},0,'separator001'),(10,1,2,8,0,'Inside',NULL,NULL,0,0,'bookmark0002')")
        .Run("INSERT INTO moz_bookmarks(id,type,fk,parent,position,title) VALUES(11,2,NULL,4,0,'news'),(12,1,1,11,0,NULL),(13,2,NULL,4,1,'work'),(14,1,1,13,0,NULL),(15,1,2,13,1,NULL)")
        .Run("INSERT INTO moz_keywords VALUES(1,'ex',1,'q=%s')");

    private static void FillSafari(SqliteEngine engine) => engine
        .Run("CREATE TABLE history_items(id INTEGER PRIMARY KEY AUTOINCREMENT,url TEXT NOT NULL UNIQUE,domain_expansion TEXT NULL,visit_count INTEGER NOT NULL)")
        .Run("CREATE TABLE history_visits(id INTEGER PRIMARY KEY AUTOINCREMENT,history_item INTEGER NOT NULL,visit_time REAL NOT NULL,title TEXT NULL,load_successful BOOLEAN NOT NULL DEFAULT 1,redirect_source INTEGER NULL UNIQUE,redirect_destination INTEGER NULL UNIQUE,origin INTEGER NOT NULL DEFAULT 0)")
        .Run("INSERT INTO history_items VALUES(1,'https://example.com/a','example',2),(2,'https://example.org/old',NULL,1)")
        // SQLite stores the third time, a whole number, as an integer.
        .Run("INSERT INTO history_visits VALUES(1,1,$1,'Start',1,NULL,NULL,0),(2,2,$1,'',1,NULL,1,0),(3,1,791784306.0,'Start',1,NULL,NULL,1)", Safari);

    internal const string SafariDownloads = """
        <?xml version="1.0" encoding="UTF-8"?>
        <plist version="1.0"><dict><key>DownloadHistory</key><array>
        <dict><key>DownloadEntryURL</key><string>https://example.com/s.zip</string><key>DownloadEntryPath</key><string>/Users/me/Downloads/s.zip</string>
        <key>DownloadEntryDateAddedKey</key><date>2026-02-03T04:05:06Z</date><key>DownloadEntryDateFinishedKey</key><date>2026-02-03T04:05:09Z</date>
        <key>DownloadEntryProgressBytesSoFar</key><integer>64</integer><key>DownloadEntryProgressTotalToLoad</key><integer>64</integer>
        <key>DownloadEntryBookmarkBlob</key><data>AAAA</data></dict>
        <dict><key>DownloadEntryURL</key><string>https://example.com/t.zip</string><key>DownloadEntryProgressBytesSoFar</key><integer>1</integer><key>DownloadEntryProgressTotalToLoad</key><integer>9</integer></dict>
        </array></dict></plist>
        """;
}
