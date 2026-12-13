using OfficeIMO.Drawing;
using System.Globalization;
using System.Xml.Linq;
using System.Text.Json;

namespace OfficeIMO.Access.Verification {
    internal static class ReportReferenceProbe {
        private static readonly int[] Counts = { 6, 7, 8, 9, 10, 11, 12, 13, 72, 73, 74, 75 };

        internal static void VerifySavedSettings(string directory) {
            foreach (string extension in new[] { "mdb", "accdb" }) {
                foreach (int count in Counts) {
                    string name = $"{count}.{extension}";
                    using var document = AccessDocument.Load(Path.Combine(directory, $"resaved-{name}"));
                    using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, $"inventory-{name}.json")));
                    var paper = reference.RootElement.GetProperty("paper");
                    var actual = document.Reports.Single().ReadPageSettings();
                    if (Twips(actual.PageSize.Width) != paper.GetProperty("Width").GetInt32() ||
                        Twips(actual.PageSize.Height) != paper.GetProperty("Height").GetInt32() ||
                        Twips(actual.LeftMargin) != paper.GetProperty("LeftMargin").GetInt32() ||
                        Twips(actual.TopMargin) != paper.GetProperty("TopMargin").GetInt32() ||
                        Twips(actual.RightMargin) != paper.GetProperty("RightMargin").GetInt32() ||
                        Twips(actual.BottomMargin) != paper.GetProperty("BottomMargin").GetInt32())
                        throw new InvalidDataException($"Saved Access paper size or margins differ from the reference sheet for {name}.");

                    // Compare directly with every page exported by Access. The JSON
                    // geometry above comes from the managed plan, not the native PDF.
                    var pdf = XDocument.Load(Path.Combine(directory, $"inventory-{name}.xml"));
                    var pages = pdf.Descendants().Where(n => n.Name.LocalName == "page").ToArray();
                    if (pages.Length == 0 || pages.Length != reference.RootElement.GetProperty("pages").GetArrayLength())
                        throw new InvalidDataException($"Missing or unexpected Access PDF pages for {name}.");
                    foreach (var page in pages) {
                        if (page.Attribute("width") is not XAttribute w || page.Attribute("height") is not XAttribute h ||
                            Math.Round((double)w * 20) != Twips(actual.PageSize.Width) || Math.Round((double)h * 20) != Twips(actual.PageSize.Height))
                            throw new InvalidDataException($"Saved report dimensions differ from the Access PDF for {name}.");
                    }
                    VerifyPrintEdits(document, actual, count);
                }
            }
        }

        private static void VerifyPrintEdits(AccessDocument document, AccessReportPageSettings original, int count) {
            var report = document.Reports.Single();
            var streams = report.Streams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            void Change() {
                report.SetPageOrientation(OfficePageOrientation.Landscape);
                report.SetPaperSize(AccessPaperSize.A3);
                var sheet = report.ReadPageSettings();
                var grid = new AccessReportColumns(2, AccessReportColumnOrder.DownThenAcross, Twips(180));
                report.SetPageSettings(new AccessReportPageSettings(sheet.PageSize, Twips(420), Twips(480), Twips(540), Twips(600), grid));
            }
            using (document.BeginUpdate()) Change();
            if (document.IsModified || !report.ReadPageSettings().PageSize.Equals(original.PageSize) ||
                report.Streams.Any(s => !streams[s.Path].SequenceEqual(s.Payload.GetBytes())))
                throw new InvalidDataException("Report settings rollback changed the original designer.");

            using (var update = document.BeginUpdate()) {
                Change();
                update.Commit();
            }
            using var buffer = new MemoryStream();
            document.Save(buffer);
            buffer.Position = 0;
            using var reopened = AccessDocument.Load(buffer);
            var saved = reopened.Reports.Single();
            var settings = saved.ReadPageSettings();
            if (Twips(settings.PageSize.Width) != 23811 || Twips(settings.PageSize.Height) != 16838 ||
                settings.LeftMargin != Twips(420) || settings.TopMargin != Twips(480) || settings.RightMargin != Twips(540) ||
                settings.BottomMargin != Twips(600) || settings.Columns is not {
                    Count: 2, Order: AccessReportColumnOrder.DownThenAcross } columns || columns.ColumnSpacing != Twips(180))
                throw new InvalidDataException("A3 landscape report settings changed during save.");
            var plan = saved.PrepareReport();
            var records = new List<AccessRowValues>();
            using (var reader = reopened.Tables[plan.RecordSource].OpenDataReader()) {
                while (reader.Read()) {
                    if (records.Count >= count) throw new InvalidDataException("Unexpected Inventory record.");
                    var row = new AccessRowValues();
                    foreach (var field in plan.RequiredFields.Keys) row[field] = reader[field];
                    records.Add(row);
                }
            }
            var ordered = plan.SortRows(records, maxRows: count);
            var pages = plan.Paginate(ordered, CultureInfo.CurrentCulture, new DateTime(2025, 1, 23), settings);
            var details = pages.SelectMany(p => p.Sections).Where(p => p.Content.Section == AccessSection.Detail).ToArray();
            if (!details.Select(p => p.Content.Values["Quantity"]).SequenceEqual(Enumerable.Range(11, count).Cast<object>()) ||
                details.Any(p => p.Left != settings.LeftMargin && p.Left != settings.LeftMargin + saved.Definition!.Width!.Value + Twips(180)) ||
                details.Any(p => p.Top + p.Height > settings.PageSize.Height - settings.BottomMargin) ||
                count >= 72 && details.All(p => p.Left == settings.LeftMargin))
                throw new InvalidDataException("A3 columns lost, reordered or misplaced Inventory rows.");
            VerifyDesktopBounds(reopened);
        }

        private static void VerifyDesktopBounds(AccessDocument document) {
            var report = document.Reports.Single();
            var original = report.Streams.ToDictionary(s => s.Path, s => s.Payload.GetBytes());
            // Access omits the zero Top of Product. Moving it adds a record before Width.
            try {
                report.Controls["Product"].Bounds = Bounds(150, 20, 3500, 380);
                throw new InvalidDataException("The product text box overlapped Quantity.");
            } catch (NotSupportedException) when (!document.IsModified) { }
            report.Controls["Product"].Bounds = Bounds(150, 20, 3250, 380);
            report.Controls["Heading"].Bounds = Bounds(150, 70, 2960, 410);
            report.Sections[AccessSection.Detail].Height = Twips(470);
            report.Width = Twips(8600);
            using var buffer = new MemoryStream();
            document.Save(buffer);
            buffer.Position = 0;
            using var copy = AccessDocument.Load(buffer);
            var saved = copy.Reports.Single();
            var root = saved.Definition!;
            var detail = root.Children.Single(n => n.Name == "Detail");
            var product = detail.Children.Single(n => n.Name == "Product");
            var heading = root.Children.SelectMany(n => n.Children).Single(n => n.Name == "Heading");
            if (Twips(root.Width) != 8600 || Twips(detail.Height) != 470 ||
                saved.Controls["Product"].Bounds != Bounds(150, 20, 3250, 380) ||
                saved.Controls["Heading"].Bounds != Bounds(150, 70, 2960, 410))
                throw new InvalidDataException("Desktop report bounds changed during save.");
            saved.Controls["Product"].Bounds = Bounds(120, 0, 3300, 390);
            saved.Controls["Heading"].Bounds = Bounds(120, 60, 3000, 420);
            saved.Sections[AccessSection.Detail].Height = Twips(420);
            saved.Width = Twips(8400);
            if (saved.Streams.Count != original.Count || saved.Streams.Any(s => !original[s.Path].SequenceEqual(s.Payload.GetBytes())))
                throw new InvalidDataException("Reversing the bounds did not restore the original report streams.");
        }

        internal static void Create(string directory, ReportOutputProbe? probe = null) {
            foreach (var format in new[] { AccessFileFormat.Mdb, AccessFileFormat.Accdb }) {
                foreach (int count in Counts) {
                    string extension = format == AccessFileFormat.Mdb ? "mdb" : "accdb";
                    string path = Path.Combine(directory, $"inventory-{count}.{extension}");
                    var rows = Enumerable.Range(1, count).Select(i => new AccessRowValues {
                        ["Batch"] = count == 75 ? Math.Max(0, i - 2) / 14 + 1 : (i - 1) / 12 + 1,
                        ["Item"] = "Łódź-" + i.ToString("000", CultureInfo.InvariantCulture),
                        ["Units"] = i + 10,
                        ["Price"] = count == 7 ? (object)1.1234m : 3
                    }).ToArray();
                    if (count is >= 9 and <= 12) SetReportKeys(rows);
                    if (count == 13) {
                        for (int i = 0; i < count; i++) {
                            rows[i]["RecordedAt"] = i switch {
                                0 => new DateTime(2024, 2, 29),
                                1 => new DateTime(1899, 12, 30, 13, 30, 45),
                                _ => new DateTime(2024, 2, 29, 13, 30, i)
                            };
                            rows[i]["Cost"] = i switch { 1 => 0m, 2 => -3.1234m, _ => 1.1234m + i };
                        }
                    }
                    WriteDatabase(path, format, rows);
                    using var loaded = AccessDocument.Load(path);
                    if (loaded.Forms.Count != 0 || loaded.Macros.Count != 0 || loaded.VbaProject.Modules.Count != 0 ||
                        loaded.DataMacros.Count != 0 || loaded.Queries.Count != 0 || loaded.Reports.Count != 1)
                        throw new InvalidDataException("Expected a single, inert report.");
                    var plan = loaded.Reports["Inventory"].PrepareReport();
                    var paper = new AccessReportPageSettings(11908, 16840, 360, 360, 360, 360);
                    var culture = count is 7 or 13 ? CultureInfo.CurrentCulture : CultureInfo.InvariantCulture;
                    object? Display(object? value) => value switch {
                        DateTime date when date.Date == new DateTime(1899, 12, 30) => date.ToString("T", culture),
                        DateTime date => date.ToString(date.TimeOfDay == TimeSpan.Zero ? "d" : "G", culture),
                        decimal amount => amount.ToString("C", culture),
                        _ => value
                    };
                    var pages = plan.Paginate(rows, culture, new DateTime(2025, 1, 23), paper).ToArray();
                    foreach (var page in pages) {
                        var drawing = page.CreateDrawing();
                        var frames = drawing.Elements.OfType<OfficeDrawingGroup>().ToArray();
                        var controls = page.Sections.SelectMany(p => p.Content.Layout.Children.Select(c => (p.Left, p.Top, Control: c))).ToArray();
                        if (frames.Length != controls.Length) throw new InvalidDataException("Missing report text frames.");
                        for (int i = 0; i < frames.Length; i++) {
                            var (left, top, control) = controls[i];
                            var frame = frames[i];
                            if (frame.X * 20 != Twips(left + control.Left!.Value) || frame.Y * 20 != Twips(top + control.Top!.Value) ||
                                frame.ClipPath.Width * 20 != Twips(control.Width) || frame.ClipPath.Height * 20 != Twips(control.Height))
                                throw new InvalidDataException($"Unexpected drawing bounds for {control.Name}.");
                        }
                        string svg = OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point);
                        var expected = page.Sections.SelectMany(p => p.Content.Layout.Children.Select(c =>
                            Convert.ToString(Display(p.Content.Values[c.Name!]), CultureInfo.InvariantCulture)));
                        var actual = XDocument.Parse(svg).Descendants(XName.Get("text", "http://www.w3.org/2000/svg")).Select(t => t.Value);
                        if (!actual.SequenceEqual(expected)) throw new InvalidDataException($"Unexpected SVG text on page {page.Number}.");
                        File.WriteAllText($"{path}-page-{page.Number}.svg", svg);
                        probe?.CheckPage(path, page, drawing);
                    }
                    var placements = pages.Select(page => new {
                        page.Number,
                        sections = page.Sections.Select(p => new {
                            role = p.Content.Section.ToString(), Top = Twips(p.Top), Height = Twips(p.Height),
                            controls = p.Content.Layout.Children.Select(control => new {
                                control.Name, left = Twips(p.Left + control.Left!.Value), top = Twips(p.Top + control.Top!.Value),
                                Width = Twips(control.Width), Height = Twips(control.Height), value = Display(p.Content.Values[control.Name!])
                            })
                        })
                    });
                    var sections = plan.Evaluate(rows, culture, new DateTime(2025, 1, 23))
                        .Select(section => new {
                            section = section.Section.ToString(), Height = Twips(section.Layout.Height),
                            controls = section.Layout.Children.Select(control => new {
                                control.Name, Left = Twips(control.Left), Top = Twips(control.Top), Width = Twips(control.Width), Height = Twips(control.Height), value = Display(section.Values[control.Name!])
                            })
                        });
                    File.WriteAllText(path + ".json", JsonSerializer.Serialize(new {
                        plan.Definition.Width, plan.GroupField, plan.OrderField, rows, sections, paper, pages = placements,
                        headerHeight = plan.PageHeader!.Height,
                        footerHeight = plan.PageFooter!.Height
                    }));
                    probe?.VerifyLayout(path);
                }
            }
        }

        // Distinct groups can be one second or one ten-thousandth apart. Display
        // their ordinal in the heading so omissions and merged groups are visible.
        private static void SetReportKeys(AccessRowValues[] rows) {
            var start = new DateTime(2024, 2, 29, 13, 30, 45);
            for (int i = 0; i < rows.Length; i++) {
                int group = rows.Length == 12 ? i : i / 3;
                int detail = i % 3;
                rows[i]["Batch"] = group + 1;
                rows[i]["BatchKey"] = rows.Length switch {
                    9 => start.AddSeconds(group),
                    10 => 1.0000m + group / 10000m,
                    11 => group + 1,
                    _ => i + 1
                };
                rows[i]["DetailKey"] = rows.Length switch {
                    9 => (detail - 1) / 10000m,
                    11 => i + 1,
                    _ => start.AddSeconds(detail)
                };
            }
        }

        private static void WriteDatabase(string path, AccessFileFormat format, AccessRowValues[] rows) {
            using var model = AccessDocument.Create(new AccessCreateOptions { Format = format });
            var stock = model.Tables.Add("Stock");
            stock.Columns.Add("Batch", AccessDataType.Int32);
            stock.Columns.Add("Item", AccessDataType.ShortText, 80);
            stock.Columns.Add("Units", AccessDataType.Int32);
            stock.Columns.Add("Price", rows.Length == 7 ? AccessDataType.Currency : AccessDataType.Int32);
            if (rows.Length == 13) {
                stock.Columns.Add("RecordedAt", AccessDataType.DateTime);
                stock.Columns.Add("Cost", AccessDataType.Currency);
            }
            bool typedKeys = rows.Length is >= 9 and <= 12;
            if (typedKeys) {
                stock.Columns.Add("BatchKey", rows.Length switch {
                    9 => AccessDataType.DateTime,
                    10 => AccessDataType.Currency,
                    11 => AccessDataType.Int32,
                    _ => AccessDataType.AutoNumber
                });
                stock.Columns.Add("DetailKey", rows.Length switch {
                    9 => AccessDataType.Currency,
                    11 => AccessDataType.AutoNumber,
                    _ => AccessDataType.DateTime
                });
            }
            // Store in reverse order so a missing native sort cannot pass by accident.
            foreach (var row in rows.Reverse()) stock.AppendRow(row);
            var fields = model.Tables["Stock"].Columns;
            var layout = new AccessDesign("Inventory", 8400, 420)
                .PageSections(600, 480)
                .Label("Heading", "Inventory", 120, 60, 3000, 420, AccessSection.PageHeader)
                .Label("EndNote", "Warehouse", 120, 30, 3000, 390, AccessSection.PageFooter)
                .GroupBy(fields[typedKeys ? "BatchKey" : "Batch"], 540, 540, rows.Length switch {
                    74 => AccessGroupKeepTogether.WholeGroup,
                    75 => AccessGroupKeepTogether.WithFirstDetail,
                    _ => AccessGroupKeepTogether.None
                })
                .OrderBy(fields[typedKeys ? "DetailKey" : "Units"])
                .Label("GroupLabel", "Batch", 120, 60, 1400, 390, AccessSection.GroupHeader)
                .TextBox("BatchNumber", fields["Batch"], 1800, 60, 1200, 390, AccessSection.GroupHeader)
                .TextBox("Product", fields[rows.Length == 13 ? "RecordedAt" : "Item"], 120, 0, 3300, 390)
                .TextBox("Quantity", fields["Units"], 3600, 0, 1500, 390)
                .CalculatedTextBox("Amount", AccessExpression.Parse(rows.Length == 7 ?
                    "=Format([Units]*[Price], \"0.0000\")" : "=[Units]*[Price]"), 5700, 0, 2400, 390)
                .Label("TotalLabel", "Total", 120, 60, 1800, 390, AccessSection.GroupFooter)
                .CalculatedTextBox("BatchTotal", AccessExpression.Parse(rows.Length == 7 ?
                    "=Format(Sum([Units]*[Price]), \"0.0000\")" : "=Sum([Units]*[Price])"),
                    5700, 60, 2400, 390, AccessSection.GroupFooter);
            if (rows.Length == 8) layout.RemoveGrouping();
            if (rows.Length == 73) layout.ReportSections(600, 540)
                .Label("Cover", "Stocktake", 120, 60, 3000, 420, AccessSection.ReportHeader)
                .Label("GrandLabel", "Grand", 120, 60, 1800, 390, AccessSection.ReportFooter)
                .CalculatedTextBox("GrandTotal", AccessExpression.Parse("=Sum([Units]*[Price])"),
                    5700, 60, 2400, 390, AccessSection.ReportFooter);
            var report = model.Reports.Add("Inventory", layout);
            if (rows.Length == 13) report.Controls["Amount"].Bind(fields["Cost"]);
            model.Save(path);
        }
    }
}
