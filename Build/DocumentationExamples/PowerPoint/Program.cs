#region QuickStart
using System.Collections.Generic;
using OfficeIMO.Drawing;
using OfficeIMO;
using OfficeIMO.PowerPoint;

Region[] regions = [new("North", 5.7m, 0.36), new("South", 4.1m, 0.31), new("West", 2.9m, 0.27)];

using var deck = PowerPointDocument.Create("Regions.pptx");
OfficeRect page = deck.SlideSize.GetContentBox(OfficeLength.Centimeters(1.5));
OfficeRect titleBand = page.TakeTop(OfficeLength.Centimeters(2.5));
IReadOnlyList<OfficeRect> halves = page.Inset(new OfficeInsets(OfficeLength.Zero, OfficeLength.Centimeters(3.5), OfficeLength.Zero, OfficeLength.Zero))
    .SplitColumns(2, OfficeLength.Centimeters(1));

PowerPointSlide slide = deck.AddSlide();
slide.AddTitle("Revenue by region", titleBand);
slide.AddTable(regions).Bounds = halves[0];
slide.AddChart(OfficeChartType.ColumnClustered, OfficeChartData.From(regions, nameof(Region.Name), nameof(Region.Revenue)), new PowerPointChartOptions {
    Title = "Revenue (USD m)",
    Left = halves[1].Left, Top = halves[1].Top, Width = halves[1].Width, Height = halves[1].Height
});

deck.Save();

record Region(string Name, decimal Revenue, double Margin);
#endregion
