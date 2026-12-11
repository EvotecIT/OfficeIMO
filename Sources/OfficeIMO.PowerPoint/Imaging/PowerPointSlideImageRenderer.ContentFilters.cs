namespace OfficeIMO.PowerPoint {
    internal static partial class PowerPointSlideImageRenderer {
        private static bool ShouldIncludeShape(PowerPointShape shape, PowerPointImageExportOptions options) {
            if (shape is PowerPointGroupShape) return true;
            switch (shape.ShapeContentType) {
                case PowerPointShapeContentType.Picture:
                case PowerPointShapeContentType.Media:
                    return options.Includes(PowerPointSlideImageContent.Pictures);
                case PowerPointShapeContentType.Table:
                    return options.Includes(PowerPointSlideImageContent.Tables);
                case PowerPointShapeContentType.Chart:
                    return options.Includes(PowerPointSlideImageContent.Charts);
                case PowerPointShapeContentType.SmartArt:
                    return options.Includes(PowerPointSlideImageContent.SmartArt);
                case PowerPointShapeContentType.TextBox:
                    return options.Includes(PowerPointSlideImageContent.TextBoxes);
                case PowerPointShapeContentType.AutoShape:
                case PowerPointShapeContentType.Connector:
                case PowerPointShapeContentType.OleObject:
                case PowerPointShapeContentType.Unknown:
                    return options.Includes(PowerPointSlideImageContent.AutoShapes);
                default:
                    return true;
            }
        }
    }
}
