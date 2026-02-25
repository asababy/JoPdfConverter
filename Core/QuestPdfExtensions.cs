using CoreModels = ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Helpers;
using QuestPDF.Fluent;
using QuestPDF.Infrastructure;

namespace ExcelToPdfConverter.Core
{
    public static class QuestPdfExtensions
    {
        public static IContainer ApplyCellStyle(
            this IContainer c,
            CoreModels.CellStyle s)
        {
            if (s.BackgroundColor != System.Drawing.Color.Transparent)
                c = c.Background(StyleConverter.ToHex(s.BackgroundColor));

            if (s.BorderTop != CoreModels.BorderStyle.None) c = c.BorderTop(0.5f);
            if (s.BorderBottom != CoreModels.BorderStyle.None) c = c.BorderBottom(0.5f);
            if (s.BorderLeft != CoreModels.BorderStyle.None) c = c.BorderLeft(0.5f);
            if (s.BorderRight != CoreModels.BorderStyle.None) c = c.BorderRight(0.5f);

            c = s.HorizontalAlignment switch
            {
                CoreModels.HorizontalAlignment.Center => c.AlignCenter(),
                CoreModels.HorizontalAlignment.Right => c.AlignRight(),
                _ => c.AlignLeft()
            };

            c = s.VerticalAlignment switch
            {
                CoreModels.VerticalAlignment.Middle => c.AlignMiddle(),
                CoreModels.VerticalAlignment.Bottom => c.AlignBottom(),
                _ => c.AlignTop()
            };

            return c.Padding(2);
        }

        public static IContainer ApplyCellStyle(
            this IContainer c,
            CoreModels.CellStyle s,
            bool? top,
            bool? right,
            bool? bottom,
            bool? left)
        {
            if (s.BackgroundColor != System.Drawing.Color.Transparent)
                c = c.Background(StyleConverter.ToHex(s.BackgroundColor));

            bool useTop = top ?? (s.BorderTop != CoreModels.BorderStyle.None);
            bool useRight = right ?? (s.BorderRight != CoreModels.BorderStyle.None);
            bool useBottom = bottom ?? (s.BorderBottom != CoreModels.BorderStyle.None);
            bool useLeft = left ?? (s.BorderLeft != CoreModels.BorderStyle.None);

            if (useTop) c = c.BorderTop(0.5f);
            if (useBottom) c = c.BorderBottom(0.5f);
            if (useLeft) c = c.BorderLeft(0.5f);
            if (useRight) c = c.BorderRight(0.5f);

            c = s.HorizontalAlignment switch
            {
                CoreModels.HorizontalAlignment.Center => c.AlignCenter(),
                CoreModels.HorizontalAlignment.Right => c.AlignRight(),
                _ => c.AlignLeft()
            };

            c = s.VerticalAlignment switch
            {
                CoreModels.VerticalAlignment.Middle => c.AlignMiddle(),
                CoreModels.VerticalAlignment.Bottom => c.AlignBottom(),
                _ => c.AlignTop()
            };

            return c.Padding(2);
        }
    }
}
