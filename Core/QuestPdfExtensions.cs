using QuestPDF.Fluent;
using QuestPDF.Infrastructure;
using ExcelToPdfConverter.Core.Models;

namespace ExcelToPdfConverter.Core
{
    public static class QuestPdfExtensions
    {
        public static void ApplyCellStylesAndText(this IContainer container, string text, CellStyle style)
        {
            var current = container;

            // 1. 背景色
            if (style.BackgroundColor != System.Drawing.Color.Transparent)
            {
                current = current.Background(Helpers.StyleConverter.ConvertToHexColor(style.BackgroundColor));
            }

            // 2. 边框：根据 style 动态判定（解决申请部门无边框问题）
            if (style.BorderTop != Core.Models.BorderStyle.None || 
                style.BorderBottom != Core.Models.BorderStyle.None)
            {
                current = current.Border(0.5f).BorderColor("#333333");
            }

            // 3. 对齐
            current = style.HorizontalAlignment switch
            {
                Core.Models.HorizontalAlignment.Center => current.AlignCenter(),
                Core.Models.HorizontalAlignment.Right => current.AlignRight(),
                _ => current.AlignLeft()
            };

            current = style.VerticalAlignment switch
            {
                Core.Models.VerticalAlignment.Middle => current.AlignMiddle(),
                Core.Models.VerticalAlignment.Bottom => current.AlignBottom(),
                _ => current.AlignTop()
            };

            // 4. 文字处理：解决溢出
            // 设定微小的 Padding 防止文字紧贴边框导致视觉溢出
            current.Padding(2).Text(text ?? "")
                   .FontSize(8.5f) 
                   .FontFamily("SimSun");
        }

        public static void ApplyCellStylesAndImage(this IContainer container, byte[] imageData, CellStyle style, float scale = 1.0f)
        {
            var current = container;

            // 1. 背景色
            if (style.BackgroundColor != System.Drawing.Color.Transparent)
            {
                current = current.Background(Helpers.StyleConverter.ConvertToHexColor(style.BackgroundColor));
            }

            // 2. 边框
            if (style.BorderTop != Core.Models.BorderStyle.None || 
                style.BorderBottom != Core.Models.BorderStyle.None)
            {
                current = current.Border(0.5f).BorderColor("#333333");
            }

            // 3. 对齐
            current = style.HorizontalAlignment switch
            {
                Core.Models.HorizontalAlignment.Center => current.AlignCenter(),
                Core.Models.HorizontalAlignment.Right => current.AlignRight(),
                _ => current.AlignLeft()
            };

            current = style.VerticalAlignment switch
            {
                Core.Models.VerticalAlignment.Middle => current.AlignMiddle(),
                Core.Models.VerticalAlignment.Bottom => current.AlignBottom(),
                _ => current.AlignTop()
            };

            // 4. 图片处理
            if (imageData != null && imageData.Length > 0)
            {
                current.Padding(2).Scale(scale).Image(imageData).FitArea();
            }
        }
    }
}