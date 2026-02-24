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

            // 2. 边框：严格按照Excel样式绘制（修复过度绘制问题）
            // 只有当单元格确实有边框时才绘制边框
            bool hasTopBorder = style.BorderTop != Core.Models.BorderStyle.None;
            bool hasBottomBorder = style.BorderBottom != Core.Models.BorderStyle.None;
            bool hasLeftBorder = style.BorderLeft != Core.Models.BorderStyle.None;
            bool hasRightBorder = style.BorderRight != Core.Models.BorderStyle.None;

            if (hasTopBorder || hasBottomBorder || hasLeftBorder || hasRightBorder)
            {
                // 分别设置四个方向的边框
                if (hasTopBorder) current = current.BorderTop(0.5f).BorderColor("#333333");
                if (hasBottomBorder) current = current.BorderBottom(0.5f).BorderColor("#333333");
                if (hasLeftBorder) current = current.BorderLeft(0.5f).BorderColor("#333333");
                if (hasRightBorder) current = current.BorderRight(0.5f).BorderColor("#333333");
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

            // 2. 边框：严格按照Excel样式绘制（修复图片边框问题）
            bool hasTopBorder = style.BorderTop != Core.Models.BorderStyle.None;
            bool hasBottomBorder = style.BorderBottom != Core.Models.BorderStyle.None;
            bool hasLeftBorder = style.BorderLeft != Core.Models.BorderStyle.None;
            bool hasRightBorder = style.BorderRight != Core.Models.BorderStyle.None;

            if (hasTopBorder || hasBottomBorder || hasLeftBorder || hasRightBorder)
            {
                // 分别设置四个方向的边框
                if (hasTopBorder) current = current.BorderTop(0.5f).BorderColor("#333333");
                if (hasBottomBorder) current = current.BorderBottom(0.5f).BorderColor("#333333");
                if (hasLeftBorder) current = current.BorderLeft(0.5f).BorderColor("#333333");
                if (hasRightBorder) current = current.BorderRight(0.5f).BorderColor("#333333");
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
                System.Diagnostics.Debug.WriteLine($"[ApplyCellStylesAndImage] 图片数据有效，开始渲染图片，缩放比例: {scale}");
                current.Padding(2).Scale(scale).Image(imageData).FitArea();
                System.Diagnostics.Debug.WriteLine($"[ApplyCellStylesAndImage] 图片渲染完成");
            }
            else
            {
                System.Diagnostics.Debug.WriteLine($"[ApplyCellStylesAndImage] 图片数据无效或为空");
            }
        }
    }
}
