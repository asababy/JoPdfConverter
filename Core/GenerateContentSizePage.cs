using ExcelToPdfConverter.Models.Core;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace ExcelToPdfConverter.Core
{
    /// <summary>
    /// 内容尺寸页面生成器 - 处理ContentSize模式的页面尺寸计算
    /// </summary>
    public static class GenerateContentSizePage
    {
        /// <summary>
        /// 根据内容尺寸生成页面尺寸
        /// </summary>
        /// <param name="options">PDF布局选项</param>
        /// <param name="contentSize">内容尺寸</param>
        /// <returns>页面尺寸</returns>
        public static PageSize GeneratePageSize(PdfLayoutOptions options, (float Width, float Height) contentSize)
        {
            float width = contentSize.Width + options.MarginLeft + options.MarginRight;
            float height = contentSize.Height + options.MarginTop + options.MarginBottom;

            if (options.ShowPageNumbers)
                height += 30f;

            width += 2f;
            height += 5f;

            width = Math.Max(width, 100f);
            height = Math.Max(height, 100f);

            return new PageSize(width, height);
        }
    }
}
