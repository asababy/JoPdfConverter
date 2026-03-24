using JoPdfConverter.Models.Core;
using QuestPDF.Infrastructure;
using QuestPDF.Helpers;

namespace JoPdfConverter.Core
{
    public static class GenerateContentSizePage
    {
        private const float MaxPdfSize = 14400f;
        private const float MinPageSize = 100f;

        public static PageSize GeneratePageSize(PdfLayoutOptions options, (float Width, float Height) contentSize)
        {
            float width = contentSize.Width + options.MarginLeft + options.MarginRight;
            float height = contentSize.Height + options.MarginTop + options.MarginBottom;

            if (options.ShowPageNumbers)
                height += 30f;

            // 微调容差，避免 QuestPDF layout overflow
            width += 2f;
            height += 5f;

            width = Math.Max(width, MinPageSize);
            height = Math.Max(height, MinPageSize);

            width = Math.Min(width, MaxPdfSize);

            // ---------- 核心策略 ----------

            if (!options.LongPageMode)
            {
                // 优先尝试单页
                height = Math.Min(height, MaxPdfSize);
            }
            else
            {
                // 降级为分页模式                
                height = Math.Min(height, MaxPdfSize - 1f);
            }

            return new PageSize(width, height);
        }
    }
}