using JoPdfConverter.Models.Core;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;

namespace JoPdfConverter.Core
{
    /// <summary>
    /// 固定模式页面生成器 - 处理Fixed模式的页面尺寸计算和内容限制
    /// </summary>
    public static class GenerateFixedModePages
    {
        /// <summary>
        /// Fixed模式安全缓冲（生产经验值）
        /// </summary>
        private const float FixedSafetyPadding = 36f;

        /// <summary>
        /// 应用Fixed模式的内容尺寸限制
        /// </summary>
        /// <param name="options">PDF布局选项</param>
        /// <param name="width">原始宽度</param>
        /// <param name="height">原始高度</param>
        /// <returns>限制后的内容尺寸</returns>
        public static (float Width, float Height) ApplyFixedSizeLimits(PdfLayoutOptions options, float width, float height)
        {
            float maxWidth;
            float maxHeight;

            switch (options.PageSize)
            {
                case PdfPageSizeName.A0:
                    maxWidth = PageSizes.A0.Width;
                    maxHeight = PageSizes.A0.Height;
                    break;
                case PdfPageSizeName.A1:
                    maxWidth = PageSizes.A1.Width;
                    maxHeight = PageSizes.A1.Height;
                    break;
                case PdfPageSizeName.A2:
                    maxWidth = PageSizes.A2.Width;
                    maxHeight = PageSizes.A2.Height;
                    break;
                case PdfPageSizeName.A3:
                    maxWidth = PageSizes.A3.Width;
                    maxHeight = PageSizes.A3.Height;
                    break;
                case PdfPageSizeName.A4:
                    maxWidth = PageSizes.A4.Width;
                    maxHeight = PageSizes.A4.Height;
                    break;
                case PdfPageSizeName.A5:
                    maxWidth = PageSizes.A5.Width;
                    maxHeight = PageSizes.A5.Height;
                    break;
                case PdfPageSizeName.Letter:
                    maxWidth = PageSizes.Letter.Width;
                    maxHeight = PageSizes.Letter.Height;
                    break;
                default:
                    maxWidth = PageSizes.A4.Width;
                    maxHeight = PageSizes.A4.Height;
                    break;
            }

            if (options.IsLandscape)
                (maxWidth, maxHeight) = (maxHeight, maxWidth);

            float allowance = ConversionConstants.MARGIN_ALLOWANCE_PT;
            width = Math.Min(width, maxWidth + allowance);
            height = Math.Min(height, maxHeight + allowance);

            return (width, height);
        }

        /// <summary>
        /// 生成Fixed模式的页面尺寸
        /// </summary>
        /// <param name="options">PDF布局选项</param>
        /// <returns>页面尺寸</returns>
        public static PageSize GeneratePageSize(PdfLayoutOptions options)
        {
            var baseSize = options.PageSize switch
            {
                PdfPageSizeName.A0 => PageSizes.A0,
                PdfPageSizeName.A1 => PageSizes.A1,
                PdfPageSizeName.A2 => PageSizes.A2,
                PdfPageSizeName.A3 => PageSizes.A3,
                PdfPageSizeName.A4 => PageSizes.A4,
                PdfPageSizeName.A5 => PageSizes.A5,
                PdfPageSizeName.Letter => PageSizes.Letter,
                _ => PageSizes.A4
            };

            return options.IsLandscape
                ? new PageSize(baseSize.Height, baseSize.Width)
                : baseSize;
        }

        /// <summary>
        /// 检查是否应该应用ShowEntire()（Fixed模式的特殊处理）
        /// </summary>
        /// <param name="layout">布局选项</param>
        /// <param name="rowSpan">行跨度</param>
        /// <param name="height">高度</param>
        /// <param name="availableHeight">可用高度</param>
        /// <returns>是否应该应用ShowEntire()</returns>
        public static bool ShouldShowEntire(PdfLayoutOptions layout, int rowSpan, float height, float availableHeight)
        {
            return layout.PageMode == PdfPageMode.Fixed && rowSpan == 1 && height > 0 && height <= availableHeight;
        }
    }
}
