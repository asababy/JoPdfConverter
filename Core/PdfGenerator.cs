
using ExcelToPdfConverter.Core.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using Serilog;  // 添加Serilog引用
using System;
using System.IO;
using System.Linq;

namespace ExcelToPdfConverter.Core
{
    /// <summary>
    /// 转换常量类 - 集中管理PDF生成相关的常量
    /// </summary>
    public static class ConversionConstants
    {
        /// <summary>
        /// 每毫米对应的点数（QuestPDF使用点作为单位）
        /// </summary>
        public const float POINTS_PER_MM = 72f / 25.4f;  // 1mm = 2.835pt
        
        /// <summary>
        /// 每点对应的毫米数
        /// </summary>
        public const float MM_PER_POINT = 25.4f / 72f;
        
        /// <summary>
        /// 默认边距（毫米）
        /// </summary>
        public const float DEFAULT_MARGIN_MM = 10f;
        
        /// <summary>
        /// 默认边距（点）
        /// </summary>
        public const float DEFAULT_MARGIN_PT = DEFAULT_MARGIN_MM * POINTS_PER_MM;
        
        /// <summary>
        /// 最小内容尺寸（毫米）
        /// </summary>
        public const float MIN_CONTENT_SIZE_MM = 50f;
        
        /// <summary>
        /// 最小内容尺寸（点）
        /// </summary>
        public const float MIN_CONTENT_SIZE_PT = MIN_CONTENT_SIZE_MM * POINTS_PER_MM;
        
        /// <summary>
        /// 边距容差（毫米）
        /// </summary>
        public const float MARGIN_ALLOWANCE_MM = 20f;
        
        /// <summary>
        /// 边距容差（点）
        /// </summary>
        public const float MARGIN_ALLOWANCE_PT = MARGIN_ALLOWANCE_MM * POINTS_PER_MM;
    }

    public class PdfGenerator
    {
        private const float DefaultRowHeight = 12f;

        // ⭐ Fixed模式安全缓冲（生产经验值）
        private const float FixedSafetyPadding = 36f;

        static PdfGenerator()
        {
            QuestPDF.Settings.License = LicenseType.Community;
        }

        public string GeneratePdf(TemplateData data, PdfLayoutOptions? options = null)
        {
            try
            {
                Log.Debug("开始生成PDF，布局模式: {PageMode}", options?.PageMode ?? PdfLayoutOptions.Default.PageMode);
                
                using var ms = new MemoryStream();

                var layout = options ?? PdfLayoutOptions.Default;
                var contentSize = GetContentSize(layout, data);
                var pageSize = ResolvePageSize(layout, contentSize);

                Document.Create(doc =>
                {
                    doc.Page(page =>
                    {
                        page.Margin(0);
                        page.Size(pageSize);

                        page.Content().Element(container =>
                        {
                            var content = container;

                            if (layout.CenterContent)
                                content = content.AlignCenter();

                            if (layout.MarginLeft > 0) content = content.PaddingLeft(layout.MarginLeft);
                            if (layout.MarginRight > 0) content = content.PaddingRight(layout.MarginRight);
                            if (layout.MarginTop > 0) content = content.PaddingTop(layout.MarginTop);
                            if (layout.MarginBottom > 0) content = content.PaddingBottom(layout.MarginBottom);

                            content.Layers(layers =>
                            {
                                layers.PrimaryLayer().Element(container =>
                                {
                                    var tableContainer = container;

                                    tableContainer.Table(table =>
                                    {
                                        var reservedFooterHeight = layout.ShowPageNumbers ? 30f : 0f;
                                        var availableHeight = pageSize.Height
                                                            - layout.MarginTop
                                                            - layout.MarginBottom
                                                            - reservedFooterHeight;

                                        float pageWidth = pageSize.Width;
                                        float availableWidth = pageWidth - layout.MarginLeft - layout.MarginRight;
                                        float totalWidth = data.ColumnWidths.Sum();
                                        float scaleFactor = totalWidth > availableWidth ? availableWidth / totalWidth : 1f;
                                        int cols = data.ColumnWidths.Count;

                                        table.ColumnsDefinition(c =>
                                        {
                                        foreach (var w in data.ColumnWidths)
                                            c.ConstantColumn(w * scaleFactor);
                                    });

                                    int rowsCount = data.Cells.Count;

                                    (int? Start, int? End) NormalizeHeaderRange(int? startRow1Based, int? endRow1Based)
                                    {
                                        if (startRow1Based != null && startRow1Based.Value <= 0)
                                            startRow1Based = null;
                                        if (endRow1Based != null && endRow1Based.Value <= 0)
                                            endRow1Based = null;

                                        if (startRow1Based == null && endRow1Based == null)
                                            return (null, null);

                                        if (startRow1Based == null && endRow1Based != null)
                                            return (1, endRow1Based);

                                        if (startRow1Based != null && endRow1Based == null)
                                            return (startRow1Based, startRow1Based);

                                        return (startRow1Based, endRow1Based);
                                    }

                                    (int? Start, int? End) NormalizeFooterRange(int? startRow1Based, int? endRow1Based)
                                    {
                                        if (startRow1Based != null && startRow1Based.Value <= 0)
                                            startRow1Based = null;
                                        if (endRow1Based != null && endRow1Based.Value <= 0)
                                            endRow1Based = null;

                                        if (startRow1Based == null && endRow1Based == null)
                                            return (null, null);

                                        if (startRow1Based != null && endRow1Based == null)
                                            return (startRow1Based, rowsCount);

                                        if (startRow1Based == null && endRow1Based != null)
                                            return (endRow1Based, rowsCount);

                                        return (startRow1Based, endRow1Based);
                                    }

                                    var headerRange1 = NormalizeHeaderRange(layout.HeaderStartRow, layout.HeaderEndRow);
                                    var footerRange1 = NormalizeFooterRange(layout.FooterStartRow, layout.FooterEndRow);

                                    int Clamp1(int value)
                                    {
                                        if (rowsCount <= 0)
                                            return 0;
                                        return Math.Min(Math.Max(value, 0), rowsCount);
                                    }

                                    int? headerStart0 = headerRange1.Start != null ? Math.Min(headerRange1.Start.Value - 1, Math.Max(0, rowsCount - 1)) : null;
                                    int? headerEndExclusive = headerRange1.End != null ? Math.Min(headerRange1.End.Value, rowsCount) : null;
                                    int? footerStart0 = footerRange1.Start != null ? Math.Min(footerRange1.Start.Value - 1, Math.Max(0, rowsCount - 1)) : null;
                                    int? footerEndExclusive = footerRange1.End != null ? Math.Min(footerRange1.End.Value, rowsCount) : null;

                                    if (headerStart0 != null) headerStart0 = Clamp1(headerStart0.Value);
                                    if (headerEndExclusive != null) headerEndExclusive = Clamp1(headerEndExclusive.Value);
                                    if (footerStart0 != null) footerStart0 = Clamp1(footerStart0.Value);
                                    if (footerEndExclusive != null) footerEndExclusive = Clamp1(footerEndExclusive.Value);

                                    if (headerStart0 != null && headerEndExclusive != null && headerEndExclusive.Value <= headerStart0.Value)
                                    {
                                        headerEndExclusive = headerStart0.Value + 1;
                                    }
                                    if (footerStart0 != null && footerEndExclusive != null && footerEndExclusive.Value <= footerStart0.Value)
                                    {
                                        footerEndExclusive = footerStart0.Value + 1;
                                    }

                                    bool IsInRange(int row, int? start0, int? endExclusive)
                                    {
                                        return start0 != null && endExclusive != null && row >= start0.Value && row < endExclusive.Value;
                                    }

                                    void RenderRowRange(Func<QuestPDF.Elements.Table.ITableCellContainer> createCell, int startRowInclusive, int endRowExclusive)
                                    {
                                        for (int r = startRowInclusive; r < endRowExclusive && r < data.Cells.Count; r++)
                                        {
                                            if (createCell == null)
                                                return;

                                            var row = data.Cells[r];

                                            for (int c = 0; c < cols; c++)
                                            {
                                                if (IsMergedSkip(data, r, c))
                                                    continue;

                                                var cell = row[c];

                                                var region = data.MergedRegions
                                                    .FirstOrDefault(x =>
                                                    x.StartRow == r &&
                                                    x.StartColumn == c);

                                                var td = createCell();

                                                float height = Math.Max(GetRowHeight(data, r), 1f);
                                                int rowSpan = 1;

                                                bool? top = null;
                                                bool? right = null;
                                                bool? bottom = null;
                                                bool? left = null;

                                                if (region != null)
                                                {
                                                    int startCol = Math.Max(0, region.StartColumn);
                                                    int endCol = Math.Min(region.EndColumn, data.ColumnWidths.Count - 1);
                                                    int startRow = Math.Max(0, region.StartRow);
                                                    int endRow = Math.Min(region.EndRow, data.RowHeights.Count - 1);

                                                    // 处理列合并
                                                    int colSpan = Math.Max(1, endCol - startCol + 1);
                                                    td.ColumnSpan((uint)colSpan);

                                                    // 处理行合并
                                                    rowSpan = Math.Max(1, endRow - startRow + 1);
                                                    td.RowSpan((uint)rowSpan);

                                                    // 计算合并区域的总高度
                                                    height = 0;
                                                    for (int hr = startRow; hr <= endRow; hr++)
                                                    {
                                                        height += GetRowHeight(data, hr);
                                                    }

                                                    // 设置边框
                                                    top = HasTopBorder(data, startRow, startCol, endCol);
                                                    bottom = HasBottomBorder(data, endRow, startCol, endCol);
                                                    left = HasLeftBorder(data, startCol, startRow, endRow);
                                                    right = HasRightBorder(data, endCol, startRow, endRow);
                                                }

                                                td.Height(height)
                                                .ScaleToFit()
                                                .Element(e =>
                                                {
                                                    var content = e;
                                                    if (layout.PageMode == PdfPageMode.Fixed && rowSpan == 1 && height > 0 && height <= availableHeight)
                                                        content = content.ShowEntire();

                                                    content.ApplyCellStyle(cell.Style, top, right, bottom, left)
                                                    .Text(cell.Text)
                                                    .FontSize(cell.Style.FontSize)
                                                    .FontFamily(cell.Style.FontFamily);
                                                });
                                            }
                                        }
                                    }

                                    // 基本Header/Footer实现
                                    // 🔧 暂时回到基本实现，确保能正常工作
                                    
                                    if (headerStart0 != null && headerEndExclusive != null)
                                    {
                                        table.Header(header =>
                                        {
                                            RenderRowRange(() => header.Cell(), headerStart0.Value, headerEndExclusive.Value);
                                        });
                                    }

                                    if (footerStart0 != null && footerEndExclusive != null)
                                    {
                                        table.Footer(footer =>
                                        {
                                            RenderRowRange(() => footer.Cell(), footerStart0.Value, footerEndExclusive.Value);
                                        });
                                    }

                                    // 主体内容渲染：跳过Header和Footer行（避免重复显示）
                                    for (int r = 0; r < data.Cells.Count; r++)
                                    {
                                        if (IsInRange(r, headerStart0, headerEndExclusive) || IsInRange(r, footerStart0, footerEndExclusive))
                                            continue;

                                        RenderRowRange(() => table.Cell(), r, r + 1);
                                    }
                                });
                            });

                            layers.Layer().Element(layer =>
                            {
                                foreach (var img in data.Images.Where(i => i.IsEmbedded))
                                {
                                    if (img.Data == null)
                                        continue;

                                    layer.TranslateX(GetX(data, img))
                                        .TranslateY(GetY(data, img))
                                        .Width(img.Width)
                                        .Height(img.Height)
                                        .Image(img.Data);
                                }
                            });

                            layers.Layer().Element(layer =>
                            {
                                foreach (var img in data.Images.Where(i => !i.IsEmbedded))
                                {
                                    if (img.Data == null)
                                        continue;

                                    layer.TranslateX(GetX(data, img))
                                        .TranslateY(GetY(data, img))
                                        .Width(img.Width)
                                        .Height(img.Height)
                                        .Image(img.Data);
                                }
                            });
                        });
                    });

                    if (layout.ShowPageNumbers)
                    {
                        page.Footer()
                            .PaddingBottom(7)
                            .Element(footer =>
                            {
                                footer.AlignCenter()
                                    .Text(text =>
                                    {
                                        text.Span("Page ").FontSize(8).FontColor(Colors.Grey.Lighten1);
                                        text.CurrentPageNumber().FontSize(8).FontColor(Colors.Grey.Lighten1);
                                        text.Span(" of ").FontSize(8).FontColor(Colors.Grey.Lighten1);
                                        text.TotalPages().FontSize(8).FontColor(Colors.Grey.Lighten1);
                                    });
                            });
                    }
                });
            }).GeneratePdf(ms);

                Log.Debug("PDF生成成功，大小: {Size} bytes", ms.Length);
                return System.Convert.ToBase64String(ms.ToArray());
            }
            catch (Exception ex)
            {
                Log.Error(ex, "PDF生成失败，布局模式: {PageMode}", options?.PageMode ?? PdfLayoutOptions.Default.PageMode);
                throw;
            }
        }

        private static bool IsMergedSkip(TemplateData d, int r, int c)
        {
            return d.MergedRegions.Any(m =>
                // 处理所有合并区域（包括水平和垂直合并）
                r >= m.StartRow && r <= m.EndRow &&
                c >= m.StartColumn && c <= m.EndColumn &&
                // 跳过非左上角的单元格（避免重复渲染）
                !(r == m.StartRow && c == m.StartColumn));
        }

        private static float GetX(TemplateData d, ExcelImage img)
        {
            float x = 0;
            int columnsToSum = Math.Min(Math.Max(img.Column, 0), d.ColumnWidths.Count);
            for (int i = 0; i < columnsToSum; i++)
                x += d.ColumnWidths[i];

            return x + img.OffsetX;
        }

        private static float GetY(TemplateData d, ExcelImage img)
        {
            float y = 0;
            int rowsToSum = Math.Min(Math.Max(img.Row, 0), d.RowHeights.Count);
            for (int i = 0; i < rowsToSum; i++)
                y += d.RowHeights[i];

            return y + img.OffsetY;
        }

        private static float GetRowHeight(TemplateData d, int r)
        {
            if (r >= 0 && r < d.RowHeights.Count)
                return d.RowHeights[r];

            return DefaultRowHeight;
        }

        private static float GetRowSpanHeight(TemplateData d, int startRow, int endRow)
        {
            if (d.RowHeights.Count == 0)
                return DefaultRowHeight;

            int safeStart = Math.Max(0, startRow);
            int safeEnd = Math.Min(endRow, d.RowHeights.Count - 1);
            if (safeEnd < safeStart)
                return DefaultRowHeight;

            float total = 0;
            for (int i = safeStart; i <= safeEnd; i++)
                total += d.RowHeights[i];

            return total > 0 ? total : DefaultRowHeight;
        }

        private static CellStyle GetCellStyle(TemplateData d, int r, int c)
        {
            if (r < 0 || r >= d.Cells.Count)
                return new CellStyle();

            var row = d.Cells[r];
            if (c < 0 || c >= row.Count)
                return new CellStyle();

            return row[c].Style;
        }

        private static bool HasTopBorder(TemplateData d, int row, int startCol, int endCol)
        {
            if (endCol < startCol)
                return false;

            for (int c = startCol; c <= endCol; c++)
            {
                if (GetCellStyle(d, row, c).BorderTop != BorderStyle.None)
                    return true;
            }

            return false;
        }

        private static bool HasBottomBorder(TemplateData d, int row, int startCol, int endCol)
        {
            if (endCol < startCol)
                return false;

            for (int c = startCol; c <= endCol; c++)
            {
                if (GetCellStyle(d, row, c).BorderBottom != BorderStyle.None)
                    return true;
            }

            return false;
        }

        private static bool HasLeftBorder(TemplateData d, int col, int startRow, int endRow)
        {
            if (endRow < startRow)
                return false;

            for (int r = startRow; r <= endRow; r++)
            {
                if (GetCellStyle(d, r, col).BorderLeft != BorderStyle.None)
                    return true;
            }

            return false;
        }

        private static bool HasRightBorder(TemplateData d, int col, int startRow, int endRow)
        {
            if (endRow < startRow)
                return false;

            for (int r = startRow; r <= endRow; r++)
            {
                if (GetCellStyle(d, r, col).BorderRight != BorderStyle.None)
                    return true;
            }

            return false;
        }

        private (float Width, float Height) GetContentSize(PdfLayoutOptions options, TemplateData d)
        {
            float tableWidth = d.ColumnWidths.Sum();
            float tableHeight = d.RowHeights.Sum();

            bool hasContent = d.ColumnWidths.Any(w => w > 0) && d.RowHeights.Any(h => h > 0);
            float minSize = ConversionConstants.MIN_CONTENT_SIZE_PT;
            if (!hasContent)
                return (minSize, minSize);

            float maxRight = tableWidth;
            float maxBottom = tableHeight;

            foreach (var img in d.Images)
            {
                float x = GetX(d, img);
                float y = GetY(d, img);
                maxRight = Math.Max(maxRight, x + img.Width);
                maxBottom = Math.Max(maxBottom, y + img.Height);
            }

            float width = Math.Max(maxRight, minSize);
            float height = Math.Max(maxBottom, minSize);

            if (options.PageMode == PdfPageMode.Fixed)
            {
                float maxWidth;
                float maxHeight;

                switch (options.PageSizeName)
                {
                    case PdfPageSizeName.A3:
                        maxWidth = PageSizes.A3.Width;
                        maxHeight = PageSizes.A3.Height;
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

                if (options.Orientation == PdfOrientation.Landscape)
                    (maxWidth, maxHeight) = (maxHeight, maxWidth);

                float allowance = ConversionConstants.MARGIN_ALLOWANCE_PT;
                width = Math.Min(width, maxWidth + allowance);
                height = Math.Min(height, maxHeight + allowance);
            }

            return (width, height);
        }

        private static PageSize ResolvePageSize(PdfLayoutOptions options, (float Width, float Height) contentSize)
        {
            if (options.PageMode == PdfPageMode.ContentSize)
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

            var baseSize = options.PageSizeName switch
            {
                PdfPageSizeName.A3 => PageSizes.A3,
                PdfPageSizeName.A5 => PageSizes.A5,
                PdfPageSizeName.Letter => PageSizes.Letter,
                _ => PageSizes.A4
            };

            return options.Orientation == PdfOrientation.Landscape
                ? new PageSize(baseSize.Height, baseSize.Width)
                : baseSize;
        }
    }

    public enum PdfPageMode
    {
        ContentSize,
        Fixed
    }

    public enum PdfOrientation
    {
        Portrait,
        Landscape
    }

    public enum PdfPageSizeName
    {
        A4,
        A3,
        A5,
        Letter
    }

    public class PdfLayoutOptions
    {
        public static PdfLayoutOptions Default { get; } = new PdfLayoutOptions();

        public PdfPageMode PageMode { get; set; } = PdfPageMode.ContentSize;
        public PdfPageSizeName PageSizeName { get; set; } = PdfPageSizeName.A4;
        public PdfOrientation Orientation { get; set; } = PdfOrientation.Landscape;

        public float MarginTop { get; set; } = 18f;
        public float MarginBottom { get; set; } = 18f;
        public float MarginLeft { get; set; } = 0f;
        public float MarginRight { get; set; } = 0f;

        public bool CenterContent { get; set; } = true;
        public bool ShowPageNumbers { get; set; } = true;

        public int? HeaderStartRow { get; set; }
        public int? HeaderEndRow { get; set; }
        public int? FooterStartRow { get; set; }
        public int? FooterEndRow { get; set; }
    }
}
