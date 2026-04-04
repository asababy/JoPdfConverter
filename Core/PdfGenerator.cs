
using JoPdfConverter.Core.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using Serilog;  // 添加Serilog引用
using System;
using System.IO;
using System.Linq;
using JoPdfConverter.Models.Core;

namespace JoPdfConverter.Core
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

        static PdfGenerator()
        {
            QuestPDF.Settings.License = LicenseType.Community;
            QuestPDF.Settings.EnableDebugging = true; // 启用调试信息
        }

        /// <summary>
        /// 外部入口：智能PDF生成，支持自动降级和错误恢复
        /// </summary>
        public string GeneratePdf(TemplateData data, PdfLayoutOptions? options = null)
        {
            var layout = options ?? PdfLayoutOptions.Default;
            
            // 非ContentSize模式直接生成
            if (layout.PageMode != PdfPageMode.ContentSize)
                return GeneratePdfInternal(data, layout);

            // ContentSize模式：先尝试单页，失败时智能降级
            try
            {
                Log.Debug("尝试ContentSize单页模式生成PDF");
                var singlePageLayout = CreateLayoutWithOptions(layout, false);
                return GeneratePdfInternal(data, singlePageLayout);
            }
            catch (QuestPDF.Drawing.Exceptions.DocumentLayoutException ex)
            {
                Log.Warning(ex, "ContentSize单页模式失败，自动降级为LongPage分页模式");
                
                try
                {
                    var longPageLayout = CreateLayoutWithOptions(layout, true);
                    return GeneratePdfInternal(data, longPageLayout);
                }
                catch (Exception fallbackEx)
                {
                    Log.Error(fallbackEx, "LongPage模式也失败，尝试Fixed模式作为最后手段");
                    
                    var fixedLayout = new PdfLayoutOptions
                    {
                        PageMode = PdfPageMode.Fixed,
                        PageSize = layout.PageSize,
                        IsLandscape = layout.IsLandscape,
                        MarginLeft = layout.MarginLeft,
                        MarginRight = layout.MarginRight,
                        MarginTop = layout.MarginTop,
                        MarginBottom = layout.MarginBottom,
                        CenterContent = layout.CenterContent,
                        ShowPageNumbers = layout.ShowPageNumbers,
                        FloatingIconScale = layout.FloatingIconScale,
                        HeaderStartRow = layout.HeaderStartRow,
                        HeaderEndRow = layout.HeaderEndRow,
                        FooterStartRow = layout.FooterStartRow,
                        FooterEndRow = layout.FooterEndRow
                    };
                    
                    return GeneratePdfInternal(data, fixedLayout);
                }
            }
        }

        /// <summary>
        /// 创建带有指定LongPageMode选项的布局配置副本
        /// </summary>
        private static PdfLayoutOptions CreateLayoutWithOptions(PdfLayoutOptions original, bool longPageMode)
        {
            return new PdfLayoutOptions
            {
                PageMode = original.PageMode,
                PageSize = original.PageSize,
                IsLandscape = original.IsLandscape,
                LongPageMode = longPageMode,
                MarginTop = original.MarginTop,
                MarginBottom = original.MarginBottom,
                MarginLeft = original.MarginLeft,
                MarginRight = original.MarginRight,
                CenterContent = original.CenterContent,
                ShowPageNumbers = original.ShowPageNumbers,
                FloatingIconScale = original.FloatingIconScale,
                HeaderStartRow = original.HeaderStartRow,
                HeaderEndRow = original.HeaderEndRow,
                FooterStartRow = original.FooterStartRow,
                FooterEndRow = original.FooterEndRow
            };
        }

        /// <summary>
        /// 内部PDF生成实现
        /// </summary>
        private string GeneratePdfInternal(TemplateData data, PdfLayoutOptions layout)
        {
            try
            {
                Log.Debug("开始生成PDF，布局模式: {PageMode}, LongPage模式: {LongPageMode}, 数据行数: {RowCount}", 
                    layout.PageMode, layout.LongPageMode, data.Cells.Count);
                
                // 对于大数据量，添加进度监控
                if (data.Cells.Count > 1000)
                {
                    Log.Information("处理大数据量文件，行数: {RowCount}，可能需要较长时间", data.Cells.Count);
                }
                
                using var ms = new MemoryStream();

                var contentSize = GetContentSize(layout, data);
                var pageSize = ResolvePageSize(layout, contentSize);

                // 对于大数据量，设置超时保护
                var timeout = data.Cells.Count > 1000 ? TimeSpan.FromMinutes(10) : TimeSpan.FromMinutes(5);
                var startTime = DateTime.Now;

                Log.Debug("开始PDF文档生成，预计超时时间: {TimeoutMinutes}分钟", timeout.TotalMinutes);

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
                                float pageWidth = pageSize.Width;
                                float availableWidth = pageWidth - layout.MarginLeft - layout.MarginRight;
                                float totalWidth = data.ColumnWidths.Sum();

                                // Fixed模式模拟Excel“按页宽缩放”：
                                // 一旦超出页宽，整张表按统一比例缩小，随后再根据缩小后的高度自动分页。
                                float sheetScaleFactor = layout.PageMode == PdfPageMode.Fixed && totalWidth > availableWidth
                                    ? availableWidth / totalWidth
                                    : 1f;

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

                                        int cols = data.ColumnWidths.Count;

                                        table.ColumnsDefinition(c =>
                                        {
                                        foreach (var w in data.ColumnWidths)
                                            c.ConstantColumn(w * sheetScaleFactor);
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
                                        // 对于大数据量，添加进度监控
                                        int totalRows = endRowExclusive - startRowInclusive;
                                        bool isLargeDataSet = totalRows > 1000;
                                        
                                        for (int r = startRowInclusive; r < endRowExclusive && r < data.Cells.Count; r++)
                                        {
                                            // 每处理500行记录一次进度（仅对大数据量）
                                            if (isLargeDataSet && r % 500 == 0)
                                            {
                                                Log.Debug("PDF生成进度: {CurrentRow}/{TotalRows} ({Progress:P1})", 
                                                    r - startRowInclusive, totalRows, (double)(r - startRowInclusive) / totalRows);
                                                
                                                // 强制垃圾回收，释放内存
                                                if (r % 1000 == 0)
                                                {
                                                    GC.Collect();
                                                    GC.WaitForPendingFinalizers();
                                                }
                                            }
                                            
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

                                                float height = Math.Max(GetRowHeight(data, r) * sheetScaleFactor, 1f);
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
                                                        height += GetRowHeight(data, hr) * sheetScaleFactor;
                                                    }

                                                    // 设置边框
                                                    top = HasTopBorder(data, startRow, startCol, endCol);
                                                    bottom = HasBottomBorder(data, endRow, startCol, endCol);
                                                    left = HasLeftBorder(data, startCol, startRow, endRow);
                                                    right = HasRightBorder(data, endCol, startRow, endRow);
                                                }

                                                td.Element(e =>
                                                {
                                                    string cellText = cell.Text ?? string.Empty;
                                                    bool keepSingleLine = !cell.Style.WrapText && !HasExplicitLineBreak(cell.Text);
                                                    float fontSize = layout.PageMode == PdfPageMode.ContentSize
                                                        ? cell.Style.FontSize
                                                        : Math.Max(cell.Style.FontSize * sheetScaleFactor, 1f);

                                                    if (layout.PageMode == PdfPageMode.Fixed && keepSingleLine)
                                                        fontSize = Math.Max(fontSize * 0.92f, 1f);

                                                    // Fixed模式下不要缩放文本去“硬塞”剩余空间，否则页尾最后一行会被压成极细的一条。
                                                    // 改为保留Excel行高，让整行在放不下时自然换到下一页。
                                                    if (layout.PageMode == PdfPageMode.ContentSize)
                                                    {
                                                        e.ApplyCellStyle(cell.Style, top, right, bottom, left)
                                                         .Text(text =>
                                                         {
                                                             var span = text.Span(cellText)
                                                                 .FontSize(fontSize)
                                                                 .FontFamily(cell.Style.FontFamily)
                                                                 .LineHeight(1.2f);

                                                             if (cell.Style.IsBold) span = span.Bold();
                                                             if (cell.Style.IsItalic) span = span.Italic();
                                                             if (cell.Style.IsUnderline) span = span.Underline();
                                                         });
                                                    }
                                                    else
                                                    {
                                                        var styledContainer = e;

                                                        // Fixed模式下，普通单行（非跨行合并）不允许被拆到两页。
                                                        // 如果当前页剩余空间不够，就整行挪到下一页，贴近Excel打印行为。
                                                        if (GenerateFixedModePages.ShouldShowEntire(layout, rowSpan, height, availableHeight))
                                                            styledContainer = styledContainer.ShowEntire();

                                                        styledContainer = styledContainer.MinHeight(height)
                                                            .ApplyCellStyle(cell.Style, top, right, bottom, left);

                                                        if (keepSingleLine)
                                                            styledContainer = styledContainer.ScaleToFit();

                                                        styledContainer.Text(text =>
                                                        {
                                                            var span = text.Span(cellText)
                                                                .FontSize(fontSize)
                                                                .FontFamily(cell.Style.FontFamily)
                                                                .LineHeight(1.2f);

                                                            if (cell.Style.IsBold) span = span.Bold();
                                                            if (cell.Style.IsItalic) span = span.Italic();
                                                            if (cell.Style.IsUnderline) span = span.Underline();
                                                        });
                                                    }
                                                });
                                            }
                                        }
                                    }

                                    // 基本Header/Footer实现                                    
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

                                    layer.TranslateX(GetX(data, img) * sheetScaleFactor)
                                        .TranslateY(GetY(data, img) * sheetScaleFactor)
                                        .Width(img.Width * sheetScaleFactor)
                                        .Height(img.Height * sheetScaleFactor)
                                        .Image(img.Data);
                                }
                            });

                            layers.Layer().Element(layer =>
                            {
                                foreach (var img in data.Images.Where(i => !i.IsEmbedded))
                                {
                                    if (img.Data == null)
                                        continue;

                                    layer.TranslateX(GetX(data, img) * sheetScaleFactor)
                                        .TranslateY(GetY(data, img) * sheetScaleFactor)
                                        .Width(img.Width * sheetScaleFactor * layout.FloatingIconScale)
                                        .Height(img.Height * sheetScaleFactor * layout.FloatingIconScale)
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
                Log.Error(ex, "PDF生成失败，布局模式: {PageMode}, LongPage模式: {LongPageMode}", 
                    layout.PageMode, layout.LongPageMode);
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

        private static bool HasExplicitLineBreak(string? text)
        {
            return !string.IsNullOrEmpty(text) &&
                   (text.Contains('\n') || text.Contains('\r'));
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

            // 智能内容复杂度分析
            AnalyzeContentComplexity(d, width, height, options);

            if (options.PageMode == PdfPageMode.Fixed)
            {
                return GenerateFixedModePages.ApplyFixedSizeLimits(options, width, height);
            }

            return (width, height);
        }

        /// <summary>
        /// 智能分析内容复杂度，提供模式选择建议
        /// </summary>
        private static void AnalyzeContentComplexity(TemplateData d, float width, float height, PdfLayoutOptions options)
        {
            if (options.PageMode != PdfPageMode.ContentSize)
                return;

            // 计算内容复杂度指标
            int rowCount = d.Cells.Count;
            int colCount = d.ColumnWidths.Count;
            float avgRowHeight = rowCount > 0 ? height / rowCount : 0;
            float avgColWidth = colCount > 0 ? width / colCount : 0;
            
            // 估算内容密度（字符数/面积）
            int totalChars = d.Cells.Sum(row => row.Sum(cell => cell.Text?.Length ?? 0));
            float contentArea = width * height;
            float density = contentArea > 0 ? totalChars / contentArea : 0;

            // 基于实际内容尺寸的智能建议
            if (height > 10000) // 超高内容
            {
                Log.Information("检测到超高内容({Height:F1}pt)，建议使用Fixed模式以获得稳定分页", height);
            }
            else if (width > 800) // 超宽内容
            {
                Log.Information("检测到超宽内容({Width:F1}pt)，建议使用A3横向页面", width);
            }
            else if (rowCount > 200 && avgRowHeight < 15) // 大量窄行
            {
                Log.Information("检测到大量行数据({RowCount}行)，建议使用Fixed模式", rowCount);
            }
            else if (colCount > 15 && avgColWidth < 50) // 大量窄列
            {
                Log.Information("检测到复杂表格结构({ColCount}列)，建议使用A3横向", colCount);
            }
            else if (density > 0.01) // 高密度内容
            {
                Log.Information("检测到高密度内容，建议使用Fixed模式以避免布局冲突");
            }

            Log.Debug("内容分析: {RowCount}行 x {ColCount}列, 尺寸: {Width:F1}x{Height:F1}pt, 密度: {Density:F4}", 
                rowCount, colCount, width, height, density);
        }

        private static PageSize ResolvePageSize(PdfLayoutOptions options, (float Width, float Height) contentSize)
        {
            if (options.PageMode == PdfPageMode.ContentSize)
            {
                return GenerateContentSizePage.GeneratePageSize(options, contentSize);
            }

            return GenerateFixedModePages.GeneratePageSize(options);
        }
    }


}
