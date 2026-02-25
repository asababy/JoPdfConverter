using ExcelToPdfConverter.Core.Models;
using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System;
using System.IO;
using System.Linq;

namespace ExcelToPdfConverter.Core
{
    public class PdfGenerator
    {
        private const float DefaultRowHeight = 12f;

        static PdfGenerator()
        {
            QuestPDF.Settings.License = LicenseType.Community;
        }

        public string GeneratePdf(TemplateData data, PdfLayoutOptions? options = null)
        {
            using var ms = new MemoryStream();

            var contentSize = GetContentSize(data);
            var layout = options ?? PdfLayoutOptions.Default;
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
                            content = content.AlignCenter();    // 左右居中

                        if (layout.MarginLeft > 0) content = content.PaddingLeft(layout.MarginLeft);
                        if (layout.MarginRight > 0) content = content.PaddingRight(layout.MarginRight);
                        if (layout.MarginTop > 0) content = content.PaddingTop(layout.MarginTop);
                        if (layout.MarginBottom > 0) content = content.PaddingBottom(layout.MarginBottom);

                        content.Layers(layers =>
                        {
                            layers.PrimaryLayer().Element(container =>
                            {
                                container.Table(table =>
                                {
                                    // 根据页面大小自动计算合适的表格宽度
                                    float pageWidth = pageSize.Width;
                                    float maxTableWidth = pageWidth * 0.92f; // 页面宽度的90%
                                    float totalWidth = data.ColumnWidths.Sum();
                                    float scaleFactor = totalWidth > maxTableWidth ? maxTableWidth / totalWidth : 1f;
                                    int cols = data.ColumnWidths.Count;
                                    
                                    table.ColumnsDefinition(c =>
                                    {
                                        foreach (var w in data.ColumnWidths)
                                            c.ConstantColumn(w * scaleFactor);
                                    });

                                    for (int r = 0; r < data.Cells.Count; r++)
                                    {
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

                                            var td = table.Cell();

                                            float height = Math.Max(GetRowHeight(data, r), 1f);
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

                                                int colSpan = Math.Max(1, endCol - startCol + 1);
                                                int rowSpan = Math.Max(1, endRow - startRow + 1);

                                                td.ColumnSpan((uint)colSpan);
                                                td.RowSpan((uint)rowSpan);

                                                height = Math.Max(GetRowSpanHeight(data, startRow, endRow), 1f);
                                                top = HasTopBorder(data, startRow, startCol, endCol);
                                                bottom = HasBottomBorder(data, endRow, startCol, endCol);
                                                left = HasLeftBorder(data, startCol, startRow, endRow);
                                                right = HasRightBorder(data, endCol, startRow, endRow);
                                            }

                                            td.Height(height)
                                              .ScaleToFit()
                                              .Element(e =>
                                              {
                                                  e.ApplyCellStyle(cell.Style, top, right, bottom, left)
                                                   .Text(cell.Text)
                                                   .FontSize(cell.Style.FontSize)
                                                   .FontFamily(cell.Style.FontFamily);
                                              });
                                        }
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

            return System.Convert.ToBase64String(ms.ToArray());
        }

        bool IsMergedSkip(TemplateData d, int r, int c)
        {
            return d.MergedRegions.Any(m =>
                r >= m.StartRow &&
                r <= m.EndRow &&
                c >= m.StartColumn &&
                c <= m.EndColumn &&
                !(r == m.StartRow && c == m.StartColumn));
        }

        float GetX(TemplateData d, ExcelImage img)
        {
            float x = 0;
            int columnsToSum = Math.Min(Math.Max(img.Column, 0), d.ColumnWidths.Count);
            for (int i = 0; i < columnsToSum; i++)
                x += d.ColumnWidths[i];

            return x + img.OffsetX;
        }

        float GetY(TemplateData d, ExcelImage img)
        {
            float y = 0;
            int rowsToSum = Math.Min(Math.Max(img.Row, 0), d.RowHeights.Count);
            for (int i = 0; i < rowsToSum; i++)
                y += d.RowHeights[i];

            return y + img.OffsetY;
        }

        float GetRowHeight(TemplateData d, int r)
        {
            if (r >= 0 && r < d.RowHeights.Count)
                return d.RowHeights[r];

            return DefaultRowHeight;
        }

        float GetRowSpanHeight(TemplateData d, int startRow, int endRow)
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

        CellStyle GetCellStyle(TemplateData d, int r, int c)
        {
            if (r < 0 || r >= d.Cells.Count)
                return new CellStyle();

            var row = d.Cells[r];
            if (c < 0 || c >= row.Count)
                return new CellStyle();

            return row[c].Style;
        }

        bool HasTopBorder(TemplateData d, int row, int startCol, int endCol)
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

        bool HasBottomBorder(TemplateData d, int row, int startCol, int endCol)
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

        bool HasLeftBorder(TemplateData d, int col, int startRow, int endRow)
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

        bool HasRightBorder(TemplateData d, int col, int startRow, int endRow)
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

        (float Width, float Height) GetContentSize(TemplateData d)
        {
            float tableWidth = d.ColumnWidths.Sum();
            float tableHeight = d.RowHeights.Sum();

            float maxRight = tableWidth;
            float maxBottom = tableHeight;

            foreach (var img in d.Images)
            {
                float x = GetX(d, img);
                float y = GetY(d, img);
                maxRight = Math.Max(maxRight, x + img.Width);
                maxBottom = Math.Max(maxBottom, y + img.Height);
            }

            // 修复：只有当内容确实为空时才使用默认A4尺寸
            // 否则使用实际内容尺寸，确保ContentSize模式下不会分页
            float width = maxRight > 0 ? maxRight : 100; // 使用较小的默认值
            float height = maxBottom > 0 ? maxBottom : 100; // 使用较小的默认值

            return (width, height);
        }

        PageSize ResolvePageSize(PdfLayoutOptions options, (float Width, float Height) contentSize)
        {
            if (options.PageMode == PdfPageMode.ContentSize)
            {
                // --- ContentSize 模式：必须确保页面比内容大 ---
                
                // 1. 基础宽高累加
                float width = contentSize.Width + options.MarginLeft + options.MarginRight;
                float height = contentSize.Height + options.MarginTop + options.MarginBottom;

                // 2. 关键：区分组件占位
                // 如果开启了页脚，必须额外预留约 25-30pt，否则 Table 尾部会因避让页脚而分页
                if (options.ShowPageNumbers)
                {
                    height += 30f; 
                }

                // 3. 容错 Buffer
                // 增加 10pt 的安全高度，解决因边框微调或舍入误差导致的强制分页
                return new PageSize(width + 5f, height + 10f);
            }
            else
            {
                // --- Fixed 模式：严格遵循纸张标准 ---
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
    }
}
