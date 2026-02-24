using QuestPDF.Fluent;
using QuestPDF.Helpers;
using QuestPDF.Infrastructure;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelToPdfConverter.Core.Models;

namespace ExcelToPdfConverter.Core
{
    public class PdfGenerator
    {
        static PdfGenerator()
        {
            // 设置社区版许可证，防止运行警告
            QuestPDF.Settings.License = LicenseType.Community;
        }

        public string GeneratePdf(TemplateData templateData, DataObject model)
        {
            using var stream = new MemoryStream();
            
            Document.Create(container =>
            {
                container.Page(page =>
                {
                    // 1. 设置页面基础属性
                    page.Margin(30);
                    // 绝大多数多列 Excel 报表建议使用 A4 横向
                    page.Size(PageSizes.A4.Landscape());

                    page.Content().Column(column =>
                {
                    // 1. 渲染悬浮图片（在表格上方）
                    var floatingImages = templateData.Images.Where(img => !img.IsEmbedded).ToList();
                    if (floatingImages.Any())
                    {
                        foreach (var image in floatingImages)
                        {
                            if (image.Data != null && image.Data.Length > 0)
                            {
                                // 尝试根据原始图片尺寸进行缩放，而不是固定尺寸
                                // 假设我们希望图片最大宽度为200，最大高度为150
                                float targetWidth = 200;
                                float targetHeight = 150;
                                float scale = 1f;

                                if (image.Width > 0 && image.Height > 0)
                                {
                                    scale = Math.Min(targetWidth / image.Width, targetHeight / image.Height);
                                }

                                column.Item()
                                    .AlignLeft() // 尝试左对齐
                                    .AlignTop() // 尝试顶对齐
                                    .Width(image.Width * scale) // 根据缩放后的宽度
                                    .Height(image.Height * scale) // 根据缩放后的高度
                                    .Image(image.Data);
                            }
                        }
                    }

                    // 2. 渲染表格
                    column.Item().Table(table =>
                    {
                        // 2. 动态定义列宽（核心：不再写死，而是使用从 Excel 解析到的宽度比例）
                        int columnCount = GetMaxColumnCount(templateData);
                        table.ColumnsDefinition(columns =>
                        {
                            for (int i = 0; i < columnCount; i++)
                            {
                                if (templateData.ColumnWidths != null && i < templateData.ColumnWidths.Count)
                                {
                                    // 使用 Excel 原始列宽作为权重
                                    columns.RelativeColumn(templateData.ColumnWidths[i]);
                                }
                                else
                                {
                                    columns.RelativeColumn(1);
                                }
                            }
                        });

                        // 3. 逐行渲染逻辑
                        for (int currentRowIndex = 0; currentRowIndex < templateData.Cells.Count; currentRowIndex++)
                        {
                            // 遵循 Saved Info: ## 开头为动态行，需要循环渲染 DynamicData
                            if (templateData.DynamicRowIndices.Contains(currentRowIndex))
                            {
                                if (model.DynamicData != null && model.DynamicData.Count > 0)
                                {
                                    foreach (var dynamicItem in model.DynamicData)
                                    {
                                        RenderSingleRow(table, templateData, currentRowIndex, dynamicItem, model.FixedData);
                                    }
                                }
                                // 如果没有动态数据，则不渲染该行模板
                            }
                            else
                            {
                                // 普通行（包含静态内容或 $$ 固定占位符）
                                RenderSingleRow(table, templateData, currentRowIndex, new Dictionary<string, object>(), model.FixedData);
                            }
                        }
                    });
                    });
                });
            }).GeneratePdf(stream);
            
            return Convert.ToBase64String(stream.ToArray());
        }

        /// <summary>
        /// 渲染单行内容，处理合并单元格和样式映射
        /// </summary>
        private void RenderSingleRow(TableDescriptor table, TemplateData templateData, int rowIndex, Dictionary<string, object> dynamicItem, Dictionary<string, object> fixedData)
        {
            var rowCells = templateData.Cells[rowIndex];

            for (int colIndex = 0; colIndex < rowCells.Count; colIndex++)
            {
                // 【关键修复】如果是合并单元格区域内的非起始单元格，必须跳过，否则会挤乱布局
                if (IsPartOfMergedRegionButNotStart(templateData, rowIndex, colIndex)) continue;

                var cellData = rowCells[colIndex];
                string content = ResolveCellContent(cellData, dynamicItem, fixedData);

                var cell = table.Cell();

                // 【关键修复】应用跨行跨列（这是标题居中、底部长框的关键）
                var region = templateData.MergedRegions.FirstOrDefault(r => r.StartRow == rowIndex && r.StartColumn == colIndex);
                if (region != null)
                {
                    uint colSpan = (uint)(region.EndColumn - region.StartColumn + 1);
                    uint rowSpan = (uint)(region.EndRow - region.StartRow + 1);
                    
                    if (colSpan > 1) cell.ColumnSpan(colSpan);
                    if (rowSpan > 1) cell.RowSpan(rowSpan);
                }

                // 检查该位置是否有嵌入的图片（扩大搜索范围）
                var embeddedImages = templateData.Images.Where(img => img.IsEmbedded).ToList();
                var image = embeddedImages.FirstOrDefault(img => 
                    (img.Row == rowIndex && img.Column == colIndex) ||  // 精确匹配
                    (img.Row == rowIndex && img.Column == colIndex + 1) ||  // 可能的列偏移
                    (img.Row == rowIndex && img.Column == colIndex - 1));   // 可能的列偏移
                
                // 调试信息：只在找到图片时输出
                cell.Element(container =>
                {
                    if (image != null && image.Data != null)
                    {
                        // 渲染图片
                        container.ApplyCellStylesAndImage(image.Data, cellData.Style);
                    }
                    else
                    {
                        // 渲染文本
                        container.ApplyCellStylesAndText(content, cellData.Style);
                    }
                });
            }
        }

        /// <summary>
        /// 解析占位符内容：支持 $$ (固定) 和 ## (动态)
        /// </summary>
        private string ResolveCellContent(CellData cell, Dictionary<string, object> dynamicItem, Dictionary<string, object> fixedData)
        {
            // 1. 处理动态行内的占位符 (##)
            if (cell.IsDynamicPlaceholder && dynamicItem.ContainsKey(cell.PlaceholderName))
                return dynamicItem[cell.PlaceholderName]?.ToString() ?? "";

            // 2. 处理固定占位符 ($$)
            if (cell.IsFixedPlaceholder && fixedData.ContainsKey(cell.PlaceholderName))
                return fixedData[cell.PlaceholderName]?.ToString() ?? "";

            // 3. 处理静态文本
            return cell.Text ?? "";
        }

        /// <summary>
        /// 检查指定单元格是否属于合并区域且不是合并的起始点
        /// </summary>
        private bool IsPartOfMergedRegionButNotStart(TemplateData data, int r, int c)
        {
            return data.MergedRegions.Any(region => 
                r >= region.StartRow && r <= region.EndRow && 
                c >= region.StartColumn && c <= region.EndColumn && 
                !(r == region.StartRow && c == region.StartColumn));
        }

        /// <summary>
        /// 获取模板中最大的列数，用于定义表格结构
        /// </summary>
        private int GetMaxColumnCount(TemplateData templateData)
        {
            return templateData.Cells.Any() ? templateData.Cells.Max(r => r.Count) : 1;
        }
    }
}