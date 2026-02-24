using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Helpers;

namespace ExcelToPdfConverter.Core
{
    public class TemplateAnalyzer
    {
        public string GenerateQuestPdfCode(TemplateData templateData)
        {
            StringBuilder codeBuilder = new StringBuilder();
            
            // 添加完整的类结构
            codeBuilder.AppendLine("using System;");
            codeBuilder.AppendLine("using System.Collections.Generic;");
            codeBuilder.AppendLine("using System.IO;");
            codeBuilder.AppendLine("using System.Linq;");
            codeBuilder.AppendLine("using QuestPDF.Elements;");
            codeBuilder.AppendLine("using QuestPDF.Fluent;");
            codeBuilder.AppendLine("using QuestPDF.Helpers;");
            codeBuilder.AppendLine("using QuestPDF.Infrastructure;");
            codeBuilder.AppendLine();
            
            // 生成数据模型类
            GenerateDataModelClasses(codeBuilder, templateData);
            
            // 生成PDF服务类
            codeBuilder.AppendLine("public static class ExcelToPdfService");
            codeBuilder.AppendLine("{");
            codeBuilder.AppendLine("    static ExcelToPdfService()");
            codeBuilder.AppendLine("    {");
            codeBuilder.AppendLine("        QuestPDF.Settings.License = LicenseType.Community;");
            codeBuilder.AppendLine("    }");
            codeBuilder.AppendLine();
            
            // 生成主方法
            codeBuilder.AppendLine("    public static byte[] GeneratePdf(YourDataModel data)");
            codeBuilder.AppendLine("    {");
            codeBuilder.AppendLine("        if (data == null)");
            codeBuilder.AppendLine("            throw new ArgumentException(\"数据不能为空\");");
            codeBuilder.AppendLine();
            codeBuilder.AppendLine("        try");
            codeBuilder.AppendLine("        {");
            codeBuilder.AppendLine("            var document = Document.Create(container =>");
            codeBuilder.AppendLine("            {");
            codeBuilder.AppendLine("                container.Page(page =>");
            codeBuilder.AppendLine("                {");
            codeBuilder.AppendLine("                    page.Size(PageSizes.A4);");
            codeBuilder.AppendLine("                    page.Margin(1, Unit.Centimetre);");
            codeBuilder.AppendLine("                    page.PageColor(Colors.White);");
            codeBuilder.AppendLine("                    page.DefaultTextStyle(x => x.FontSize(10).FontFamily(Fonts.Calibri));");
            codeBuilder.AppendLine();
            
            // 生成页面内容
            GeneratePageContent(codeBuilder, templateData);
            
            codeBuilder.AppendLine("                });");
            codeBuilder.AppendLine("            });");
            codeBuilder.AppendLine();
            codeBuilder.AppendLine("            return document.GeneratePdf();");
            codeBuilder.AppendLine("        }");
            codeBuilder.AppendLine("        catch (Exception ex)");
            codeBuilder.AppendLine("        {");
            codeBuilder.AppendLine("            throw new InvalidOperationException($\"PDF生成失败: {ex.Message}\");");
            codeBuilder.AppendLine("        }");
            codeBuilder.AppendLine("    }");
            codeBuilder.AppendLine("}");
            
            return codeBuilder.ToString();
        }

        private void GenerateDataModelClasses(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("// 数据模型类");
            codeBuilder.AppendLine("public class YourDataModel");
            codeBuilder.AppendLine("{");
            
            // 根据固定占位符生成属性
            foreach (var placeholder in templateData.FixedPlaceholders)
            {
                string propertyName = char.ToUpper(placeholder.Key[0]) + placeholder.Key.Substring(1);
                codeBuilder.AppendLine($"    public string {propertyName} {{ get; set; }}");
            }
            
            codeBuilder.AppendLine();
            codeBuilder.AppendLine("    public List<DetailItem> Details { get; set; } = new List<DetailItem>();");
            codeBuilder.AppendLine("}");
            codeBuilder.AppendLine();
            
            // 生成明细项类
            codeBuilder.AppendLine("public class DetailItem");
            codeBuilder.AppendLine("{");
            
            // 根据动态占位符生成属性
            var dynamicPlaceholders = templateData.DynamicPlaceholders.Keys.ToList();
            foreach (var placeholder in dynamicPlaceholders)
            {
                string propertyName = char.ToUpper(placeholder[0]) + placeholder.Substring(1);
                codeBuilder.AppendLine($"    public string {propertyName} {{ get; set; }}");
            }
            
            codeBuilder.AppendLine("}");
            codeBuilder.AppendLine();
        }

        private void GeneratePageContent(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("                    page.Content()");
            codeBuilder.AppendLine("                        .PaddingVertical(0.5f, Unit.Centimetre)");
            codeBuilder.AppendLine("                        .Column(column =>");
            codeBuilder.AppendLine("                        {");
            
            // 生成固定内容
            GenerateFixedContent(codeBuilder, templateData);
            
            // 生成表格内容
            codeBuilder.AppendLine("                            // 明细数据表格");
            codeBuilder.AppendLine("                            column.Item().PaddingTop(0.3f, Unit.Centimetre);");
            codeBuilder.AppendLine("                            column.Item().Table(table =>");
            codeBuilder.AppendLine("                            {");
            
            // 生成表格列定义
            GenerateTableColumns(codeBuilder, templateData);
            
            // 生成表头
            GenerateTableHeader(codeBuilder, templateData);
            
            // 生成数据行
            GenerateTableDataRows(codeBuilder, templateData);
            
            codeBuilder.AppendLine("                            });");
            codeBuilder.AppendLine("                        });");
            codeBuilder.AppendLine();
            codeBuilder.AppendLine("                    page.Footer()");
            codeBuilder.AppendLine("                        .AlignCenter()");
            codeBuilder.AppendLine("                        .Text(x =>");
            codeBuilder.AppendLine("                        {");
            codeBuilder.AppendLine("                            x.Span(\"第 \");");
            codeBuilder.AppendLine("                            x.CurrentPageNumber();");
            codeBuilder.AppendLine("                            x.Span(\" 页，共 \");");
            codeBuilder.AppendLine("                            x.TotalPages();");
            codeBuilder.AppendLine("                            x.Span(\" 页\");");
            codeBuilder.AppendLine("                        });");
        }

        private void GenerateFixedContent(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("                            // 基本信息");
            
            // 找到包含固定占位符的行
            var fixedRows = new List<int>();
            for (int i = 0; i < templateData.Cells.Count; i++)
            {
                var row = templateData.Cells[i];
                if (row.Any(cell => cell.IsFixedPlaceholder))
                {
                    fixedRows.Add(i);
                }
            }
            
            // 生成固定内容的行
            foreach (int rowIndex in fixedRows)
            {
                var rowCells = templateData.Cells[rowIndex];
                codeBuilder.AppendLine($"                            column.Item().Row(row =>");
                codeBuilder.AppendLine("                            {");
                
                for (int colIndex = 0; colIndex < rowCells.Count; colIndex++)
                {
                    var cell = rowCells[colIndex];
                    if (cell.IsFixedPlaceholder)
                    {
                        string propertyName = char.ToUpper(cell.PlaceholderName[0]) + cell.PlaceholderName.Substring(1);
                        codeBuilder.AppendLine($"                                row.RelativeItem().Element(elem =>");
                        codeBuilder.AppendLine("                                {");
                        GenerateCellStyleCode(codeBuilder, cell.Style);
                        string displayText = cell.Text.Replace("$$", "");
                        codeBuilder.AppendLine($"                                    elem.Text(\"{displayText}: {{data.{propertyName}}}\");");
                        codeBuilder.AppendLine("                                });");
                    }
                    else if (!string.IsNullOrWhiteSpace(cell.Text))
                    {
                        codeBuilder.AppendLine($"                                row.RelativeItem().Element(elem =>");
                        codeBuilder.AppendLine("                                {");
                        GenerateCellStyleCode(codeBuilder, cell.Style);
                        codeBuilder.AppendLine($"                                    elem.Text(\"{cell.Text}\");");
                        codeBuilder.AppendLine("                                });");
                    }
                }
                
                codeBuilder.AppendLine("                            });");
            }
        }

        private void GenerateTableColumns(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("                                // 定义表格列");
            codeBuilder.AppendLine("                                table.ColumnsDefinition(columns =>");
            codeBuilder.AppendLine("                                {");
            
            // 找到动态行的列数
            int dynamicColumns = 0;
            foreach (int rowIndex in templateData.DynamicRowIndices)
            {
                if (rowIndex < templateData.Cells.Count)
                {
                    dynamicColumns = Math.Max(dynamicColumns, templateData.Cells[rowIndex].Count);
                }
            }
            
            // 为每列生成相对宽度
            for (int i = 0; i < dynamicColumns; i++)
            {
                codeBuilder.AppendLine($"                                    columns.RelativeColumn();");
            }
            
            codeBuilder.AppendLine("                                });");
        }

        private void GenerateTableHeader(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("                                // 表头");
            codeBuilder.AppendLine("                                table.Header(header =>");
            codeBuilder.AppendLine("                                {");
            
            // 找到动态行作为表头模板
            if (templateData.DynamicRowIndices.Any())
            {
                int headerRowIndex = templateData.DynamicRowIndices.First();
                if (headerRowIndex < templateData.Cells.Count)
                {
                    var headerCells = templateData.Cells[headerRowIndex];
                    for (int i = 0; i < headerCells.Count; i++)
                    {
                        var cell = headerCells[i];
                        string headerText = cell.IsStaticValue ? cell.Text : 
                                        cell.IsDynamicPlaceholder ? cell.PlaceholderName : "";
                        codeBuilder.AppendLine($"                                    header.Cell().Element(CellStyle).Text(\"{headerText}\").FontSize(7).Bold();");
                    }
                }
            }
            
            codeBuilder.AppendLine("                                });");
        }

        private void GenerateTableDataRows(StringBuilder codeBuilder, TemplateData templateData)
        {
            codeBuilder.AppendLine("                                // 数据行");
            codeBuilder.AppendLine("                                if (data.Details != null)");
            codeBuilder.AppendLine("                                {");
            codeBuilder.AppendLine("                                    for (int i = 0; i < data.Details.Count; i++)");
            codeBuilder.AppendLine("                                    {");
            codeBuilder.AppendLine("                                        var detail = data.Details[i];");
            codeBuilder.AppendLine("                                        table.Cell().Element(CellStyle).Text((i + 1).ToString()).FontSize(7);");
            
            // 根据动态占位符生成数据行
            var dynamicPlaceholders = templateData.DynamicPlaceholders.Keys.ToList();
            foreach (var placeholder in dynamicPlaceholders)
            {
                string propertyName = char.ToUpper(placeholder[0]) + placeholder.Substring(1);
                codeBuilder.AppendLine($"                                        table.Cell().Element(CellStyle).Text(detail.{propertyName} ?? \"\").FontSize(7);");
            }
            
            codeBuilder.AppendLine("                                    }");
            codeBuilder.AppendLine("                                }");
            codeBuilder.AppendLine();
            codeBuilder.AppendLine("                                // 单元格样式");
            codeBuilder.AppendLine("                                static IContainer CellStyle(IContainer container)");
            codeBuilder.AppendLine("                                {");
            codeBuilder.AppendLine("                                    return container");
            codeBuilder.AppendLine("                                        .Border(1)");
            codeBuilder.AppendLine("                                        .BorderColor(Colors.Grey.Lighten2)");
            codeBuilder.AppendLine("                                        .Padding(2)");
            codeBuilder.AppendLine("                                        .AlignCenter()");
            codeBuilder.AppendLine("                                        .AlignMiddle();");
            codeBuilder.AppendLine("                                }");
        }

        public void GenerateCellStyleCode(StringBuilder codeBuilder, CellStyle style)
        {
            // 背景色
            if (style.BackgroundColor != System.Drawing.Color.Transparent)
            {
                string hexColor = StyleConverter.ConvertToHexColor(style.BackgroundColor);
                codeBuilder.AppendLine($"                                    elem.Background(\"{hexColor}\");");
            }
            
            // 边框样式
            if (style.BorderTop != Core.Models.BorderStyle.None ||
                style.BorderBottom != Core.Models.BorderStyle.None ||
                style.BorderLeft != Core.Models.BorderStyle.None ||
                style.BorderRight != Core.Models.BorderStyle.None)
            {
                codeBuilder.AppendLine("                                    elem.Border(1);");
                codeBuilder.AppendLine("                                    elem.BorderColor(Colors.Black);");
            }
            
            // 对齐方式
            string verticalAlign = StyleConverter.ConvertToQuestPdfVerticalAlignment(style.VerticalAlignment);
            if (!string.IsNullOrEmpty(verticalAlign))
            {
                codeBuilder.AppendLine($"                                    elem.{verticalAlign};");
            }
            
            // 字体样式
            codeBuilder.AppendLine("                                    elem.Text(text =>");
            codeBuilder.AppendLine("                                    {");
            
            if (style.IsBold)
                codeBuilder.AppendLine("                                        text.Bold();");
            
            if (style.IsItalic)
                codeBuilder.AppendLine("                                        text.Italic();");
            
            if (style.IsUnderline)
                codeBuilder.AppendLine("                                        text.Underline();");
            
            codeBuilder.AppendLine($"                                        text.FontSize({style.FontSize});");
            codeBuilder.AppendLine($"                                        text.FontFamily(\"{style.FontFamily}\");");
            
            // 水平对齐
            string horizontalAlign = StyleConverter.ConvertToQuestPdfHorizontalAlignment(style.HorizontalAlignment);
            if (!string.IsNullOrEmpty(horizontalAlign))
            {
                codeBuilder.AppendLine($"                                        text.{horizontalAlign};");
            }
            
            codeBuilder.AppendLine("                                    });");
        }
    }
}