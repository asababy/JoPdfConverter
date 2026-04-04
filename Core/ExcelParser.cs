using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using JoPdfConverter.Core.Models;
using JoPdfConverter.Helpers;
using NPOI.Util;
using Serilog;

namespace JoPdfConverter.Core
{
    public class ExcelParser
    {
        public static TemplateData ParseExcelTemplate(byte[] excelBytes, bool skipImages = false)
        {
            var templateData = new TemplateData();
            using (var stream = new MemoryStream(excelBytes))
            {
                Log.Debug("开始解析Excel模板，文件大小: {Size} bytes, SkipImages={SkipImages}", excelBytes.Length, skipImages);

                IWorkbook workbook = (excelBytes.Length > 4 && excelBytes[0] == 0x50 && excelBytes[1] == 0x4B)
                    ? new XSSFWorkbook(stream) : new HSSFWorkbook(stream);

                ISheet sheet = workbook.GetSheetAt(0);

                try
                {
                    var pane = sheet.PaneInformation;
                    if (pane != null)
                    {
                        var headerRows = (int)pane.HorizontalSplitPosition;
                        if (headerRows > 0)
                            templateData.HeaderRowCount = headerRows;
                    }
                }
                catch
                {
                }

                // 1. 先解析宽度（改用像素单位，这对于等比缩放计算更精确）
                ParseColumnWidths(sheet, templateData);
                // 2. 解析行高
                ParseRowHeights(sheet, templateData);
                // 3. 解析图片
                if (!skipImages)
                    ParseImages(sheet, templateData);
                // 4. 解析单元格
                ParseCells(sheet, templateData);
                // 5. 解析合并区域
                ParseMergedRegions(sheet, templateData);           
                // 6. 修剪空行和列
                TrimTrailingEmptyRowsAndColumns(templateData);

                Log.Debug("Excel模板解析完成，Rows={Rows}, Cols={Cols}, Images={Images}, SkipImages={SkipImages}",
                    templateData.Cells.Count, templateData.ColumnWidths.Count, templateData.Images.Count, skipImages);
            }
            return templateData;
        }

        private static void ParseImages(ISheet sheet, TemplateData templateData)
        {            
            if (sheet is XSSFSheet xssfSheet)
            {
                if (xssfSheet.CreateDrawingPatriarch() is not XSSFDrawing drawing)
                {
                    return;
                }

                foreach (var shape in drawing.GetShapes())
                {
                    if (shape is XSSFPicture picture)
                    {
                        if (picture.GetAnchor() is XSSFClientAnchor anchor)
                        {
                            // 检测图片类型：嵌入单元格 vs 悬浮图片
                            bool isEmbeddedInCell = (anchor.AnchorType == 0 && anchor.Col1 == anchor.Col2 && anchor.Row1 == anchor.Row2);

                            // 获取图片在Excel中的实际显示尺寸
                            // Excel中的图片尺寸可以通过锚点的dx1, dy1, dx2, dy2计算
                            float imageWidth = Math.Abs(anchor.Dx2 - anchor.Dx1) / Units.EMU_PER_PIXEL;
                            float imageHeight = Math.Abs(anchor.Dy2 - anchor.Dy1) / Units.EMU_PER_PIXEL;

                            // 如果计算出的尺寸不合理，使用默认值
                            if (imageWidth <= 0 || imageHeight <= 0)
                            {
                                imageWidth = 200;
                                imageHeight = 150;
                            }

                            // 计算图片的实际像素位置
                            int adjustedRow = anchor.Row1;
                            int adjustedCol = anchor.Col1;

                            templateData.Images.Add(new ExcelImage
                            {
                                Data = picture.PictureData.Data,
                                Row = adjustedRow,
                                Column = adjustedCol,
                                IsEmbedded = isEmbeddedInCell,
                                Width = PixelsToPoints(imageWidth),
                                Height = PixelsToPoints(imageHeight),
                                OffsetX = PixelsToPoints(anchor.Dx1 / Units.EMU_PER_PIXEL),
                                OffsetY = PixelsToPoints(anchor.Dy1 / Units.EMU_PER_PIXEL)
                            });
                        }
                    }
                }
            }
        }

        private static void ParseColumnWidths(ISheet sheet, TemplateData templateData)
        {
            int maxCols = 0;
            for (int i = 0; i <= Math.Min(sheet.LastRowNum, 50); i++)
            {
                var row = sheet.GetRow(i);
                if (row != null && row.LastCellNum > maxCols) maxCols = row.LastCellNum;
            }

            for (int i = 0; i < maxCols; i++)
            {
                // 改用像素单位，这对于等比缩放计算更精确
                float width = (float)sheet.GetColumnWidthInPixels(i);
                float widthPoints = PixelsToPoints(width);
                
                // 为防止换行，给每列增加额外的缓冲空间（约10%）
                // 这可以解决Excel和PDF字体度量差异导致的意外换行
                float bufferedWidth = widthPoints > 0 ? widthPoints * 1.1f : PixelsToPoints(50f);
                
                templateData.ColumnWidths.Add(bufferedWidth);
            }
        }

        private static void ParseRowHeights(ISheet sheet, TemplateData templateData)
        {
            int rowCount = sheet.LastRowNum + 1;
            float defaultHeight = sheet.DefaultRowHeightInPoints;
            if (defaultHeight <= 0)
                defaultHeight = 15f; // 增加默认行高，避免文本截断

            for (int i = 0; i < rowCount; i++)
            {
                var row = sheet.GetRow(i);
                float height = row?.HeightInPoints > 0
                    ? row.HeightInPoints
                    : defaultHeight;

                // 确保最小行高，避免文本无法显示
                height = Math.Max(height, 12f);
                
                templateData.RowHeights.Add(height);
            }
        }

        private static float PixelsToPoints(float pixels)
        {
            // return pixels * 72f / 96f;
            return pixels * Units.POINT_DPI / Units.PIXEL_DPI;

        }

        private static void ParseCells(ISheet sheet, TemplateData templateData)
        {
            int rowCount = sheet.LastRowNum + 1;
            
            for (int rowIndex = 0; rowIndex < rowCount; rowIndex++)
            {
                IRow row = sheet.GetRow(rowIndex);
                var rowCells = new List<CellData>();
                int maxCol = Math.Max(row?.LastCellNum ?? 0, templateData.ColumnWidths.Count);

                for (int colIndex = 0; colIndex < maxCol; colIndex++)
                {
                    ICell? cell = row?.GetCell(colIndex);
                    var cellData = new CellData();

                    if (cell != null)
                    {
                        cellData.Text = GetCellText(cell) ?? string.Empty;
                        cellData.Style = ExtractCellStyle(cell);
                    }

                    rowCells.Add(cellData);
                }

                templateData.Cells.Add(rowCells);
            }
        }

        private static string GetCellText(ICell cell)
        {
            return cell.CellType switch {
                CellType.String => cell.StringCellValue ?? string.Empty,
                CellType.Numeric => FormatNumericCell(cell),
                CellType.Boolean => (cell.BooleanCellValue ? cell.BooleanCellValue.ToString() : string.Empty),
                CellType.Formula => GetFormulaCellValue(cell),
                _ => string.Empty
            };
        }

        private static string FormatNumericCell(ICell cell)
        {
            string formatString = cell.CellStyle.GetDataFormatString();
            
            // 检查是否为日期格式
            if (DateUtil.IsCellDateFormatted(cell))
            {
                return FormatDateCell(cell, formatString);
            }
            
            // 如果没有格式字符串，使用默认显示
            if (string.IsNullOrEmpty(formatString))
            {
                return cell.NumericCellValue.ToString();
            }
            
            // 处理Excel格式字符串中的分号分隔符，只取正数格式
            string cleanFormat = GetPrimaryFormat(formatString);
            
            // 动态解析格式字符串
            return ApplyExcelFormat(cell.NumericCellValue, cleanFormat);
        }
        
        private static string GetPrimaryFormat(string excelFormat)
        {
            if (string.IsNullOrEmpty(excelFormat))
                return excelFormat;
                
            // Excel格式字符串格式：正数;负数;零值;文本
            // 我们只需要正数格式（第一个分号前的部分）
            int semicolonIndex = excelFormat.IndexOf(';');
            if (semicolonIndex > 0)
            {
                return excelFormat.Substring(0, semicolonIndex);
            }
            
            return excelFormat;
        }
        
        private static string FormatDateCell(ICell cell, string formatString)
        {
            try
            {
                DateTime? dateValue = cell.DateCellValue;
                if (!dateValue.HasValue)
                {
                    return string.Empty;
                }
                
                // 如果没有格式字符串，使用默认格式
                if (string.IsNullOrEmpty(formatString))
                {
                    return dateValue.Value.ToString("yyyy-MM-dd");
                }
                
                // 处理Excel格式字符串中的分号分隔符，只取正数格式
                string cleanFormat = GetPrimaryFormat(formatString);
                
                // 动态解析Excel日期格式
                string dotNetFormat = ConvertExcelDateFormatToDotNet(cleanFormat);
                return dateValue.Value.ToString(dotNetFormat);
            }
            catch
            {
                // 如果日期格式化失败，返回默认格式
                return cell.DateCellValue?.ToString("yyyy-MM-dd") ?? string.Empty;
            }
        }
        
        private static string ConvertExcelDateFormatToDotNet(string excelFormat)
        {
            // Excel日期格式转换为.NET日期格式
            string result = excelFormat;
            
            // 年份格式
            result = result.Replace("yyyy", "yyyy");
            result = result.Replace("yy", "yy");
            
            // 月份格式
            result = result.Replace("mmmm", "MMMM");  // January
            result = result.Replace("mmm", "MMM");    // Jan
            result = result.Replace("mm", "MM");      // 01-12
            result = result.Replace("m", "M");       // 1-12
            
            // 日格式
            result = result.Replace("dd", "dd");      // 01-31
            result = result.Replace("d", "d");        // 1-31
            
            // 星期格式
            result = result.Replace("dddd", "dddd");  // Monday
            result = result.Replace("ddd", "ddd");    // Mon
            
            // 时间格式（如果包含）
            result = result.Replace("hh", "HH");      // 24小时制
            result = result.Replace("h", "H");        // 24小时制
            result = result.Replace("ss", "ss");      // 秒
            result = result.Replace("s", "s");         // 秒
            
            // AM/PM 标记
            result = result.Replace("am/pm", "tt");
            result = result.Replace("a/p", "t");
            
            // 移除Excel特有的字符
            result = result.Replace("\\-", "-");
            result = result.Replace("\\/", "/");
            result = result.Replace("\\ ", " ");
            result = result.Replace("\"", "");
            result = result.Replace("@", "");
            
            return result;
        }
        
        private static string ApplyExcelFormat(double value, string formatString)
        {
            try
            {
                // 处理百分比格式
                if (formatString.Contains("%"))
                {
                    double percentValue = value * 100;
                    string numberFormat = ExtractNumberFormat(formatString.Replace("%", ""));
                    return percentValue.ToString(numberFormat) + "%";
                }
                
                // 处理货币格式
                if (formatString.Contains("¥") || formatString.Contains("$") || formatString.Contains("€") || formatString.Contains("₤"))
                {
                    string currency = ExtractCurrencySymbol(formatString);
                    string numberFormat = ExtractNumberFormat(formatString.Replace(currency, ""));
                    return currency + value.ToString(numberFormat);
                }
                
                // 处理其他数字格式
                return value.ToString(ExtractNumberFormat(formatString));
            }
            catch
            {
                // 如果格式解析失败，返回默认值
                return value.ToString();
            }
        }
        
        private static string ExtractCurrencySymbol(string formatString)
        {
            if (formatString.Contains("¥")) return "¥";
            if (formatString.Contains("$")) return "$";
            if (formatString.Contains("€")) return "€";
            if (formatString.Contains("₤")) return "₤";
            return "";
        }
        
        private static string ExtractNumberFormat(string formatString)
        {
            // 移除所有非格式字符
            string cleanFormat = formatString.Replace(",", "").Replace("¥", "").Replace("$", "").Replace("€", "").Replace("₤", "");
            
            // 计算小数位数
            if (cleanFormat.Contains("."))
            {
                string[] parts = cleanFormat.Split('.');
                if (parts.Length == 2)
                {
                    int decimalPlaces = parts[1].Count(c => c == '0' || c == '#');
                    if (decimalPlaces > 0)
                    {
                        // 检查是否需要千分位
                        bool useThousands = formatString.Contains(",");
                        return useThousands ? $"N{decimalPlaces}" : $"F{decimalPlaces}";
                    }
                }
            }
            
            // 检查是否需要千分位（无小数）
            if (formatString.Contains(",") || cleanFormat.Contains("#,"))
            {
                return "N0";
            }
            
            // 默认格式
            return cleanFormat.Contains("#") || cleanFormat.Contains("0") ? "F2" : "G";
        }

        private static string GetFormulaCellValue(ICell cell)
        {
            try
            {
                // 获取公式计算后的值
                switch (cell.CachedFormulaResultType)
                {
                    case CellType.Numeric:
                        return FormatNumericCell(cell);
                    case CellType.String:
                        return cell.StringCellValue ?? string.Empty;
                    case CellType.Boolean:
                        return cell.BooleanCellValue.ToString();
                    case CellType.Blank:
                        return string.Empty;
                    case CellType.Error:
                        return cell.CellFormula ?? string.Empty;
                    default:
                        // 尝试获取计算后的值
                        if (cell.CachedFormulaResultType == CellType.Formula)
                        {
                            // 对于未知类型，尝试强制计算
                            switch (cell.CellType)
                            {
                                case CellType.String:
                                    return cell.StringCellValue ?? string.Empty;
                                case CellType.Numeric:
                                    return FormatNumericCell(cell);
                                default:
                                    return cell.CellFormula ?? string.Empty;
                            }
                        }
                        return cell.CellFormula ?? string.Empty;
                }
            }
            catch
            {
                // 如果获取计算值失败，返回公式本身
                return cell.CellFormula ?? string.Empty;
            }
        }

        public static CellStyle ExtractCellStyle(ICell cell)
        {
            var style = new CellStyle();
            ICellStyle cellStyle = cell.CellStyle;
            style.BorderTop = StyleConverter.ConvertToBorderStyle(cellStyle.BorderTop);
            style.BorderBottom = StyleConverter.ConvertToBorderStyle(cellStyle.BorderBottom);
            style.BorderLeft = StyleConverter.ConvertToBorderStyle(cellStyle.BorderLeft);
            style.BorderRight = StyleConverter.ConvertToBorderStyle(cellStyle.BorderRight);
            style.BackgroundColor = StyleConverter.ConvertToColor(cellStyle);
            IFont font = cell.Sheet.Workbook.GetFontAt(cellStyle.FontIndex);
            style.FontSize = (int)font.FontHeightInPoints;
            style.FontFamily = font.FontName;
            style.WrapText = cellStyle.WrapText;
            style.HorizontalAlignment = StyleConverter.ConvertToHorizontalAlignment(cellStyle.Alignment);
            style.VerticalAlignment = StyleConverter.ConvertToVerticalAlignment(cellStyle.VerticalAlignment);
            return style;
        }


        private static void ParseMergedRegions(ISheet sheet, TemplateData templateData)
        {
            for (int i = 0; i < sheet.NumMergedRegions; i++)
            {
                var m = sheet.GetMergedRegion(i);
                templateData.MergedRegions.Add(new MergedRegion {
                    StartRow = m.FirstRow, EndRow = m.LastRow,
                    StartColumn = m.FirstColumn, EndColumn = m.LastColumn
                });
            }
        }

        private static void TrimTrailingEmptyRowsAndColumns(TemplateData data)
        {
            if (data.Cells.Count == 0)
                return;

            int lastRow = -1;
            int lastCol = -1;

            for (int r = 0; r < data.Cells.Count; r++)
            {
                var row = data.Cells[r];
                for (int c = 0; c < row.Count; c++)
                {
                    var cell = row[c];
                    if (!IsEmptyCell(cell))
                    {
                        lastRow = Math.Max(lastRow, r);
                        lastCol = Math.Max(lastCol, c);
                    }
                }
            }

            foreach (var region in data.MergedRegions)
            {
                lastRow = Math.Max(lastRow, region.EndRow);
                lastCol = Math.Max(lastCol, region.EndColumn);
            }

            foreach (var img in data.Images)
            {
                lastRow = Math.Max(lastRow, img.Row);
                lastCol = Math.Max(lastCol, img.Column);
            }

            if (lastRow < 0)
                lastRow = 0;
            if (lastCol < 0)
                lastCol = 0;

            if (lastRow < data.Cells.Count - 1)
                data.Cells.RemoveRange(lastRow + 1, data.Cells.Count - lastRow - 1);

            if (lastRow < data.RowHeights.Count - 1)
                data.RowHeights.RemoveRange(lastRow + 1, data.RowHeights.Count - lastRow - 1);

            if (lastCol < data.ColumnWidths.Count - 1)
                data.ColumnWidths.RemoveRange(lastCol + 1, data.ColumnWidths.Count - lastCol - 1);

            foreach (var row in data.Cells)
            {
                if (row.Count > lastCol + 1)
                    row.RemoveRange(lastCol + 1, row.Count - lastCol - 1);
            }
        }

        private static bool IsEmptyCell(CellData cell)
        {
            if (!string.IsNullOrWhiteSpace(cell.Text))
                return false;

            var style = cell.Style;
            if (style.BackgroundColor != System.Drawing.Color.Transparent)
                return false;
            if (style.BorderTop != JoPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderBottom != JoPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderLeft != JoPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderRight != JoPdfConverter.Core.Models.BorderStyle.None)
                return false;

            return true;
        }
    }
}
