using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Helpers;

namespace ExcelToPdfConverter.Core
{
    public class ExcelParser
    {
        public TemplateData ParseExcelTemplate(byte[] excelBytes)
        {
            var templateData = new TemplateData();
            using (var stream = new MemoryStream(excelBytes))
            {
                IWorkbook workbook = (excelBytes.Length > 4 && excelBytes[0] == 0x50 && excelBytes[1] == 0x4B)
                    ? new XSSFWorkbook(stream) : new HSSFWorkbook(stream);

                ISheet sheet = workbook.GetSheetAt(0);
                
                // 1. 先解析宽度（改用像素单位，这对于等比缩放计算更精确）
                ParseColumnWidths(sheet, templateData);
                // 2. 解析图片
                ParseImages(sheet, templateData);
                // 3. 解析单元格
                ParseCells(sheet, templateData);
                // 5. 解析合併區域
                ParseMergedRegions(sheet, templateData);
                // 6. 標記動態行
                IdentifyDynamicRows(templateData);
            }
            return templateData;
        }

        private void ParseImages(ISheet sheet, TemplateData templateData)
        {            
            if (sheet is XSSFSheet xssfSheet)
            {
                var drawing = xssfSheet.CreateDrawingPatriarch() as XSSFDrawing;
                if (drawing == null) 
                {
                    return;
                }
                
                foreach (var shape in drawing.GetShapes())
                {
                    if (shape is XSSFPicture picture)
                    {
                        var anchor = picture.GetAnchor() as XSSFClientAnchor;
                        if (anchor != null)
                        {
                            // 检测图片类型：嵌入单元格 vs 悬浮图片
                            bool isEmbeddedInCell = (anchor.AnchorType == 0 && anchor.Col1 == anchor.Col2 && anchor.Row1 == anchor.Row2);
                            bool isFloating = !isEmbeddedInCell;
                            
                            // 获取图片在Excel中的实际显示尺寸
                            // Excel中的图片尺寸可以通过锚点的dx1, dy1, dx2, dy2计算
                            float imageWidth = Math.Abs(anchor.Dx2 - anchor.Dx1) / 9525f; // EMU转换为像素
                            float imageHeight = Math.Abs(anchor.Dy2 - anchor.Dy1) / 9525f; // EMU转换为像素
                            
                            // 如果计算出的尺寸不合理，使用默认值
                            if (imageWidth <= 0 || imageHeight <= 0)
                            {
                                imageWidth = 200;
                                imageHeight = 150;
                            }
                            
                            // 计算图片的实际像素位置
                            int adjustedRow = anchor.Row1;
                            int adjustedCol = anchor.Col1;
                            
                            // 对于悬浮图片，使用原始位置
                            if (isFloating)
                            {
                                // 不调整位置，保持原始Excel中的位置
                                adjustedRow = anchor.Row1;
                                adjustedCol = anchor.Col1;
                            }
                            else
                            {
                                // 对于嵌入图片，如果位置过大，尝试减去偏移
                                if (adjustedRow > 100) adjustedRow = 0;
                                if (adjustedCol > 100) adjustedCol = 2;
                            }
                            
                            templateData.Images.Add(new ExcelImage {
                                Data = picture.PictureData.Data,
                                Row = adjustedRow,
                                Column = adjustedCol,
                                IsEmbedded = isEmbeddedInCell,
                                Width = imageWidth,
                                Height = imageHeight
                            });
                        }
                    }
                }
            }
        }

        private void ParseColumnWidths(ISheet sheet, TemplateData templateData)
        {
            int maxCols = 0;
            for (int i = 0; i <= Math.Min(sheet.LastRowNum, 50); i++)
            {
                var row = sheet.GetRow(i);
                if (row != null && row.LastCellNum > maxCols) maxCols = row.LastCellNum;
            }

            for (int i = 0; i < maxCols; i++)
            {
                // 改用像素單位，這對於等比縮放計算更精確
                float width = (float)sheet.GetColumnWidthInPixels(i); 
                templateData.ColumnWidths.Add(width > 0 ? width : 50f);
            }
        }

        private void ParseCells(ISheet sheet, TemplateData templateData)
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
                        CheckPlaceholders(cellData, templateData);
                    }

                    rowCells.Add(cellData);
                }

                templateData.Cells.Add(rowCells);
            }
        }

        private string GetCellText(ICell cell)
        {
            return cell.CellType switch {
                CellType.String => cell.StringCellValue ?? string.Empty,
                CellType.Numeric => DateUtil.IsCellDateFormatted(cell) ? cell.DateCellValue?.ToString("yyyy-MM-dd") ?? string.Empty : cell.NumericCellValue.ToString(),
                CellType.Boolean => (cell.BooleanCellValue ? cell.BooleanCellValue.ToString() : string.Empty),
                CellType.Formula => cell.CellType == CellType.Numeric ? cell.NumericCellValue.ToString() : cell.CellFormula ?? string.Empty,
                _ => string.Empty
            };
        }

        public CellStyle ExtractCellStyle(ICell cell)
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
            style.HorizontalAlignment = StyleConverter.ConvertToHorizontalAlignment(cellStyle.Alignment);
            style.VerticalAlignment = StyleConverter.ConvertToVerticalAlignment(cellStyle.VerticalAlignment);
            return style;
        }

        private void CheckPlaceholders(CellData cellData, TemplateData templateData)
        {
            string text = cellData.Text;
            if (text.StartsWith("$$")) {
                cellData.IsFixedPlaceholder = true;
                cellData.PlaceholderName = text.Substring(2);
                templateData.FixedPlaceholders[cellData.PlaceholderName] = text;
            } else if (text.StartsWith("##")) {
                cellData.IsDynamicPlaceholder = true;
                cellData.PlaceholderName = text.Substring(2);
                templateData.DynamicPlaceholders[cellData.PlaceholderName] = text;
            } else if (!string.IsNullOrWhiteSpace(text)) {
                cellData.IsStaticValue = true;
            }
        }

        private void ParseMergedRegions(ISheet sheet, TemplateData templateData)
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

        private void IdentifyDynamicRows(TemplateData templateData)
        {
            for (int i = 0; i < templateData.Cells.Count; i++)
                if (templateData.Cells[i].Any(c => c.IsDynamicPlaceholder))
                    templateData.DynamicRowIndices.Add(i);
        }
    }
}