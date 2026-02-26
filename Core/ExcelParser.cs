using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using ExcelToPdfConverter.Core.Models;
using ExcelToPdfConverter.Helpers;
using NPOI.Util;

namespace ExcelToPdfConverter.Core
{
    public class ExcelParser
    {
        public static TemplateData ParseExcelTemplate(byte[] excelBytes)
        {
            var templateData = new TemplateData();
            using (var stream = new MemoryStream(excelBytes))
            {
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
                ParseImages(sheet, templateData);
                // 4. 解析单元格
                ParseCells(sheet, templateData);
                // 5. 解析合并区域
                ParseMergedRegions(sheet, templateData);           
                // 6. 修剪空行和列
                TrimTrailingEmptyRowsAndColumns(templateData);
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
                templateData.ColumnWidths.Add(widthPoints > 0 ? widthPoints : PixelsToPoints(50f));
            }
        }

        private static void ParseRowHeights(ISheet sheet, TemplateData templateData)
        {
            int rowCount = sheet.LastRowNum + 1;
            float defaultHeight = sheet.DefaultRowHeightInPoints;
            if (defaultHeight <= 0)
                defaultHeight = 12f;

            for (int i = 0; i < rowCount; i++)
            {
                var row = sheet.GetRow(i);
                float height = row?.HeightInPoints > 0
                    ? row.HeightInPoints
                    : defaultHeight;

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
                CellType.Numeric => DateUtil.IsCellDateFormatted(cell) ? cell.DateCellValue?.ToString("yyyy-MM-dd") ?? string.Empty : cell.NumericCellValue.ToString(),
                CellType.Boolean => (cell.BooleanCellValue ? cell.BooleanCellValue.ToString() : string.Empty),
                CellType.Formula => cell.CellType == CellType.Numeric ? cell.NumericCellValue.ToString() : cell.CellFormula ?? string.Empty,
                _ => string.Empty
            };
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
            if (style.BorderTop != ExcelToPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderBottom != ExcelToPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderLeft != ExcelToPdfConverter.Core.Models.BorderStyle.None)
                return false;
            if (style.BorderRight != ExcelToPdfConverter.Core.Models.BorderStyle.None)
                return false;

            return true;
        }
    }
}
