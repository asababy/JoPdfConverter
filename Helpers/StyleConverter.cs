using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;
using NPOI.HSSF.UserModel;
using System;
using System.Drawing;
using ExcelToPdfConverter.Core.Models;

namespace ExcelToPdfConverter.Helpers
{
    public static class StyleConverter
    {
        public static ExcelToPdfConverter.Core.Models.BorderStyle ConvertToBorderStyle(NPOI.SS.UserModel.BorderStyle npoiBorder)
        {
            return (int)npoiBorder switch
            {
                0 => ExcelToPdfConverter.Core.Models.BorderStyle.None,    // None
                1 => ExcelToPdfConverter.Core.Models.BorderStyle.Thin,   // Thin
                2 => ExcelToPdfConverter.Core.Models.BorderStyle.Medium, // Medium
                3 => ExcelToPdfConverter.Core.Models.BorderStyle.Dashed, // Dashed
                4 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // Dotted
                5 => ExcelToPdfConverter.Core.Models.BorderStyle.Thick,  // Thick
                6 => ExcelToPdfConverter.Core.Models.BorderStyle.Double, // Double
                7 => ExcelToPdfConverter.Core.Models.BorderStyle.Thin,   // Hair -> Thin

                // 以下是对应报错的原始数值映射（基于 Excel 规范）
                8 => ExcelToPdfConverter.Core.Models.BorderStyle.Dashed, // MediumDashed
                9 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // DashDot -> Dotted
                10 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // MediumDashDot
                11 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // DashDotDot
                12 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // MediumDashDotDot
                13 => ExcelToPdfConverter.Core.Models.BorderStyle.Dotted, // SlantedDashDot

                _ => ExcelToPdfConverter.Core.Models.BorderStyle.None
            };
        }
        public static Color ConvertToColor(ICellStyle npoiStyle)
        {
            if (npoiStyle.FillPattern == FillPattern.SolidForeground)
            {
                try
                {
                    if (npoiStyle is XSSFCellStyle xssfStyle)
                    {
                        var fill = xssfStyle.FillForegroundXSSFColor;
                        if (fill != null && fill.RGB != null)
                        {
                            byte[] rgb = fill.RGB;
                            return Color.FromArgb(rgb[0], rgb[1], rgb[2]);
                        }
                    }
                    else if (npoiStyle is HSSFCellStyle hssfStyle)
                    {
                        short colorIndex = hssfStyle.FillForegroundColor;
                        if (colorIndex >= 0 && colorIndex < 64)
                        {
                            // 使用 HSSFCellStyle 的 GetWorkbook() 方法获取 workbook
                            var workbookField = typeof(HSSFCellStyle).GetField("_workbook", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance);
                            var workbook = workbookField?.GetValue(hssfStyle) as HSSFWorkbook;
                            if (workbook != null)
                            {
                                var palette = workbook.GetCustomPalette();
                                var hssfColor = palette.GetColor(colorIndex);
                                if (hssfColor != null && hssfColor.RGB != null)
                                {
                                    byte[] rgb = hssfColor.RGB;
                                    return Color.FromArgb(rgb[0], rgb[1], rgb[2]);
                                }
                            }
                        }
                    }
                }
                catch (Exception)
                {
                    // 忽略颜色转换错误，返回透明色
                }
            }
            return Color.Transparent;
        }

        public static ExcelToPdfConverter.Core.Models.HorizontalAlignment ConvertToHorizontalAlignment(NPOI.SS.UserModel.HorizontalAlignment npoiAlign)
        {
            return npoiAlign switch
            {
                NPOI.SS.UserModel.HorizontalAlignment.Left => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Left,
                NPOI.SS.UserModel.HorizontalAlignment.Center => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Center,
                NPOI.SS.UserModel.HorizontalAlignment.Right => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Right,
                NPOI.SS.UserModel.HorizontalAlignment.Justify => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Justify,
                NPOI.SS.UserModel.HorizontalAlignment.CenterSelection => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Center,
                _ => ExcelToPdfConverter.Core.Models.HorizontalAlignment.Left
            };
        }

        public static ExcelToPdfConverter.Core.Models.VerticalAlignment ConvertToVerticalAlignment(NPOI.SS.UserModel.VerticalAlignment npoiAlign)
        {
            return npoiAlign switch
            {
                NPOI.SS.UserModel.VerticalAlignment.Top => ExcelToPdfConverter.Core.Models.VerticalAlignment.Top,
                NPOI.SS.UserModel.VerticalAlignment.Center => ExcelToPdfConverter.Core.Models.VerticalAlignment.Middle,
                NPOI.SS.UserModel.VerticalAlignment.Bottom => ExcelToPdfConverter.Core.Models.VerticalAlignment.Bottom,
                NPOI.SS.UserModel.VerticalAlignment.Justify => ExcelToPdfConverter.Core.Models.VerticalAlignment.Middle,
                _ => ExcelToPdfConverter.Core.Models.VerticalAlignment.Middle
            };
        }

        public static string ConvertToQuestPdfBorderStyle(ExcelToPdfConverter.Core.Models.BorderStyle borderStyle)
        {
            return borderStyle switch
            {
                ExcelToPdfConverter.Core.Models.BorderStyle.Thin => "1pt solid #000000",
                ExcelToPdfConverter.Core.Models.BorderStyle.Medium => "2pt solid #000000",
                ExcelToPdfConverter.Core.Models.BorderStyle.Thick => "3pt solid #000000",
                ExcelToPdfConverter.Core.Models.BorderStyle.Dotted => "1pt dotted #000000",
                ExcelToPdfConverter.Core.Models.BorderStyle.Dashed => "1pt dashed #000000",
                ExcelToPdfConverter.Core.Models.BorderStyle.Double => "3pt double #000000",
                _ => "none"
            };
        }

        public static string ConvertToQuestPdfHorizontalAlignment(ExcelToPdfConverter.Core.Models.HorizontalAlignment alignment)
        {
            return alignment switch
            {
                ExcelToPdfConverter.Core.Models.HorizontalAlignment.Left => "AlignLeft()",
                ExcelToPdfConverter.Core.Models.HorizontalAlignment.Center => "AlignCenter()",
                ExcelToPdfConverter.Core.Models.HorizontalAlignment.Right => "AlignRight()",
                ExcelToPdfConverter.Core.Models.HorizontalAlignment.Justify => "AlignJustify()",
                _ => "AlignLeft()"
            };
        }

        public static string ConvertToQuestPdfVerticalAlignment(ExcelToPdfConverter.Core.Models.VerticalAlignment alignment)
        {
            return alignment switch
            {
                ExcelToPdfConverter.Core.Models.VerticalAlignment.Top => "AlignTop()",
                ExcelToPdfConverter.Core.Models.VerticalAlignment.Middle => "AlignMiddle()",
                ExcelToPdfConverter.Core.Models.VerticalAlignment.Bottom => "AlignBottom()",
                _ => "AlignMiddle()"
            };
        }

        public static string ConvertToHexColor(Color color)
        {
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}