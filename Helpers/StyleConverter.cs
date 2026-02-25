using System.Drawing;
using CoreModels = ExcelToPdfConverter.Core.Models;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace ExcelToPdfConverter.Helpers
{
    public static class StyleConverter
    {
        public static CoreModels.BorderStyle ConvertToBorderStyle(NPOI.SS.UserModel.BorderStyle style)
        {
            return style switch
            {
                NPOI.SS.UserModel.BorderStyle.Thin => CoreModels.BorderStyle.Thin,
                NPOI.SS.UserModel.BorderStyle.Medium => CoreModels.BorderStyle.Medium,
                NPOI.SS.UserModel.BorderStyle.Thick => CoreModels.BorderStyle.Thick,
                NPOI.SS.UserModel.BorderStyle.Dashed => CoreModels.BorderStyle.Dashed,
                NPOI.SS.UserModel.BorderStyle.Dotted => CoreModels.BorderStyle.Dotted,
                NPOI.SS.UserModel.BorderStyle.Double => CoreModels.BorderStyle.Double,
                _ => CoreModels.BorderStyle.None
            };
        }

        public static Color ConvertToColor(ICellStyle style)
        {
            if (style is XSSFCellStyle xssf)
            {
                var c = xssf.FillForegroundXSSFColor;
                if (c?.RGB != null)
                    return Color.FromArgb(c.RGB[0], c.RGB[1], c.RGB[2]);
            }
            return Color.Transparent;
        }

        public static CoreModels.HorizontalAlignment ConvertToHorizontalAlignment(NPOI.SS.UserModel.HorizontalAlignment a)
        {
            return a switch
            {
                NPOI.SS.UserModel.HorizontalAlignment.Center => CoreModels.HorizontalAlignment.Center,
                NPOI.SS.UserModel.HorizontalAlignment.Right => CoreModels.HorizontalAlignment.Right,
                _ => CoreModels.HorizontalAlignment.Left
            };
        }

        public static CoreModels.VerticalAlignment ConvertToVerticalAlignment(NPOI.SS.UserModel.VerticalAlignment a)
        {
            return a switch
            {
                NPOI.SS.UserModel.VerticalAlignment.Center => CoreModels.VerticalAlignment.Middle,
                NPOI.SS.UserModel.VerticalAlignment.Bottom => CoreModels.VerticalAlignment.Bottom,
                _ => CoreModels.VerticalAlignment.Top
            };
        }

        public static string ToHex(Color c)
        {
            return $"#{c.R:X2}{c.G:X2}{c.B:X2}";
        }
    }
}
