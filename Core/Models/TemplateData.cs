using System;
using System.Collections.Generic;

namespace ExcelToPdfConverter.Core.Models
{
    public class TemplateData
    {
        public List<List<CellData>> Cells { get; set; } = new List<List<CellData>>();
        public List<MergedRegion> MergedRegions { get; set; } = new List<MergedRegion>();
        public List<float> ColumnWidths { get; set; } = new List<float>();
        public List<ExcelImage> Images { get; set; } = new List<ExcelImage>(); // 用于存储 Logo
    }

    public class ExcelImage
    {
        public byte[]? Data { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }
        public bool IsEmbedded { get; set; } = false; // true=嵌入单元格, false=悬浮图片
        public float Width { get; set; } = 0; // 图片原始宽度
        public float Height { get; set; } = 0; // 图片原始高度
    }

    public class CellData
    {
        public string Text { get; set; } = string.Empty;
        public CellStyle Style { get; set; } = new CellStyle();
    }

    public class MergedRegion
    {
        public int StartRow { get; set; }
        public int EndRow { get; set; }
        public int StartColumn { get; set; }
        public int EndColumn { get; set; }
    }
}