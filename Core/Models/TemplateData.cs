using System;
using System.Collections.Generic;

namespace ExcelToPdfConverter.Core.Models
{
    public class TemplateData
    {
        public List<List<CellData>> Cells { get; set; } = new List<List<CellData>>();
        public List<MergedRegion> MergedRegions { get; set; } = new List<MergedRegion>();
        public List<int> DynamicRowIndices { get; set; } = new List<int>();
        public List<float> ColumnWidths { get; set; } = new List<float>();
        public List<ExcelImage> Images { get; set; } = new List<ExcelImage>(); // 用于存储 Logo
        public Dictionary<string, string> FixedPlaceholders { get; set; } = new Dictionary<string, string>();
        public Dictionary<string, string> DynamicPlaceholders { get; set; } = new Dictionary<string, string>();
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
        public bool IsFixedPlaceholder { get; set; } = false;
        public bool IsDynamicPlaceholder { get; set; } = false;
        public string PlaceholderName { get; set; } = string.Empty;
        public bool IsStaticValue { get; set; } = false; // 必须保留，修复 Analyzer 报错
    }

    public class MergedRegion
    {
        public int StartRow { get; set; }
        public int EndRow { get; set; }
        public int StartColumn { get; set; }
        public int EndColumn { get; set; }
    }

    public class DataObject
    {
        public Dictionary<string, object> FixedData { get; set; } = new Dictionary<string, object>();
        public List<Dictionary<string, object>> DynamicData { get; set; } = new List<Dictionary<string, object>>();
    }
}