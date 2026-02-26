using System.Collections.Generic;

namespace ExcelToPdfConverter.Core.Models
{
    public class TemplateData
    {
        public List<List<CellData>> Cells { get; set; } = new();
        public List<MergedRegion> MergedRegions { get; set; } = new();
        public List<float> ColumnWidths { get; set; } = new();
        public List<float> RowHeights { get; set; } = new();
        public List<ExcelImage> Images { get; set; } = new();

        public int HeaderRowCount { get; set; } = 0;
    }

    public class ExcelImage
    {
        public byte[]? Data { get; set; }
        public int Row { get; set; }
        public int Column { get; set; }

        public bool IsEmbedded { get; set; }

        public float Width { get; set; }
        public float Height { get; set; }

        public float OffsetX { get; set; }
        public float OffsetY { get; set; }
    }

    public class CellData
    {
        public string Text { get; set; } = "";
        public CellStyle Style { get; set; } = new();
    }

    public class MergedRegion
    {
        public int StartRow { get; set; }
        public int EndRow { get; set; }
        public int StartColumn { get; set; }
        public int EndColumn { get; set; }
    }
}