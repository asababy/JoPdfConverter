using System;

namespace ExcelToPdfConverter.Models.Core
{
    public enum PdfPageMode
    {
        ContentSize,
        Fixed
    }

    public enum PdfOrientation
    {
        Portrait,
        Landscape
    }

    public enum PdfPageSizeName
    {
        A4,
        A3,
        A5,
        Letter
    }

    public class PdfLayoutOptions
    {
        public static PdfLayoutOptions Default { get; } = new PdfLayoutOptions();

        public PdfPageMode PageMode { get; set; } = PdfPageMode.ContentSize;
        public PdfPageSizeName PageSizeName { get; set; } = PdfPageSizeName.A4;
        public PdfOrientation Orientation { get; set; } = PdfOrientation.Landscape;

        public float MarginTop { get; set; } = 10f;
        public float MarginBottom { get; set; } = 10f;
        public float MarginLeft { get; set; } = 5f;
        public float MarginRight { get; set; } = 5f;

        public bool CenterContent { get; set; } = true;
        public bool ShowPageNumbers { get; set; } = true;

        public int? HeaderStartRow { get; set; }
        public int? HeaderEndRow { get; set; }
        public int? FooterStartRow { get; set; }
        public int? FooterEndRow { get; set; }

        /// <summary>
        /// 悬浮图标放大系数
        /// 默认 1.3f，可根据需要调大（如 1.5f、2f）或调小（如 1.0f）。
        /// </summary>
        public float FloatingIconScale { get; set; } = 1.3f;
    }
}
