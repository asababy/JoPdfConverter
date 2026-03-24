using System;

namespace JoPdfConverter.Models.Core
{
    public enum PdfPageMode
    {
        ContentSize,
        Fixed
    }

    public enum PdfPageSizeName
    {
        A0,
        A1,
        A2,
        A3,
        A4,
        A5,
        Letter
    }

    public class PdfLayoutOptions
    {
        public static PdfLayoutOptions Default { get; } = new PdfLayoutOptions();

        public PdfPageMode PageMode { get; set; } = PdfPageMode.ContentSize;
        public PdfPageSizeName PageSize { get; set; } = PdfPageSizeName.A4;
        public bool IsLandscape { get; set; } = true;

        /// <summary>
        /// 是否启用长页面模式（用于ContentSize模式下的分页处理）
        /// false: 尝试单页显示，失败时可能抛出异常
        /// true: 启用分页模式，内容超出时自动分页
        /// </summary>
        public bool LongPageMode { get; set; } = false;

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
