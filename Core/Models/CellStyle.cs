using System.Drawing;

namespace JoPdfConverter.Core.Models
{
    public class CellStyle
    {
        public BorderStyle BorderTop { get; set; }
        public BorderStyle BorderBottom { get; set; }
        public BorderStyle BorderLeft { get; set; }
        public BorderStyle BorderRight { get; set; }

        public Color BackgroundColor { get; set; } = Color.Transparent;

        public bool IsBold { get; set; }
        public bool IsItalic { get; set; }
        public bool IsUnderline { get; set; }

        public int FontSize { get; set; } = 10;
        public string FontFamily { get; set; } = "SimSun";
        public bool WrapText { get; set; }

        public HorizontalAlignment HorizontalAlignment { get; set; }
        public VerticalAlignment VerticalAlignment { get; set; }
    }

    public enum BorderStyle
    {
        None,
        Thin,
        Medium,
        Thick,
        Dotted,
        Dashed,
        Double
    }

    public enum HorizontalAlignment
    {
        Left,
        Center,
        Right,
        Justify
    }

    public enum VerticalAlignment
    {
        Top,
        Middle,
        Bottom
    }
}
