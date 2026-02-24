using System;
using System.Drawing;

namespace ExcelToPdfConverter.Core.Models
{
    public class CellStyle
    {
        public BorderStyle BorderTop { get; set; } = BorderStyle.None;
        public BorderStyle BorderBottom { get; set; } = BorderStyle.None;
        public BorderStyle BorderLeft { get; set; } = BorderStyle.None;
        public BorderStyle BorderRight { get; set; } = BorderStyle.None;
        public Color BackgroundColor { get; set; } = Color.Transparent;
        public bool IsBold { get; set; } = false;
        public bool IsItalic { get; set; } = false;
        public bool IsUnderline { get; set; } = false;
        public int FontSize { get; set; } = 10;
        public string FontFamily { get; set; } = "Arial";
        public HorizontalAlignment HorizontalAlignment { get; set; } = HorizontalAlignment.Left;
        public VerticalAlignment VerticalAlignment { get; set; } = VerticalAlignment.Middle;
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