using System;
using System.Drawing;

namespace AutomaticFormatting
{
    /// <summary>Measures texts in points, without Excel.</summary>
    internal sealed class TextRuler : IDisposable
    {
        private readonly Bitmap _bitmap = new Bitmap(1, 1);
        private readonly Graphics _graphics;
        private readonly StringFormat _format = new StringFormat(StringFormat.GenericTypographic)
        {
            FormatFlags = StringFormatFlags.MeasureTrailingSpaces
        };

        public TextRuler()
        {
            _graphics = Graphics.FromImage(_bitmap);
            _graphics.PageUnit = GraphicsUnit.Point;
        }

        /// <summary>With a width, the text is wrapped to it.</summary>
        public SizeF Size(string text, Font font, double width = 0) =>
            _graphics.MeasureString(text, font, new SizeF(width > 0 ? (float)width : 1e6f, 1e6f), _format);

        public int Lines(string text, Font font, double width) =>
            Math.Max(1, (int)Math.Round(Size(text, font, width).Height / font.GetHeight(72)));

        public void Dispose()
        {
            _format.Dispose();
            _graphics.Dispose();
            _bitmap.Dispose();
        }
    }
}
