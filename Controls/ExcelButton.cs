using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using ExcelConverterTool.Theme;

namespace ExcelConverterTool.Controls
{
    public enum ExcelButtonStyle
    {
        Primary,   // solid green, like Excel's ribbon action buttons
        Secondary  // light grey outline
    }

    public class ExcelButton : Button
    {
        public ExcelButtonStyle Style { get; set; } = ExcelButtonStyle.Primary;

        private bool _hover;

        public ExcelButton()
        {
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Font = new Font("Segoe UI", 9.5F, FontStyle.Bold);
            Height = 34;
            Cursor = Cursors.Hand;
            DoubleBuffered = true;
            MouseEnter += (s, e) => { _hover = true; Invalidate(); };
            MouseLeave += (s, e) => { _hover = false; Invalidate(); };
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            var g = pevent.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;

            Color back, fore, border;

            if (!Enabled)
            {
                back = ExcelColors.ButtonSecondaryBg;
                fore = ExcelColors.TextMuted;
                border = ExcelColors.ButtonSecondaryBorder;
            }
            else if (Style == ExcelButtonStyle.Primary)
            {
                back = _hover ? ExcelColors.RibbonGreenDark : ExcelColors.RibbonGreen;
                fore = Color.White;
                border = back;
            }
            else
            {
                back = _hover ? ExcelColors.ButtonSecondaryBgHover : ExcelColors.ButtonSecondaryBg;
                fore = ExcelColors.TextMain;
                border = ExcelColors.ButtonSecondaryBorder;
            }

            using var path = RoundedRect(new Rectangle(0, 0, Width - 1, Height - 1), 6);
            using var backBrush = new SolidBrush(back);
            using var borderPen = new Pen(border);

            g.FillPath(backBrush, path);
            g.DrawPath(borderPen, path);

            TextRenderer.DrawText(g, Text, Font, ClientRectangle, fore,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private static GraphicsPath RoundedRect(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int d = radius * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }
    }
}
