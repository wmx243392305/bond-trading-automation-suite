using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;

namespace BondTradeFiller
{
    public static class UiTheme
    {
        public static GraphicsPath CreateRoundedPath(RectangleF rect, float radius)
        {
            GraphicsPath path = new GraphicsPath();
            float r = Math.Max(0f, Math.Min(radius, Math.Min(rect.Width, rect.Height) / 2f));
            if (r <= 0.5f)
            {
                path.AddRectangle(rect);
                return path;
            }
            float d = r * 2f;
            path.AddArc(rect.X, rect.Y, d, d, 180, 90);
            path.AddArc(rect.Right - d, rect.Y, d, d, 270, 90);
            path.AddArc(rect.Right - d, rect.Bottom - d, d, d, 0, 90);
            path.AddArc(rect.X, rect.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        public static void DrawRoundedRect(Graphics g, Rectangle bounds, float radius, Color fillColor, Color borderColor, float borderWidth = 1f)
        {
            if (bounds.Width <= 1 || bounds.Height <= 1) return;
            SmoothingMode prev = g.SmoothingMode;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            try
            {
                float inset = borderWidth > 0 ? borderWidth / 2f : 0f;
                RectangleF rf = new RectangleF(
                    bounds.X + inset,
                    bounds.Y + inset,
                    bounds.Width - borderWidth - 1f,
                    bounds.Height - borderWidth - 1f);
                using (GraphicsPath path = CreateRoundedPath(rf, radius))
                {
                    if (fillColor.A > 0)
                    {
                        using (SolidBrush br = new SolidBrush(fillColor))
                            g.FillPath(br, path);
                    }
                    if (borderWidth > 0 && borderColor.A > 0)
                    {
                        using (Pen pen = new Pen(borderColor, borderWidth))
                            g.DrawPath(pen, path);
                    }
                }
            }
            finally
            {
                g.SmoothingMode = prev;
            }
        }

        public static Color AdjustBrightness(Color c, int delta)
        {
            return Color.FromArgb(
                c.A,
                Math.Max(0, Math.Min(255, c.R + delta)),
                Math.Max(0, Math.Min(255, c.G + delta)),
                Math.Max(0, Math.Min(255, c.B + delta)));
        }
    }

    public class RoundedButton : Button
    {
        private bool _isHovered;
        private bool _isPressed;
        private int _cornerRadius = 8;
        private Color _borderColor = Color.FromArgb(209, 213, 219);
        private float _borderSize = 1f;

        public int CornerRadius
        {
            get { return _cornerRadius; }
            set { _cornerRadius = Math.Max(0, value); Invalidate(); }
        }

        public Color BorderColor
        {
            get { return _borderColor; }
            set { _borderColor = value; Invalidate(); }
        }

        public float BorderSize
        {
            get { return _borderSize; }
            set { _borderSize = Math.Max(0f, value); Invalidate(); }
        }

        public RoundedButton()
        {
            SetStyle(
                ControlStyles.UserPaint |
                ControlStyles.AllPaintingInWmPaint |
                ControlStyles.OptimizedDoubleBuffer |
                ControlStyles.ResizeRedraw |
                ControlStyles.SupportsTransparentBackColor,
                true);
            FlatStyle = FlatStyle.Flat;
            FlatAppearance.BorderSize = 0;
            Cursor = Cursors.Hand;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _isHovered = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _isHovered = false;
            _isPressed = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnMouseDown(MouseEventArgs mevent)
        {
            if (mevent.Button == MouseButtons.Left)
            {
                _isPressed = true;
                Invalidate();
            }
            base.OnMouseDown(mevent);
        }

        protected override void OnMouseUp(MouseEventArgs mevent)
        {
            _isPressed = false;
            Invalidate();
            base.OnMouseUp(mevent);
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            Invalidate();
            base.OnEnabledChanged(e);
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            Graphics g = pevent.Graphics;
            Color parentBg = (Parent != null && Parent.BackColor.A > 0) ? Parent.BackColor : SystemColors.Control;
            if (parentBg == Color.Transparent) parentBg = Color.FromArgb(247, 247, 248);
            g.Clear(parentBg);

            Color fill = BackColor;
            Color textCol = ForeColor;
            Color bCol = _borderColor;
            float bSize = _borderSize;

            if (!Enabled)
            {
                fill = Color.FromArgb(243, 244, 246);
                textCol = Color.FromArgb(156, 163, 175);
                bCol = Color.FromArgb(229, 231, 235);
                bSize = 1f;
            }
            else if (_isPressed)
            {
                bool isDark = (fill.R + fill.G + fill.B) < 300;
                fill = UiTheme.AdjustBrightness(fill, isDark ? 24 : -18);
            }
            else if (_isHovered)
            {
                bool isDark = (fill.R + fill.G + fill.B) < 300;
                fill = UiTheme.AdjustBrightness(fill, isDark ? 16 : -9);
            }

            Rectangle rect = new Rectangle(0, 0, Width, Height);
            UiTheme.DrawRoundedRect(g, rect, _cornerRadius, fill, bCol, bSize);

            Rectangle textRect = new Rectangle(4, 0, Math.Max(1, Width - 8), Height);
            TextFormatFlags flags = TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix;
            TextRenderer.DrawText(g, Text, Font, textRect, textCol, flags);
        }
    }
}
