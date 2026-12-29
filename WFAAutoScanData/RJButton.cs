using System;
using System.ComponentModel;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Windows.Forms;

namespace CustomControls.RJControls
{
    public class RJButton : Button
    {
        // Fields
        private int borderSize = 0;
        private int borderRadius = 0;
        private Color borderColor = Color.PaleVioletRed;
        private Color hoverColor = Color.Empty;
        private Color disabledBackColor = Color.FromArgb(203, 213, 225); // Xám nhạt hiện đại khi Disabled
        private Color disabledForeColor = Color.FromArgb(100, 116, 139); // Xám đậm dễ đọc khi Disabled
        private bool isHovered = false;
        private bool isPressed = false;

        // Properties
        [Category("RJ Code Advance")]
        public int BorderSize
        {
            get { return borderSize; }
            set { borderSize = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public int BorderRadius
        {
            get { return borderRadius; }
            set { borderRadius = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public Color BorderColor
        {
            get { return borderColor; }
            set { borderColor = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public Color HoverColor
        {
            get { return hoverColor; }
            set { hoverColor = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public Color DisabledBackColor
        {
            get { return disabledBackColor; }
            set { disabledBackColor = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public Color DisabledForeColor
        {
            get { return disabledForeColor; }
            set { disabledForeColor = value; this.Invalidate(); }
        }

        [Category("RJ Code Advance")]
        public Color BackgroundColor
        {
            get { return this.BackColor; }
            set { this.BackColor = value; }
        }

        [Category("RJ Code Advance")]
        public Color TextColor
        {
            get { return this.ForeColor; }
            set { this.ForeColor = value; }
        }

        // Constructor
        public RJButton()
        {
            this.FlatStyle = FlatStyle.Flat;
            this.FlatAppearance.BorderSize = 0;
            this.Size = new Size(150, 40);
            this.BackColor = Color.MediumSlateBlue;
            this.ForeColor = Color.White;
            this.Cursor = Cursors.Hand;
            this.Resize += new EventHandler(Button_Resize);
        }

        // Bắt sự kiện Hover và Click
        protected override void OnMouseEnter(EventArgs e)
        {
            base.OnMouseEnter(e);
            isHovered = true;
            this.Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            isHovered = false;
            isPressed = false;
            this.Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs mevent)
        {
            base.OnMouseDown(mevent);
            if (mevent.Button == MouseButtons.Left)
            {
                isPressed = true;
                this.Invalidate();
            }
        }

        protected override void OnMouseUp(MouseEventArgs mevent)
        {
            base.OnMouseUp(mevent);
            isPressed = false;
            this.Invalidate();
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            if (!this.Enabled)
            {
                isHovered = false;
                isPressed = false;
            }
            this.Invalidate();
        }

        // Methods
        private GraphicsPath GetFigurePath(Rectangle rect, int radius)
        {
            GraphicsPath path = new GraphicsPath();
            float curveSize = radius * 2F;

            path.StartFigure();
            path.AddArc(rect.X, rect.Y, curveSize, curveSize, 180, 90);
            path.AddArc(rect.Right - curveSize, rect.Y, curveSize, curveSize, 270, 90);
            path.AddArc(rect.Right - curveSize, rect.Bottom - curveSize, curveSize, curveSize, 0, 90);
            path.AddArc(rect.X, rect.Bottom - curveSize, curveSize, curveSize, 90, 90);
            path.CloseFigure();
            return path;
        }

        protected override void OnPaint(PaintEventArgs pevent)
        {
            base.OnPaint(pevent);

            Rectangle rectSurface = this.ClientRectangle;
            Rectangle rectBorder = Rectangle.Inflate(rectSurface, -borderSize, -borderSize);
            int smoothSize = borderSize > 0 ? borderSize : 2;

            // 1. Phân biệt rõ màu nền & màu chữ giữa Enabled và Disabled
            Color currentBackColor;
            Color currentForeColor;
            Color currentBorderColor;

            if (!this.Enabled)
            {
                currentBackColor = disabledBackColor;
                currentForeColor = disabledForeColor;
                currentBorderColor = Color.FromArgb(180, 190, 205);
            }
            else
            {
                currentForeColor = this.ForeColor;
                currentBorderColor = borderColor;

                if (isPressed)
                    currentBackColor = ControlPaint.Dark(this.BackColor, 0.12f);
                else if (isHovered)
                    currentBackColor = hoverColor != Color.Empty ? hoverColor : ControlPaint.Light(this.BackColor, 0.22f);
                else
                    currentBackColor = this.BackColor;
            }

            // 2. Vẽ nền và viền
            if (borderRadius > 2)
            {
                using (GraphicsPath pathSurface = GetFigurePath(rectSurface, borderRadius))
                using (GraphicsPath pathBorder = GetFigurePath(rectBorder, Math.Max(1, borderRadius - borderSize)))
                using (Pen penSurface = new Pen(this.Parent?.BackColor ?? Color.White, smoothSize))
                using (Pen penBorder = new Pen(currentBorderColor, borderSize))
                using (SolidBrush brushSurface = new SolidBrush(currentBackColor))
                {
                    pevent.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
                    this.Region = new Region(pathSurface);

                    pevent.Graphics.FillPath(brushSurface, pathSurface);
                    pevent.Graphics.DrawPath(penSurface, pathSurface);

                    if (borderSize >= 1)
                        pevent.Graphics.DrawPath(penBorder, pathBorder);

                    if (isHovered && this.Enabled && borderSize == 0)
                    {
                        using (Pen penGlow = new Pen(Color.FromArgb(140, Color.White), 2))
                            pevent.Graphics.DrawPath(penGlow, pathSurface);
                    }
                }
            }
            else
            {
                pevent.Graphics.SmoothingMode = SmoothingMode.None;
                this.Region = new Region(rectSurface);

                using (SolidBrush brushSurface = new SolidBrush(currentBackColor))
                    pevent.Graphics.FillRectangle(brushSurface, rectSurface);

                if (borderSize >= 1)
                {
                    using (Pen penBorder = new Pen(currentBorderColor, borderSize))
                    {
                        penBorder.Alignment = PenAlignment.Inset;
                        pevent.Graphics.DrawRectangle(penBorder, 0, 0, this.Width - 1, this.Height - 1);
                    }
                }
                else if (isHovered && this.Enabled)
                {
                    using (Pen penGlow = new Pen(Color.FromArgb(140, Color.White), 2))
                    {
                        penGlow.Alignment = PenAlignment.Inset;
                        pevent.Graphics.DrawRectangle(penGlow, 0, 0, this.Width - 1, this.Height - 1);
                    }
                }
            }

            // 3. Vẽ Icon (tự động làm mờ 45% nếu nút bị Disabled)
            if (this.Image != null)
            {
                int imgX = string.IsNullOrEmpty(this.Text) ? (this.Width - this.Image.Width) / 2 : 12;
                int imgY = (this.Height - this.Image.Height) / 2;
                Rectangle imgRect = new Rectangle(imgX, imgY, this.Image.Width, this.Image.Height);

                if (this.Enabled)
                {
                    pevent.Graphics.DrawImage(this.Image, imgRect);
                }
                else
                {
                    using (ImageAttributes attr = new ImageAttributes())
                    {
                        ColorMatrix matrix = new ColorMatrix { Matrix33 = 0.45f }; // Độ mờ 45%
                        attr.SetColorMatrix(matrix);
                        pevent.Graphics.DrawImage(this.Image, imgRect, 0, 0, this.Image.Width, this.Image.Height, GraphicsUnit.Pixel, attr);
                    }
                }
            }

            // 4. Vẽ chữ (chỉ gọi 1 lần duy nhất)
            if (!string.IsNullOrEmpty(this.Text))
            {
                TextRenderer.DrawText(
                    pevent.Graphics,
                    this.Text,
                    this.Font,
                    rectSurface,
                    currentForeColor,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter
                );
            }
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            if (this.Parent != null)
                this.Parent.BackColorChanged += new EventHandler(Container_BackColorChanged);
        }

        private void Container_BackColorChanged(object sender, EventArgs e)
        {
            this.Invalidate();
        }
        private void Button_Resize(object sender, EventArgs e)
        {
            if (borderRadius > this.Height)
                borderRadius = this.Height;
        }
    }
}