using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace WordAddIn1.BrowserHost
{
    internal sealed class YiWriteBrowserHomePanel : Panel
    {
        private readonly float _dpi;
        private readonly Font _titleFont;
        private readonly Font _emptyFont;
        private IList<YiWriteBrowserHistoryEntry> _entries = new List<YiWriteBrowserHistoryEntry>();
        private bool _expanded;
        private int _hot = -1;
        private bool _hotExpand;

        public YiWriteBrowserHomePanel(float dpiScale)
        {
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            _titleFont = YiWriteBrowserGlyph.UiFont(8.5f);
            _emptyFont = YiWriteBrowserGlyph.UiFont(11f);
            Dock = DockStyle.Fill;
            BackColor = Color.White;
            DoubleBuffered = true;
        }

        public event YiWriteBrowserUrlHandler OpenRequested;

        public void SetEntries(IList<YiWriteBrowserHistoryEntry> entries)
        {
            _entries = entries ?? new List<YiWriteBrowserHistoryEntry>();
            if (_entries.Count <= 1)
            {
                _expanded = false;
            }

            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            LayoutTiles(out List<Rectangle> tiles, out Rectangle expand);
            int hot = -1;
            bool hotExpand = false;
            for (int i = 0; i < tiles.Count; i++)
            {
                if (tiles[i].Contains(e.Location))
                {
                    hot = i;
                    break;
                }
            }

            if (expand.Width > 0 && expand.Contains(e.Location))
            {
                hotExpand = true;
            }

            if (hot != _hot || hotExpand != _hotExpand)
            {
                _hot = hot;
                _hotExpand = hotExpand;
                Cursor = hot >= 0 || hotExpand ? Cursors.Hand : Cursors.Default;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hot = -1;
            _hotExpand = false;
            Cursor = Cursors.Default;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            LayoutTiles(out List<Rectangle> tiles, out Rectangle expand);
            if (expand.Width > 0 && expand.Contains(e.Location))
            {
                _expanded = !_expanded;
                Invalidate();
                return;
            }

            for (int i = 0; i < tiles.Count; i++)
            {
                if (!tiles[i].Contains(e.Location) || i >= _entries.Count)
                {
                    continue;
                }

                YiWriteBrowserUrlHandler handler = OpenRequested;
                if (handler != null)
                {
                    handler(this, _entries[i].Url);
                }

                return;
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.Clear(Color.White);
            if (_entries.Count == 0)
            {
                TextRenderer.DrawText(
                    g,
                    "还没有浏览记录",
                    _emptyFont,
                    ClientRectangle,
                    YiWriteBrowserChromeTheme.TextMuted,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
                return;
            }

            LayoutTiles(out List<Rectangle> tiles, out Rectangle expand);
            int circle = Scale(48);
            for (int i = 0; i < tiles.Count; i++)
            {
                YiWriteBrowserHistoryEntry entry = _entries[i];
                Rectangle tile = tiles[i];
                var bubble = new Rectangle(tile.X + (tile.Width - circle) / 2, tile.Y + Scale(4), circle, circle);
                if (i == _hot)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                    {
                        g.FillEllipse(brush, Rectangle.Inflate(bubble, Scale(4), Scale(4)));
                    }
                }

                using (GraphicsPath clip = new GraphicsPath())
                {
                    clip.AddEllipse(bubble);
                    GraphicsState state = g.Save();
                    g.SetClip(clip);
                    YiWriteBrowserGlyph.DrawImageOrLetter(g, bubble, entry.FaviconPng, entry.Title, entry.Url);
                    g.Restore(state);
                }

                var text = new Rectangle(tile.X + Scale(2), bubble.Bottom + Scale(6), tile.Width - Scale(4), Scale(32));
                TextRenderer.DrawText(
                    g,
                    string.IsNullOrEmpty(entry.Title) ? entry.Url : entry.Title,
                    _titleFont,
                    text,
                    YiWriteBrowserChromeTheme.TextMuted,
                    TextFormatFlags.HorizontalCenter
                    | TextFormatFlags.WordBreak
                    | TextFormatFlags.EndEllipsis
                    | TextFormatFlags.TextBoxControl);
            }

            if (expand.Width > 0)
            {
                DrawExpand(g, expand);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _titleFont.Dispose();
                _emptyFont.Dispose();
            }

            base.Dispose(disposing);
        }

        private void DrawExpand(Graphics g, Rectangle tile)
        {
            int circle = Scale(48);
            var bubble = new Rectangle(tile.X + (tile.Width - circle) / 2, tile.Y + Scale(4), circle, circle);
            using (var brush = new SolidBrush(_hotExpand ? Color.FromArgb(0xE8, 0xEA, 0xED) : Color.FromArgb(0xF1, 0xF3, 0xF4)))
            {
                g.FillEllipse(brush, bubble);
            }

            using (var pen = new Pen(YiWriteBrowserChromeTheme.TextMuted, 1.6f))
            {
                int cx = bubble.X + bubble.Width / 2;
                int cy = bubble.Y + bubble.Height / 2;
                int arm = Scale(6);
                if (_expanded)
                {
                    g.DrawLine(pen, cx - arm, cy + Scale(2), cx, cy - Scale(3));
                    g.DrawLine(pen, cx, cy - Scale(3), cx + arm, cy + Scale(2));
                }
                else
                {
                    g.DrawLine(pen, cx - arm, cy - Scale(2), cx, cy + Scale(3));
                    g.DrawLine(pen, cx, cy + Scale(3), cx + arm, cy - Scale(2));
                }
            }

            var text = new Rectangle(tile.X, bubble.Bottom + Scale(6), tile.Width, Scale(20));
            TextRenderer.DrawText(
                g,
                _expanded ? "收起" : "展开",
                _titleFont,
                text,
                YiWriteBrowserChromeTheme.TextMuted,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter);
        }

        private void LayoutTiles(out List<Rectangle> tiles, out Rectangle expand)
        {
            tiles = new List<Rectangle>();
            expand = Rectangle.Empty;
            int tileW = Scale(84);
            int tileH = Scale(96);
            int gap = Scale(8);
            int perRow = Math.Max(1, (Width - Scale(32)) / (tileW + gap));
            bool more = _entries.Count > perRow;
            int count = _entries.Count;
            if (!_expanded)
            {
                count = more ? Math.Max(0, perRow - 1) : _entries.Count;
            }
            else
            {
                count = Math.Min(24, _entries.Count);
            }

            int columns = _expanded ? perRow : Math.Max(1, count + (more ? 1 : 0));
            int rows = Math.Max(1, (int)Math.Ceiling((count + (more ? 1 : 0)) / (double)Math.Max(1, perRow)));
            if (!_expanded)
            {
                rows = 1;
            }

            int blockW = columns * tileW + Math.Max(0, columns - 1) * gap;
            int blockH = rows * tileH + Math.Max(0, rows - 1) * gap;
            int x0 = Math.Max(Scale(8), (Width - blockW) / 2);
            int y0 = Math.Max(Scale(24), (Height - blockH) / 2 - Scale(20));
            for (int i = 0; i < count; i++)
            {
                int col = _expanded ? i % perRow : i;
                int row = _expanded ? i / perRow : 0;
                tiles.Add(new Rectangle(x0 + col * (tileW + gap), y0 + row * (tileH + gap), tileW, tileH));
            }

            if (more)
            {
                int col = _expanded ? count % perRow : count;
                int row = _expanded ? count / perRow : 0;
                expand = new Rectangle(x0 + col * (tileW + gap), y0 + row * (tileH + gap), tileW, tileH);
            }
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }
    }
}
