using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Windows.Forms;

namespace WordAddIn1.BrowserHost
{
    internal delegate void YiWriteBrowserUrlHandler(object sender, string url);

    internal delegate void YiWriteBrowserRemoveHandler(object sender, bool removed);

    internal sealed class YiWriteBrowserSuggestPopup : Form
    {
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;

        private readonly float _dpi;
        private readonly Font _titleFont;
        private readonly Font _urlFont;
        private readonly List<YiWriteBrowserHistoryEntry> _items = new List<YiWriteBrowserHistoryEntry>();
        private int _selected = -1;
        private int _hot = -1;
        private int _scroll;

        public YiWriteBrowserSuggestPopup(float dpiScale)
        {
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            _titleFont = YiWriteBrowserGlyph.UiFont(9.5f);
            _urlFont = YiWriteBrowserGlyph.UiFont(8f);
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            DoubleBuffered = true;
            KeyPreview = false;
        }

        public event YiWriteBrowserUrlHandler OpenRequested;

        public event EventHandler DeleteRequested;

        public bool HasSelection
        {
            get { return _selected >= 0 && _selected < _items.Count; }
        }

        public string SelectedUrl
        {
            get { return HasSelection ? _items[_selected].Url : null; }
        }

        protected override bool ShowWithoutActivation
        {
            get { return true; }
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= WsExNoActivate | WsExToolWindow;
                return cp;
            }
        }

        public void ShowItems(Form owner, Rectangle anchor, IList<YiWriteBrowserHistoryEntry> items)
        {
            _items.Clear();
            if (items != null)
            {
                _items.AddRange(items);
            }

            _selected = -1;
            _hot = -1;
            _scroll = 0;
            if (_items.Count == 0)
            {
                HidePopup();
                return;
            }

            int row = RowHeight;
            int visible = Math.Min(8, _items.Count);
            int width = Math.Max(anchor.Width, Scale(360));
            int height = visible * row + Scale(8);
            Rectangle screen = Screen.FromRectangle(anchor).WorkingArea;
            int x = anchor.Left;
            int y = anchor.Bottom + Scale(4);
            if (y + height > screen.Bottom)
            {
                y = anchor.Top - height - Scale(4);
            }

            if (x + width > screen.Right)
            {
                x = screen.Right - width;
            }

            Bounds = new Rectangle(x, y, width, height);
            if (!Visible)
            {
                Show(owner);
            }

            Invalidate();
        }

        public void HidePopup()
        {
            if (Visible)
            {
                Hide();
            }
        }

        public void MoveSelection(int delta)
        {
            if (_items.Count == 0)
            {
                return;
            }

            if (_selected < 0)
            {
                _selected = delta > 0 ? 0 : _items.Count - 1;
            }
            else
            {
                _selected = Math.Max(0, Math.Min(_items.Count - 1, _selected + delta));
            }

            EnsureVisible(_selected);
            Invalidate();
        }

        public bool DeleteSelection()
        {
            if (!HasSelection)
            {
                return false;
            }

            EventHandler handler = DeleteRequested;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }

            return true;
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            int step = e.Delta > 0 ? -1 : 1;
            _scroll = Math.Max(0, Math.Min(Math.Max(0, _items.Count - VisibleRows()), _scroll + step));
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexAt(e.Location);
            if (index != _hot)
            {
                _hot = index;
                Invalidate();
            }
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hot = -1;
            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            int index = IndexAt(e.Location);
            if (index < 0)
            {
                return;
            }

            if (CloseBox(index).Contains(e.Location))
            {
                _selected = index;
                EventHandler handler = DeleteRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }

                return;
            }

            YiWriteBrowserUrlHandler open = OpenRequested;
            if (open != null)
            {
                open(this, _items[index].Url);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);
            using (var pen = new Pen(YiWriteBrowserChromeTheme.OmniboxBorder))
            {
                g.DrawRectangle(pen, 0, 0, Width - 1, Height - 1);
            }

            int row = RowHeight;
            int first = _scroll;
            int last = Math.Min(_items.Count, first + VisibleRows());
            for (int i = first; i < last; i++)
            {
                Rectangle bounds = RowBounds(i);
                bool hot = i == _hot || i == _selected;
                if (hot)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                    {
                        g.FillRectangle(brush, bounds);
                    }
                }

                int icon = Scale(16);
                var iconBox = new Rectangle(bounds.X + Scale(12), bounds.Y + (bounds.Height - icon) / 2, icon, icon);
                YiWriteBrowserHistoryEntry item = _items[i];
                YiWriteBrowserGlyph.DrawImageOrLetter(g, iconBox, item.FaviconPng, item.Title, item.Url);
                int textLeft = iconBox.Right + Scale(10);
                int textRight = bounds.Right - Scale(12);
                if (hot)
                {
                    Rectangle close = CloseBox(i);
                    textRight = close.Left - Scale(6);
                    using (var pen = new Pen(YiWriteBrowserChromeTheme.TextMuted, 1.4f))
                    {
                        int inset = Scale(4);
                        g.DrawLine(pen, close.Left + inset, close.Top + inset, close.Right - inset, close.Bottom - inset);
                        g.DrawLine(pen, close.Right - inset, close.Top + inset, close.Left + inset, close.Bottom - inset);
                    }
                }

                var titleRect = new Rectangle(textLeft, bounds.Y + Scale(4), Math.Max(8, textRight - textLeft), Scale(18));
                var urlRect = new Rectangle(textLeft, titleRect.Bottom, titleRect.Width, Scale(16));
                TextRenderer.DrawText(
                    g,
                    string.IsNullOrEmpty(item.Title) ? item.Url : item.Title,
                    _titleFont,
                    titleRect,
                    YiWriteBrowserChromeTheme.Text,
                    TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
                TextRenderer.DrawText(
                    g,
                    item.Url ?? "",
                    _urlFont,
                    urlRect,
                    YiWriteBrowserChromeTheme.TextMuted,
                    TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _titleFont.Dispose();
                _urlFont.Dispose();
            }

            base.Dispose(disposing);
        }

        private void EnsureVisible(int index)
        {
            if (index < _scroll)
            {
                _scroll = index;
            }
            else if (index >= _scroll + VisibleRows())
            {
                _scroll = index - VisibleRows() + 1;
            }
        }

        private int VisibleRows()
        {
            return Math.Max(1, (Height - Scale(8)) / RowHeight);
        }

        private int RowHeight
        {
            get { return Scale(44); }
        }

        private Rectangle RowBounds(int index)
        {
            int row = RowHeight;
            return new Rectangle(Scale(4), Scale(4) + (index - _scroll) * row, Width - Scale(8), row);
        }

        private Rectangle CloseBox(int index)
        {
            Rectangle row = RowBounds(index);
            int size = Scale(16);
            return new Rectangle(row.Right - Scale(8) - size, row.Y + (row.Height - size) / 2, size, size);
        }

        private int IndexAt(Point point)
        {
            int first = _scroll;
            int last = Math.Min(_items.Count, first + VisibleRows());
            for (int i = first; i < last; i++)
            {
                if (RowBounds(i).Contains(point))
                {
                    return i;
                }
            }

            return -1;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }
    }
}
