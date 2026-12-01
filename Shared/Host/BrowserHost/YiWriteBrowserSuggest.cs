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

    internal sealed class YiWriteBrowserSuggestPopup : Form, IMessageFilter
    {
        private const int WsExNoActivate = 0x08000000;
        private const int WsExToolWindow = 0x00000080;

        private readonly float _dpi;
        private readonly Font _titleFont;
        private readonly Font _urlFont;
        private readonly Font _urlBoldFont;
        private readonly List<YiWriteBrowserHistoryEntry> _items = new List<YiWriteBrowserHistoryEntry>();
        private string _query = "";
        private Rectangle _anchor;
        private bool _filtering;
        private int _selected = -1;
        private int _hot = -1;
        private int _scroll;

        public YiWriteBrowserSuggestPopup(float dpiScale)
        {
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            _titleFont = YiWriteBrowserGlyph.UiFont(10f);
            _urlFont = YiWriteBrowserGlyph.UiFont(10f);
            _urlBoldFont = YiWriteBrowserGlyph.UiFont(10f, FontStyle.Bold);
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

        public void ShowItems(Form owner, Rectangle anchor, IList<YiWriteBrowserHistoryEntry> items, string query)
        {
            _items.Clear();
            _query = query ?? "";
            if (items != null)
            {
                _items.AddRange(items);
            }

            _selected = -1;
            _hot = -1;
            _scroll = 0;
            _anchor = anchor;
            if (_items.Count == 0)
            {
                HidePopup();
                return;
            }

            int row = RowHeight;
            int visible = Math.Min(8, _items.Count);
            int width = Math.Max(8, anchor.Width);
            Rectangle screen = Screen.FromRectangle(anchor).WorkingArea;
            int below = screen.Bottom - anchor.Bottom;
            int chrome = Scale(12);
            while (visible > 1 && visible * row + chrome > below)
            {
                visible--;
            }

            int height = visible * row + chrome;
            int x = anchor.Left;
            int y = anchor.Bottom - 2;
            Bounds = new Rectangle(x, y, width, height);
            ApplyShape();
            AttachFilter();
            if (!Visible)
            {
                Show(owner);
            }

            Invalidate();
        }

        public void HidePopup()
        {
            DetachFilter();
            if (Visible)
            {
                Hide();
            }
        }

        public bool PreFilterMessage(ref Message m)
        {
            const int WmLButtonDown = 0x0201;
            const int WmRButtonDown = 0x0204;
            const int WmMButtonDown = 0x0207;
            const int WmNcLButtonDown = 0x00A1;
            if (!Visible
                || (m.Msg != WmLButtonDown && m.Msg != WmRButtonDown && m.Msg != WmMButtonDown && m.Msg != WmNcLButtonDown))
            {
                return false;
            }

            Point screen = Cursor.Position;
            if (Bounds.Contains(screen) || _anchor.Contains(screen))
            {
                return false;
            }

            HidePopup();
            return false;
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
            int radius = Scale(16);
            using (var pen = new Pen(YiWriteBrowserChromeTheme.OmniboxBorder, 1f))
            using (GraphicsPath stroke = BottomOpenStroke(new Rectangle(0, 0, Width - 1, Height - 1), radius))
            {
                g.DrawPath(pen, stroke);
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

                DrawSuggestionLine(
                    g,
                    new Rectangle(textLeft, bounds.Y, Math.Max(8, textRight - textLeft), bounds.Height),
                    item);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                DetachFilter();
                _titleFont.Dispose();
                _urlFont.Dispose();
                _urlBoldFont.Dispose();
            }

            base.Dispose(disposing);
        }

        private void AttachFilter()
        {
            if (_filtering)
            {
                return;
            }

            Application.AddMessageFilter(this);
            _filtering = true;
        }

        private void DetachFilter()
        {
            if (!_filtering)
            {
                return;
            }

            Application.RemoveMessageFilter(this);
            _filtering = false;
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

        private void ApplyShape()
        {
            int radius = Scale(16);
            using (GraphicsPath path = BottomRounded(new Rectangle(0, 0, Width, Height), radius))
            {
                Region previous = Region;
                Region = new Region(path);
                if (previous != null)
                {
                    previous.Dispose();
                }
            }
        }

        private static GraphicsPath BottomRounded(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddLine(bounds.X, bounds.Y, bounds.Right, bounds.Y);
            path.AddLine(bounds.Right, bounds.Y, bounds.Right, bounds.Bottom - r);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.AddLine(bounds.X, bounds.Bottom - r, bounds.X, bounds.Y);
            path.CloseFigure();
            return path;
        }

        private static GraphicsPath BottomOpenStroke(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddLine(bounds.X, bounds.Y, bounds.X, bounds.Bottom - r);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 180, -90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 90, -90);
            path.AddLine(bounds.Right, bounds.Bottom - r, bounds.Right, bounds.Y);
            return path;
        }

        private int VisibleRows()
        {
            return Math.Max(1, (Height - Scale(12)) / RowHeight);
        }

        private int RowHeight
        {
            get { return Scale(34); }
        }

        private Rectangle RowBounds(int index)
        {
            int row = RowHeight;
            return new Rectangle(Scale(6), (index - _scroll) * row, Width - Scale(12), row);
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

        private void DrawSuggestionLine(Graphics g, Rectangle bounds, YiWriteBrowserHistoryEntry item)
        {
            string title = (item.Title ?? "").Trim();
            string url = DisplayUrl(item.Url);
            int match = -1;
            int matchLen = 0;
            string needle = MatchNeedle(_query);
            if (needle.Length > 0 && url.Length > 0)
            {
                match = url.IndexOf(needle, StringComparison.OrdinalIgnoreCase);
                if (match >= 0)
                {
                    matchLen = needle.Length;
                }
            }

            if (title.Length == 0)
            {
                DrawUrl(g, bounds, url, match, matchLen);
                return;
            }

            string separator = url.Length == 0 ? "" : " - ";
            int sepWidth = separator.Length == 0 ? 0 : Measure(g, separator, _titleFont);
            int urlWidth = MeasureUrl(g, url, match, matchLen);
            int titleWidth = Measure(g, title, _titleFont);
            int titleLimit = titleWidth;
            int urlLimit = urlWidth;
            int available = bounds.Width;
            if (titleWidth + sepWidth + urlWidth > available)
            {
                int urlFloor = Math.Min(urlWidth, Math.Max(Scale(96), available / 2));
                titleLimit = Math.Max(0, available - sepWidth - urlFloor);
                urlLimit = Math.Max(0, available - sepWidth - Math.Min(titleWidth, titleLimit));
                if (titleLimit < Scale(24) && titleWidth > 0)
                {
                    titleLimit = Math.Min(titleWidth, Math.Max(Scale(24), available / 3));
                    urlLimit = Math.Max(0, available - sepWidth - titleLimit);
                }
            }

            int x = bounds.X;
            if (titleLimit > 0)
            {
                var titleRect = new Rectangle(x, bounds.Y, titleLimit, bounds.Height);
                TextRenderer.DrawText(
                    g,
                    title,
                    _titleFont,
                    titleRect,
                    YiWriteBrowserChromeTheme.Text,
                    TextFormatFlags.EndEllipsis | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
                x += Math.Min(titleLimit, titleWidth);
            }

            if (separator.Length > 0 && x < bounds.Right)
            {
                TextRenderer.DrawText(
                    g,
                    separator,
                    _titleFont,
                    new Rectangle(x, bounds.Y, sepWidth, bounds.Height),
                    YiWriteBrowserChromeTheme.Text,
                    TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine);
                x += sepWidth;
            }

            if (url.Length > 0 && urlLimit > 0)
            {
                DrawUrl(g, new Rectangle(x, bounds.Y, urlLimit, bounds.Height), url, match, matchLen);
            }
        }

        private void DrawUrl(Graphics g, Rectangle bounds, string url, int match, int matchLen)
        {
            string before = match > 0 ? url.Substring(0, match) : "";
            string mid = match >= 0 ? url.Substring(match, matchLen) : "";
            string after = match >= 0 ? url.Substring(match + matchLen) : url;
            int x = bounds.X;
            int right = bounds.Right;
            x = DrawUrlPiece(g, before, _urlFont, x, bounds.Y, bounds.Height, right, false);
            x = DrawUrlPiece(g, mid, _urlBoldFont, x, bounds.Y, bounds.Height, right, after.Length == 0);
            DrawUrlPiece(g, after, _urlFont, x, bounds.Y, bounds.Height, right, true);
        }

        private static int DrawUrlPiece(Graphics g, string text, Font font, int x, int y, int height, int right, bool ellipsis)
        {
            if (string.IsNullOrEmpty(text) || x >= right)
            {
                return x;
            }

            int available = right - x;
            int width = Measure(g, text, font);
            var rect = new Rectangle(x, y, Math.Min(width, available), height);
            TextFormatFlags flags = TextFormatFlags.VerticalCenter
                | TextFormatFlags.NoPadding
                | TextFormatFlags.NoPrefix
                | TextFormatFlags.SingleLine;
            if (width > available)
            {
                if (!ellipsis)
                {
                    return right;
                }

                flags |= TextFormatFlags.EndEllipsis;
                rect.Width = available;
            }

            TextRenderer.DrawText(g, text, font, rect, Color.FromArgb(0x1A, 0x73, 0xE8), flags);
            return x + Math.Min(width, available);
        }

        private int MeasureUrl(Graphics g, string url, int match, int matchLen)
        {
            if (string.IsNullOrEmpty(url))
            {
                return 0;
            }

            if (match < 0)
            {
                return Measure(g, url, _urlFont);
            }

            string before = match > 0 ? url.Substring(0, match) : "";
            string mid = url.Substring(match, matchLen);
            string after = url.Substring(match + matchLen);
            return Measure(g, before, _urlFont) + Measure(g, mid, _urlBoldFont) + Measure(g, after, _urlFont);
        }

        private static int Measure(Graphics g, string text, Font font)
        {
            if (string.IsNullOrEmpty(text))
            {
                return 0;
            }

            return TextRenderer.MeasureText(
                g,
                text,
                font,
                new Size(int.MaxValue, int.MaxValue),
                TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix | TextFormatFlags.SingleLine).Width;
        }

        private static string DisplayUrl(string url)
        {
            string text = StripScheme(url);
            if (text.EndsWith("/"))
            {
                text = text.Substring(0, text.Length - 1);
            }

            return text;
        }

        private static string MatchNeedle(string query)
        {
            return DisplayUrl(query).Trim();
        }

        private static string StripScheme(string url)
        {
            string text = (url ?? "").Trim();
            if (text.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return text.Substring("https://".Length);
            }

            if (text.StartsWith("http://", StringComparison.OrdinalIgnoreCase))
            {
                return text.Substring("http://".Length);
            }

            return text;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }
    }
}
