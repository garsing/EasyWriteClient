using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace WordAddIn1.BrowserHost
{
    internal static class YiWriteBrowserChromeTheme
    {
        public static readonly Color Frame = Color.FromArgb(0xDE, 0xE1, 0xE6);
        public static readonly Color Toolbar = Color.White;
        public static readonly Color TabSelected = Color.White;
        public static readonly Color TabHover = Color.FromArgb(0xE8, 0xEA, 0xED);
        public static readonly Color Omnibox = Color.FromArgb(0xF1, 0xF3, 0xF4);
        public static readonly Color OmniboxFocus = Color.White;
        public static readonly Color OmniboxBorder = Color.FromArgb(0xC4, 0xC7, 0xC5);
        public static readonly Color Text = Color.FromArgb(0x1F, 0x1F, 0x1F);
        public static readonly Color TextMuted = Color.FromArgb(0x44, 0x47, 0x46);
        public static readonly Color CloseHover = Color.FromArgb(0xE8, 0x11, 0x23);
        public static readonly Color CaptionHover = Color.FromArgb(0xE8, 0xEA, 0xED);
        public static readonly Color PlusHover = Color.FromArgb(0xE8, 0xEA, 0xED);
    }

    internal sealed class YiWriteBrowserTabStrip : Control
    {
        private const int WmNclButtonDown = 0xA1;
        private const int HtCaption = 0x2;

        private readonly float _dpi;
        private readonly Font _tabFont;
        private readonly YiWriteBrowserCaptionButton _btnMin;
        private readonly YiWriteBrowserCaptionButton _btnMax;
        private readonly YiWriteBrowserCaptionButton _btnClose;

        private IList<YiWriteBrowserPage> _pages = new List<YiWriteBrowserPage>();
        private YiWriteBrowserPage _front;
        private int _hotTab = -1;
        private bool _hotClose;
        private bool _hotPlus;
        private bool _captionAwaitDrag;
        private Point _captionDownScreen;
        private int _pressTab = -1;
        private Point _pressAt;
        private bool _tabDragging;
        private bool _suppressClick;
        private int _dropIndex = -1;
        private int _cueIndex = -1;
        private int _cueWidth;
        private int _grabX;
        private int _grabY;
        private int _dragWidth;
        private int _dragHeight;
        private bool _moveWindow;
        private bool _windowOut;
        private bool _torn;
        private YiWriteBrowserForm _carrier;
        private float[] _slideLeft;
        private Timer _slideTimer;
        private YiWriteTabGhost _ghost;

        public YiWriteBrowserTabStrip(float dpiScale)
        {
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            _tabFont = new Font("Segoe UI", 9f, FontStyle.Regular, GraphicsUnit.Point);
            Disposed += (s, e) =>
            {
                if (_slideTimer != null)
                {
                    _slideTimer.Stop();
                    _slideTimer.Dispose();
                    _slideTimer = null;
                }

                if (_ghost != null)
                {
                    _ghost.Close();
                    _ghost = null;
                }
            };

            SetStyle(
                ControlStyles.AllPaintingInWmPaint
                | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw
                | ControlStyles.Selectable,
                true);

            Dock = DockStyle.Top;
            BackColor = YiWriteBrowserChromeTheme.Frame;
            TabStop = false;

            int btnW = Scale(46);
            _btnClose = new YiWriteBrowserCaptionButton(YiWriteBrowserCaptionKind.Close, _dpi)
            {
                Dock = DockStyle.Right,
                Width = btnW
            };
            _btnClose.Click += (s, e) =>
            {
                EventHandler handler = CloseWindowRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }
            };

            _btnMax = new YiWriteBrowserCaptionButton(YiWriteBrowserCaptionKind.Maximize, _dpi)
            {
                Dock = DockStyle.Right,
                Width = btnW
            };
            _btnMax.Click += (s, e) =>
            {
                EventHandler handler = MaximizeRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }
            };

            _btnMin = new YiWriteBrowserCaptionButton(YiWriteBrowserCaptionKind.Minimize, _dpi)
            {
                Dock = DockStyle.Right,
                Width = btnW
            };
            _btnMin.Click += (s, e) =>
            {
                EventHandler handler = MinimizeRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }
            };

            Controls.Add(_btnMin);
            Controls.Add(_btnMax);
            Controls.Add(_btnClose);
            Height = Scale(36);
        }

        public event EventHandler<string> TabActivateRequested;

        public event EventHandler<string> TabCloseRequested;

        public event EventHandler NewTabRequested;

        public event EventHandler MinimizeRequested;

        public event EventHandler MaximizeRequested;

        public event EventHandler CloseWindowRequested;

        public void BindPages(IList<YiWriteBrowserPage> pages, YiWriteBrowserPage front)
        {
            _pages = pages ?? new List<YiWriteBrowserPage>();
            _front = front;
            Invalidate();
        }

        public void SetMaximized(bool maximized)
        {
            _btnMax.Kind = maximized
                ? YiWriteBrowserCaptionKind.Restore
                : YiWriteBrowserCaptionKind.Maximize;
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                _tabFont.Dispose();
            }

            base.Dispose(disposing);
        }

        protected override void OnResize(EventArgs e)
        {
            base.OnResize(e);
            if (_btnClose == null || _btnMax == null || _btnMin == null)
            {
                return;
            }

            int h = Height;
            _btnClose.Height = h;
            _btnMax.Height = h;
            _btnMin.Height = h;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;

            using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.Frame))
            {
                g.FillRectangle(brush, ClientRectangle);
            }

            LayoutTabs(out List<Rectangle> tabs, out Rectangle plus);
            if ((_tabDragging && !_windowOut && !_torn) || _cueIndex >= 0)
            {
                DrawSlidingTabs(g, tabs);
            }
            else
            {
                for (int i = 0; i < tabs.Count; i++)
                {
                    DrawTab(g, i, tabs[i]);
                }
            }

            if (!_tabDragging && _cueIndex < 0)
            {
                DrawTabSeparators(g, tabs);
            }

            DrawPlus(g, plus);
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (_pressTab >= 0 && e.Button == MouseButtons.Left)
            {
                int dx = e.X - _pressAt.X;
                int dy = e.Y - _pressAt.Y;
                if (!_tabDragging && dx * dx + dy * dy >= 16)
                {
                    BeginTabDrag();
                }

                if (_tabDragging)
                {
                    DragTab(e.Location);
                    return;
                }
            }

            if (_captionAwaitDrag && e.Button == MouseButtons.Left)
            {
                int dx = Cursor.Position.X - _captionDownScreen.X;
                int dy = Cursor.Position.Y - _captionDownScreen.Y;
                if (dx * dx + dy * dy >= 16)
                {
                    _captionAwaitDrag = false;
                    Capture = false;
                    YiWriteBrowserForm dragForm = FindForm() as YiWriteBrowserForm;
                    if (dragForm != null && dragForm.IsCustomMaximized)
                    {
                        dragForm.ToggleMaximizeRestore();
                    }

                    BeginCaptionDrag();
                }

                return;
            }

            HitTest(e.Location, out int tab, out bool close, out bool plus);
            if (tab == _hotTab && close == _hotClose && plus == _hotPlus)
            {
                return;
            }

            _hotTab = tab;
            _hotClose = close;
            _hotPlus = plus;
            Invalidate();
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            _hotTab = -1;
            _hotClose = false;
            _hotPlus = false;
            Invalidate();
        }

        protected override void OnMouseClick(MouseEventArgs e)
        {
            base.OnMouseClick(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            if (_suppressClick)
            {
                _suppressClick = false;
                return;
            }

            HitTest(e.Location, out int tab, out bool close, out bool plus);
            if (plus)
            {
                EventHandler handler = NewTabRequested;
                if (handler != null)
                {
                    handler(this, EventArgs.Empty);
                }

                return;
            }

            if (tab < 0 || tab >= _pages.Count)
            {
                return;
            }

            YiWriteBrowserPage page = _pages[tab];
            if (page == null)
            {
                return;
            }

            if (close)
            {
                EventHandler<string> closeHandler = TabCloseRequested;
                if (closeHandler != null)
                {
                    closeHandler(this, page.TabUuid);
                }

                return;
            }

            EventHandler<string> activate = TabActivateRequested;
            if (activate != null)
            {
                activate(this, page.TabUuid);
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            HitTest(e.Location, out int tab, out bool close, out bool plus);
            if (tab >= 0 && !close && !plus)
            {
                _pressTab = tab;
                _pressAt = e.Location;
                _tabDragging = false;
                Capture = true;
                return;
            }

            if (tab >= 0 || close || plus)
            {
                return;
            }

            YiWriteBrowserForm form = FindForm() as YiWriteBrowserForm;
            if (form == null)
            {
                return;
            }

            if (form.IsCustomMaximized)
            {
                _captionAwaitDrag = true;
                _captionDownScreen = Cursor.Position;
                Capture = true;
                return;
            }

            BeginCaptionDrag();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_tabDragging && _pressTab >= 0)
            {
                int index = _pressTab;
                YiWriteBrowserForm self = FindForm() as YiWriteBrowserForm;
                bool windowOut = _windowOut;
                bool torn = _torn;
                YiWriteBrowserForm carrier = _carrier;
                YiWriteBrowserForm landed = null;
                int insert = 0;
                if (!windowOut)
                {
                    TryStrip(_windowOut ? carrier : null, out landed, out insert);
                }

                EndTabDrag();
                _suppressClick = true;
                _pressTab = -1;
                _captionAwaitDrag = false;
                Capture = false;
                if (windowOut || self == null)
                {
                    return;
                }

                if (!torn && (landed == null || ReferenceEquals(landed, self)))
                {
                    if (landed != null)
                    {
                        self.MoveTab(index, insert);
                    }

                    return;
                }

                YiWriteBrowserForm from = carrier ?? self;
                int fromIndex = ReferenceEquals(from, self) ? index : 0;
                if (landed != null && !ReferenceEquals(landed, from))
                {
                    from.TransferTab(fromIndex, landed, insert);
                }

                if (from != null && !from.IsDisposed && from.Left < -10000)
                {
                    PlaceCarrier(from);
                }

                return;
            }

            _pressTab = -1;
            _tabDragging = false;
            _captionAwaitDrag = false;
            Capture = false;
        }

        private void BeginTabDrag()
        {
            _tabDragging = true;
            LayoutTabs(out List<Rectangle> tabs, out _);
            if (_pressTab < 0 || _pressTab >= tabs.Count)
            {
                return;
            }

            Rectangle tab = tabs[_pressTab];
            _dragWidth = tab.Width;
            _dragHeight = tab.Height;
            _grabX = _pressAt.X - tab.Left;
            _grabY = _pressAt.Y - tab.Top;
            _slideLeft = new float[tabs.Count];
            for (int i = 0; i < tabs.Count; i++)
            {
                _slideLeft[i] = tabs[i].Left;
            }

            _moveWindow = _pages != null && _pages.Count <= 1;
            _windowOut = false;
            _torn = false;
            _carrier = null;
            if (_ghost == null)
            {
                _ghost = new YiWriteTabGhost();
            }

            Point screen = PointToScreen(tab.Location);
            _ghost.ShowTab(this, _pressTab, screen, tab.Size);
            Capture = true;
            EnsureSlideTimer();
        }

        private void DragTab(Point location)
        {
            YiWriteBrowserForm self = FindForm() as YiWriteBrowserForm;
            YiWriteBrowserForm skip = _windowOut ? _carrier : null;
            YiWriteBrowserForm landed;
            int insert;
            bool over = TryStrip(skip, out landed, out insert);
            if (over)
            {
                _windowOut = false;
                _dropIndex = -1;
                if (_carrier != null && !_carrier.IsDisposed && _carrier.Left > -10000)
                {
                    _carrier.Location = new Point(-20000, -20000);
                }

                ShowGhost();
                YiWriteBrowserHost.ForEach(candidate =>
                {
                    if (!ReferenceEquals(candidate, landed))
                    {
                        candidate.ClearDropCue();
                    }
                });
                if (self != null && ReferenceEquals(landed, self) && !_torn)
                {
                    _dropIndex = insert;
                }
                else if (landed != null)
                {
                    landed.SetDropCue(insert, _dragWidth);
                }
            }
            else
            {
                _windowOut = true;
                _dropIndex = -1;
                YiWriteBrowserHost.ForEach(candidate => candidate.ClearDropCue());
                if (_ghost != null)
                {
                    _ghost.HideTab();
                }

                EnsureCarrier(self);
                if (_carrier != null)
                {
                    PlaceCarrier(_carrier);
                }
            }

            Capture = true;
            EnsureSlideTimer();
            Invalidate();
        }

        private void EnsureCarrier(YiWriteBrowserForm self)
        {
            if (_carrier != null && !_carrier.IsDisposed)
            {
                return;
            }

            if (_moveWindow)
            {
                _carrier = self;
                return;
            }

            if (self == null)
            {
                return;
            }

            _carrier = self.DetachToWindow(_pressTab);
            _torn = _carrier != null;
        }

        private void PlaceCarrier(YiWriteBrowserForm form)
        {
            if (form == null || form.IsDisposed)
            {
                return;
            }

            if (form.IsCustomMaximized)
            {
                form.ToggleMaximizeRestore();
            }

            Point desired = new Point(Cursor.Position.X - _grabX, Cursor.Position.Y - _grabY);
            Point tabInForm = form.PointToClient(form.TabScreenOrigin(0));
            form.Location = new Point(desired.X - tabInForm.X, desired.Y - tabInForm.Y);
            form.Opacity = 1;
        }

        private void ShowGhost()
        {
            if (_ghost == null)
            {
                _ghost = new YiWriteTabGhost();
            }

            YiWriteBrowserTabStrip strip = this;
            int index = _pressTab;
            if (_torn && _carrier != null && !_carrier.IsDisposed)
            {
                strip = _carrier.TabStripForDrag();
                index = 0;
            }

            _ghost.ShowTab(
                strip,
                index,
                new Point(Cursor.Position.X - _grabX, Cursor.Position.Y - _grabY),
                new Size(_dragWidth, _dragHeight));
        }

        private bool TryStrip(YiWriteBrowserForm skip, out YiWriteBrowserForm landed, out int insert)
        {
            YiWriteBrowserForm found = null;
            int slotFound = 0;
            Point screen = Cursor.Position;
            YiWriteBrowserForm self = FindForm() as YiWriteBrowserForm;
            YiWriteBrowserHost.ForEach(candidate =>
            {
                if (found != null || ReferenceEquals(candidate, skip) || candidate.Left < -10000)
                {
                    return;
                }

                int ignore = !_torn && ReferenceEquals(candidate, self) ? _pressTab : -1;
                int slot;
                if (candidate.TryTabStripInsert(screen, ignore, DragProbeScreenX(), _dragWidth, out slot))
                {
                    found = candidate;
                    slotFound = slot;
                }
            });

            landed = found;
            insert = slotFound;
            return found != null;
        }

        private void EndTabDrag()
        {
            _tabDragging = false;
            _dropIndex = -1;
            _moveWindow = false;
            _windowOut = false;
            _torn = false;
            _carrier = null;
            if (_ghost != null)
            {
                _ghost.HideTab();
            }

            YiWriteBrowserHost.ForEach(candidate => candidate.ClearDropCue());
            Invalidate();
        }

        private void EnsureSlideTimer()
        {
            if (_slideTimer == null)
            {
                _slideTimer = new Timer { Interval = 16 };
                _slideTimer.Tick += (s, e) =>
                {
                    Invalidate();
                    if (!_tabDragging && _cueIndex < 0 && SlidesSettled())
                    {
                        _slideTimer.Stop();
                    }
                };
            }

            if (!_slideTimer.Enabled)
            {
                _slideTimer.Start();
            }
        }

        private bool SlidesSettled()
        {
            if (_slideLeft == null)
            {
                return true;
            }

            LayoutTabs(out List<Rectangle> tabs, out _);
            if (tabs.Count != _slideLeft.Length)
            {
                return true;
            }

            for (int i = 0; i < tabs.Count; i++)
            {
                if (Math.Abs(_slideLeft[i] - tabs[i].Left) > 0.8f)
                {
                    return false;
                }
            }

            return true;
        }

        private void DrawSlidingTabs(Graphics g, List<Rectangle> tabs)
        {
            if (tabs.Count == 0)
            {
                return;
            }

            if (_slideLeft == null || _slideLeft.Length != tabs.Count)
            {
                _slideLeft = new float[tabs.Count];
                for (int i = 0; i < tabs.Count; i++)
                {
                    _slideLeft[i] = tabs[i].Left;
                }
            }

            int drag = _tabDragging ? _pressTab : -1;
            int hole = _tabDragging ? _dropIndex : _cueIndex;
            int holeW = drag >= 0 && drag < tabs.Count ? tabs[drag].Width : _cueWidth;
            int x = tabs[0].Left;
            int slot = 0;
            for (int i = 0; i < tabs.Count; i++)
            {
                if (i == drag)
                {
                    continue;
                }

                if (slot == hole)
                {
                    x += holeW;
                }

                float current = _slideLeft[i];
                float next = current + (x - current) * 0.38f;
                if (Math.Abs(next - x) < 0.8f)
                {
                    next = x;
                }

                _slideLeft[i] = next;
                var rect = new Rectangle((int)Math.Round(next), tabs[i].Y, tabs[i].Width, tabs[i].Height);
                DrawTab(g, i, rect);
                x += tabs[i].Width;
                slot++;
            }
        }

        private int DragProbeScreenX()
        {
            return Cursor.Position.X - _grabX + _dragWidth / 2;
        }

        internal Point TabScreenOrigin(int index)
        {
            LayoutTabs(out List<Rectangle> tabs, out _);
            if (index < 0 || index >= tabs.Count)
            {
                return PointToScreen(Point.Empty);
            }

            return PointToScreen(tabs[index].Location);
        }

        internal bool TryInsertIndex(Point screen, int ignoreIndex, int probeScreenX, int dragWidth, out int insertIndex)
        {
            insertIndex = 0;
            if (!IsHandleCreated)
            {
                return false;
            }

            Rectangle hit = TabStripScreenBounds();
            if (!hit.Contains(screen))
            {
                return false;
            }

            int center = PointToClient(new Point(probeScreenX, screen.Y)).X;
            int dragHalf = Math.Max(0, dragWidth) / 2;
            LayoutTabs(out List<Rectangle> tabs, out _);
            int visual = 0;
            for (int i = 0; i < tabs.Count; i++)
            {
                if (i == ignoreIndex)
                {
                    continue;
                }

                int swapAt = tabs[i].Left + tabs[i].Width / 2;
                if (ignoreIndex >= 0)
                {
                    swapAt += i < ignoreIndex ? dragHalf : -dragHalf;
                }

                if (center < swapAt)
                {
                    insertIndex = visual;
                    return true;
                }

                visual++;
            }

            insertIndex = visual;
            return true;
        }

        internal void SetDropCue(int index, int width)
        {
            if (index < 0)
            {
                index = 0;
            }

            if (_cueIndex == index && _cueWidth == width)
            {
                return;
            }

            _cueIndex = index;
            _cueWidth = Math.Max(Scale(48), width);
            EnsureSlideTimer();
            Invalidate();
        }

        internal void ClearDropCue()
        {
            if (_cueIndex < 0 && _cueWidth == 0)
            {
                return;
            }

            _cueIndex = -1;
            _cueWidth = 0;
            Invalidate();
        }

        private Rectangle TabStripScreenBounds()
        {
            Rectangle bounds = RectangleToScreen(ClientRectangle);
            int slop = Scale(12);
            bounds.Inflate(slop, slop);
            return bounds;
        }

        protected override void OnMouseDoubleClick(MouseEventArgs e)
        {
            base.OnMouseDoubleClick(e);
            if (e.Button != MouseButtons.Left)
            {
                return;
            }

            HitTest(e.Location, out int tab, out bool close, out bool plus);
            if (tab >= 0 || close || plus)
            {
                return;
            }

            EventHandler handler = MaximizeRequested;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private void BeginCaptionDrag()
        {
            YiWriteBrowserForm form = FindForm() as YiWriteBrowserForm;
            if (form == null)
            {
                return;
            }

            ReleaseCapture();
            SendMessage(form.Handle, WmNclButtonDown, (IntPtr)HtCaption, IntPtr.Zero);
        }

        internal void PaintDraggedTab(Graphics g, int index, Rectangle bounds)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.Clear(Color.Transparent);
            if (index >= 0 && index < _pages.Count)
            {
                YiWriteBrowserPage page = _pages[index];
                bool selected = page != null && page == _front;
                Color fill = selected
                    ? YiWriteBrowserChromeTheme.TabSelected
                    : index == _hotTab
                        ? YiWriteBrowserChromeTheme.TabHover
                        : YiWriteBrowserChromeTheme.Frame;
                using (GraphicsPath path = RoundedTopRect(bounds, Scale(8)))
                using (var brush = new SolidBrush(fill))
                {
                    g.FillPath(brush, path);
                }
            }

            DrawTab(g, index, bounds);
        }

        private void DrawTab(Graphics g, int index, Rectangle bounds)
        {
            if (index < 0 || index >= _pages.Count || bounds.Width < 8)
            {
                return;
            }

            YiWriteBrowserPage page = _pages[index];
            bool selected = page != null && page == _front;
            bool hot = index == _hotTab;

            if (selected || hot)
            {
                Color fill = selected
                    ? YiWriteBrowserChromeTheme.TabSelected
                    : YiWriteBrowserChromeTheme.TabHover;
                int radius = Scale(8);
                using (GraphicsPath path = RoundedTopRect(bounds, radius))
                using (var brush = new SolidBrush(fill))
                {
                    g.FillPath(brush, path);
                }
            }

            int closeSize = Scale(16);
            int closePad = Scale(8);
            var close = new Rectangle(
                bounds.Right - closePad - closeSize,
                bounds.Y + (bounds.Height - closeSize) / 2,
                closeSize,
                closeSize);

            bool showClose = selected || hot;
            if (showClose)
            {
                bool closeHot = hot && _hotClose;
                if (closeHot)
                {
                    using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.CloseHover))
                    {
                        g.FillEllipse(brush, close);
                    }
                }

                using (var pen = new Pen(closeHot ? Color.White : YiWriteBrowserChromeTheme.TextMuted, 1.2f * _dpi))
                {
                    int inset = Scale(4);
                    g.DrawLine(
                        pen,
                        close.Left + inset,
                        close.Top + inset,
                        close.Right - inset,
                        close.Bottom - inset);
                    g.DrawLine(
                        pen,
                        close.Right - inset,
                        close.Top + inset,
                        close.Left + inset,
                        close.Bottom - inset);
                }
            }

            int textLeft = bounds.X + Scale(10);
            bool showIcon = page != null && !string.IsNullOrEmpty(page.AddressBarText);
            if (showIcon)
            {
                int icon = Scale(16);
                var iconBox = new Rectangle(textLeft, bounds.Y + (bounds.Height - icon) / 2, icon, icon);
                Image favicon = page.Favicon;
                bool drawn = false;
                if (favicon != null)
                {
                    try
                    {
                        YiWriteBrowserGlyph.DrawCrisp(g, iconBox, favicon);
                        drawn = true;
                    }
                    catch
                    {
                        drawn = false;
                    }
                }

                if (!drawn)
                {
                    YiWriteBrowserGlyph.DrawLetter(
                        g,
                        iconBox,
                        YiWriteBrowserGlyph.Letter(page.DisplayTitle, page.CurrentUrl),
                        YiWriteBrowserGlyph.ColorFor(page.CurrentUrl));
                }

                textLeft = iconBox.Right + Scale(6);
            }

            var textRect = new Rectangle(
                textLeft,
                bounds.Y,
                Math.Max(8, (showClose ? close.Left : bounds.Right) - textLeft - Scale(4)),
                bounds.Height);
            TextRenderer.DrawText(
                g,
                page != null ? page.DisplayTitle : "",
                _tabFont,
                textRect,
                selected ? YiWriteBrowserChromeTheme.Text : YiWriteBrowserChromeTheme.TextMuted,
                TextFormatFlags.EndEllipsis
                | TextFormatFlags.VerticalCenter
                | TextFormatFlags.NoPadding
                | TextFormatFlags.Left);
        }

        private void DrawTabSeparators(Graphics g, List<Rectangle> tabs)
        {
            if (tabs == null || tabs.Count < 2)
            {
                return;
            }

            int lineH = Scale(16);
            using (var pen = new Pen(Color.FromArgb(0x80, 0x86, 0x8B), 1f))
            {
                for (int i = 0; i < tabs.Count - 1; i++)
                {
                    if (!TabIsQuiet(i) || !TabIsQuiet(i + 1))
                    {
                        continue;
                    }

                    Rectangle left = tabs[i];
                    int x = left.Right;
                    int mid = left.Y + left.Height / 2;
                    int y = mid - lineH / 2;
                    g.DrawLine(pen, x, y, x, y + lineH);
                }
            }
        }

        private bool TabIsQuiet(int index)
        {
            if (index < 0 || _pages == null || index >= _pages.Count)
            {
                return false;
            }

            if (index == _hotTab)
            {
                return false;
            }

            YiWriteBrowserPage page = _pages[index];
            return page == null || page != _front;
        }

        private void DrawPlus(Graphics g, Rectangle bounds)
        {
            if (bounds.Width < 4)
            {
                return;
            }

            if (_hotPlus)
            {
                using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.PlusHover))
                {
                    g.FillEllipse(brush, bounds);
                }
            }

            using (var pen = new Pen(YiWriteBrowserChromeTheme.TextMuted, 1.4f * _dpi))
            {
                int cx = bounds.X + bounds.Width / 2;
                int cy = bounds.Y + bounds.Height / 2;
                int arm = Math.Max(4, bounds.Width / 5);
                g.DrawLine(pen, cx - arm, cy, cx + arm, cy);
                g.DrawLine(pen, cx, cy - arm, cx, cy + arm);
            }
        }

        private void LayoutTabs(out List<Rectangle> tabs, out Rectangle plus)
        {
            tabs = new List<Rectangle>();
            int caption = _btnMin.Width + _btnMax.Width + _btnClose.Width;
            int left = Scale(8);
            int plusSize = Scale(28);
            int gap = Scale(4);
            int rightLimit = Width - caption - Scale(8);
            int available = rightLimit - left - plusSize - gap;
            int count = _pages != null ? _pages.Count : 0;
            int tabH = Height - Scale(4);
            int tabY = Scale(4);
            int tabW = count <= 0
                ? Scale(180)
                : Math.Max(Scale(48), Math.Min(Scale(240), available / count));

            int x = left;
            for (int i = 0; i < count; i++)
            {
                if (x + Scale(24) > rightLimit)
                {
                    break;
                }

                int w = Math.Min(tabW, Math.Max(Scale(48), rightLimit - plusSize - gap - x));
                tabs.Add(new Rectangle(x, tabY, w, tabH));
                x += w;
            }

            int plusY = (Height - plusSize) / 2;
            plus = new Rectangle(Math.Min(x + gap, rightLimit - plusSize), plusY, plusSize, plusSize);
        }

        private void HitTest(Point pt, out int tabIndex, out bool close, out bool plus)
        {
            tabIndex = -1;
            close = false;
            plus = false;
            LayoutTabs(out List<Rectangle> tabs, out Rectangle plusRect);
            if (plusRect.Contains(pt))
            {
                plus = true;
                return;
            }

            for (int i = 0; i < tabs.Count; i++)
            {
                if (!tabs[i].Contains(pt))
                {
                    continue;
                }

                tabIndex = i;
                int closeSize = Scale(16);
                int closePad = Scale(8);
                var closeRect = new Rectangle(
                    tabs[i].Right - closePad - closeSize,
                    tabs[i].Y + (tabs[i].Height - closeSize) / 2,
                    closeSize,
                    closeSize);
                close = closeRect.Contains(pt);
                return;
            }
        }

        private static GraphicsPath RoundedTopRect(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            path.AddArc(bounds.X, bounds.Y, r * 2, r * 2, 180, 90);
            path.AddArc(bounds.Right - r * 2, bounds.Y, r * 2, r * 2, 270, 90);
            path.AddLine(bounds.Right, bounds.Bottom, bounds.X, bounds.Bottom);
            path.CloseFigure();
            return path;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        [DllImport("user32.dll")]
        private static extern bool ReleaseCapture();

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    }

    internal sealed class YiWriteBrowserAddressBar : Panel
    {
        private readonly float _dpi;
        private readonly YiWriteBrowserNavButton _back;
        private readonly YiWriteBrowserNavButton _forward;
        private readonly YiWriteBrowserNavButton _reload;
        private readonly YiWriteBrowserStarButton _star;
        private readonly YiWriteBrowserFolderButton _bookmarks;
        private readonly YiWriteBrowserDownloadButton _downloads;
        private readonly TextBox _input;
        private bool _focused;
        private bool _suggestOpen;

        public YiWriteBrowserAddressBar(float dpiScale)
        {
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            DoubleBuffered = true;

            int btn = Scale(32);
            _back = new YiWriteBrowserNavButton(YiWriteBrowserNavKind.Back, _dpi)
            {
                Size = new Size(btn, btn)
            };
            _forward = new YiWriteBrowserNavButton(YiWriteBrowserNavKind.Forward, _dpi)
            {
                Size = new Size(btn, btn)
            };
            _reload = new YiWriteBrowserNavButton(YiWriteBrowserNavKind.Reload, _dpi)
            {
                Size = new Size(btn, btn)
            };
            _back.Click += (s, e) => Raise(BackRequested);
            _forward.Click += (s, e) => Raise(ForwardRequested);
            _reload.Click += (s, e) => Raise(ReloadRequested);
            _star = new YiWriteBrowserStarButton(_dpi);
            _star.Click += (s, e) => Raise(StarRequested);
            _bookmarks = new YiWriteBrowserFolderButton(_dpi);
            _bookmarks.Click += (s, e) => Raise(BookmarksRequested);
            _downloads = new YiWriteBrowserDownloadButton(_dpi);
            _downloads.Visible = false;
            _downloads.Click += (s, e) => Raise(DownloadsRequested);

            _input = new TextBox
            {
                BorderStyle = BorderStyle.None,
                Font = new Font("Segoe UI", 10f, FontStyle.Regular, GraphicsUnit.Point),
                ForeColor = YiWriteBrowserChromeTheme.Text,
                BackColor = YiWriteBrowserChromeTheme.Omnibox,
                TabStop = true
            };
            _input.GotFocus += (s, e) =>
            {
                _focused = true;
                _input.BackColor = YiWriteBrowserChromeTheme.OmniboxFocus;
                _star.BackColor = YiWriteBrowserChromeTheme.OmniboxFocus;
                Invalidate();
            };
            _input.LostFocus += (s, e) =>
            {
                _focused = false;
                _input.BackColor = YiWriteBrowserChromeTheme.Omnibox;
                _star.BackColor = YiWriteBrowserChromeTheme.Omnibox;
                Invalidate();
            };

            Controls.Add(_back);
            Controls.Add(_forward);
            Controls.Add(_reload);
            Controls.Add(_downloads);
            Controls.Add(_bookmarks);
            Controls.Add(_star);
            Controls.Add(_input);
            Dock = DockStyle.Top;
            Height = Scale(40);
            BackColor = YiWriteBrowserChromeTheme.Toolbar;
            Padding = new Padding(Scale(8), Scale(4), Scale(12), Scale(4));
            SetNavState(false, false, false);
            var tip = new ToolTip();
            tip.SetToolTip(_star, "收藏此页");
            tip.SetToolTip(_bookmarks, "书签");
            tip.SetToolTip(_downloads, "下载");
        }

        public TextBox Input
        {
            get { return _input; }
        }

        public event EventHandler BackRequested;

        public event EventHandler ForwardRequested;

        public event EventHandler ReloadRequested;

        public event EventHandler StarRequested;

        public event EventHandler BookmarksRequested;

        public event EventHandler DownloadsRequested;

        public void SetDownloadsState(bool visible, bool active, bool open)
        {
            if (_downloads == null)
            {
                return;
            }

            _downloads.Visible = visible;
            _downloads.Active = active;
            _downloads.Opened = open;
            PerformLayout();
        }

        public Rectangle DownloadsScreenBounds
        {
            get { return _downloads.RectangleToScreen(_downloads.ClientRectangle); }
        }

        public void SetStarState(bool visible, bool bookmarked)
        {
            if (_star == null)
            {
                return;
            }

            _star.Visible = visible;
            _star.Bookmarked = bookmarked;
            PerformLayout();
        }

        public Rectangle OmniboxScreenBounds
        {
            get { return RectangleToScreen(FieldBounds); }
        }

        public Rectangle StarScreenBounds
        {
            get { return _star.RectangleToScreen(_star.ClientRectangle); }
        }

        public Rectangle BookmarksScreenBounds
        {
            get { return _bookmarks.RectangleToScreen(_bookmarks.ClientRectangle); }
        }

        public void SetSuggestOpen(bool open)
        {
            if (_suggestOpen == open)
            {
                return;
            }

            _suggestOpen = open;
            Invalidate();
        }

        public void SetNavState(bool canGoBack, bool canGoForward, bool canReload)
        {
            if (_back != null)
            {
                _back.Enabled = canGoBack;
            }

            if (_forward != null)
            {
                _forward.Enabled = canGoForward;
            }

            if (_reload != null)
            {
                _reload.Enabled = canReload;
            }
        }

        public void SetSchemeHint(string url)
        {
            Invalidate();
        }

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            if (_input == null)
            {
                return;
            }

            LayoutNavButtons();
            Rectangle field = FieldBounds;
            int star = _star != null && _star.Visible ? Scale(28) : 0;
            int textLeft = field.X + Scale(12);
            int textTop = field.Y + Math.Max(0, (field.Height - _input.PreferredHeight) / 2);
            int textRight = field.Right - Scale(12) - star;
            _input.SetBounds(
                textLeft,
                textTop,
                Math.Max(20, textRight - textLeft),
                _input.PreferredHeight);
            if (_star != null)
            {
                int size = Scale(28);
                _star.SetBounds(field.Right - Scale(8) - size, field.Y + (field.Height - size) / 2, size, size);
                _star.BackColor = _focused ? YiWriteBrowserChromeTheme.OmniboxFocus : YiWriteBrowserChromeTheme.Omnibox;
            }

            int tool = Scale(32);
            int toolX = Width - Padding.Right - tool;
            int toolY = Math.Max(0, (Height - tool) / 2);
            if (_bookmarks != null)
            {
                _bookmarks.SetBounds(toolX, toolY, tool, tool);
            }

            if (_downloads != null && _downloads.Visible)
            {
                toolX -= tool;
                _downloads.SetBounds(toolX, toolY, tool, tool);
            }
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            using (var bg = new SolidBrush(YiWriteBrowserChromeTheme.Toolbar))
            {
                g.FillRectangle(bg, ClientRectangle);
            }

            Rectangle field = FieldBounds;
            int radius = Scale(16);
            bool joined = _suggestOpen && _focused;
            using (GraphicsPath path = joined ? RoundedTop(field, radius) : RoundedRect(field, radius))
            using (var fill = new SolidBrush(
                _focused ? YiWriteBrowserChromeTheme.OmniboxFocus : YiWriteBrowserChromeTheme.Omnibox))
            {
                g.FillPath(fill, path);
                if (_focused)
                {
                    using (var pen = new Pen(YiWriteBrowserChromeTheme.OmniboxBorder, 1f))
                    using (GraphicsPath stroke = joined ? OpenBottomStroke(field, radius) : RoundedRect(field, radius))
                    {
                        g.DrawPath(pen, stroke);
                    }
                }
            }

        }

        private void LayoutNavButtons()
        {
            if (_back == null)
            {
                return;
            }

            int btn = Scale(32);
            int gap = Scale(2);
            int x = Padding.Left;
            int y = Math.Max(0, (Height - btn) / 2);
            _back.SetBounds(x, y, btn, btn);
            x += btn + gap;
            _forward.SetBounds(x, y, btn, btn);
            x += btn + gap;
            _reload.SetBounds(x, y, btn, btn);
        }

        private int NavClusterWidth
        {
            get { return Scale(32) * 3 + Scale(2) * 2 + Scale(8); }
        }

        private Rectangle FieldBounds
        {
            get
            {
                int left = Padding.Left + NavClusterWidth;
                int tools = Scale(36);
                if (_downloads != null && _downloads.Visible)
                {
                    tools += Scale(36);
                }

                int rightGap = Padding.Right + tools;
                return new Rectangle(
                    left,
                    Padding.Top,
                    Math.Max(8, Width - left - rightGap),
                    Math.Max(8, Height - Padding.Vertical));
            }
        }

        private static void Raise(EventHandler handler)
        {
            if (handler != null)
            {
                handler(null, EventArgs.Empty);
            }
        }

        private static GraphicsPath RoundedRect(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            path.AddArc(bounds.X, bounds.Y, r * 2, r * 2, 180, 90);
            path.AddArc(bounds.Right - r * 2, bounds.Y, r * 2, r * 2, 270, 90);
            path.AddArc(bounds.Right - r * 2, bounds.Bottom - r * 2, r * 2, r * 2, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - r * 2, r * 2, r * 2, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static GraphicsPath RoundedTop(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddLine(bounds.Right, bounds.Y + r, bounds.Right, bounds.Bottom);
            path.AddLine(bounds.Right, bounds.Bottom, bounds.X, bounds.Bottom);
            path.CloseFigure();
            return path;
        }

        private static GraphicsPath OpenBottomStroke(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddLine(bounds.Right, bounds.Y + r, bounds.Right, bounds.Bottom + 1);
            path.StartFigure();
            path.AddLine(bounds.X, bounds.Bottom + 1, bounds.X, bounds.Y + r);
            return path;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }
    }

    internal enum YiWriteBrowserNavKind
    {
        Back,
        Forward,
        Reload
    }

    internal sealed class YiWriteBrowserNavButton : Control
    {
        private readonly float _dpi;
        private readonly YiWriteBrowserNavKind _kind;
        private bool _hover;

        public YiWriteBrowserNavButton(YiWriteBrowserNavKind kind, float dpiScale)
        {
            _kind = kind;
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint
                | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw,
                true);
            TabStop = false;
            BackColor = YiWriteBrowserChromeTheme.Toolbar;
        }

        protected override void OnEnabledChanged(EventArgs e)
        {
            base.OnEnabledChanged(e);
            Invalidate();
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(YiWriteBrowserChromeTheme.Toolbar);
            if (Enabled && _hover)
            {
                int pad = Math.Max(2, (int)Math.Round(2 * _dpi));
                var oval = new Rectangle(pad, pad, Width - pad * 2, Height - pad * 2);
                using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.CaptionHover))
                {
                    g.FillEllipse(brush, oval);
                }
            }

            Color icon = Enabled
                ? YiWriteBrowserChromeTheme.TextMuted
                : Color.FromArgb(0xC4, 0xC7, 0xC5);
            float cx = Width / 2f;
            float cy = Height / 2f;
            float s = Math.Min(Width, Height) * 0.16f;
            using (var pen = new Pen(icon, Math.Max(1.4f, 1.5f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                switch (_kind)
                {
                    case YiWriteBrowserNavKind.Back:
                        g.DrawLines(pen, new[]
                        {
                            new PointF(cx + s * 0.55f, cy - s * 1.15f),
                            new PointF(cx - s * 0.75f, cy),
                            new PointF(cx + s * 0.55f, cy + s * 1.15f)
                        });
                        break;
                    case YiWriteBrowserNavKind.Forward:
                        g.DrawLines(pen, new[]
                        {
                            new PointF(cx - s * 0.55f, cy - s * 1.15f),
                            new PointF(cx + s * 0.75f, cy),
                            new PointF(cx - s * 0.55f, cy + s * 1.15f)
                        });
                        break;
                    case YiWriteBrowserNavKind.Reload:
                        float r = s * 1.28f;
                        var ring = new RectangleF(cx - r, cy - r, r * 2f, r * 2f);
                        const float startDeg = 350f;
                        const float sweepDeg = 280f;
                        g.DrawArc(pen, ring, startDeg, sweepDeg);
                        double endRad = 270.0 * Math.PI / 180.0;
                        float ex = cx + r * (float)Math.Cos(endRad);
                        float ey = cy + r * (float)Math.Sin(endRad);
                        float head = r * 0.72f;
                        float half = r * 0.42f;
                        using (var fill = new SolidBrush(icon))
                        {
                            g.FillPolygon(fill, new[]
                            {
                                new PointF(ex + head, ey),
                                new PointF(ex - half * 0.15f, ey - half),
                                new PointF(ex - half * 0.15f, ey + half)
                            });
                        }

                        break;
                }
            }
        }
    }

    internal enum YiWriteBrowserCaptionKind
    {
        Minimize,
        Maximize,
        Restore,
        Close
    }

    internal sealed class YiWriteBrowserCaptionButton : Control
    {
        private readonly float _dpi;
        private bool _hover;
        private YiWriteBrowserCaptionKind _kind;

        public YiWriteBrowserCaptionButton(YiWriteBrowserCaptionKind kind, float dpiScale)
        {
            _kind = kind;
            _dpi = dpiScale <= 0 ? 1f : dpiScale;
            SetStyle(
                ControlStyles.AllPaintingInWmPaint
                | ControlStyles.UserPaint
                | ControlStyles.OptimizedDoubleBuffer
                | ControlStyles.ResizeRedraw,
                true);
            TabStop = false;
            BackColor = YiWriteBrowserChromeTheme.Frame;
        }

        public YiWriteBrowserCaptionKind Kind
        {
            get { return _kind; }
            set
            {
                if (_kind == value)
                {
                    return;
                }

                _kind = value;
                Invalidate();
            }
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            Color bg = YiWriteBrowserChromeTheme.Frame;
            if (_hover)
            {
                bg = _kind == YiWriteBrowserCaptionKind.Close
                    ? YiWriteBrowserChromeTheme.CloseHover
                    : YiWriteBrowserChromeTheme.CaptionHover;
            }

            using (var brush = new SolidBrush(bg))
            {
                g.FillRectangle(brush, ClientRectangle);
            }

            Color icon = _hover && _kind == YiWriteBrowserCaptionKind.Close
                ? Color.White
                : YiWriteBrowserChromeTheme.Text;
            using (var pen = new Pen(icon, Math.Max(1f, _dpi)))
            {
                float cx = Width / 2f;
                float cy = Height / 2f;
                float s = Math.Min(Width, Height) * 0.12f;
                switch (_kind)
                {
                    case YiWriteBrowserCaptionKind.Minimize:
                        g.DrawLine(pen, cx - s * 1.2f, cy, cx + s * 1.2f, cy);
                        break;
                    case YiWriteBrowserCaptionKind.Maximize:
                        g.DrawRectangle(pen, cx - s, cy - s, s * 2f, s * 2f);
                        break;
                    case YiWriteBrowserCaptionKind.Restore:
                        float o = s * 0.35f;
                        g.DrawRectangle(pen, cx - s + o, cy - s - o, s * 1.7f, s * 1.7f);
                        using (var erase = new SolidBrush(bg))
                        {
                            g.FillRectangle(erase, cx - s - 0.5f, cy - s + o - 0.5f, s * 1.7f + 1f, s * 1.7f + 1f);
                        }

                        g.DrawRectangle(pen, cx - s, cy - s + o, s * 1.7f, s * 1.7f);
                        break;
                    case YiWriteBrowserCaptionKind.Close:
                        g.DrawLine(pen, cx - s, cy - s, cx + s, cy + s);
                        g.DrawLine(pen, cx + s, cy - s, cx - s, cy + s);
                        break;
                }
            }
        }
    }

    internal sealed class YiWriteBrowserStarButton : Control
    {
        private readonly float _dpi;
        private bool _hover;

        public YiWriteBrowserStarButton(float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.SupportsTransparentBackColor, true);
            TabStop = false;
            BackColor = YiWriteBrowserChromeTheme.Omnibox;
        }

        public bool Bookmarked { get; set; }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            PaintAddressField(g);
            g.SmoothingMode = SmoothingMode.AntiAlias;
            if (_hover)
            {
                int hover = Math.Max(8, (int)Math.Round(Math.Min(Width, Height) * 0.72));
                int hx = (Width - hover) / 2;
                int hy = (Height - hover) / 2;
                using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.CaptionHover))
                {
                    g.FillEllipse(brush, hx, hy, hover, hover);
                }
            }

            Color color = Bookmarked ? Color.FromArgb(0x1A, 0x73, 0xE8) : YiWriteBrowserChromeTheme.TextMuted;
            float outer = Math.Min(Width, Height) * 0.28f;
            float cx = Width / 2f;
            float cy = Height / 2f;
            using (var path = new GraphicsPath(FillMode.Alternate))
            using (var brush = new SolidBrush(color))
            {
                path.AddPolygon(StarPoints(cx, cy, outer));
                if (!Bookmarked)
                {
                    float inset = Math.Max(1.15f, 1.25f * _dpi);
                    path.AddPolygon(StarPoints(cx, cy, Math.Max(outer * 0.62f, outer - inset)));
                }

                g.FillPath(brush, path);
            }
        }

        private void PaintAddressField(Graphics g)
        {
            if (Parent == null)
            {
                g.Clear(BackColor);
                return;
            }

            GraphicsState state = g.Save();
            try
            {
                g.ResetClip();
                g.TranslateTransform(-Left, -Top);
                var area = new Rectangle(Left, Top, Width, Height);
                g.SetClip(area);
                var args = new PaintEventArgs(g, area);
                InvokePaintBackground(Parent, args);
                InvokePaint(Parent, args);
            }
            finally
            {
                g.Restore(state);
            }
        }

        private static PointF[] StarPoints(float cx, float cy, float outer)
        {
            float inner = outer * 0.45f;
            var points = new PointF[10];
            for (int i = 0; i < 10; i++)
            {
                double angle = -Math.PI / 2 + i * Math.PI / 5;
                float radius = i % 2 == 0 ? outer : inner;
                points[i] = new PointF(cx + radius * (float)Math.Cos(angle), cy + radius * (float)Math.Sin(angle));
            }

            return points;
        }
    }

    internal sealed class YiWriteBrowserDownloadButton : Control
    {
        private readonly float _dpi;
        private bool _hover;

        public YiWriteBrowserDownloadButton(float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            TabStop = false;
            BackColor = YiWriteBrowserChromeTheme.Toolbar;
        }

        public bool Active { get; set; }

        public bool Opened { get; set; }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            PaintBar(g);
            var circle = new Rectangle(2, 2, Width - 4, Height - 4);
            if (_hover || Opened)
            {
                using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.CaptionHover))
                {
                    g.FillEllipse(brush, circle);
                }
            }

            Color ink = Active ? Color.FromArgb(0x1A, 0x73, 0xE8) : YiWriteBrowserChromeTheme.TextMuted;
            using (var pen = new Pen(ink, Math.Max(1.4f, 1.5f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                float cx = Width / 2f;
                float top = Height * 0.28f;
                float bottom = Height * 0.62f;
                g.DrawLine(pen, cx, top, cx, bottom);
                float wing = Width * 0.16f;
                g.DrawLine(pen, cx - wing, bottom - wing, cx, bottom);
                g.DrawLine(pen, cx + wing, bottom - wing, cx, bottom);
                g.DrawLine(pen, cx - wing * 1.35f, bottom + wing * 0.55f, cx + wing * 1.35f, bottom + wing * 0.55f);
            }
        }

        private void PaintBar(Graphics g)
        {
            if (Parent == null)
            {
                g.Clear(BackColor);
                return;
            }

            GraphicsState state = g.Save();
            try
            {
                g.ResetClip();
                g.TranslateTransform(-Left, -Top);
                var area = new Rectangle(Left, Top, Width, Height);
                g.SetClip(area);
                var args = new PaintEventArgs(g, area);
                InvokePaintBackground(Parent, args);
                InvokePaint(Parent, args);
            }
            finally
            {
                g.Restore(state);
            }
        }
    }

    internal sealed class YiWriteBrowserFolderButton : Control
    {
        private readonly float _dpi;
        private bool _hover;

        public YiWriteBrowserFolderButton(float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.UserPaint | ControlStyles.OptimizedDoubleBuffer, true);
            TabStop = false;
            BackColor = YiWriteBrowserChromeTheme.Toolbar;
        }

        protected override void OnMouseEnter(EventArgs e)
        {
            _hover = true;
            Invalidate();
            base.OnMouseEnter(e);
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            _hover = false;
            Invalidate();
            base.OnMouseLeave(e);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(YiWriteBrowserChromeTheme.Toolbar);
            if (_hover)
            {
                using (var brush = new SolidBrush(YiWriteBrowserChromeTheme.CaptionHover))
                {
                    g.FillEllipse(brush, 2, 2, Width - 4, Height - 4);
                }
            }

            Bitmap folder = YiWriteBrowserGlyph.FolderIcon();
            if (folder != null)
            {
                int side = Math.Max(12, (int)Math.Round(Math.Min(Width, Height) * 0.5));
                var box = new Rectangle((Width - side) / 2, (Height - side) / 2, side, side);
                YiWriteBrowserGlyph.DrawCrisp(g, box, folder);
                return;
            }

            float s = Math.Min(Width, Height) * 0.22f;
            float x = Width / 2f - s;
            float y = Height / 2f - s * 0.7f;
            using (var pen = new Pen(YiWriteBrowserChromeTheme.TextMuted, Math.Max(1.2f, 1.3f * _dpi)))
            {
                g.DrawLine(pen, x, y + s * 0.35f, x + s * 0.55f, y + s * 0.35f);
                g.DrawLine(pen, x + s * 0.7f, y + s * 0.15f, x + s * 2f, y + s * 0.15f);
                g.DrawRectangle(pen, x, y + s * 0.35f, s * 2f, s * 1.35f);
            }
        }
    }

    internal sealed class YiWriteTabGhost : Form
    {
        private YiWriteBrowserTabStrip _strip;
        private int _index;
        private bool _presenting;

        public YiWriteTabGhost()
        {
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            ShowIcon = false;
            TopMost = true;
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
                cp.ExStyle |= 0x00080000 | 0x08000000;
                return cp;
            }
        }

        public void ShowTab(YiWriteBrowserTabStrip strip, int index, Point screen, Size size)
        {
            _strip = strip;
            _index = index;
            Size = size;
            Location = screen;
            if (!Visible)
            {
                Show();
            }

            Present();
        }

        public void HideTab()
        {
            _strip = null;
            _index = -1;
            if (Visible)
            {
                Hide();
            }
        }

        protected override void OnLocationChanged(EventArgs e)
        {
            base.OnLocationChanged(e);
            if (IsHandleCreated && Visible)
            {
                Present();
            }
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x000F && IsHandleCreated)
            {
                ValidateRect(Handle, IntPtr.Zero);
                Present();
                return;
            }

            base.WndProc(ref m);
        }

        private void Present()
        {
            if (_presenting || _strip == null || !IsHandleCreated || Width < 2 || Height < 2)
            {
                return;
            }

            _presenting = true;
            try
            {
                using (var bitmap = new Bitmap(Width, Height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(bitmap))
                    {
                        _strip.PaintDraggedTab(g, _index, new Rectangle(0, 0, Width, Height));
                    }

                    PushLayer(bitmap);
                }
            }
            finally
            {
                _presenting = false;
            }
        }

        private void PushLayer(Bitmap bitmap)
        {
            int width = bitmap.Width;
            int height = bitmap.Height;
            var info = new BITMAPINFO
            {
                bmiHeader = new BITMAPINFOHEADER
                {
                    biSize = Marshal.SizeOf(typeof(BITMAPINFOHEADER)),
                    biWidth = width,
                    biHeight = -height,
                    biPlanes = 1,
                    biBitCount = 32,
                    biCompression = 0
                }
            };
            IntPtr bits;
            IntPtr section = CreateDIBSection(IntPtr.Zero, ref info, 0, out bits, IntPtr.Zero, 0);
            if (section == IntPtr.Zero)
            {
                return;
            }

            System.Drawing.Imaging.BitmapData data = bitmap.LockBits(
                new Rectangle(0, 0, width, height),
                System.Drawing.Imaging.ImageLockMode.ReadOnly,
                System.Drawing.Imaging.PixelFormat.Format32bppArgb);
            try
            {
                int length = Math.Abs(data.Stride) * height;
                byte[] buffer = new byte[length];
                Marshal.Copy(data.Scan0, buffer, 0, length);
                for (int i = 0; i < length; i += 4)
                {
                    byte alpha = buffer[i + 3];
                    if (alpha == 0)
                    {
                        buffer[i] = 0;
                        buffer[i + 1] = 0;
                        buffer[i + 2] = 0;
                    }
                    else if (alpha < 255)
                    {
                        buffer[i] = (byte)(buffer[i] * alpha / 255);
                        buffer[i + 1] = (byte)(buffer[i + 1] * alpha / 255);
                        buffer[i + 2] = (byte)(buffer[i + 2] * alpha / 255);
                    }
                }

                Marshal.Copy(buffer, 0, bits, length);
            }
            finally
            {
                bitmap.UnlockBits(data);
            }

            IntPtr screenDc = GetDC(IntPtr.Zero);
            IntPtr memDc = CreateCompatibleDC(screenDc);
            IntPtr old = SelectObject(memDc, section);
            try
            {
                var size = new LwSize { cx = width, cy = height };
                var src = new LwPoint();
                var dst = new LwPoint { x = Left, y = Top };
                var blend = new BLENDFUNCTION
                {
                    BlendOp = 0,
                    BlendFlags = 0,
                    SourceConstantAlpha = 255,
                    AlphaFormat = 1
                };
                UpdateLayeredWindow(Handle, screenDc, ref dst, ref size, memDc, ref src, 0, ref blend, 2);
            }
            finally
            {
                SelectObject(memDc, old);
                DeleteObject(section);
                DeleteDC(memDc);
                ReleaseDC(IntPtr.Zero, screenDc);
            }
        }

        [DllImport("user32.dll")]
        private static extern bool ValidateRect(IntPtr hWnd, IntPtr rect);

        [DllImport("user32.dll", SetLastError = true)]
        private static extern bool UpdateLayeredWindow(IntPtr hwnd, IntPtr hdcDst, ref LwPoint pptDst, ref LwSize psize, IntPtr hdcSrc, ref LwPoint pptSrc, int crKey, ref BLENDFUNCTION pblend, int dwFlags);

        [DllImport("user32.dll")]
        private static extern IntPtr GetDC(IntPtr hWnd);

        [DllImport("user32.dll")]
        private static extern int ReleaseDC(IntPtr hWnd, IntPtr hDc);

        [DllImport("gdi32.dll", SetLastError = true)]
        private static extern IntPtr CreateDIBSection(IntPtr hdc, ref BITMAPINFO pbmi, uint usage, out IntPtr bits, IntPtr hSection, uint offset);

        [DllImport("gdi32.dll")]
        private static extern IntPtr CreateCompatibleDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteDC(IntPtr hdc);

        [DllImport("gdi32.dll")]
        private static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);

        [DllImport("gdi32.dll")]
        private static extern bool DeleteObject(IntPtr obj);

        [StructLayout(LayoutKind.Sequential)]
        private struct LwPoint
        {
            public int x;
            public int y;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct LwSize
        {
            public int cx;
            public int cy;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BLENDFUNCTION
        {
            public byte BlendOp;
            public byte BlendFlags;
            public byte SourceConstantAlpha;
            public byte AlphaFormat;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFOHEADER
        {
            public int biSize;
            public int biWidth;
            public int biHeight;
            public short biPlanes;
            public short biBitCount;
            public int biCompression;
            public int biSizeImage;
            public int biXPelsPerMeter;
            public int biYPelsPerMeter;
            public int biClrUsed;
            public int biClrImportant;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct BITMAPINFO
        {
            public BITMAPINFOHEADER bmiHeader;
        }
    }
}
