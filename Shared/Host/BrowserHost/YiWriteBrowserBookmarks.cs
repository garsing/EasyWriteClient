using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using System.Windows.Forms;

namespace WordAddIn1.BrowserHost
{
    internal sealed class YiWriteBrowserBookmarkController
    {
        private readonly YiWriteBrowserForm _form;
        private readonly float _dpi;
        private readonly Func<YiWriteBrowserLibrary> _library;
        private readonly YiWriteBookmarkSidebar _sidebar;
        private readonly Panel _undoBar;
        private readonly Timer _undoTimer;
        private List<YiWriteDownloadMenuEntry> _contextEntries;
        private List<YiWriteBrowserBookmarkNode> _undoSnap;
        private int _mute;
        private string _contextNodeId;
        private string _contextParentId;
        private YiWriteStarBubble _bubble;
        private YiWriteBookmarkMenu _menu;

        public YiWriteBrowserBookmarkController(YiWriteBrowserForm form, float dpi, Func<YiWriteBrowserLibrary> library)
        {
            _form = form;
            _dpi = dpi <= 0 ? 1f : dpi;
            _library = library;
            _sidebar = new YiWriteBookmarkSidebar(this, _dpi);
            _undoBar = BuildUndoBar();
            _undoTimer = new Timer { Interval = 6000 };
            _undoTimer.Tick += (s, e) => ClearUndo();
        }

        public Control Sidebar
        {
            get { return _sidebar; }
        }

        public Control UndoBar
        {
            get { return _undoBar; }
        }

        public YiWriteBrowserLibrary Library
        {
            get { return _library != null ? _library() : null; }
        }

        public void OnLibraryChanged()
        {
            _sidebar.Reload(Library);
            if (_menu != null && _menu.Visible)
            {
                _menu.Reload();
            }

            if (_mute == 0)
            {
                ClearUndo();
            }
        }

        public void CloseMenu()
        {
            if (_menu != null)
            {
                _menu.CloseFromRoot();
            }
        }

        public void ToggleMenu(Rectangle anchor)
        {
            if (_menu != null && _menu.Visible)
            {
                CloseMenu();
                return;
            }

            _menu = YiWriteBookmarkMenu.ShowRoot(this, _form, anchor, _dpi);
        }

        public void ShowSidebar()
        {
            CloseMenu();
            _sidebar.Visible = true;
            _sidebar.Reload(Library);
        }

        public void AddCurrentPage()
        {
            if (_form != null)
            {
                _form.AddCurrentBookmark();
            }
        }

        public void ShowStar(string url, string title, byte[] png, Rectangle anchor)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null || !YiWriteBrowserLibrary.IsHttp(url))
            {
                return;
            }

            CloseMenu();
            YiWriteBrowserBookmarkNode existing = library.FindFirstBookmark(url);
            bool created = existing == null;
            string id = created
                ? library.AddBookmark(library.LastFolderId, string.IsNullOrWhiteSpace(title) ? url : title, url, png)
                : existing.Id;
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            ShowBubble(id, created, anchor);
        }

        private void ShowBubble(string id, bool created, Rectangle anchor)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            if (_bubble != null && !_bubble.IsDisposed)
            {
                _bubble.Close();
            }

            _bubble = new YiWriteStarBubble(library, id, created, _dpi);
            _bubble.Committed += (s, removed) =>
            {
                YiWriteBrowserLibrary current = Library;
                if (current == null)
                {
                    return;
                }

                if (removed)
                {
                    DeleteNode(id);
                    return;
                }

                _mute++;
                try
                {
                    current.UpdateBookmark(id, _bubble.NameText, _bubble.FolderId);
                }
                finally
                {
                    _mute--;
                }
            };
            _bubble.ShowAt(_form, anchor);
        }

        public void Open(string url)
        {
            CloseMenu();
            if (_form != null)
            {
                _form.BeginOpen(url, false);
            }
        }

        public void OpenNew(string url)
        {
            CloseMenu();
            if (_form != null)
            {
                _form.BeginOpen(url, true);
            }
        }

        public void OpenAll(string folderId)
        {
            CloseMenu();
            YiWriteBrowserLibrary library = Library;
            if (library == null || _form == null)
            {
                return;
            }

            _form.BeginOpenAll(library.CollectLinks(folderId));
        }

        public void Edit(string id)
        {
            YiWriteBrowserLibrary library = Library;
            YiWriteBrowserBookmarkNode node = library != null ? library.FindNode(id) : null;
            if (node == null || node.IsFolder || _form == null)
            {
                return;
            }

            CloseMenu();
            ShowBubble(node.Id, false, _form.StarAnchor());
        }

        public void Rename(string id)
        {
            YiWriteBrowserLibrary library = Library;
            YiWriteBrowserBookmarkNode node = library != null ? library.FindNode(id) : null;
            if (node == null || !node.IsFolder)
            {
                return;
            }

            ShowSidebar();
            _sidebar.StartRename(id);
        }

        public void DeleteNode(string id)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null || string.IsNullOrEmpty(id))
            {
                return;
            }

            _mute++;
            List<YiWriteBrowserBookmarkNode> snap;
            try
            {
                snap = library.RemoveSubtree(id);
            }
            finally
            {
                _mute--;
            }

            if (snap == null || snap.Count == 0)
            {
                return;
            }

            _undoSnap = snap;
            _undoBar.Visible = true;
            _undoTimer.Stop();
            _undoTimer.Start();
        }

        public void Cut(string id)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            library.Cut(new[] { id });
        }

        public void Copy(string id)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            library.Copy(new[] { id });
        }

        public void Paste(string parentId)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            _mute++;
            try
            {
                library.Paste(parentId);
            }
            finally
            {
                _mute--;
            }
        }

        public void AddBookmark(string parentId)
        {
            string name = YiWriteBrowserPrompt.Ask(_form, "添加书签", "");
            if (name == null)
            {
                return;
            }

            string url = YiWriteBrowserPrompt.Ask(_form, "网址", "https://");
            string normalized;
            string error = null;
            if (url == null || !YiWriteBrowserForm.TryNormalizeUserUrl(url, out normalized, out error))
            {
                if (!string.IsNullOrEmpty(error))
                {
                    MessageBox.Show(_form, error, "易写浏览器", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }

                return;
            }

            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            _mute++;
            try
            {
                library.AddBookmark(parentId, name, normalized, null);
            }
            finally
            {
                _mute--;
            }
        }

        public void AddFolder(string parentId)
        {
            string id = CreateFolderInline(parentId);
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            ShowSidebar();
            _sidebar.StartRename(id);
        }

        public string CreateFolderInline(string parentId)
        {
            return CreateFolder(parentId, "新建文件夹", true);
        }

        public void RenameNow(string id, string name)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null || string.IsNullOrWhiteSpace(name))
            {
                return;
            }

            _mute++;
            try
            {
                library.Rename(id, name.Trim());
            }
            finally
            {
                _mute--;
            }
        }

        private string CreateFolder(string parentId, string name, bool insertFirst)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return null;
            }

            _mute++;
            try
            {
                string id = library.AddFolder(parentId, name);
                if (insertFirst && !string.IsNullOrEmpty(id))
                {
                    library.Move(id, parentId, 0);
                }

                return id;
            }
            finally
            {
                _mute--;
            }
        }

        public void Move(string id, string parentId, int index, bool copy)
        {
            YiWriteBrowserLibrary library = Library;
            if (library == null)
            {
                return;
            }

            _mute++;
            try
            {
                if (copy)
                {
                    library.DuplicateInto(id, parentId);
                }
                else
                {
                    library.Move(id, parentId, index);
                }
            }
            finally
            {
                _mute--;
            }
        }

        public void ShowContext(Control owner, Point screen, string nodeId, string parentId)
        {
            _contextNodeId = nodeId;
            _contextParentId = parentId;
            _contextEntries = new List<YiWriteDownloadMenuEntry>();
            FillContext();
            List<YiWriteDownloadMenuEntry> entries = _contextEntries;
            _contextEntries = null;
            if (entries.Count == 0)
            {
                return;
            }

            Form host = owner != null ? owner.FindForm() : null;
            if (host == null)
            {
                host = _form;
            }

            var menu = new YiWriteDownloadRowMenu(_dpi, entries);
            menu.ShowAt(host, screen);
        }

        private void FillContext()
        {
            YiWriteBrowserLibrary library = Library;
            YiWriteBrowserBookmarkNode node = library != null ? library.FindNode(_contextNodeId) : null;
            if (node != null && !node.IsFolder)
            {
                AddItem("打开", () => Open(node.Url));
                AddItem("在新标签页中打开", () => OpenNew(node.Url));
                AddItem("修改", () => Edit(node.Id));
                AddItem("删除", () => DeleteNode(node.Id));
                AddSeparator();
                AddItem("剪切", () => Cut(node.Id));
                AddItem("复制", () => Copy(node.Id));
                AddPaste(node.ParentId);
                AddSeparator();
                AddItem("添加新文件夹", () => AddFolder(node.ParentId));
                return;
            }

            if (node != null && node.IsFolder)
            {
                AddItem("打开全部", () => OpenAll(node.Id));
                AddItem("重命名", () => Rename(node.Id));
                AddItem("删除", () => DeleteNode(node.Id));
                AddSeparator();
                AddItem("剪切", () => Cut(node.Id));
                AddItem("复制", () => Copy(node.Id));
                AddPaste(node.Id);
                AddSeparator();
                AddItem("添加新文件夹", () => AddFolder(node.Id));
                return;
            }

            AddItem("添加新文件夹", () => AddFolder(_contextParentId));
            AddPaste(_contextParentId);
        }

        private void AddPaste(string parentId)
        {
            YiWriteBrowserLibrary library = Library;
            bool enabled = library != null && library.CanPaste;
            _contextEntries.Add(new YiWriteDownloadMenuEntry("粘贴", () => Paste(parentId), enabled));
        }

        private void AddSeparator()
        {
            _contextEntries.Add(YiWriteDownloadMenuEntry.Line());
        }

        private void AddItem(string text, Action action)
        {
            _contextEntries.Add(new YiWriteDownloadMenuEntry(text, action));
        }

        private Panel BuildUndoBar()
        {
            int h = Math.Max(32, (int)Math.Round(36 * _dpi));
            var bar = new Panel
            {
                Dock = DockStyle.Bottom,
                Height = h,
                Visible = false,
                BackColor = Color.FromArgb(0x32, 0x33, 0x36)
            };
            var label = new Label
            {
                Text = "已删除",
                ForeColor = Color.White,
                AutoSize = true,
                Font = YiWriteBrowserGlyph.UiFont(9f),
                Location = new Point((int)(16 * _dpi), (h - 16) / 2)
            };
            var button = new Button
            {
                Text = "撤消",
                FlatStyle = FlatStyle.Flat,
                ForeColor = Color.FromArgb(0x8A, 0xB4, 0xF8),
                BackColor = Color.FromArgb(0x32, 0x33, 0x36),
                Font = YiWriteBrowserGlyph.UiFont(9f),
                Size = new Size((int)(72 * _dpi), h - 8),
                Location = new Point(label.Right + (int)(16 * _dpi), 4)
            };
            button.FlatAppearance.BorderSize = 0;
            button.Click += (s, e) => Undo();
            bar.Controls.Add(label);
            bar.Controls.Add(button);
            bar.Resize += (s, e) =>
            {
                button.Left = label.Right + (int)(16 * _dpi);
            };
            return bar;
        }

        private void Undo()
        {
            YiWriteBrowserLibrary library = Library;
            List<YiWriteBrowserBookmarkNode> snap = _undoSnap;
            ClearUndo();
            if (library == null || snap == null)
            {
                return;
            }

            _mute++;
            try
            {
                library.Restore(snap);
            }
            finally
            {
                _mute--;
            }
        }

        private void ClearUndo()
        {
            _undoTimer.Stop();
            _undoSnap = null;
            _undoBar.Visible = false;
        }
    }

    internal static class YiWriteBrowserPrompt
    {
        public static string Ask(IWin32Window owner, string caption, string initial)
        {
            using (var form = new Form())
            {
                form.Text = caption;
                form.FormBorderStyle = FormBorderStyle.FixedDialog;
                form.StartPosition = FormStartPosition.CenterParent;
                form.MinimizeBox = false;
                form.MaximizeBox = false;
                form.ShowInTaskbar = false;
                form.ClientSize = new Size(380, 120);
                form.Font = YiWriteBrowserGlyph.UiFont(9f);
                var box = new TextBox
                {
                    Left = 16,
                    Top = 20,
                    Width = 348,
                    Text = initial ?? ""
                };
                var ok = new Button
                {
                    Text = "确定",
                    DialogResult = DialogResult.OK,
                    Left = 196,
                    Top = 68,
                    Width = 76
                };
                var cancel = new Button
                {
                    Text = "取消",
                    DialogResult = DialogResult.Cancel,
                    Left = 284,
                    Top = 68,
                    Width = 76
                };
                form.Controls.Add(box);
                form.Controls.Add(ok);
                form.Controls.Add(cancel);
                form.AcceptButton = ok;
                form.CancelButton = cancel;
                form.Shown += (s, e) =>
                {
                    box.Focus();
                    box.SelectAll();
                };
                if (form.ShowDialog(owner) != DialogResult.OK)
                {
                    return null;
                }

                return (box.Text ?? "").Trim();
            }
        }
    }

    internal sealed class YiWriteStarBubble : Form
    {
        private readonly YiWriteBrowserLibrary _library;
        private readonly string _bookmarkId;
        private readonly string _url;
        private readonly TextBox _name;
        private readonly Panel _nameFrame;
        private readonly Panel _folderFrame;
        private readonly List<FolderItem> _folderItems = new List<FolderItem>();
        private readonly Button _doneButton;
        private readonly Button _removeButton;
        private readonly Bitmap _icon;
        private readonly string _letter;
        private readonly Color _letterColor;
        private readonly float _dpi;
        private int _folderIndex;
        private bool _done;
        private bool _nameFocused;
        private bool _folderOpen;
        private bool _pickerOpen;
        private FolderMenu _folderMenu;

        public YiWriteStarBubble(YiWriteBrowserLibrary library, string bookmarkId, bool justAdded, float dpi)
        {
            _dpi = dpi <= 0 ? 1f : dpi;
            _library = library;
            _bookmarkId = bookmarkId;
            YiWriteBrowserBookmarkNode node = library.FindNode(bookmarkId);
            _url = node != null ? node.Url : "";
            _letter = YiWriteBrowserGlyph.Letter(node != null ? node.Title : "", node != null ? node.Url : "");
            _letterColor = YiWriteBrowserGlyph.ColorFor(node != null ? (node.Url ?? node.Title) : "");
            _icon = DecodeIcon(node != null ? node.FaviconPng : null);

            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            AutoScaleMode = AutoScaleMode.None;
            ShowInTaskbar = false;
            ShowIcon = false;
            BackColor = Color.White;
            DoubleBuffered = true;
            Font = YiWriteBrowserGlyph.UiFont(9.5f);
            ClientSize = new Size(Scale(448), Scale(200));

            var title = new Label
            {
                Text = justAdded ? "已添加书签" : "修改书签",
                Font = YiWriteBrowserGlyph.UiFont(12f, FontStyle.Bold),
                AutoSize = true,
                ForeColor = Color.FromArgb(0x1F, 0x1F, 0x1F),
                BackColor = Color.White,
                Location = new Point(Scale(132), Scale(18))
            };
            var close = new Button
            {
                Text = "×",
                FlatStyle = FlatStyle.Flat,
                Font = YiWriteBrowserGlyph.UiFont(12f),
                Size = new Size(Scale(28), Scale(28)),
                BackColor = Color.White,
                TabStop = false
            };
            close.FlatAppearance.BorderSize = 0;
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(0xF1, 0xF3, 0xF4);
            close.Location = new Point(ClientSize.Width - Scale(36), Scale(12));
            close.Click += (s, e) => Commit(false);

            int fieldX = Scale(184);
            int fieldW = ClientSize.Width - fieldX - Scale(20);
            var nameLabel = new Label
            {
                Text = "名称",
                AutoSize = true,
                ForeColor = Color.FromArgb(0x3C, 0x40, 0x43),
                BackColor = Color.White,
                Location = new Point(Scale(132), Scale(64))
            };
            _nameFrame = new Panel
            {
                Location = new Point(fieldX, Scale(54)),
                Size = new Size(fieldW, Scale(36)),
                BackColor = Color.White
            };
            _nameFrame.Paint += PaintNameFrame;
            _name = new TextBox
            {
                BorderStyle = BorderStyle.None,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                Text = node != null ? node.Title : "",
                BackColor = Color.White
            };
            _name.GotFocus += (s, e) => { _nameFocused = true; _nameFrame.Invalidate(); };
            _name.LostFocus += (s, e) => { _nameFocused = false; _nameFrame.Invalidate(); };
            _nameFrame.Resize += (s, e) =>
            {
                int pad = Scale(8);
                _name.SetBounds(pad, Math.Max(0, (_nameFrame.Height - _name.PreferredHeight) / 2), Math.Max(8, _nameFrame.Width - pad * 2), _name.PreferredHeight);
            };
            _nameFrame.Controls.Add(_name);
            _name.SetBounds(Scale(10), Math.Max(0, (_nameFrame.Height - _name.PreferredHeight) / 2), Math.Max(8, _nameFrame.Width - Scale(20)), _name.PreferredHeight);

            var folderLabel = new Label
            {
                Text = "文件夹",
                AutoSize = true,
                ForeColor = Color.FromArgb(0x3C, 0x40, 0x43),
                BackColor = Color.White,
                Location = new Point(Scale(132), Scale(108))
            };
            _folderFrame = new Panel
            {
                Location = new Point(fieldX, Scale(100)),
                Size = new Size(fieldW, Scale(36)),
                BackColor = Color.White,
                Cursor = Cursors.Hand
            };
            _folderFrame.Paint += PaintFolderFrame;
            _folderFrame.MouseDown += (s, e) =>
            {
                if (e.Button == MouseButtons.Left)
                {
                    ToggleFolders();
                }
            };
            LoadRecentFolders(library, node != null ? node.ParentId : null);

            _doneButton = Pill("完成", Color.FromArgb(0x1A, 0x73, 0xE8), Color.White);
            _removeButton = Pill("移除", Color.FromArgb(0xD3, 0xE3, 0xFD), Color.FromArgb(0x1A, 0x73, 0xE8));
            int btnW = Scale(76);
            int btnH = Scale(36);
            int btnY = ClientSize.Height - Scale(20) - btnH;
            _removeButton.SetBounds(ClientSize.Width - Scale(20) - btnW, btnY, btnW, btnH);
            _doneButton.SetBounds(_removeButton.Left - Scale(8) - btnW, btnY, btnW, btnH);
            _removeButton.Click += (s, e) => Commit(true);
            _doneButton.Click += (s, e) => Commit(false);
            RoundControl(_doneButton, btnH / 2);
            RoundControl(_removeButton, btnH / 2);

            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(nameLabel);
            Controls.Add(_nameFrame);
            Controls.Add(folderLabel);
            Controls.Add(_folderFrame);
            Controls.Add(_doneButton);
            Controls.Add(_removeButton);
            AcceptButton = _doneButton;
            CancelButton = _doneButton;
            Shown += (s, e) =>
            {
                _name.Focus();
                _name.SelectAll();
            };
        }

        public event YiWriteBrowserRemoveHandler Committed;

        public string NameText
        {
            get { return (_name.Text ?? "").Trim(); }
        }

        public string FolderId
        {
            get
            {
                if (_folderIndex < 0 || _folderIndex >= _folderItems.Count || _folderItems[_folderIndex].ChooseOther)
                {
                    return null;
                }

                return _folderItems[_folderIndex].Id;
            }
        }

        public void ShowAt(Form owner, Rectangle anchor)
        {
            ApplyShape();
            Rectangle screen = Screen.FromRectangle(anchor).WorkingArea;
            int x = anchor.Left - Scale(40);
            int y = anchor.Bottom + Scale(8);
            if (x + Width > screen.Right)
            {
                x = screen.Right - Width - Scale(8);
            }

            if (y + Height > screen.Bottom)
            {
                y = anchor.Top - Height - Scale(8);
            }

            Location = new Point(Math.Max(screen.Left, x), Math.Max(screen.Top, y));
            Show(owner);
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.Clear(Color.White);
            var edge = new Rectangle(Scale(1), Scale(1), Math.Max(2, Width - Scale(3)), Math.Max(2, Height - Scale(3)));
            using (GraphicsPath edgePath = Round(edge, Scale(16)))
            using (var edgePen = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
            {
                g.DrawPath(edgePen, edgePath);
            }

            var card = new Rectangle(Scale(20), Scale(52), Scale(96), Scale(96));
            using (GraphicsPath path = Round(card, Scale(12)))
            using (var pen = new Pen(Color.FromArgb(0xE0, 0xE0, 0xE0)))
            {
                g.DrawPath(pen, path);
            }

            int glyph = Scale(36);
            var iconBox = new Rectangle(
                card.X + (card.Width - glyph) / 2,
                card.Y + (card.Height - glyph) / 2,
                glyph,
                glyph);
            if (_icon != null)
            {
                YiWriteBrowserGlyph.DrawCrisp(g, iconBox, _icon);
            }
            else
            {
                YiWriteBrowserGlyph.DrawLetter(g, iconBox, _letter, _letterColor);
            }
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (_folderOpen || _pickerOpen)
            {
                return;
            }

            Commit(false);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && _icon != null)
            {
                _icon.Dispose();
            }

            base.Dispose(disposing);
        }

        private void PaintNameFrame(object sender, PaintEventArgs e)
        {
            PaintField(e.Graphics, (Control)sender, _nameFocused ? Color.FromArgb(0x1A, 0x73, 0xE8) : Color.FromArgb(0xDA, 0xDC, 0xE0), _nameFocused ? 1.5f : 1f);
        }

        private void PaintFolderFrame(object sender, PaintEventArgs e)
        {
            Control panel = (Control)sender;
            Graphics g = e.Graphics;
            PaintField(g, panel, _folderOpen ? Color.FromArgb(0x1A, 0x73, 0xE8) : Color.FromArgb(0xDA, 0xDC, 0xE0), 1f);
            string label = _folderIndex >= 0 && _folderIndex < _folderItems.Count ? _folderItems[_folderIndex].Label : "";
            var text = new Rectangle(Scale(10), 0, Math.Max(8, panel.Width - Scale(32)), panel.Height);
            TextRenderer.DrawText(
                g,
                label ?? "",
                Font,
                text,
                Color.FromArgb(0x1F, 0x1F, 0x1F),
                TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            int cx = panel.Width - Scale(16);
            int cy = panel.Height / 2;
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), 1.4f))
            {
                g.DrawLine(pen, cx - Scale(4), cy - Scale(2), cx, cy + Scale(2));
                g.DrawLine(pen, cx, cy + Scale(2), cx + Scale(4), cy - Scale(2));
            }
        }

        private void PaintField(Graphics g, Control panel, Color color, float width)
        {
            g.SmoothingMode = SmoothingMode.AntiAlias;
            var bounds = new Rectangle(1, 1, Math.Max(2, panel.Width - 3), Math.Max(2, panel.Height - 3));
            using (GraphicsPath path = Round(bounds, Scale(8)))
            using (var pen = new Pen(color, width))
            {
                g.DrawPath(pen, path);
            }
        }

        private void LoadRecentFolders(YiWriteBrowserLibrary library, string parent)
        {
            const int limit = 5;
            string current = parent;
            string currentLabel = "书签";
            if (!string.IsNullOrEmpty(parent) && library != null)
            {
                YiWriteBrowserBookmarkNode node = library.FindNode(parent);
                if (node != null && node.IsFolder)
                {
                    currentLabel = string.IsNullOrEmpty(node.Title) ? "文件夹" : node.Title;
                }
                else
                {
                    current = null;
                }
            }

            AddRecentFolder(current, currentLabel);
            if (library != null)
            {
                foreach (YiWriteBrowserBookmarkNode folder in library.RecentFolders(limit))
                {
                    if (_folderItems.Count >= limit)
                    {
                        break;
                    }

                    AddRecentFolder(folder.Id, string.IsNullOrEmpty(folder.Title) ? "文件夹" : folder.Title);
                }
            }

            _folderIndex = 0;
            _folderItems.Add(new FolderItem(null, "选择其他文件夹...", true));
        }

        private void AddRecentFolder(string id, string label)
        {
            for (int i = 0; i < _folderItems.Count; i++)
            {
                if (string.Equals(_folderItems[i].Id ?? "", id ?? "", StringComparison.Ordinal))
                {
                    return;
                }
            }

            _folderItems.Add(new FolderItem(id, label));
        }

        private void EnsureFolder(string id, string label)
        {
            for (int i = 0; i < _folderItems.Count; i++)
            {
                if (_folderItems[i].ChooseOther)
                {
                    continue;
                }

                if (string.Equals(_folderItems[i].Id ?? "", id ?? "", StringComparison.Ordinal))
                {
                    _folderIndex = i;
                    return;
                }
            }

            int at = _folderItems.Count;
            if (at > 0 && _folderItems[at - 1].ChooseOther)
            {
                at--;
            }

            _folderItems.Insert(at, new FolderItem(id, string.IsNullOrEmpty(label) ? "书签" : label));
            _folderIndex = at;
        }

        private void OpenFolderPicker()
        {
            if (IsDisposed || _library == null)
            {
                _pickerOpen = false;
                return;
            }

            _pickerOpen = true;
            Hide();
            Form host = Owner != null && !Owner.IsDisposed ? Owner : this;
            Form mask = null;
            try
            {
                mask = new Form
                {
                    FormBorderStyle = FormBorderStyle.None,
                    ShowInTaskbar = false,
                    StartPosition = FormStartPosition.Manual,
                    BackColor = Color.FromArgb(0x80, 0x86, 0x8B),
                    Opacity = 0.35,
                    Bounds = host.Bounds
                };
                mask.Show(host);
                using (var dialog = new YiWriteBookmarkFolderDialog(_library, _bookmarkId, _name.Text, _url, FolderId, _dpi))
                {
                    if (dialog.ShowDialog(mask) == DialogResult.OK)
                    {
                        _name.Text = dialog.ChosenName;
                        EnsureFolder(dialog.ChosenFolderId, dialog.ChosenFolderLabel);
                    }
                }
            }
            finally
            {
                if (mask != null)
                {
                    mask.Close();
                    mask.Dispose();
                }

                _pickerOpen = false;
                _folderOpen = false;
                Commit(false);
            }
        }

        private void ToggleFolders()
        {
            if (_folderMenu != null && !_folderMenu.IsDisposed)
            {
                _folderMenu.Close();
                _folderMenu = null;
                _folderOpen = false;
                _folderFrame.Invalidate();
                return;
            }

            _folderOpen = true;
            _folderFrame.Invalidate();
            _folderMenu = new FolderMenu(this, _folderItems, _folderIndex, _dpi);
            _folderMenu.FormClosed += (s, e) =>
            {
                _folderOpen = false;
                if (_folderFrame != null && !_folderFrame.IsDisposed)
                {
                    _folderFrame.Invalidate();
                }

                if (_pickerOpen || IsDisposed)
                {
                    return;
                }

                if (!ContainsFocus && !Bounds.Contains(Cursor.Position))
                {
                    Commit(false);
                }
            };
            Rectangle anchor = _folderFrame.RectangleToScreen(_folderFrame.ClientRectangle);
            _folderMenu.ShowAt(this, anchor);
        }

        private void ChooseFolder(int index)
        {
            if (index < 0 || index >= _folderItems.Count)
            {
                return;
            }

            if (_folderItems[index].ChooseOther)
            {
                _pickerOpen = true;
                _folderOpen = false;
                BeginInvoke(new Action(OpenFolderPicker));
                return;
            }

            _folderIndex = index;
            _folderOpen = false;
            if (_folderFrame != null && !_folderFrame.IsDisposed)
            {
                _folderFrame.Invalidate();
            }
        }

        private void Commit(bool removed)
        {
            if (_done)
            {
                return;
            }

            _done = true;
            YiWriteBrowserRemoveHandler handler = Committed;
            if (handler != null)
            {
                handler(this, removed);
            }

            Close();
        }

        private void ApplyShape()
        {
            using (GraphicsPath path = Round(new Rectangle(0, 0, Width, Height), Scale(16)))
            {
                Region previous = Region;
                Region = new Region(path);
                if (previous != null)
                {
                    previous.Dispose();
                }
            }
        }

        private Button Pill(string text, Color back, Color fore)
        {
            var button = new Button
            {
                Text = text,
                FlatStyle = FlatStyle.Flat,
                BackColor = back,
                ForeColor = fore,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                TabStop = false
            };
            button.FlatAppearance.BorderSize = 0;
            button.FlatAppearance.MouseOverBackColor = back;
            return button;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        private static void RoundControl(Control control, int radius)
        {
            using (GraphicsPath path = Round(new Rectangle(0, 0, control.Width, control.Height), radius))
            {
                control.Region = new Region(path);
            }
        }

        private static GraphicsPath Round(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(Math.Max(1, bounds.Width), Math.Max(1, bounds.Height)) / 2));
            int d = r * 2;
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static Bitmap DecodeIcon(string pngBase64)
        {
            if (string.IsNullOrEmpty(pngBase64))
            {
                return null;
            }

            try
            {
                using (var ms = new System.IO.MemoryStream(Convert.FromBase64String(pngBase64)))
                using (Image image = Image.FromStream(ms))
                {
                    return new Bitmap(image);
                }
            }
            catch
            {
                return null;
            }
        }

        private sealed class FolderMenu : Form
        {
            private readonly YiWriteStarBubble _owner;
            private readonly List<FolderItem> _items;
            private readonly int _selected;
            private readonly float _dpi;
            private int _hot = -1;

            public FolderMenu(YiWriteStarBubble owner, List<FolderItem> items, int selected, float dpi)
            {
                _owner = owner;
                _items = items;
                _dpi = dpi <= 0 ? 1f : dpi;
                _selected = selected;
                _hot = selected;
                FormBorderStyle = FormBorderStyle.None;
                AutoScaleMode = AutoScaleMode.None;
                ShowInTaskbar = false;
                StartPosition = FormStartPosition.Manual;
                BackColor = Color.White;
                DoubleBuffered = true;
                Font = YiWriteBrowserGlyph.UiFont(9.5f);
                int row = Scale(32);
                ClientSize = new Size(owner._folderFrame.Width, Math.Min(Scale(240), Math.Max(row, items.Count * row) + Scale(8)));
            }

            public void ShowAt(Form owner, Rectangle anchor)
            {
                using (GraphicsPath path = YiWriteStarBubble.Round(new Rectangle(0, 0, Width, Height), Scale(8)))
                {
                    Region = new Region(path);
                }

                Rectangle screen = Screen.FromRectangle(anchor).WorkingArea;
                int y = anchor.Bottom + Scale(4);
                if (y + Height > screen.Bottom)
                {
                    y = anchor.Top - Height - Scale(4);
                }

                Location = new Point(anchor.Left, Math.Max(screen.Top, y));
                Show(owner);
            }

            protected override void OnPaint(PaintEventArgs e)
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.Clear(Color.White);
                int row = Scale(32);
                for (int i = 0; i < _items.Count; i++)
                {
                    var bounds = new Rectangle(Scale(4), Scale(4) + i * row, Width - Scale(8), row);
                    if (_items[i].ChooseOther)
                    {
                        using (var pen = new Pen(Color.FromArgb(0xE8, 0xEA, 0xED)))
                        {
                            g.DrawLine(pen, bounds.X + Scale(8), bounds.Y + Scale(2), bounds.Right - Scale(8), bounds.Y + Scale(2));
                        }
                    }

                    if (i == _hot)
                    {
                        var pill = new Rectangle(bounds.X, bounds.Y + (_items[i].ChooseOther ? Scale(4) : 0), bounds.Width, bounds.Height - (_items[i].ChooseOther ? Scale(4) : 0));
                        using (var brush = new SolidBrush(Color.FromArgb(0xE8, 0xF0, 0xFE)))
                        using (GraphicsPath path = Round(pill, Scale(6)))
                        {
                            g.FillPath(brush, path);
                        }
                    }

                    int textX = bounds.X + Scale(12);
                    if (i == _selected && !_items[i].ChooseOther)
                    {
                        TextRenderer.DrawText(
                            g,
                            "✓",
                            Font,
                            new Rectangle(bounds.X + Scale(4), bounds.Y, Scale(16), bounds.Height),
                            Color.FromArgb(0x1A, 0x73, 0xE8),
                            TextFormatFlags.VerticalCenter | TextFormatFlags.HorizontalCenter | TextFormatFlags.NoPadding);
                        textX = bounds.X + Scale(22);
                    }

                    TextRenderer.DrawText(
                        g,
                        _items[i].Label ?? "",
                        Font,
                        new Rectangle(textX, bounds.Y, bounds.Right - textX - Scale(8), bounds.Height),
                        Color.FromArgb(0x1F, 0x1F, 0x1F),
                        TextFormatFlags.VerticalCenter | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding);
                }

                using (GraphicsPath edge = Round(new Rectangle(0, 0, Width - 1, Height - 1), Scale(8)))
                using (var pen = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
                {
                    g.DrawPath(pen, edge);
                }
            }

            protected override void OnMouseMove(MouseEventArgs e)
            {
                base.OnMouseMove(e);
                int index = (e.Y - Scale(4)) / Scale(32);
                if (index < 0 || index >= _items.Count)
                {
                    index = -1;
                }

                if (index != _hot)
                {
                    _hot = index;
                    Invalidate();
                }
            }

            protected override void OnMouseDown(MouseEventArgs e)
            {
                base.OnMouseDown(e);
                if (e.Button == MouseButtons.Left && _hot >= 0)
                {
                    _owner.ChooseFolder(_hot);
                    Close();
                }
            }

            protected override void OnDeactivate(EventArgs e)
            {
                base.OnDeactivate(e);
                Close();
            }

            private int Scale(int value)
            {
                return (int)Math.Round(value * _dpi);
            }

            private static GraphicsPath Round(Rectangle bounds, int radius)
            {
                return YiWriteStarBubble.Round(bounds, radius);
            }
        }

        private sealed class FolderItem
        {
            public FolderItem(string id, string label)
                : this(id, label, false)
            {
            }

            public FolderItem(string id, string label, bool chooseOther)
            {
                Id = id;
                Label = label;
                ChooseOther = chooseOther;
            }

            public string Id { get; }

            public string Label { get; }

            public bool ChooseOther { get; }

            public override string ToString()
            {
                return Label ?? "";
            }
        }
    }

    internal sealed class YiWriteBookmarkFolderDialog : Form
    {
        private readonly YiWriteBrowserLibrary _library;
        private readonly string _bookmarkId;
        private readonly TextBox _name;
        private readonly TextBox _url;
        private readonly TreeView _tree;
        private readonly float _dpi;
        private TextBox _renameBox;
        private Panel _renameHost;
        private string _renameId;
        private bool _renameCancel;

        public YiWriteBookmarkFolderDialog(YiWriteBrowserLibrary library, string bookmarkId, string name, string url, string folderId, float dpi)
        {
            _library = library;
            _bookmarkId = bookmarkId;
            _dpi = dpi <= 0 ? 1f : dpi;
            FormBorderStyle = FormBorderStyle.None;
            StartPosition = FormStartPosition.Manual;
            ShowInTaskbar = false;
            BackColor = Color.White;
            DoubleBuffered = true;
            Font = YiWriteBrowserGlyph.UiFont(9.5f);
            ClientSize = new Size(Scale(480), Scale(560));
            Text = "修改书签";

            var title = new Label
            {
                Text = "修改书签",
                Font = YiWriteBrowserGlyph.UiFont(14f, FontStyle.Bold),
                AutoSize = true,
                ForeColor = Color.FromArgb(0x1F, 0x1F, 0x1F),
                BackColor = Color.White,
                Location = new Point(Scale(24), Scale(20))
            };
            var close = new Button
            {
                Text = "×",
                FlatStyle = FlatStyle.Flat,
                Font = YiWriteBrowserGlyph.UiFont(12f),
                Size = new Size(Scale(32), Scale(32)),
                BackColor = Color.White,
                TabStop = false
            };
            close.FlatAppearance.BorderSize = 0;
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(0xF1, 0xF3, 0xF4);
            close.Location = new Point(ClientSize.Width - Scale(44), Scale(14));
            close.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };

            int labelX = Scale(24);
            int fieldX = Scale(84);
            int fieldW = ClientSize.Width - fieldX - Scale(24);
            var nameLabel = new Label
            {
                Text = "名称",
                AutoSize = true,
                ForeColor = Color.FromArgb(0x3C, 0x40, 0x43),
                BackColor = Color.White,
                Location = new Point(labelX, Scale(78))
            };
            _name = Field(name, fieldX, Scale(68), fieldW);
            var urlLabel = new Label
            {
                Text = "网址",
                AutoSize = true,
                ForeColor = Color.FromArgb(0x3C, 0x40, 0x43),
                BackColor = Color.White,
                Location = new Point(labelX, Scale(126))
            };
            _url = Field(url, fieldX, Scale(116), fieldW);

            var treeHost = new Panel
            {
                Location = new Point(Scale(24), Scale(168)),
                Size = new Size(ClientSize.Width - Scale(48), Scale(300)),
                BackColor = Color.White
            };
            treeHost.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                var bounds = new Rectangle(1, 1, Math.Max(4, treeHost.Width - 3), Math.Max(4, treeHost.Height - 3));
                using (GraphicsPath path = Round(bounds, Scale(8)))
                using (var pen = new Pen(Color.FromArgb(0x1A, 0x73, 0xE8), 1.4f))
                {
                    g.DrawPath(pen, path);
                }
            };
            _tree = new YiWriteBookmarkTree
            {
                BorderStyle = BorderStyle.None,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                DrawMode = TreeViewDrawMode.OwnerDrawAll,
                FullRowSelect = true,
                HideSelection = true,
                ShowLines = false,
                ShowPlusMinus = false,
                ShowRootLines = false,
                ItemHeight = Math.Max(24, Scale(32)),
                BackColor = Color.White
            };
            _tree.DrawNode += DrawFolderNode;
            _tree.MouseDown += ToggleChevron;
            _tree.MouseUp += ShowFolderMenu;
            _tree.AfterExpand += (s, e) => AlignFolderRows();
            _tree.AfterCollapse += (s, e) => AlignFolderRows();
            treeHost.Controls.Add(_tree);
            treeHost.Resize += (s, e) =>
            {
                int pad = Scale(8);
                _tree.SetBounds(pad, pad, Math.Max(8, treeHost.Width - pad * 2), Math.Max(8, treeHost.Height - pad * 2));
            };
            int pad0 = Scale(8);
            _tree.SetBounds(pad0, pad0, Math.Max(8, treeHost.Width - pad0 * 2), Math.Max(8, treeHost.Height - pad0 * 2));

            var create = Pill("新建文件夹", Color.White, Color.FromArgb(0x1A, 0x73, 0xE8), Color.FromArgb(0x1A, 0x73, 0xE8));
            var save = Pill("保存", Color.FromArgb(0x1A, 0x73, 0xE8), Color.White, Color.Empty);
            var cancel = Pill("取消", Color.FromArgb(0xD3, 0xE3, 0xFD), Color.FromArgb(0x1A, 0x73, 0xE8), Color.Empty);
            int btnH = Scale(36);
            int btnY = ClientSize.Height - Scale(24) - btnH;
            create.SetBounds(Scale(24), btnY, Scale(128), btnH);
            cancel.SetBounds(ClientSize.Width - Scale(24) - Scale(88), btnY, Scale(88), btnH);
            save.SetBounds(cancel.Left - Scale(12) - Scale(88), btnY, Scale(88), btnH);
            create.Click += (s, e) => CreateFolder();
            save.Click += (s, e) => Accept();
            cancel.Click += (s, e) => { DialogResult = DialogResult.Cancel; Close(); };
            AcceptButton = save;
            CancelButton = cancel;

            Controls.Add(title);
            Controls.Add(close);
            Controls.Add(nameLabel);
            Controls.Add(_name.Parent);
            Controls.Add(urlLabel);
            Controls.Add(_url.Parent);
            Controls.Add(treeHost);
            Controls.Add(create);
            Controls.Add(save);
            Controls.Add(cancel);
            nameLabel.Top = _name.Parent.Top + (_name.Parent.Height - nameLabel.Height) / 2;
            urlLabel.Top = _url.Parent.Top + (_url.Parent.Height - urlLabel.Height) / 2;
            FillTree(folderId);
            Shown += (s, e) =>
            {
                ApplyShape();
                _name.Focus();
                _name.SelectAll();
            };
        }

        public string ChosenName
        {
            get { return (_name.Text ?? "").Trim(); }
        }

        public string ChosenFolderId
        {
            get
            {
                TreeNode node = _tree.SelectedNode;
                string id = node != null ? node.Tag as string : null;
                return string.IsNullOrEmpty(id) ? null : id;
            }
        }

        public string ChosenFolderLabel
        {
            get
            {
                TreeNode node = _tree.SelectedNode;
                if (node == null || string.IsNullOrEmpty(node.Tag as string))
                {
                    return "书签";
                }

                return node.Text;
            }
        }

        protected override void OnLoad(EventArgs e)
        {
            base.OnLoad(e);
            Rectangle area = Owner != null && !Owner.IsDisposed
                ? Screen.FromControl(Owner).WorkingArea
                : Screen.PrimaryScreen.WorkingArea;
            Location = new Point(
                area.Left + Math.Max(0, (area.Width - Width) / 2),
                area.Top + Math.Max(0, (area.Height - Height) / 2));
        }

        protected override void OnPaintBackground(PaintEventArgs e)
        {
            e.Graphics.Clear(Color.White);
        }

        private void DrawFolderNode(object sender, DrawTreeNodeEventArgs e)
        {
            if (e.Node == null)
            {
                return;
            }

            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.FillRectangle(Brushes.White, e.Bounds);
            if (e.Bounds.Top < 0 || e.Bounds.Height < _tree.ItemHeight - 2)
            {
                return;
            }

            int mid = e.Bounds.Y + e.Bounds.Height / 2;
            int x = e.Bounds.X + Scale(10) + e.Node.Level * Scale(18);
            if (e.Node.Nodes.Count > 0)
            {
                DrawChevron(g, x + Scale(5), mid, e.Node.IsExpanded);
            }

            x += Scale(16);
            int icon = Scale(16);
            var glyph = new Rectangle(x, mid - icon / 2, icon, icon);
            Bitmap folder = YiWriteBrowserGlyph.FolderIcon();
            if (folder != null)
            {
                YiWriteBrowserGlyph.DrawCrisp(g, glyph, folder);
            }

            if (e.Node.Tag as string == _renameId)
            {
                return;
            }

            int textX = glyph.Right + Scale(8);
            Size textSize = TextRenderer.MeasureText(g, e.Node.Text ?? "", _tree.Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            if (e.Node == _tree.SelectedNode)
            {
                var pill = new Rectangle(glyph.X - Scale(4), mid - Scale(12), textSize.Width + icon + Scale(16), Scale(24));
                int max = e.Bounds.Right - pill.X - Scale(8);
                if (pill.Width > max)
                {
                    pill.Width = Math.Max(Scale(24), max);
                }

                using (GraphicsPath path = Round(pill, Scale(6)))
                using (var brush = new SolidBrush(Color.FromArgb(0xD3, 0xE3, 0xFC)))
                {
                    g.FillPath(brush, path);
                }

                if (folder != null)
                {
                    YiWriteBrowserGlyph.DrawCrisp(g, glyph, folder);
                }
            }

            var text = new Rectangle(textX, e.Bounds.Y, Math.Max(8, e.Bounds.Right - textX - Scale(8)), e.Bounds.Height);
            TextRenderer.DrawText(
                g,
                e.Node.Text ?? "",
                _tree.Font,
                text,
                Color.FromArgb(0x1F, 0x1F, 0x1F),
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }

        private void AlignFolderRows()
        {
            if (_tree == null || _tree.IsDisposed)
            {
                return;
            }

            _tree.BeginInvoke(new Action(() =>
            {
                if (_tree.IsDisposed)
                {
                    return;
                }

                for (int i = 0; i < 6; i++)
                {
                    TreeNode top = _tree.GetNodeAt(4, 4);
                    if (top == null || top.Bounds.Top >= 0)
                    {
                        break;
                    }

                    SendMessage(_tree.Handle, 0x0115, (IntPtr)0, IntPtr.Zero);
                }

                _tree.Invalidate();
            }));
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        private void ToggleChevron(object sender, MouseEventArgs e)
        {
            TreeNode node = _tree.GetNodeAt(e.Location);
            if (node == null || node.Nodes.Count == 0)
            {
                return;
            }

            int x = Scale(10) + node.Level * Scale(18);
            var chevron = new Rectangle(x, node.Bounds.Y, Scale(16), node.Bounds.Height);
            if (!chevron.Contains(e.Location))
            {
                return;
            }

            if (node.IsExpanded)
            {
                node.Collapse();
            }
            else
            {
                node.Expand();
            }
        }

        private void DrawChevron(Graphics g, int cx, int cy, bool expanded)
        {
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), Math.Max(1.2f, 1.4f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                if (expanded)
                {
                    g.DrawLines(pen, new[]
                    {
                        new PointF(cx - Scale(4), cy - Scale(1)),
                        new PointF(cx, cy + Scale(3)),
                        new PointF(cx + Scale(4), cy - Scale(1))
                    });
                }
                else
                {
                    g.DrawLines(pen, new[]
                    {
                        new PointF(cx - Scale(2), cy - Scale(4)),
                        new PointF(cx + Scale(2), cy),
                        new PointF(cx - Scale(2), cy + Scale(4))
                    });
                }
            }
        }

        private void ShowFolderMenu(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Right || _library == null)
            {
                return;
            }

            TreeNode at = _tree.GetNodeAt(e.Location);
            if (at != null)
            {
                _tree.SelectedNode = at;
            }

            string id = at != null ? at.Tag as string : null;
            YiWriteBrowserBookmarkNode node = _library.FindNode(id);
            var entries = new List<YiWriteDownloadMenuEntry>();
            if (node != null && node.IsFolder)
            {
                entries.Add(new YiWriteDownloadMenuEntry("打开全部", () => OpenFolderLinks(node.Id)));
                entries.Add(new YiWriteDownloadMenuEntry("重命名", () => BeginRename(node.Id)));
                entries.Add(new YiWriteDownloadMenuEntry("删除", () => DeleteFolder(node.Id)));
                entries.Add(YiWriteDownloadMenuEntry.Line());
                entries.Add(new YiWriteDownloadMenuEntry("剪切", () => _library.Cut(new[] { node.Id })));
                entries.Add(new YiWriteDownloadMenuEntry("复制", () => _library.Copy(new[] { node.Id })));
                entries.Add(new YiWriteDownloadMenuEntry("粘贴", () => { _library.Paste(node.Id); FillTree(node.Id); }, _library.CanPaste));
                entries.Add(YiWriteDownloadMenuEntry.Line());
                entries.Add(new YiWriteDownloadMenuEntry("添加新文件夹", () => AddFolderUnder(node.Id)));
            }
            else
            {
                entries.Add(new YiWriteDownloadMenuEntry("添加新文件夹", () => AddFolderUnder(null)));
                entries.Add(new YiWriteDownloadMenuEntry("粘贴", () => { _library.Paste(null); FillTree(null); }, _library.CanPaste));
            }

            var menu = new YiWriteDownloadRowMenu(_dpi, entries);
            menu.ShowAt(this, _tree.PointToScreen(e.Location));
        }

        private void OpenFolderLinks(string id)
        {
            YiWriteBrowserForm form = BrowserForm();
            if (form == null || _library == null)
            {
                return;
            }

            form.BeginOpenAll(_library.CollectLinks(id));
        }

        private void DeleteFolder(string id)
        {
            string parentId = null;
            YiWriteBrowserBookmarkNode node = _library != null ? _library.FindNode(id) : null;
            if (node != null)
            {
                parentId = node.ParentId;
            }

            YiWriteBrowserForm form = BrowserForm();
            if (form != null && form.Bookmarks != null)
            {
                form.Bookmarks.DeleteNode(id);
            }
            else if (_library != null)
            {
                _library.RemoveSubtree(id);
            }

            if (string.Equals(_renameId, id, StringComparison.Ordinal))
            {
                HideRename();
            }

            FillTree(parentId);
        }

        private void AddFolderUnder(string parentId)
        {
            if (parentId != null)
            {
                TreeNode parent = FindNode(_tree.Nodes, parentId);
                _tree.SelectedNode = parent;
            }
            else
            {
                _tree.SelectedNode = null;
            }

            CreateFolder();
            TreeNode created = _tree.SelectedNode;
            string id = created != null ? created.Tag as string : null;
            if (!string.IsNullOrEmpty(id))
            {
                BeginRename(id);
            }
        }

        private void BeginRename(string id)
        {
            TreeNode node = FindNode(_tree.Nodes, id);
            YiWriteBrowserBookmarkNode folder = _library != null ? _library.FindNode(id) : null;
            if (node == null || folder == null || !folder.IsFolder)
            {
                return;
            }

            if (_renameBox == null)
            {
                _renameHost = new Panel
                {
                    Visible = false,
                    BackColor = Color.White
                };
                _renameHost.Paint += (s, e) =>
                {
                    Graphics g = e.Graphics;
                    g.SmoothingMode = SmoothingMode.AntiAlias;
                    g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                    g.Clear(Color.White);
                    var bounds = new Rectangle(1, 1, Math.Max(4, _renameHost.Width - 3), Math.Max(4, _renameHost.Height - 3));
                    using (GraphicsPath path = Round(bounds, Scale(5)))
                    using (var pen = new Pen(Color.FromArgb(0x1A, 0x73, 0xE8), 1.25f))
                    {
                        g.DrawPath(pen, path);
                    }
                };
                _renameBox = new TextBox
                {
                    BorderStyle = BorderStyle.None,
                    BackColor = Color.White,
                    ForeColor = Color.FromArgb(0x1F, 0x1F, 0x1F)
                };
                _renameBox.TextChanged += (s, e) => PlaceRename();
                _renameBox.KeyDown += (s, e) =>
                {
                    if (e.KeyCode == Keys.Enter)
                    {
                        e.SuppressKeyPress = true;
                        CommitRename();
                    }
                    else if (e.KeyCode == Keys.Escape)
                    {
                        e.SuppressKeyPress = true;
                        _renameCancel = true;
                        HideRename();
                        _tree.Focus();
                    }
                };
                _renameBox.LostFocus += (s, e) =>
                {
                    if (_renameCancel)
                    {
                        _renameCancel = false;
                        return;
                    }

                    CommitRename();
                };
                _renameHost.Controls.Add(_renameBox);
                _tree.Controls.Add(_renameHost);
            }

            _renameId = id;
            _renameCancel = false;
            _tree.SelectedNode = node;
            node.EnsureVisible();
            _renameBox.Font = _tree.Font;
            _renameBox.Text = folder.Title ?? "新建文件夹";
            _renameHost.Visible = true;
            PlaceRename();
            _renameBox.Focus();
            _renameBox.SelectAll();
            _tree.Invalidate();
        }

        private void PlaceRename()
        {
            if (_renameHost == null || !_renameHost.Visible || string.IsNullOrEmpty(_renameId))
            {
                return;
            }

            TreeNode node = FindNode(_tree.Nodes, _renameId);
            if (node == null || !node.IsVisible)
            {
                CommitRename();
                return;
            }

            int x = Scale(10) + node.Level * Scale(18) + Scale(40);
            int textH = Math.Max(Scale(16), _renameBox.PreferredHeight);
            int hostH = textH + Scale(6);
            int y = node.Bounds.Y + (node.Bounds.Height - hostH) / 2;
            Size measured = TextRenderer.MeasureText(_renameBox.Text + " ", _tree.Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            int width = Math.Max(Scale(72), measured.Width + Scale(16));
            int max = Math.Max(Scale(72), _tree.ClientSize.Width - x - Scale(12));
            width = Math.Min(width, max);
            _renameHost.SetBounds(x - Scale(4), y, width, hostH);
            _renameBox.SetBounds(Scale(6), Math.Max(0, (hostH - textH) / 2), Math.Max(8, width - Scale(12)), textH);
            _renameHost.BringToFront();
        }

        private void CommitRename()
        {
            if (_renameHost == null || !_renameHost.Visible || string.IsNullOrEmpty(_renameId) || _library == null)
            {
                return;
            }

            string id = _renameId;
            string text = (_renameBox.Text ?? "").Trim();
            HideRename();
            if (text.Length == 0)
            {
                return;
            }

            _library.Rename(id, text);
            TreeNode node = FindNode(_tree.Nodes, id);
            if (node != null)
            {
                node.Text = text;
                _tree.Invalidate();
            }
        }

        private void HideRename()
        {
            _renameId = null;
            if (_renameHost != null)
            {
                _renameHost.Visible = false;
            }

            if (_tree != null)
            {
                _tree.Invalidate();
            }
        }

        private YiWriteBrowserForm BrowserForm()
        {
            Form owner = Owner;
            while (owner != null)
            {
                YiWriteBrowserForm browser = owner as YiWriteBrowserForm;
                if (browser != null)
                {
                    return browser;
                }

                owner = owner.Owner;
            }

            return null;
        }

        private void FillTree(string folderId)
        {
            var expanded = new HashSet<string>(StringComparer.Ordinal);
            CollectOpenFolders(_tree.Nodes, expanded);
            _tree.BeginUpdate();
            _tree.Nodes.Clear();
            AddFolderNodes(_tree.Nodes, null);
            RestoreOpenFolders(_tree.Nodes, expanded);
            TreeNode selected = FindNode(_tree.Nodes, folderId ?? "");
            TreeNode parent = selected != null ? selected.Parent : null;
            while (parent != null)
            {
                parent.Expand();
                parent = parent.Parent;
            }

            _tree.SelectedNode = selected;
            if (selected != null)
            {
                selected.EnsureVisible();
            }

            _tree.EndUpdate();
        }

        private static void CollectOpenFolders(TreeNodeCollection nodes, HashSet<string> ids)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.IsExpanded && node.Tag is string id)
                {
                    ids.Add(id);
                }

                CollectOpenFolders(node.Nodes, ids);
            }
        }

        private static void RestoreOpenFolders(TreeNodeCollection nodes, HashSet<string> ids)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.Tag is string id && ids.Contains(id))
                {
                    node.Expand();
                }

                RestoreOpenFolders(node.Nodes, ids);
            }
        }

        private void AddFolderNodes(TreeNodeCollection nodes, string parentId)
        {
            if (_library == null)
            {
                return;
            }

            foreach (YiWriteBrowserBookmarkNode child in _library.Children(parentId))
            {
                if (child == null || !child.IsFolder)
                {
                    continue;
                }

                var node = new TreeNode(string.IsNullOrEmpty(child.Title) ? "文件夹" : child.Title) { Tag = child.Id };
                nodes.Add(node);
                AddFolderNodes(node.Nodes, child.Id);
            }
        }

        private void CreateFolder()
        {
            if (_library == null)
            {
                return;
            }

            TreeNode parent = _tree.SelectedNode;
            string parentId = parent != null ? parent.Tag as string : null;
            if (string.IsNullOrEmpty(parentId))
            {
                parentId = null;
            }

            string id = _library.AddFolder(parentId, "新建文件夹");
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            var node = new TreeNode("新建文件夹") { Tag = id };
            if (parent == null)
            {
                _tree.Nodes.Add(node);
            }
            else
            {
                parent.Nodes.Add(node);
                parent.Expand();
            }
            _tree.SelectedNode = node;
            node.EnsureVisible();
        }

        private void Accept()
        {
            YiWriteBrowserBookmarkNode node = _library != null ? _library.FindNode(_bookmarkId) : null;
            if (node != null && !node.IsFolder)
            {
                string url = (_url.Text ?? "").Trim();
                if (url.Length > 0)
                {
                    node.Url = url;
                }
            }

            DialogResult = DialogResult.OK;
            Close();
        }

        private TextBox Field(string text, int x, int y, int width)
        {
            var frame = new Panel
            {
                Location = new Point(x, y),
                Size = new Size(width, Scale(36)),
                BackColor = Color.White
            };
            var box = new TextBox
            {
                BorderStyle = BorderStyle.None,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                Text = text ?? "",
                BackColor = Color.White
            };
            frame.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                var bounds = new Rectangle(1, 1, Math.Max(2, frame.Width - 3), Math.Max(2, frame.Height - 3));
                using (GraphicsPath path = Round(bounds, Scale(8)))
                using (var pen = new Pen(Color.FromArgb(0xDA, 0xDC, 0xE0)))
                {
                    g.DrawPath(pen, path);
                }
            };
            frame.Resize += (s, e) =>
            {
                int pad = Scale(10);
                box.SetBounds(pad, Math.Max(0, (frame.Height - box.PreferredHeight) / 2), Math.Max(8, frame.Width - pad * 2), box.PreferredHeight);
            };
            frame.Controls.Add(box);
            box.SetBounds(Scale(10), Math.Max(0, (frame.Height - box.PreferredHeight) / 2), Math.Max(8, frame.Width - Scale(20)), box.PreferredHeight);
            return box;
        }

        private void ApplyShape()
        {
            using (GraphicsPath path = Round(new Rectangle(0, 0, Width, Height), Scale(16)))
            {
                Region previous = Region;
                Region = new Region(path);
                if (previous != null)
                {
                    previous.Dispose();
                }
            }
        }

        private Button Pill(string text, Color back, Color fore, Color border)
        {
            var button = new Button
            {
                Text = "",
                Tag = text,
                FlatStyle = FlatStyle.Flat,
                BackColor = Color.White,
                ForeColor = fore,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                TabStop = false
            };
            button.FlatAppearance.BorderSize = 0;
            button.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.White);
                var bounds = new Rectangle(1, 1, Math.Max(4, button.Width - 3), Math.Max(4, button.Height - 3));
                using (GraphicsPath path = Round(bounds, bounds.Height / 2))
                using (var brush = new SolidBrush(back))
                {
                    g.FillPath(brush, path);
                    if (border.A > 0)
                    {
                        using (var pen = new Pen(border, 1.25f))
                        {
                            g.DrawPath(pen, path);
                        }
                    }
                }

                TextRenderer.DrawText(
                    g,
                    button.Tag as string ?? "",
                    button.Font,
                    bounds,
                    fore,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            };
            return button;
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        private static GraphicsPath Round(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(Math.Max(1, bounds.Width), Math.Max(1, bounds.Height)) / 2));
            int d = r * 2;
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static TreeNode FindNode(TreeNodeCollection nodes, string id)
        {
            foreach (TreeNode node in nodes)
            {
                if (string.Equals(node.Tag as string ?? "", id ?? "", StringComparison.Ordinal))
                {
                    return node;
                }

                TreeNode child = FindNode(node.Nodes, id);
                if (child != null)
                {
                    return child;
                }
            }

            return null;
        }
    }

    internal sealed class YiWriteBookmarkTree : TreeView
    {
        public YiWriteBookmarkTree()
        {
            SetStyle(ControlStyles.OptimizedDoubleBuffer | ControlStyles.AllPaintingInWmPaint, true);
            UpdateStyles();
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            SendMessage(Handle, 0x1100 + 44, (IntPtr)0x0004, (IntPtr)0x0004);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == 0x0014)
            {
                IntPtr hdc = m.WParam;
                if (hdc != IntPtr.Zero)
                {
                    using (Graphics g = Graphics.FromHdc(hdc))
                    {
                        g.Clear(BackColor);
                    }
                }

                m.Result = (IntPtr)1;
                return;
            }

            base.WndProc(ref m);
        }

        [DllImport("user32.dll")]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);
    }

    internal sealed class YiWriteBookmarkSidebar : Panel
    {
        private const string NewFolderTag = "\u0001new-folder";

        private readonly YiWriteBrowserBookmarkController _controller;
        private readonly YiWriteBookmarkTree _tree;
        private readonly TextBox _search;
        private readonly Dictionary<string, Bitmap> _rowIcons = new Dictionary<string, Bitmap>(StringComparer.Ordinal);
        private readonly float _dpi;
        private YiWriteBrowserLibrary _library;
        private TreeNode _hover;
        private bool _toggle;
        private bool _addHot;
        private Panel _editHost;
        private TextBox _editBox;
        private string _editId;
        private bool _editCancel;
        private bool _committing;
        private ScrollHook _scroll;

        public YiWriteBookmarkSidebar(YiWriteBrowserBookmarkController controller, float dpi)
        {
            _controller = controller;
            _dpi = dpi <= 0 ? 1f : dpi;
            Width = Math.Max(240, (int)(320 * _dpi));
            Dock = DockStyle.Right;
            Visible = false;
            BackColor = Color.White;

            int headerH = Scale(48);
            var bar = new Panel { Dock = DockStyle.Top, Height = headerH, BackColor = Color.White };
            var title = new Label
            {
                Text = "书签",
                Font = YiWriteBrowserGlyph.UiFont(12f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(Scale(16), (headerH - Scale(22)) / 2)
            };
            var close = new Button
            {
                Text = "×",
                FlatStyle = FlatStyle.Flat,
                Font = YiWriteBrowserGlyph.UiFont(14f),
                Size = new Size(Scale(32), Scale(32)),
                TabStop = false
            };
            close.FlatAppearance.BorderSize = 0;
            close.FlatAppearance.MouseOverBackColor = Color.FromArgb(0xE8, 0xEA, 0xED);
            close.Click += (s, e) => Visible = false;
            bar.Controls.Add(title);
            bar.Controls.Add(close);
            bar.Resize += (s, e) =>
            {
                close.Location = new Point(bar.Width - close.Width - Scale(8), (bar.Height - close.Height) / 2);
                title.Top = (bar.Height - title.Height) / 2;
            };

            var searchHost = new Panel { Dock = DockStyle.Top, Height = Scale(52), BackColor = Color.White };
            var searchFrame = new Panel { BackColor = Color.White };
            searchFrame.Paint += PaintSearchFrame;
            _search = new TextBox
            {
                BorderStyle = BorderStyle.None,
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                ForeColor = YiWriteBrowserChromeTheme.Text,
                BackColor = Color.FromArgb(0xE8, 0xEE, 0xF6)
            };
            _search.TextChanged += (s, e) => Rebuild();
            _search.HandleCreated += (s, e) => SetCue(_search, "搜索书签");
            searchFrame.Controls.Add(_search);
            searchFrame.Resize += (s, e) =>
            {
                int left = Scale(34);
                int pad = Scale(12);
                _search.SetBounds(left, Math.Max(0, (searchFrame.Height - _search.PreferredHeight) / 2), Math.Max(8, searchFrame.Width - left - pad), _search.PreferredHeight);
            };
            searchHost.Controls.Add(searchFrame);
            searchHost.Resize += (s, e) =>
            {
                int h = Scale(36);
                searchFrame.SetBounds(Scale(12), (searchHost.Height - h) / 2, Math.Max(8, searchHost.Width - Scale(24)), h);
            };

            var section = new Panel { Dock = DockStyle.Top, Height = Scale(40), BackColor = Color.White };
            var all = new Label
            {
                Text = "所有书签",
                Font = YiWriteBrowserGlyph.UiFont(10f, FontStyle.Bold),
                AutoSize = true,
                Location = new Point(Scale(16), Scale(8))
            };
            section.Controls.Add(all);
            section.Resize += (s, e) => { all.Top = (section.Height - all.Height) / 2; };

            var foot = new Panel { Dock = DockStyle.Bottom, Height = Scale(72), BackColor = Color.White };
            var add = new Panel
            {
                Font = YiWriteBrowserGlyph.UiFont(9.5f),
                BackColor = Color.FromArgb(0xD3, 0xE3, 0xFD),
                Cursor = Cursors.Hand
            };
            add.Paint += PaintAddButton;
            add.Click += (s, e) => _controller.AddCurrentPage();
            add.MouseEnter += (s, e) =>
            {
                _addHot = true;
                add.Invalidate();
            };
            add.MouseLeave += (s, e) =>
            {
                _addHot = false;
                add.Invalidate();
            };
            add.BackColor = Color.White;
            foot.Controls.Add(add);
            foot.Resize += (s, e) =>
            {
                int h = Scale(40);
                add.SetBounds(Scale(12), (foot.Height - h) / 2, Math.Max(8, foot.Width - Scale(24)), h);
                add.Invalidate();
            };

            _tree = new YiWriteBookmarkTree
            {
                Dock = DockStyle.Fill,
                BorderStyle = BorderStyle.None,
                Font = YiWriteBrowserGlyph.UiFont(10f),
                HideSelection = true,
                FullRowSelect = true,
                ShowLines = false,
                ShowPlusMinus = false,
                ShowRootLines = false,
                DrawMode = TreeViewDrawMode.OwnerDrawAll,
                AllowDrop = true,
                ItemHeight = Math.Max(28, Scale(40)),
                BackColor = Color.White
            };
            _tree.DrawNode += OnDrawNode;
            _tree.BeforeExpand += BlockMouseToggle;
            _tree.BeforeCollapse += BlockMouseToggle;
            _tree.MouseMove += OnTreeMouseMove;
            _tree.MouseLeave += (s, e) =>
            {
                if (_hover == null)
                {
                    return;
                }

                _hover = null;
                _tree.Invalidate();
            };
            _tree.NodeMouseClick += OnNodeMouseClick;
            _tree.ItemDrag += OnItemDrag;
            _tree.DragEnter += OnDragEnter;
            _tree.DragOver += OnDragOver;
            _tree.DragDrop += OnDragDrop;
            _tree.MouseUp += OnTreeMouseUp;
            _tree.HandleCreated += (s, e) =>
            {
                if (_scroll != null)
                {
                    _scroll.ReleaseHandle();
                }

                _scroll = new ScrollHook();
                _scroll.Scrolled += (a, b) => PlaceFolderEdit();
                _scroll.AssignHandle(_tree.Handle);
            };

            var edge = new Panel { Dock = DockStyle.Left, Width = 1, BackColor = Color.FromArgb(0xDA, 0xDC, 0xE0) };
            Controls.Add(_tree);
            Controls.Add(foot);
            Controls.Add(section);
            Controls.Add(searchHost);
            Controls.Add(bar);
            Controls.Add(edge);
        }

        public void Reload(YiWriteBrowserLibrary library)
        {
            CommitFolderEdit();
            _library = library;
            Rebuild();
        }

        public void StartRename(string id)
        {
            if (_library == null || _library.FindNode(id) == null)
            {
                return;
            }

            if (FindTreeNode(_tree.Nodes, id) == null && _search.Text.Length > 0)
            {
                _search.Text = "";
            }

            BeginInvoke(new Action(() => BeginFolderEdit(id)));
        }

        private void Rebuild()
        {
            var expanded = new HashSet<string>(StringComparer.Ordinal);
            CollectExpanded(_tree.Nodes, expanded);
            string query = (_search.Text ?? "").Trim();
            _tree.BeginUpdate();
            _tree.Nodes.Clear();
            ClearRowIcons();
            if (_library != null)
            {
                if (query.Length == 0)
                {
                    _tree.Nodes.Add(new TreeNode("新建文件夹") { Tag = NewFolderTag });
                }

                AddChildren(_library, null, _tree.Nodes, query);
            }

            if (query.Length > 0)
            {
                ExpandAll(_tree.Nodes);
            }
            else
            {
                RestoreExpanded(_tree.Nodes, expanded);
            }

            _tree.EndUpdate();
        }

        private bool AddChildren(YiWriteBrowserLibrary library, string parentId, TreeNodeCollection nodes, string query)
        {
            bool any = false;
            foreach (YiWriteBrowserBookmarkNode child in library.Children(parentId))
            {
                if (child.IsFolder)
                {
                    string name = string.IsNullOrEmpty(child.Title) ? "文件夹" : child.Title;
                    int count = LinkCount(library, child.Id);
                    var node = new TreeNode(name + " (" + count + ")")
                    {
                        Tag = child.Id
                    };
                    nodes.Add(node);
                    bool childHit = AddChildren(library, child.Id, node.Nodes, query);
                    bool selfHit = query.Length == 0 || Contains(child.Title, query);
                    if (query.Length > 0 && !childHit && !selfHit)
                    {
                        nodes.Remove(node);
                    }
                    else
                    {
                        any = true;
                    }
                }
                else if (query.Length == 0 || Contains(child.Title, query) || Contains(child.Url, query))
                {
                    CacheLinkIcon(child);
                    string text = string.IsNullOrEmpty(child.Title) ? child.Url : child.Title;
                    var node = new TreeNode(text)
                    {
                        Tag = child.Id
                    };
                    nodes.Add(node);
                    any = true;
                }
            }

            return any;
        }

        private static int LinkCount(YiWriteBrowserLibrary library, string folderId)
        {
            int count = 0;
            foreach (YiWriteBrowserBookmarkNode child in library.Children(folderId))
            {
                count += child.IsFolder ? LinkCount(library, child.Id) : 1;
            }

            return count;
        }

        private static bool Contains(string text, string query)
        {
            return (text ?? "").IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static void ExpandAll(TreeNodeCollection nodes)
        {
            foreach (TreeNode node in nodes)
            {
                node.Expand();
                ExpandAll(node.Nodes);
            }
        }

        private void PaintSearchFrame(object sender, PaintEventArgs e)
        {
            var panel = (Control)sender;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.White);
            var bounds = new Rectangle(1, 1, Math.Max(2, panel.Width - 3), Math.Max(2, panel.Height - 3));
            using (GraphicsPath path = Round(bounds, bounds.Height / 2))
            using (var fill = new SolidBrush(Color.FromArgb(0xE8, 0xEE, 0xF6)))
            {
                g.FillPath(fill, path);
            }

            int d = Scale(14);
            int x = Scale(12);
            int y = (panel.Height - d) / 2;
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), Math.Max(1.2f, 1.4f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawEllipse(pen, x, y, d - 4, d - 4);
                g.DrawLine(pen, x + d - 5, y + d - 5, x + d, y + d);
            }
        }

        private void PaintAddButton(object sender, PaintEventArgs e)
        {
            var panel = (Control)sender;
            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.White);
            var pill = new Rectangle(1, 1, Math.Max(2, panel.Width - 3), Math.Max(2, panel.Height - 3));
            using (GraphicsPath path = Round(pill, pill.Height / 2))
            using (var fill = new SolidBrush(_addHot ? Color.FromArgb(0xC2, 0xD7, 0xFB) : Color.FromArgb(0xD3, 0xE3, 0xFD)))
            {
                g.FillPath(fill, path);
            }
            string text = "添加当前标签页";
            Size textSize = TextRenderer.MeasureText(g, text, panel.Font, Size.Empty, TextFormatFlags.NoPadding);
            int icon = Scale(18);
            int gap = Scale(8);
            int total = icon + gap + textSize.Width;
            int x = Math.Max(Scale(8), (panel.Width - total) / 2);
            int cy = panel.Height / 2;
            var circle = new Rectangle(x, cy - icon / 2, icon, icon);
            using (var pen = new Pen(Color.FromArgb(0x1F, 0x1F, 0x1F), Math.Max(1.2f, 1.35f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawEllipse(pen, circle);
                float cx = circle.X + circle.Width / 2f;
                float mid = circle.Y + circle.Height / 2f;
                float arm = icon * 0.22f;
                g.DrawLine(pen, cx - arm, mid, cx + arm, mid);
                g.DrawLine(pen, cx, mid - arm, cx, mid + arm);
            }

            TextRenderer.DrawText(
                g,
                text,
                panel.Font,
                new Rectangle(x + icon + gap, 0, textSize.Width + Scale(8), panel.Height),
                Color.FromArgb(0x1F, 0x1F, 0x1F),
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }

        private static GraphicsPath Round(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            if (bounds.Width < 2 || bounds.Height < 2)
            {
                path.AddRectangle(bounds);
                return path;
            }

            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void StrokeRound(Graphics g, Rectangle bounds, int radius, Color color, float width)
        {
            int inset = Math.Max(1, (int)Math.Ceiling(width));
            var inner = new Rectangle(
                bounds.X + inset,
                bounds.Y + inset,
                Math.Max(2, bounds.Width - inset * 2),
                Math.Max(2, bounds.Height - inset * 2));
            using (GraphicsPath path = Round(bounds, radius))
            using (GraphicsPath hole = Round(inner, Math.Max(1, radius - inset)))
            using (var brush = new SolidBrush(color))
            {
                path.AddPath(hole, false);
                path.FillMode = FillMode.Alternate;
                g.FillPath(brush, path);
            }
        }

        private static void SetCue(TextBox box, string text)
        {
            if (box.IsHandleCreated)
            {
                SendMessage(box.Handle, 0x1501, (IntPtr)1, text);
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, string lParam);

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        private void CacheLinkIcon(YiWriteBrowserBookmarkNode node)
        {
            if (node == null || node.IsFolder || string.IsNullOrEmpty(node.Id) || _rowIcons.ContainsKey(node.Id))
            {
                return;
            }

            int size = Math.Max(16, Scale(32));
            Bitmap bmp = YiWriteBrowserGlyph.BitmapFromBase64(node.FaviconPng, size)
                ?? YiWriteBrowserGlyph.LetterIcon(
                    YiWriteBrowserGlyph.Letter(node.Title, node.Url),
                    YiWriteBrowserGlyph.ColorFor(node.Url),
                    size);
            if (bmp != null)
            {
                _rowIcons[node.Id] = bmp;
            }
        }

        private void OnDrawNode(object sender, DrawTreeNodeEventArgs e)
        {
            if (e.Node == null)
            {
                return;
            }

            Graphics g = e.Graphics;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.FillRectangle(Brushes.White, e.Bounds);
            bool hot = e.Node == _hover || e.Node == _tree.SelectedNode;
            if (hot)
            {
                var bar = new Rectangle(e.Bounds.X + Scale(6), e.Bounds.Y + Scale(2), Math.Max(4, e.Bounds.Width - Scale(12)), Math.Max(4, e.Bounds.Height - Scale(4)));
                using (GraphicsPath path = Round(bar, Scale(8)))
                using (var brush = new SolidBrush(e.Node == _tree.SelectedNode ? Color.FromArgb(0xE8, 0xF0, 0xFE) : Color.FromArgb(0xF1, 0xF3, 0xF4)))
                {
                    g.FillPath(brush, path);
                }
            }

            string tag = e.Node.Tag as string;
            bool create = tag == NewFolderTag;
            YiWriteBrowserBookmarkNode node = !create && _library != null ? _library.FindNode(tag) : null;
            bool folder = node != null && node.IsFolder;
            int mid = e.Bounds.Y + e.Bounds.Height / 2;
            int x = e.Bounds.X + Scale(12) + e.Node.Level * Scale(18);
            if (create)
            {
                DrawPlus(g, x + Scale(6), mid);
                DrawRowText(g, e.Node.Text, RowTextX(e.Node), e.Bounds, false);
                return;
            }

            if (folder)
            {
                DrawChevron(g, x + Scale(6), mid, e.Node.IsExpanded);
            }

            x += Scale(18);
            int tile = Scale(22);
            var icon = new Rectangle(x, mid - tile / 2, tile, tile);
            if (folder)
            {
                using (GraphicsPath path = Round(icon, Scale(6)))
                using (var brush = new SolidBrush(Color.FromArgb(0xD3, 0xE3, 0xFC)))
                {
                    g.FillPath(brush, path);
                }

                Bitmap folderIcon = YiWriteBrowserGlyph.FolderIcon();
                if (folderIcon != null)
                {
                    int inner = Math.Max(8, (int)Math.Round(tile * 0.72));
                    YiWriteBrowserGlyph.DrawCrisp(
                        g,
                        new Rectangle(icon.X + (tile - inner) / 2, icon.Y + (tile - inner) / 2, inner, inner),
                        folderIcon);
                }
            }
            else
            {
                Bitmap iconBmp;
                int mark = Scale(16);
                var box = new Rectangle(icon.X + (tile - mark) / 2, icon.Y + (tile - mark) / 2, mark, mark);
                if (tag != null && _rowIcons.TryGetValue(tag, out iconBmp))
                {
                    YiWriteBrowserGlyph.DrawCrisp(g, box, iconBmp);
                }
            }

            if (tag != _editId)
            {
                DrawRowText(g, e.Node.Text, RowTextX(e.Node), e.Bounds, e.Node == _hover);
            }
            if (e.Node == _hover && !create)
            {
                DrawKebab(g, KebabRect(e.Node));
            }
        }

        private int RowTextX(TreeNode node)
        {
            int x = Scale(12) + node.Level * Scale(18);
            if ((node.Tag as string) == NewFolderTag)
            {
                return x + Scale(22);
            }

            return x + Scale(18) + Scale(22) + Scale(8);
        }

        private void DrawRowText(Graphics g, string text, int x, Rectangle row, bool reserveKebab)
        {
            int right = row.Right - Scale(10) - (reserveKebab ? Scale(28) : 0);
            var area = new Rectangle(x, row.Y, Math.Max(0, right - x), row.Height);
            TextRenderer.DrawText(
                g,
                text ?? "",
                _tree.Font,
                area,
                Color.FromArgb(0x1F, 0x1F, 0x1F),
                TextFormatFlags.VerticalCenter | TextFormatFlags.Left | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
        }

        private void DrawChevron(Graphics g, int cx, int cy, bool expanded)
        {
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), Math.Max(1.2f, 1.4f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                pen.LineJoin = LineJoin.Round;
                if (expanded)
                {
                    g.DrawLines(pen, new[]
                    {
                        new PointF(cx - Scale(4), cy - Scale(2)),
                        new PointF(cx, cy + Scale(2)),
                        new PointF(cx + Scale(4), cy - Scale(2))
                    });
                }
                else
                {
                    g.DrawLines(pen, new[]
                    {
                        new PointF(cx - Scale(2), cy - Scale(4)),
                        new PointF(cx + Scale(2), cy),
                        new PointF(cx - Scale(2), cy + Scale(4))
                    });
                }
            }
        }

        private void DrawPlus(Graphics g, int cx, int cy)
        {
            int arm = Scale(5);
            using (var pen = new Pen(Color.FromArgb(0x5F, 0x63, 0x68), Math.Max(1.2f, 1.4f * _dpi)))
            {
                pen.StartCap = LineCap.Round;
                pen.EndCap = LineCap.Round;
                g.DrawLine(pen, cx - arm, cy, cx + arm, cy);
                g.DrawLine(pen, cx, cy - arm, cx, cy + arm);
            }
        }

        private void DrawKebab(Graphics g, Rectangle box)
        {
            int cx = box.X + box.Width / 2;
            int cy = box.Y + box.Height / 2;
            int gap = Math.Max(3, Scale(4));
            using (var brush = new SolidBrush(Color.FromArgb(0x5F, 0x63, 0x68)))
            {
                for (int i = -1; i <= 1; i++)
                {
                    g.FillEllipse(brush, cx - Scale(1), cy + i * gap - Scale(1), Scale(3), Scale(3));
                }
            }
        }

        private Rectangle KebabRect(TreeNode node)
        {
            Rectangle row = node.Bounds;
            int size = Scale(28);
            return new Rectangle(_tree.ClientSize.Width - size - Scale(6), row.Y + (row.Height - size) / 2, size, size);
        }

        private void OnTreeMouseMove(object sender, MouseEventArgs e)
        {
            TreeNode node = _tree.HitTest(e.Location).Node;
            if (node == _hover)
            {
                return;
            }

            TreeNode previous = _hover;
            _hover = node;
            InvalidateRow(previous);
            InvalidateRow(node);
        }

        private void InvalidateRow(TreeNode node)
        {
            if (node == null)
            {
                return;
            }

            Rectangle row = node.Bounds;
            row.X = 0;
            row.Width = _tree.ClientSize.Width;
            _tree.Invalidate(row);
        }

        private void BlockMouseToggle(object sender, TreeViewCancelEventArgs e)
        {
            if (!_toggle && e.Action == TreeViewAction.ByMouse)
            {
                e.Cancel = true;
            }
        }

        private void OnNodeMouseClick(object sender, TreeNodeMouseClickEventArgs e)
        {
            if (e.Button != MouseButtons.Left || e.Node == null)
            {
                return;
            }

            string tag = e.Node.Tag as string;
            if (tag == NewFolderTag)
            {
                string id = _controller.CreateFolderInline(null);
                if (!string.IsNullOrEmpty(id))
                {
                    _tree.BeginInvoke(new Action(() => BeginFolderEdit(id)));
                }

                return;
            }

            if (e.Node == _hover && KebabRect(e.Node).Contains(e.Location))
            {
                _controller.ShowContext(_tree, _tree.PointToScreen(e.Location), tag, null);
                return;
            }

            YiWriteBrowserLibrary library = _controller.Library;
            YiWriteBrowserBookmarkNode node = library != null ? library.FindNode(tag) : null;
            if (node == null)
            {
                return;
            }

            if (node.IsFolder)
            {
                _toggle = true;
                if (e.Node.IsExpanded)
                {
                    e.Node.Collapse();
                }
                else
                {
                    e.Node.Expand();
                }

                _toggle = false;
                return;
            }

            _controller.Open(node.Url);
        }

        private void OnTreeMouseUp(object sender, MouseEventArgs e)
        {
            if (e.Button != MouseButtons.Right)
            {
                return;
            }

            TreeNode at = _tree.GetNodeAt(e.Location);
            string id = at != null ? at.Tag as string : null;
            _controller.ShowContext(_tree, _tree.PointToScreen(e.Location), id, null);
        }

        private void OnItemDrag(object sender, ItemDragEventArgs e)
        {
            TreeNode node = e.Item as TreeNode;
            if (node == null || (node.Tag as string) == NewFolderTag)
            {
                return;
            }

            bool copy = (ModifierKeys & Keys.Control) == Keys.Control;
            var data = new DataObject();
            data.SetData(YiWriteBrowserDrag.Format, node.Tag as string);
            data.SetData(YiWriteBrowserDrag.CopyFormat, copy ? "1" : "0");
            _tree.DoDragDrop(data, copy ? DragDropEffects.Copy : DragDropEffects.Move);
        }

        private void OnDragEnter(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(YiWriteBrowserDrag.Format) ? DragDropEffects.Move : DragDropEffects.None;
        }

        private void OnDragOver(object sender, DragEventArgs e)
        {
            e.Effect = e.Data.GetDataPresent(YiWriteBrowserDrag.Format)
                ? (((e.KeyState & 8) == 8) ? DragDropEffects.Copy : DragDropEffects.Move)
                : DragDropEffects.None;
        }

        private void OnDragDrop(object sender, DragEventArgs e)
        {
            string id = e.Data.GetData(YiWriteBrowserDrag.Format) as string;
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            bool copy = string.Equals(e.Data.GetData(YiWriteBrowserDrag.CopyFormat) as string, "1", StringComparison.Ordinal);
            Point point = _tree.PointToClient(new Point(e.X, e.Y));
            TreeNode at = _tree.GetNodeAt(point);
            YiWriteBrowserLibrary library = _controller.Library;
            string parent = null;
            int index = int.MaxValue;
            if (at != null && (at.Tag as string) == NewFolderTag)
            {
                parent = null;
                index = 0;
            }
            else if (at != null && library != null)
            {
                YiWriteBrowserBookmarkNode node = library.FindNode(at.Tag as string);
                if (node != null && node.IsFolder)
                {
                    parent = node.Id;
                }
                else if (node != null)
                {
                    parent = node.ParentId;
                    index = node.Index;
                }
            }

            _controller.Move(id, parent, index, copy);
        }

        private static void CollectExpanded(TreeNodeCollection nodes, HashSet<string> ids)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.IsExpanded && node.Tag is string id)
                {
                    ids.Add(id);
                }

                CollectExpanded(node.Nodes, ids);
            }
        }

        private static void RestoreExpanded(TreeNodeCollection nodes, HashSet<string> ids)
        {
            foreach (TreeNode node in nodes)
            {
                if (node.Tag is string id && ids.Contains(id))
                {
                    node.Expand();
                }

                RestoreExpanded(node.Nodes, ids);
            }
        }

        private void ClearRowIcons()
        {
            foreach (Bitmap image in _rowIcons.Values)
            {
                if (image != null)
                {
                    image.Dispose();
                }
            }

            _rowIcons.Clear();
        }

        private void BeginFolderEdit(string id)
        {
            TreeNode node = FindTreeNode(_tree.Nodes, id);
            YiWriteBrowserBookmarkNode bookmark = _library != null ? _library.FindNode(id) : null;
            if (node == null || bookmark == null || !bookmark.IsFolder)
            {
                return;
            }

            EnsureEditor();
            _editId = id;
            _editCancel = false;
            TreeNode parent = node.Parent;
            while (parent != null)
            {
                parent.Expand();
                parent = parent.Parent;
            }

            _tree.SelectedNode = node;
            node.EnsureVisible();
            _editBox.Font = _tree.Font;
            _editBox.Text = bookmark.Title ?? "新建文件夹";
            _editHost.Visible = true;
            PlaceFolderEdit();
            _editBox.Focus();
            _editBox.SelectAll();
            _tree.Invalidate();
        }

        private void PlaceFolderEdit()
        {
            if (_editHost == null || !_editHost.Visible || string.IsNullOrEmpty(_editId))
            {
                return;
            }

            TreeNode node = FindTreeNode(_tree.Nodes, _editId);
            if (node == null || !node.IsVisible)
            {
                CommitFolderEdit();
                return;
            }

            int x = RowTextX(node);
            int textH = Math.Max(Scale(16), _editBox.PreferredHeight);
            int hostH = textH + Scale(6);
            int y = node.Bounds.Y + (node.Bounds.Height - hostH) / 2;
            Size measured = TextRenderer.MeasureText(_editBox.Text + " ", _tree.Font, Size.Empty, TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            int width = Math.Max(Scale(72), measured.Width + Scale(16));
            int max = Math.Max(Scale(72), _tree.ClientSize.Width - x - Scale(12));
            width = Math.Min(width, max);
            _editHost.SetBounds(x - Scale(4), y, width, hostH);
            _editBox.SetBounds(Scale(6), Math.Max(0, (hostH - textH) / 2), Math.Max(8, width - Scale(12)), textH);
            _editHost.BringToFront();
        }

        private void EnsureEditor()
        {
            if (_editBox != null)
            {
                return;
            }

            _editHost = new Panel
            {
                Visible = false,
                BackColor = Color.White
            };
            _editHost.Paint += (s, e) =>
            {
                Graphics g = e.Graphics;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                g.Clear(Color.White);
                var bounds = new Rectangle(1, 1, Math.Max(4, _editHost.Width - 3), Math.Max(4, _editHost.Height - 3));
                StrokeRound(g, bounds, Scale(5), Color.FromArgb(0x1A, 0x73, 0xE8), 1.25f);
            };
            _editBox = new TextBox
            {
                BorderStyle = BorderStyle.None,
                BackColor = Color.White,
                ForeColor = Color.FromArgb(0x1F, 0x1F, 0x1F)
            };
            _editBox.TextChanged += (s, e) => PlaceFolderEdit();
            _editBox.KeyDown += (s, e) =>
            {
                if (e.KeyCode == Keys.Enter)
                {
                    e.SuppressKeyPress = true;
                    CommitFolderEdit();
                }
                else if (e.KeyCode == Keys.Escape)
                {
                    e.SuppressKeyPress = true;
                    _editCancel = true;
                    HideFolderEdit();
                    _tree.Focus();
                }
            };
            _editBox.LostFocus += (s, e) =>
            {
                if (_editCancel)
                {
                    _editCancel = false;
                    return;
                }

                CommitFolderEdit();
            };
            _editHost.Controls.Add(_editBox);
            _tree.Controls.Add(_editHost);
        }

        private void CommitFolderEdit()
        {
            if (_committing || _editHost == null || !_editHost.Visible || string.IsNullOrEmpty(_editId))
            {
                return;
            }

            _committing = true;
            try
            {
                string id = _editId;
                string text = (_editBox.Text ?? "").Trim();
                HideFolderEdit();
                if (text.Length == 0)
                {
                    return;
                }

                YiWriteBrowserBookmarkNode node = _library != null ? _library.FindNode(id) : null;
                if (node != null && !string.Equals(node.Title, text, StringComparison.Ordinal))
                {
                    _controller.RenameNow(id, text);
                }
            }
            finally
            {
                _committing = false;
            }
        }

        private void HideFolderEdit()
        {
            _editId = null;
            if (_editHost != null)
            {
                _editHost.Visible = false;
            }

            if (_tree != null)
            {
                _tree.Invalidate();
            }
        }

        private static TreeNode FindTreeNode(TreeNodeCollection nodes, string id)
        {
            foreach (TreeNode node in nodes)
            {
                if (string.Equals(node.Tag as string, id, StringComparison.Ordinal))
                {
                    return node;
                }

                TreeNode child = FindTreeNode(node.Nodes, id);
                if (child != null)
                {
                    return child;
                }
            }

            return null;
        }

        private sealed class ScrollHook : NativeWindow
        {
            public event EventHandler Scrolled;

            protected override void WndProc(ref Message m)
            {
                base.WndProc(ref m);
                if (m.Msg == 0x114 || m.Msg == 0x115 || m.Msg == 0x20A)
                {
                    EventHandler handler = Scrolled;
                    if (handler != null)
                    {
                        handler(this, EventArgs.Empty);
                    }
                }
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                ClearRowIcons();
                if (_scroll != null)
                {
                    _scroll.ReleaseHandle();
                    _scroll = null;
                }
            }

            base.Dispose(disposing);
        }
    }

    internal sealed class YiWriteBookmarkMenu : Form, IMessageFilter
    {
        private readonly YiWriteBrowserBookmarkController _controller;
        private readonly string _parentId;
        private readonly bool _root;
        private readonly float _dpi;
        private readonly Font _font;
        private readonly List<Row> _rows = new List<Row>();
        private readonly Timer _hoverTimer;
        private int _hot = -1;
        private int _press = -1;
        private Point _pressAt;
        private bool _dragged;
        private bool _filter;
        private YiWriteBookmarkMenu _child;

        private YiWriteBookmarkMenu(YiWriteBrowserBookmarkController controller, string parentId, bool root, float dpi)
        {
            _controller = controller;
            _parentId = parentId;
            _root = root;
            _dpi = dpi <= 0 ? 1f : dpi;
            _font = YiWriteBrowserGlyph.UiFont(9f);
            FormBorderStyle = FormBorderStyle.None;
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            BackColor = Color.White;
            DoubleBuffered = true;
            AllowDrop = true;
            SetStyle(ControlStyles.UserPaint | ControlStyles.AllPaintingInWmPaint, true);
            _hoverTimer = new Timer { Interval = 200 };
            _hoverTimer.Tick += (s, e) => OpenHotFolder();
            Reload();
        }

        public static YiWriteBookmarkMenu ShowRoot(YiWriteBrowserBookmarkController controller, Form owner, Rectangle anchor, float dpi)
        {
            var menu = new YiWriteBookmarkMenu(controller, null, true, dpi);
            menu.Place(owner, anchor, true);
            return menu;
        }

        public void CloseFromRoot()
        {
            if (IsDisposed)
            {
                return;
            }

            DetachFilter();
            if (_child != null)
            {
                _child.CloseFromRoot();
                _child = null;
            }

            Close();
        }

        public void Reload()
        {
            _rows.Clear();
            YiWriteBrowserLibrary library = _controller.Library;
            if (_root)
            {
                _rows.Add(new Row { Kind = RowKind.Sidebar, Text = "打开侧边栏即可查看所有书签" });
            }

            if (library != null)
            {
                foreach (YiWriteBrowserBookmarkNode child in library.Children(_parentId))
                {
                    _rows.Add(new Row
                    {
                        Kind = child.IsFolder ? RowKind.Folder : RowKind.Link,
                        Node = child,
                        Text = string.IsNullOrEmpty(child.Title) ? child.Url : child.Title
                    });
                }
            }

            if (_rows.Count == (_root ? 1 : 0))
            {
                _rows.Add(new Row { Kind = RowKind.Empty, Text = "（空）" });
            }

            int row = RowHeight;
            ClientSize = new Size(Scale(280), Math.Min(Scale(480), _rows.Count * row + Scale(12)));
            Invalidate();
        }

        protected override CreateParams CreateParams
        {
            get
            {
                CreateParams cp = base.CreateParams;
                cp.ExStyle |= 0x00080000;
                return cp;
            }
        }

        public void Place(Form owner, Rectangle anchor, bool below)
        {
            Rectangle screen = Screen.FromRectangle(anchor).WorkingArea;
            int x = below ? anchor.Left : anchor.Right;
            int y = below ? anchor.Bottom + Scale(4) : anchor.Top;
            if (x + Width > screen.Right)
            {
                x = below ? screen.Right - Width : anchor.Left - Width;
            }

            if (y + Height > screen.Bottom)
            {
                y = Math.Max(screen.Top, screen.Bottom - Height);
            }

            Location = new Point(x, y);
            if (owner != null)
            {
                Show(owner);
                Present();
                AttachFilter();
            }
        }

        public bool PreFilterMessage(ref Message m)
        {
            const int WmLButtonDown = 0x0201;
            const int WmRButtonDown = 0x0204;
            const int WmMButtonDown = 0x0207;
            const int WmNcLButtonDown = 0x00A1;
            if (!_root
                || !Visible
                || (m.Msg != WmLButtonDown && m.Msg != WmRButtonDown && m.Msg != WmMButtonDown && m.Msg != WmNcLButtonDown))
            {
                return false;
            }

            if (HitMenu(Cursor.Position))
            {
                return false;
            }

            BeginInvoke(new Action(() =>
            {
                if (!IsDisposed)
                {
                    CloseFromRoot();
                }
            }));
            return false;
        }

        private void AttachFilter()
        {
            if (!_root || _filter)
            {
                return;
            }

            Application.AddMessageFilter(this);
            _filter = true;
        }

        private void DetachFilter()
        {
            if (!_filter)
            {
                return;
            }

            Application.RemoveMessageFilter(this);
            _filter = false;
        }

        protected override bool ShowWithoutActivation
        {
            get { return !_root; }
        }

        protected override void OnDeactivate(EventArgs e)
        {
            base.OnDeactivate(e);
            if (!_root || IsDisposed)
            {
                return;
            }

            BeginInvoke(new Action(CloseIfStillInactive));
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            int index = IndexAt(e.Y);
            if (e.Button == MouseButtons.Left && _press >= 0 && !_dragged)
            {
                int dx = e.X - _pressAt.X;
                int dy = e.Y - _pressAt.Y;
                if (dx * dx + dy * dy > 16 && _rows[_press].Node != null)
                {
                    _dragged = true;
                    string id = _rows[_press].Node.Id;
                    bool copy = (ModifierKeys & Keys.Control) == Keys.Control;
                    var data = new DataObject();
                    data.SetData(YiWriteBrowserDrag.Format, id);
                    data.SetData(YiWriteBrowserDrag.CopyFormat, copy ? "1" : "0");
                    DoDragDrop(data, copy ? DragDropEffects.Copy : DragDropEffects.Move);
                    return;
                }
            }

            if (index == _hot)
            {
                return;
            }

            _hot = index;
            _hoverTimer.Stop();
            if (index >= 0 && _rows[index].Kind == RowKind.Folder)
            {
                _hoverTimer.Start();
            }
            else if (_child != null)
            {
                _child.CloseFromRoot();
                _child = null;
            }

            Invalidate();
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            _press = IndexAt(e.Y);
            _pressAt = e.Location;
            _dragged = false;
            if (e.Button == MouseButtons.Right && _press >= 0)
            {
                Row row = _rows[_press];
                string id = row.Node != null ? row.Node.Id : null;
                _controller.ShowContext(this, PointToScreen(e.Location), id, _parentId);
            }
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            if (_dragged || e.Button != MouseButtons.Left || _press < 0 || _press >= _rows.Count)
            {
                _press = -1;
                return;
            }

            Row row = _rows[_press];
            _press = -1;
            if (row.Kind == RowKind.Sidebar)
            {
                _controller.ShowSidebar();
            }
            else if (row.Kind == RowKind.Link && row.Node != null)
            {
                _controller.Open(row.Node.Url);
            }
            else if (row.Kind == RowKind.Folder)
            {
                OpenHotFolder();
            }
        }

        protected override void OnDragEnter(DragEventArgs e)
        {
            base.OnDragEnter(e);
            e.Effect = e.Data.GetDataPresent(YiWriteBrowserDrag.Format) ? DragDropEffects.Move : DragDropEffects.None;
        }

        protected override void OnDragOver(DragEventArgs e)
        {
            base.OnDragOver(e);
            e.Effect = e.Data.GetDataPresent(YiWriteBrowserDrag.Format)
                ? (((e.KeyState & 8) == 8) ? DragDropEffects.Copy : DragDropEffects.Move)
                : DragDropEffects.None;
        }

        protected override void OnDragDrop(DragEventArgs e)
        {
            base.OnDragDrop(e);
            string id = e.Data.GetData(YiWriteBrowserDrag.Format) as string;
            if (string.IsNullOrEmpty(id))
            {
                return;
            }

            bool copy = string.Equals(e.Data.GetData(YiWriteBrowserDrag.CopyFormat) as string, "1", StringComparison.Ordinal);
            Point point = PointToClient(new Point(e.X, e.Y));
            int index = IndexAt(point.Y);
            string parent = _parentId;
            int at = int.MaxValue;
            if (index >= 0 && _rows[index].Node != null)
            {
                if (_rows[index].Kind == RowKind.Folder)
                {
                    parent = _rows[index].Node.Id;
                }
                else
                {
                    parent = _rows[index].Node.ParentId;
                    at = _rows[index].Node.Index;
                }
            }

            _controller.Move(id, parent, at, copy);
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            Present();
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
            if (_presenting || !IsHandleCreated || Width < 2 || Height < 2)
            {
                return;
            }

            _presenting = true;
            try
            {
                using (var bmp = new Bitmap(Width, Height, PixelFormat.Format32bppArgb))
                {
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        DrawMenu(g);
                    }

                    PushLayer(bmp);
                }
            }
            finally
            {
                _presenting = false;
            }
        }

        private void DrawMenu(Graphics g)
        {
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.PixelOffsetMode = PixelOffsetMode.HighQuality;
            g.Clear(Color.Transparent);
            int radius = Scale(8);
            var card = new Rectangle(1, 1, Math.Max(4, Width - 3), Math.Max(4, Height - 3));
            using (GraphicsPath path = Rounded(card, radius))
            {
                using (var fill = new SolidBrush(Color.White))
                {
                    g.FillPath(fill, path);
                }

                g.SetClip(path);
                DrawRows(g);
                g.ResetClip();
            }

            StrokeRound(g, card, radius, YiWriteBrowserChromeTheme.OmniboxBorder, 1f);
        }

        private void DrawRows(Graphics g)
        {
            for (int i = 0; i < _rows.Count; i++)
            {
                Rectangle bounds = new Rectangle(Scale(6), Scale(6) + i * RowHeight, Width - Scale(12), RowHeight);
                if (i == _hot && _rows[i].Kind != RowKind.Empty)
                {
                    using (var brush = new SolidBrush(Color.FromArgb(0xF1, 0xF3, 0xF4)))
                    {
                        g.FillRectangle(brush, bounds);
                    }
                }

                Row row = _rows[i];
                int icon = Scale(16);
                var iconBox = new Rectangle(bounds.X + Scale(8), bounds.Y + (bounds.Height - icon) / 2, icon, icon);
                if (row.Kind == RowKind.Link && row.Node != null)
                {
                    YiWriteBrowserGlyph.DrawImageOrLetter(g, iconBox, row.Node.FaviconPng, row.Node.Title, row.Node.Url);
                }
                else if (row.Kind == RowKind.Folder || row.Kind == RowKind.Sidebar)
                {
                    Bitmap folder = row.Kind == RowKind.Sidebar
                        ? YiWriteBrowserGlyph.SidebarIcon()
                        : YiWriteBrowserGlyph.FolderIcon();
                    if (folder != null)
                    {
                        YiWriteBrowserGlyph.DrawCrisp(g, iconBox, folder);
                    }
                    else
                    {
                        YiWriteBrowserGlyph.DrawLetter(g, iconBox, "夹", Color.FromArgb(0xF9, 0xAB, 0x00));
                    }
                }

                int textRight = bounds.Right - Scale(8);
                if (row.Kind == RowKind.Folder)
                {
                    textRight -= Scale(16);
                    using (var pen = new Pen(YiWriteBrowserChromeTheme.TextMuted, 1.4f))
                    {
                        int cx = bounds.Right - Scale(14);
                        int cy = bounds.Y + bounds.Height / 2;
                        g.DrawLine(pen, cx - Scale(3), cy - Scale(4), cx + Scale(2), cy);
                        g.DrawLine(pen, cx + Scale(2), cy, cx - Scale(3), cy + Scale(4));
                    }
                }

                var text = new RectangleF(iconBox.Right + Scale(8), bounds.Y, Math.Max(8, textRight - iconBox.Right - Scale(8)), bounds.Height);
                Color color = row.Kind == RowKind.Empty ? YiWriteBrowserChromeTheme.TextMuted : Color.FromArgb(0x3C, 0x40, 0x43);
                using (var brush = new SolidBrush(color))
                using (var format = new StringFormat())
                {
                    format.Trimming = StringTrimming.EllipsisCharacter;
                    format.FormatFlags = StringFormatFlags.NoWrap;
                    format.LineAlignment = StringAlignment.Center;
                    format.Alignment = StringAlignment.Near;
                    g.DrawString(row.Text ?? "", _font, brush, text, format);
                }
            }
        }

        private bool _presenting;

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

            BitmapData data = bitmap.LockBits(new Rectangle(0, 0, width, height), ImageLockMode.ReadOnly, PixelFormat.Format32bppArgb);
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

        private static GraphicsPath Rounded(Rectangle bounds, int radius)
        {
            var path = new GraphicsPath();
            int r = Math.Max(1, Math.Min(radius, Math.Min(bounds.Width, bounds.Height) / 2));
            int d = r * 2;
            path.AddArc(bounds.X, bounds.Y, d, d, 180, 90);
            path.AddArc(bounds.Right - d, bounds.Y, d, d, 270, 90);
            path.AddArc(bounds.Right - d, bounds.Bottom - d, d, d, 0, 90);
            path.AddArc(bounds.X, bounds.Bottom - d, d, d, 90, 90);
            path.CloseFigure();
            return path;
        }

        private static void StrokeRound(Graphics g, Rectangle bounds, int radius, Color color, float width)
        {
            int inset = Math.Max(1, (int)Math.Ceiling(width));
            var inner = new Rectangle(
                bounds.X + inset,
                bounds.Y + inset,
                Math.Max(2, bounds.Width - inset * 2),
                Math.Max(2, bounds.Height - inset * 2));
            using (GraphicsPath path = Rounded(bounds, radius))
            using (GraphicsPath hole = Rounded(inner, Math.Max(1, radius - inset)))
            using (var brush = new SolidBrush(color))
            {
                path.AddPath(hole, false);
                path.FillMode = FillMode.Alternate;
                g.FillPath(brush, path);
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
            {
                DetachFilter();
                _hoverTimer.Dispose();
                _font.Dispose();
            }

            base.Dispose(disposing);
        }

        private void OpenHotFolder()
        {
            _hoverTimer.Stop();
            if (_hot < 0 || _hot >= _rows.Count || _rows[_hot].Kind != RowKind.Folder)
            {
                return;
            }

            if (_child != null)
            {
                _child.CloseFromRoot();
            }

            Rectangle row = RectangleToScreen(new Rectangle(0, Scale(4) + _hot * RowHeight, Width, RowHeight));
            _child = new YiWriteBookmarkMenu(_controller, _rows[_hot].Node.Id, false, _dpi);
            _child.Place(this, row, false);
        }

        private void CloseIfStillInactive()
        {
            if (IsDisposed || HitMenu(Cursor.Position))
            {
                return;
            }

            CloseFromRoot();
        }

        private bool HitMenu(Point screen)
        {
            if (!IsDisposed && Visible && Bounds.Contains(screen))
            {
                return true;
            }

            return _child != null && !_child.IsDisposed && _child.HitMenu(screen);
        }

        private int IndexAt(int y)
        {
            int index = (y - Scale(4)) / RowHeight;
            if (index < 0 || index >= _rows.Count)
            {
                return -1;
            }

            return index;
        }

        private int RowHeight
        {
            get { return Scale(32); }
        }

        private int Scale(int value)
        {
            return (int)Math.Round(value * _dpi);
        }

        private enum RowKind
        {
            Sidebar,
            Folder,
            Link,
            Empty
        }

        private sealed class Row
        {
            public RowKind Kind;
            public string Text;
            public YiWriteBrowserBookmarkNode Node;
        }
    }
}
