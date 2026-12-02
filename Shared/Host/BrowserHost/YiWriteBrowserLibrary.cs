using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Text;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using Newtonsoft.Json;

namespace WordAddIn1.BrowserHost
{
    internal sealed class YiWriteBrowserHistoryEntry
    {
        [JsonProperty("url")]
        public string Url { get; set; }

        [JsonProperty("title")]
        public string Title { get; set; }

        [JsonProperty("visitedAtUtc")]
        public DateTime VisitedAtUtc { get; set; }

        [JsonProperty("faviconPng")]
        public string FaviconPng { get; set; }
    }

    internal sealed class YiWriteBrowserBookmarkNode
    {
        [JsonProperty("id")]
        public string Id { get; set; }

        [JsonProperty("parentId")]
        public string ParentId { get; set; }

        [JsonProperty("isFolder")]
        public bool IsFolder { get; set; }

        [JsonProperty("title")]
        public string Title { get; set; }

        [JsonProperty("url")]
        public string Url { get; set; }

        [JsonProperty("index")]
        public int Index { get; set; }

        [JsonProperty("faviconPng")]
        public string FaviconPng { get; set; }
    }

    internal sealed class YiWriteBrowserLibrary
    {
        public const int HistoryCap = 300;
        public const int SuggestLimit = 12;
        private const int FaviconStoreMaxBytes = 64 * 1024;
        private const int TitleMax = 300;
        private const int UrlMax = 2000;

        private static readonly JsonSerializerSettings JsonSettings = new JsonSerializerSettings
        {
            DateTimeZoneHandling = DateTimeZoneHandling.Utc,
            NullValueHandling = NullValueHandling.Include
        };

        private readonly List<YiWriteBrowserHistoryEntry> _history = new List<YiWriteBrowserHistoryEntry>();
        private readonly List<YiWriteBrowserBookmarkNode> _bookmarks = new List<YiWriteBrowserBookmarkNode>();
        private readonly string _path;
        private string _lastFolderId;
        private bool _clipCut;
        private List<string> _clipRootIds = new List<string>();
        private List<YiWriteBrowserBookmarkNode> _clipSnapshot;

        public YiWriteBrowserLibrary(string folder)
        {
            if (string.IsNullOrWhiteSpace(folder))
            {
                throw new ArgumentException("目录不能为空。", nameof(folder));
            }

            Folder = folder;
            Directory.CreateDirectory(folder);
            _path = Path.Combine(folder, "yiwrite-library.json");
            Load();
        }

        public event EventHandler Changed;

        public string Folder { get; }

        public string LastFolderId
        {
            get { return _lastFolderId; }
        }

        public bool CanPaste
        {
            get
            {
                if (_clipCut)
                {
                    return _clipRootIds != null && _clipRootIds.Count > 0;
                }

                return _clipSnapshot != null && _clipSnapshot.Count > 0;
            }
        }

        public void CommitVisit(string url, string title, byte[] png)
        {
            if (!IsHttp(url))
            {
                return;
            }

            string cleanUrl = CleanUrl(url);
            if (cleanUrl == null)
            {
                return;
            }

            YiWriteBrowserHistoryEntry existing = FindHistory(cleanUrl);
            string b64 = ToStoredPng(png);
            if (existing == null)
            {
                _history.Add(new YiWriteBrowserHistoryEntry
                {
                    Url = cleanUrl,
                    Title = CleanTitle(title),
                    VisitedAtUtc = DateTime.UtcNow,
                    FaviconPng = b64
                });
                TrimHistory();
            }
            else
            {
                existing.VisitedAtUtc = DateTime.UtcNow;
                string cleaned = CleanTitle(title);
                if (!string.IsNullOrEmpty(cleaned))
                {
                    existing.Title = cleaned;
                }

                if (b64 != null && YiWriteBrowserIcons.Edge(png) >= YiWriteBrowserIcons.Edge(existing.FaviconPng))
                {
                    existing.FaviconPng = b64;
                }
            }

            FillBookmarkIcons(cleanUrl, b64);
            Save();
            Raise();
        }

        public void UpdateMeta(string url, string title, byte[] png)
        {
            if (!IsHttp(url))
            {
                return;
            }

            YiWriteBrowserHistoryEntry existing = FindHistory(url);
            if (existing == null)
            {
                return;
            }

            bool changed = false;
            string cleaned = CleanTitle(title);
            if (!string.IsNullOrEmpty(cleaned) && !string.Equals(cleaned, existing.Title, StringComparison.Ordinal))
            {
                existing.Title = cleaned;
                changed = true;
            }

            string b64 = ToStoredPng(png);
            if (b64 != null
                && YiWriteBrowserIcons.Edge(png) >= YiWriteBrowserIcons.Edge(existing.FaviconPng)
                && !string.Equals(b64, existing.FaviconPng, StringComparison.Ordinal))
            {
                existing.FaviconPng = b64;
                changed = true;
            }

            if (FillBookmarkIcons(existing.Url, b64))
            {
                changed = true;
            }

            if (!changed)
            {
                return;
            }

            Save();
            Raise();
        }

        public IList<YiWriteBrowserHistoryEntry> Recent(int limit)
        {
            return Match(null, limit);
        }

        public IList<YiWriteBrowserHistoryEntry> Match(string query, int limit)
        {
            if (limit <= 0)
            {
                return new List<YiWriteBrowserHistoryEntry>();
            }

            string q = (query ?? "").Trim();
            IEnumerable<YiWriteBrowserHistoryEntry> src = _history;
            if (q.Length > 0)
            {
                src = _history.Where(entry =>
                    IndexOf(entry.Title, q) || IndexOf(entry.Url, q));
            }

            return src
                .OrderByDescending(entry => entry.VisitedAtUtc)
                .Take(limit)
                .ToList();
        }

        public void DeleteVisit(string url)
        {
            YiWriteBrowserHistoryEntry existing = FindHistory(url);
            if (existing == null)
            {
                return;
            }

            _history.Remove(existing);
            Save();
            Raise();
        }

        public IList<YiWriteBrowserHistoryEntry> RecentBySite(int limit)
        {
            var result = new List<YiWriteBrowserHistoryEntry>();
            if (limit <= 0)
            {
                return result;
            }

            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (YiWriteBrowserHistoryEntry entry in _history.OrderByDescending(item => item.VisitedAtUtc))
            {
                string key = SiteKey(entry.Url);
                if (!seen.Add(key))
                {
                    continue;
                }

                result.Add(entry);
                if (result.Count >= limit)
                {
                    break;
                }
            }

            return result;
        }

        public bool IsBookmarked(string url)
        {
            return FindFirstBookmark(url) != null;
        }

        public YiWriteBrowserBookmarkNode FindFirstBookmark(string url)
        {
            if (!IsHttp(url))
            {
                return null;
            }

            return WalkFirst(null, url);
        }

        public IList<YiWriteBrowserBookmarkNode> Children(string parentId)
        {
            return _bookmarks
                .Where(node => SameParent(node.ParentId, parentId))
                .OrderBy(node => node.Index)
                .ThenBy(node => node.Id, StringComparer.Ordinal)
                .ToList();
        }

        public YiWriteBrowserBookmarkNode FindNode(string id)
        {
            if (string.IsNullOrEmpty(id))
            {
                return null;
            }

            for (int i = 0; i < _bookmarks.Count; i++)
            {
                if (string.Equals(_bookmarks[i].Id, id, StringComparison.Ordinal))
                {
                    return _bookmarks[i];
                }
            }

            return null;
        }

        public string FolderLabel(string id)
        {
            var parts = new List<string>();
            YiWriteBrowserBookmarkNode node = FindNode(id);
            int guard = 0;
            while (node != null && guard < 32)
            {
                parts.Add(string.IsNullOrEmpty(node.Title) ? "文件夹" : node.Title);
                node = FindNode(node.ParentId);
                guard++;
            }

            parts.Reverse();
            return string.Join(" / ", parts.ToArray());
        }

        public IList<YiWriteBrowserBookmarkNode> AllFolders()
        {
            var list = new List<YiWriteBrowserBookmarkNode>();
            CollectFolders(null, list);
            return list;
        }

        public IList<YiWriteBrowserBookmarkNode> RecentFolders(int limit)
        {
            var list = new List<YiWriteBrowserBookmarkNode>();
            if (limit <= 0)
            {
                return list;
            }

            for (int i = _bookmarks.Count - 1; i >= 0 && list.Count < limit; i--)
            {
                YiWriteBrowserBookmarkNode node = _bookmarks[i];
                if (node != null && node.IsFolder)
                {
                    list.Add(node);
                }
            }

            return list;
        }

        public string AddBookmark(string parentId, string title, string url, byte[] png)
        {
            if (!IsFolderOrRoot(parentId) || !IsHttp(url))
            {
                return null;
            }

            var node = new YiWriteBrowserBookmarkNode
            {
                Id = NewId(),
                ParentId = EmptyToNull(parentId),
                IsFolder = false,
                Title = CleanTitle(title),
                Url = CleanUrl(url),
                Index = NextIndex(parentId),
                FaviconPng = ToStoredPng(png)
            };
            if (string.IsNullOrEmpty(node.Title))
            {
                node.Title = node.Url;
            }

            _bookmarks.Add(node);
            _lastFolderId = node.ParentId;
            Save();
            Raise();
            return node.Id;
        }

        public string AddFolder(string parentId, string title)
        {
            if (!IsFolderOrRoot(parentId))
            {
                return null;
            }

            string name = CleanTitle(title);
            if (string.IsNullOrEmpty(name))
            {
                name = "新建文件夹";
            }

            var node = new YiWriteBrowserBookmarkNode
            {
                Id = NewId(),
                ParentId = EmptyToNull(parentId),
                IsFolder = true,
                Title = name,
                Index = NextIndex(parentId)
            };
            _bookmarks.Add(node);
            Save();
            Raise();
            return node.Id;
        }

        public void Rename(string id, string title)
        {
            YiWriteBrowserBookmarkNode node = FindNode(id);
            if (node == null)
            {
                return;
            }

            string name = CleanTitle(title);
            if (string.IsNullOrEmpty(name))
            {
                return;
            }

            node.Title = name;
            Save();
            Raise();
        }

        public void UpdateBookmark(string id, string title, string parentId)
        {
            YiWriteBrowserBookmarkNode node = FindNode(id);
            if (node == null || node.IsFolder)
            {
                return;
            }

            string name = CleanTitle(title);
            if (!string.IsNullOrEmpty(name))
            {
                node.Title = name;
            }

            string parent = EmptyToNull(parentId);
            if (!IsFolderOrRoot(parent))
            {
                parent = null;
            }

            _lastFolderId = parent;
            if (!SameParent(node.ParentId, parent))
            {
                Move(id, parent, int.MaxValue);
                return;
            }

            Save();
            Raise();
        }

        public List<YiWriteBrowserBookmarkNode> RemoveSubtree(string id)
        {
            YiWriteBrowserBookmarkNode node = FindNode(id);
            if (node == null)
            {
                return new List<YiWriteBrowserBookmarkNode>();
            }

            List<YiWriteBrowserBookmarkNode> snapshot = SnapshotTree(id);
            string parent = node.ParentId;
            foreach (YiWriteBrowserBookmarkNode item in snapshot)
            {
                YiWriteBrowserBookmarkNode live = FindNode(item.Id);
                if (live != null)
                {
                    _bookmarks.Remove(live);
                }

                if (string.Equals(_lastFolderId, item.Id, StringComparison.Ordinal))
                {
                    _lastFolderId = null;
                }
            }

            Compact(parent);
            Save();
            Raise();
            return snapshot;
        }

        public void Restore(IList<YiWriteBrowserBookmarkNode> snapshot)
        {
            if (snapshot == null || snapshot.Count == 0)
            {
                return;
            }

            var ids = new HashSet<string>(snapshot.Select(node => node.Id));
            foreach (YiWriteBrowserBookmarkNode node in snapshot)
            {
                bool parentInSnapshot = !string.IsNullOrEmpty(node.ParentId) && ids.Contains(node.ParentId);
                if (!parentInSnapshot)
                {
                    string parent = node.ParentId;
                    if (!IsFolderOrRoot(parent))
                    {
                        parent = null;
                        node.ParentId = null;
                    }

                    foreach (YiWriteBrowserBookmarkNode sibling in Children(parent))
                    {
                        if (sibling.Index >= node.Index)
                        {
                            sibling.Index++;
                        }
                    }
                }
            }

            foreach (YiWriteBrowserBookmarkNode node in snapshot)
            {
                if (FindNode(node.Id) == null)
                {
                    _bookmarks.Add(Clone(node));
                }
            }

            Save();
            Raise();
        }

        public bool Move(string id, string newParentId, int index)
        {
            YiWriteBrowserBookmarkNode node = FindNode(id);
            string parent = EmptyToNull(newParentId);
            if (node == null || !IsFolderOrRoot(parent))
            {
                return false;
            }

            if (node.IsFolder && (string.Equals(parent, id, StringComparison.Ordinal) || IsUnder(parent, id)))
            {
                return false;
            }

            Detach(node);
            IList<YiWriteBrowserBookmarkNode> siblings = Children(parent);
            if (index < 0 || index > siblings.Count)
            {
                index = siblings.Count;
            }

            foreach (YiWriteBrowserBookmarkNode sibling in siblings)
            {
                if (sibling.Index >= index)
                {
                    sibling.Index++;
                }
            }

            node.ParentId = parent;
            node.Index = index;
            Save();
            Raise();
            return true;
        }

        public void DuplicateInto(string id, string targetParentId)
        {
            if (FindNode(id) == null || !IsFolderOrRoot(targetParentId))
            {
                return;
            }

            if (FindNode(id).IsFolder && (string.Equals(targetParentId, id, StringComparison.Ordinal) || IsUnder(targetParentId, id)))
            {
                return;
            }

            PasteSnapshot(SnapshotTree(id), EmptyToNull(targetParentId));
        }

        public IList<string> CollectLinks(string folderId)
        {
            var urls = new List<string>();
            CollectLinks(EmptyToNull(folderId), urls);
            return urls;
        }

        public void Cut(IList<string> rootIds)
        {
            _clipCut = true;
            _clipRootIds = Topmost(rootIds);
            _clipSnapshot = null;
        }

        public void Copy(IList<string> rootIds)
        {
            _clipCut = false;
            _clipRootIds = Topmost(rootIds);
            _clipSnapshot = new List<YiWriteBrowserBookmarkNode>();
            for (int i = 0; i < _clipRootIds.Count; i++)
            {
                _clipSnapshot.AddRange(SnapshotTree(_clipRootIds[i]));
            }
        }

        public void Paste(string targetParentId)
        {
            string parent = EmptyToNull(targetParentId);
            if (!IsFolderOrRoot(parent))
            {
                return;
            }

            if (_clipCut)
            {
                List<string> roots = Topmost(_clipRootIds);
                for (int i = 0; i < roots.Count; i++)
                {
                    if (FindNode(roots[i]) == null)
                    {
                        continue;
                    }

                    if (string.Equals(parent, roots[i], StringComparison.Ordinal) || IsUnder(parent, roots[i]))
                    {
                        continue;
                    }

                    Move(roots[i], parent, int.MaxValue);
                }

                _clipRootIds = new List<string>();
                _clipCut = false;
                return;
            }

            if (_clipSnapshot == null || _clipSnapshot.Count == 0)
            {
                return;
            }

            PasteSnapshot(_clipSnapshot, parent);
        }

        public static bool IsHttp(string url)
        {
            if (string.IsNullOrWhiteSpace(url))
            {
                return false;
            }

            if (!Uri.TryCreate(url.Trim(), UriKind.Absolute, out Uri uri))
            {
                return false;
            }

            return uri.Scheme == Uri.UriSchemeHttp || uri.Scheme == Uri.UriSchemeHttps;
        }

        public static string SiteKey(string url)
        {
            if (!Uri.TryCreate(url ?? "", UriKind.Absolute, out Uri uri))
            {
                return url ?? "";
            }

            string host = (uri.Host ?? "").ToLowerInvariant();
            if (host.StartsWith("www.", StringComparison.Ordinal))
            {
                host = host.Substring(4);
            }

            return host;
        }

        private void CollectLinks(string parentId, List<string> urls)
        {
            foreach (YiWriteBrowserBookmarkNode child in Children(parentId))
            {
                if (child.IsFolder)
                {
                    CollectLinks(child.Id, urls);
                }
                else if (IsHttp(child.Url))
                {
                    urls.Add(child.Url);
                }
            }
        }

        private void PasteSnapshot(IList<YiWriteBrowserBookmarkNode> snapshot, string targetParentId)
        {
            var idMap = new Dictionary<string, string>(StringComparer.Ordinal);
            var sourceIds = new HashSet<string>(snapshot.Select(node => node.Id));
            foreach (YiWriteBrowserBookmarkNode node in snapshot)
            {
                idMap[node.Id] = NewId();
            }

            int appended = NextIndex(targetParentId);
            foreach (YiWriteBrowserBookmarkNode node in snapshot)
            {
                YiWriteBrowserBookmarkNode copy = Clone(node);
                copy.Id = idMap[node.Id];
                bool parentInSet = !string.IsNullOrEmpty(node.ParentId) && sourceIds.Contains(node.ParentId);
                if (parentInSet)
                {
                    copy.ParentId = idMap[node.ParentId];
                }
                else
                {
                    copy.ParentId = targetParentId;
                    copy.Index = appended;
                    appended++;
                }

                _bookmarks.Add(copy);
            }

            Save();
            Raise();
        }

        private List<string> Topmost(IList<string> ids)
        {
            var list = new List<string>();
            if (ids == null)
            {
                return list;
            }

            for (int i = 0; i < ids.Count; i++)
            {
                string id = ids[i];
                if (FindNode(id) == null)
                {
                    continue;
                }

                bool nested = false;
                for (int j = 0; j < ids.Count; j++)
                {
                    if (i != j && IsUnder(id, ids[j]))
                    {
                        nested = true;
                        break;
                    }
                }

                if (!nested && !list.Contains(id))
                {
                    list.Add(id);
                }
            }

            return list;
        }

        private List<YiWriteBrowserBookmarkNode> SnapshotTree(string id)
        {
            var list = new List<YiWriteBrowserBookmarkNode>();
            YiWriteBrowserBookmarkNode node = FindNode(id);
            if (node == null)
            {
                return list;
            }

            list.Add(Clone(node));
            if (node.IsFolder)
            {
                foreach (YiWriteBrowserBookmarkNode child in Children(node.Id))
                {
                    list.AddRange(SnapshotTree(child.Id));
                }
            }

            return list;
        }

        private void Detach(YiWriteBrowserBookmarkNode node)
        {
            string parent = node.ParentId;
            int index = node.Index;
            node.ParentId = "\0";
            foreach (YiWriteBrowserBookmarkNode sibling in Children(parent))
            {
                if (sibling.Index > index)
                {
                    sibling.Index--;
                }
            }
        }

        private void Compact(string parentId)
        {
            int index = 0;
            foreach (YiWriteBrowserBookmarkNode sibling in Children(parentId))
            {
                sibling.Index = index;
                index++;
            }
        }

        private int NextIndex(string parentId)
        {
            int max = -1;
            foreach (YiWriteBrowserBookmarkNode sibling in Children(parentId))
            {
                if (sibling.Index > max)
                {
                    max = sibling.Index;
                }
            }

            return max + 1;
        }

        private bool IsFolderOrRoot(string parentId)
        {
            if (string.IsNullOrEmpty(parentId))
            {
                return true;
            }

            YiWriteBrowserBookmarkNode node = FindNode(parentId);
            return node != null && node.IsFolder;
        }

        private bool IsUnder(string nodeId, string ancestorId)
        {
            if (string.IsNullOrEmpty(nodeId) || string.IsNullOrEmpty(ancestorId))
            {
                return false;
            }

            YiWriteBrowserBookmarkNode node = FindNode(nodeId);
            int guard = 0;
            while (node != null && guard < 64)
            {
                if (string.Equals(node.Id, ancestorId, StringComparison.Ordinal))
                {
                    return true;
                }

                node = FindNode(node.ParentId);
                guard++;
            }

            return false;
        }

        private YiWriteBrowserBookmarkNode WalkFirst(string parentId, string url)
        {
            foreach (YiWriteBrowserBookmarkNode child in Children(parentId))
            {
                if (!child.IsFolder && UrlEquals(child.Url, url))
                {
                    return child;
                }

                if (child.IsFolder)
                {
                    YiWriteBrowserBookmarkNode inner = WalkFirst(child.Id, url);
                    if (inner != null)
                    {
                        return inner;
                    }
                }
            }

            return null;
        }

        private void CollectFolders(string parentId, List<YiWriteBrowserBookmarkNode> list)
        {
            foreach (YiWriteBrowserBookmarkNode child in Children(parentId))
            {
                if (!child.IsFolder)
                {
                    continue;
                }

                list.Add(child);
                CollectFolders(child.Id, list);
            }
        }

        private bool FillBookmarkIcons(string url, string b64)
        {
            if (string.IsNullOrEmpty(b64))
            {
                return false;
            }

            bool changed = false;
            for (int i = 0; i < _bookmarks.Count; i++)
            {
                YiWriteBrowserBookmarkNode node = _bookmarks[i];
                if (node.IsFolder || !UrlEquals(node.Url, url) || !string.IsNullOrEmpty(node.FaviconPng))
                {
                    continue;
                }

                node.FaviconPng = b64;
                changed = true;
            }

            return changed;
        }

        private void TrimHistory()
        {
            if (_history.Count <= HistoryCap)
            {
                return;
            }

            List<YiWriteBrowserHistoryEntry> oldest = _history
                .OrderBy(entry => entry.VisitedAtUtc)
                .Take(_history.Count - HistoryCap)
                .ToList();
            for (int i = 0; i < oldest.Count; i++)
            {
                _history.Remove(oldest[i]);
            }
        }

        private YiWriteBrowserHistoryEntry FindHistory(string url)
        {
            for (int i = 0; i < _history.Count; i++)
            {
                if (UrlEquals(_history[i].Url, url))
                {
                    return _history[i];
                }
            }

            return null;
        }

        private void Load()
        {
            _history.Clear();
            _bookmarks.Clear();
            _lastFolderId = null;
            if (!File.Exists(_path))
            {
                return;
            }

            try
            {
                string json = File.ReadAllText(_path, Encoding.UTF8);
                LibraryFile file = JsonConvert.DeserializeObject<LibraryFile>(json, JsonSettings);
                if (file == null)
                {
                    return;
                }

                if (file.History != null)
                {
                    for (int i = 0; i < file.History.Count; i++)
                    {
                        YiWriteBrowserHistoryEntry entry = file.History[i];
                        if (entry == null || !IsHttp(entry.Url))
                        {
                            continue;
                        }

                        entry.Url = CleanUrl(entry.Url);
                        entry.VisitedAtUtc = ToUtc(entry.VisitedAtUtc);
                        _history.Add(entry);
                    }
                }

                if (file.Bookmarks != null)
                {
                    for (int i = 0; i < file.Bookmarks.Count; i++)
                    {
                        YiWriteBrowserBookmarkNode node = file.Bookmarks[i];
                        if (node == null || string.IsNullOrEmpty(node.Id))
                        {
                            continue;
                        }

                        node.ParentId = EmptyToNull(node.ParentId);
                        _bookmarks.Add(node);
                    }
                }

                _lastFolderId = EmptyToNull(file.LastFolderId);
                if (!IsFolderOrRoot(_lastFolderId))
                {
                    _lastFolderId = null;
                }
            }
            catch
            {
                _history.Clear();
                _bookmarks.Clear();
                _lastFolderId = null;
            }
        }

        private void Save()
        {
            try
            {
                var file = new LibraryFile
                {
                    History = _history,
                    Bookmarks = _bookmarks,
                    LastFolderId = _lastFolderId
                };
                string json = JsonConvert.SerializeObject(file, Formatting.Indented, JsonSettings);
                string tmp = _path + ".tmp";
                File.WriteAllText(tmp, json, Encoding.UTF8);
                if (File.Exists(_path))
                {
                    File.Replace(tmp, _path, null);
                }
                else
                {
                    File.Move(tmp, _path);
                }
            }
            catch
            {
            }
        }

        private void Raise()
        {
            EventHandler handler = Changed;
            if (handler != null)
            {
                handler(this, EventArgs.Empty);
            }
        }

        private static bool UrlEquals(string left, string right)
        {
            return string.Equals(left ?? "", right ?? "", StringComparison.OrdinalIgnoreCase);
        }

        private static bool IndexOf(string text, string query)
        {
            return (text ?? "").IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool SameParent(string left, string right)
        {
            return string.Equals(left ?? "", right ?? "", StringComparison.Ordinal);
        }

        private static string EmptyToNull(string value)
        {
            return string.IsNullOrEmpty(value) ? null : value;
        }

        private static string NewId()
        {
            return Guid.NewGuid().ToString("N");
        }

        private static string CleanUrl(string url)
        {
            string text = (url ?? "").Trim();
            if (text.Length == 0 || text.Length > UrlMax || !IsHttp(text))
            {
                return null;
            }

            return text;
        }

        private static string CleanTitle(string title)
        {
            if (string.IsNullOrWhiteSpace(title))
            {
                return "";
            }

            string text = title.Replace('\r', ' ').Replace('\n', ' ').Trim();
            if (text.Length > TitleMax)
            {
                text = text.Substring(0, TitleMax);
            }

            return text;
        }

        private static string ToStoredPng(byte[] png)
        {
            if (png == null || png.Length == 0 || png.Length > FaviconStoreMaxBytes)
            {
                return null;
            }

            return Convert.ToBase64String(png);
        }

        private static DateTime ToUtc(DateTime value)
        {
            if (value.Kind == DateTimeKind.Utc)
            {
                return value;
            }

            if (value.Kind == DateTimeKind.Local)
            {
                return value.ToUniversalTime();
            }

            return DateTime.SpecifyKind(value, DateTimeKind.Utc);
        }

        private static YiWriteBrowserBookmarkNode Clone(YiWriteBrowserBookmarkNode node)
        {
            return new YiWriteBrowserBookmarkNode
            {
                Id = node.Id,
                ParentId = node.ParentId,
                IsFolder = node.IsFolder,
                Title = node.Title,
                Url = node.Url,
                Index = node.Index,
                FaviconPng = node.FaviconPng
            };
        }

        private sealed class LibraryFile
        {
            [JsonProperty("history")]
            public List<YiWriteBrowserHistoryEntry> History { get; set; }

            [JsonProperty("bookmarks")]
            public List<YiWriteBrowserBookmarkNode> Bookmarks { get; set; }

            [JsonProperty("lastFolderId")]
            public string LastFolderId { get; set; }
        }
    }

    internal static class YiWriteBrowserDrag
    {
        public const string Format = "YiWriteBookmarkId";
        public const string CopyFormat = "YiWriteBookmarkCopy";
    }

    internal static class YiWriteBrowserGlyph
    {
        private static readonly Color[] Palette =
        {
            Color.FromArgb(0x1A, 0x73, 0xE8),
            Color.FromArgb(0xE8, 0x71, 0x0A),
            Color.FromArgb(0x18, 0x80, 0x38),
            Color.FromArgb(0xC5, 0x22, 0x1F),
            Color.FromArgb(0x7B, 0x1F, 0xA2),
            Color.FromArgb(0x00, 0x7B, 0x83),
            Color.FromArgb(0xE3, 0x74, 0x00),
            Color.FromArgb(0x3C, 0x40, 0x43)
        };

        public static Font UiFont(float size)
        {
            return UiFont(size, FontStyle.Regular);
        }

        public static Font UiFont(float size, FontStyle style)
        {
            try
            {
                return new Font("Microsoft YaHei UI", size, style, GraphicsUnit.Point);
            }
            catch
            {
                return new Font(FontFamily.GenericSansSerif, size, style, GraphicsUnit.Point);
            }
        }

        public static Bitmap FolderIcon()
        {
            if (_folderIcon != null)
            {
                return _folderIcon;
            }

            try
            {
                using (Stream stream = typeof(YiWriteBrowserGlyph).Assembly
                    .GetManifestResourceStream("WordAddIn1.BrowserHost.folder.png"))
                {
                    if (stream == null)
                    {
                        return null;
                    }

                    using (Image image = Image.FromStream(stream))
                    {
                        _folderIcon = new Bitmap(image);
                    }
                }
            }
            catch
            {
                _folderIcon = null;
            }

            return _folderIcon;
        }

        public static Bitmap FolderIcon(int size)
        {
            Bitmap source = FolderIcon();
            if (source == null || size <= 0)
            {
                return LetterIcon("夹", Color.FromArgb(0xF9, 0xAB, 0x00), Math.Max(1, size));
            }

            var bmp = new Bitmap(size, size);
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.Clear(Color.Transparent);
                DrawCrisp(g, new Rectangle(0, 0, size, size), source);
            }

            return bmp;
        }

        private static Bitmap _folderIcon;

        public static Bitmap SidebarIcon()
        {
            if (_sidebarIcon != null)
            {
                return _sidebarIcon;
            }

            try
            {
                using (Stream stream = typeof(YiWriteBrowserGlyph).Assembly
                    .GetManifestResourceStream("WordAddIn1.BrowserHost.sidebar.png"))
                {
                    if (stream == null)
                    {
                        return null;
                    }

                    using (Image image = Image.FromStream(stream))
                    {
                        _sidebarIcon = new Bitmap(image);
                    }
                }
            }
            catch
            {
                _sidebarIcon = null;
            }

            return _sidebarIcon;
        }

        private static Bitmap _sidebarIcon;

        public static string Letter(string title, string url)
        {
            string text = (title ?? "").Trim();
            if (text.Length == 0)
            {
                string host = YiWriteBrowserLibrary.SiteKey(url);
                text = host ?? "";
            }

            if (text.Length == 0)
            {
                return "?";
            }

            string letter = text.Substring(0, 1);
            return letter.ToUpperInvariant();
        }

        public static Color ColorFor(string key)
        {
            string text = key ?? "";
            int hash = 0;
            for (int i = 0; i < text.Length; i++)
            {
                hash = unchecked(hash * 31 + text[i]);
            }

            if (hash < 0)
            {
                hash = -hash;
            }

            return Palette[hash % Palette.Length];
        }

        public static Bitmap BitmapFromPng(byte[] png, int size)
        {
            if (png == null || png.Length == 0 || size <= 0)
            {
                return null;
            }

            try
            {
                using (Bitmap source = DecodePng(png))
                {
                    if (source == null)
                    {
                        return null;
                    }

                    var bmp = new Bitmap(size, size);
                    using (Graphics g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.Transparent);
                        DrawCrisp(g, new Rectangle(0, 0, size, size), source);
                    }

                    return bmp;
                }
            }
            catch
            {
                return null;
            }
        }

        private static Bitmap DecodePng(byte[] png)
        {
            using (var ms = new MemoryStream(png))
            using (Image image = Image.FromStream(ms))
            {
                return new Bitmap(image);
            }
        }

        public static Bitmap BitmapFromBase64(string b64, int size)
        {
            if (string.IsNullOrEmpty(b64))
            {
                return null;
            }

            try
            {
                return BitmapFromPng(Convert.FromBase64String(b64), size);
            }
            catch
            {
                return null;
            }
        }

        public static Bitmap LetterIcon(string letter, Color color, int size)
        {
            var bmp = new Bitmap(Math.Max(1, size), Math.Max(1, size));
            using (Graphics g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.ClearTypeGridFit;
                g.Clear(Color.Transparent);
                DrawLetter(g, new Rectangle(0, 0, bmp.Width, bmp.Height), letter, color);
            }

            return bmp;
        }

        public static void DrawLetter(Graphics g, Rectangle box, string letter, Color color)
        {
            using (var brush = new SolidBrush(color))
            {
                g.FillEllipse(brush, box);
            }

            using (Font font = UiFont(Math.Max(7f, box.Height * 0.45f), FontStyle.Bold))
            {
                TextRenderer.DrawText(
                    g,
                    letter ?? "?",
                    font,
                    box,
                    Color.White,
                    TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter | TextFormatFlags.NoPadding);
            }
        }

        public static void DrawSiteTile(Graphics g, Rectangle bubble, string pngBase64, string title, string url)
        {
            Bitmap icon = null;
            try
            {
                if (!string.IsNullOrEmpty(pngBase64))
                {
                    icon = DecodePng(Convert.FromBase64String(pngBase64));
                }
            }
            catch
            {
                icon = null;
            }

            if (icon != null && Math.Min(icon.Width, icon.Height) >= YiWriteBrowserIcons.MinTileEdge)
            {
                try
                {
                    using (var plate = new SolidBrush(Color.FromArgb(0xE8, 0xF0, 0xFE)))
                    {
                        g.FillEllipse(plate, bubble);
                    }

                    int glyph = Math.Max(1, (int)Math.Round(Math.Min(bubble.Width, bubble.Height) * 0.56));
                    var box = new Rectangle(
                        bubble.X + (bubble.Width - glyph) / 2,
                        bubble.Y + (bubble.Height - glyph) / 2,
                        glyph,
                        glyph);
                    DrawCrisp(g, box, icon);
                }
                finally
                {
                    icon.Dispose();
                }

                return;
            }

            if (icon != null)
            {
                icon.Dispose();
            }

            DrawLetter(g, bubble, Letter(title, url), ColorFor(url ?? title));
        }

        public static void DrawImageOrLetter(Graphics g, Rectangle box, string pngBase64, string title, string url)
        {
            Bitmap icon = null;
            try
            {
                if (!string.IsNullOrEmpty(pngBase64))
                {
                    icon = DecodePng(Convert.FromBase64String(pngBase64));
                }
            }
            catch
            {
                icon = null;
            }

            if (icon != null)
            {
                try
                {
                    DrawCrisp(g, box, icon);
                }
                finally
                {
                    icon.Dispose();
                }

                return;
            }

            DrawLetter(g, box, Letter(title, url), ColorFor(url ?? title));
        }

        public static void DrawCrisp(Graphics g, Rectangle box, Image icon)
        {
            if (icon.Width <= 0 || icon.Height <= 0 || box.Width <= 0 || box.Height <= 0)
            {
                return;
            }

            int destW;
            int destH;
            InterpolationMode mode;
            if (icon.Width <= box.Width && icon.Height <= box.Height)
            {
                int factor = Math.Min(box.Width / icon.Width, box.Height / icon.Height);
                if (factor < 1)
                {
                    factor = 1;
                }

                destW = icon.Width * factor;
                destH = icon.Height * factor;
                mode = InterpolationMode.NearestNeighbor;
            }
            else
            {
                float scale = Math.Min(box.Width / (float)icon.Width, box.Height / (float)icon.Height);
                destW = Math.Max(1, (int)Math.Round(icon.Width * scale));
                destH = Math.Max(1, (int)Math.Round(icon.Height * scale));
                mode = InterpolationMode.HighQualityBicubic;
            }

            var target = new Rectangle(
                box.X + (box.Width - destW) / 2,
                box.Y + (box.Height - destH) / 2,
                destW,
                destH);
            InterpolationMode previousMode = g.InterpolationMode;
            PixelOffsetMode previousPixel = g.PixelOffsetMode;
            CompositingQuality previousQuality = g.CompositingQuality;
            g.InterpolationMode = mode;
            g.PixelOffsetMode = PixelOffsetMode.Half;
            g.CompositingQuality = mode == InterpolationMode.NearestNeighbor
                ? CompositingQuality.HighSpeed
                : CompositingQuality.HighQuality;
            g.DrawImage(icon, target);
            g.InterpolationMode = previousMode;
            g.PixelOffsetMode = previousPixel;
            g.CompositingQuality = previousQuality;
        }
    }
}
