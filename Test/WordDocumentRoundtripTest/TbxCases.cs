using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using WordAddIn1;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    /// <summary>表书签钉号改走 OOXML。对照 docs/测试/word测试/表书签钉号改走OOXML。前缀 tbx-。不进 wt-st。</summary>
    internal static class TbxCases
    {
        public const int Target = 7;

        private const string Template =
            @"D:\documents\易写\易写产品试用\2. 体验素材\1-公司类信贷业务调查模板（长安跨越2） (1).docx";

        private const string PartialBookmark = "ewT_Partial1";
        private const string PartialId = "T_Partial1";
        private const string NewMark = "新表字TBX";
        private const string OuterMark = "外表字TBX";
        private const string InnerMark = "内表字TBX";
        private const string PartialTop = "半截甲TBX";
        private const string PartialBottom = "半截乙TBX";

        private static readonly Regex CollectIdsRegex = new Regex(
            @"step=CollectIdsFromWord elapsed_ms=(\d+) tables=(\d+) channel=([A-Za-z]+)");

        private static readonly Regex TableIdRegex = new Regex("<table id=\"(T_[^\"]+)\"");

        private static HashSet<string> Only;

        public static void Run(
            TestRun run,
            string host,
            string filter,
            int wordBefore,
            int wpsBefore,
            bool wordWinBefore,
            bool wpsWinBefore)
        {
            Only = Pick(filter);
            if (Only != null)
            {
                run.TotalTarget = Only.Count;
            }

            var session = new WdSession(host);
            Case(run, "tbx-title-still", () => TitleStill(session));
            Case(run, "tbx-bookmark-fast", () => BookmarkFast(session));
            Case(run, "tbx-bookmark-new", () => BookmarkNew(session));
            Case(run, "tbx-resolve-order", () => ResolveOrder(session));
            Case(run, "tbx-partial", () => Partial(session));
            Case(run, "tbx-nested", () => Nested(session));
            Case(run, "tbx-no-quit", () => NoQuit(wordBefore, wpsBefore, wordWinBefore, wpsWinBefore));
        }

        private static string TitleStill(WdSession session)
        {
            string path = session.NewDocxPath();
            string channel = null;
            try
            {
                ToolResult opened = session.Open(path, true, session.App);
                if (!opened.Success)
                {
                    return opened.Error ?? "空白稿打不开";
                }

                channel = WdSession.Str(opened, "channel_id");
                string added = Edit(session, path, doc =>
                {
                    Word.Range at = doc.Range(doc.Content.End - 1, doc.Content.End - 1);
                    doc.Tables.Add(at, 1, 1);
                    return null;
                }, doc =>
                {
                    AddLateTable(doc, 1, 1, null);
                    return null;
                });
                if (added != null)
                {
                    return added;
                }

                DateTime started = DateTime.Now;
                string readError = ReadIds(session, channel, out List<string> ids);
                string log = ReadStampLog(started);
                if (readError != null)
                {
                    return readError;
                }

                string title = "";
                int bookmarks = -1;
                string seen = Edit(session, path, doc =>
                {
                    title = doc.Tables[1].Title ?? "";
                    bookmarks = CountWordBookmarks(doc, "ewT_");
                    return null;
                }, doc =>
                {
                    object table = LateTable(doc, 1);
                    title = Convert.ToString(WdSession.ComGet(table, "Title")) ?? "";
                    bookmarks = CountLateBookmarks(doc, "ewT_");
                    return null;
                });
                if (seen != null)
                {
                    return seen;
                }

                string stamp = AssertTitleStamp(log);
                bool titleOk = title.IndexOf("ew:T_", StringComparison.Ordinal) >= 0 && bookmarks == 0;
                if (session.IsWps && !titleOk && bookmarks == 1 && ids.Count == 1 && Legal(ids[0]))
                {
                    return "WPS 空白稿写不上 Title，走了书签。Title=" + title + " 书签=" + bookmarks + " " + stamp;
                }

                return titleOk && stamp == null && ids.Count == 1 && Legal(ids[0])
                    ? null
                    : "Title=" + title + " ewT_=" + bookmarks + " 号=" + Join(ids) + " " + (stamp ?? "");
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string BookmarkFast(WdSession session)
        {
            string path = null;
            try
            {
                DateTime started = DateTime.Now;
                string opened = OpenCopy(session, out path, out string channel);
                if (opened != null)
                {
                    return opened;
                }

                string inserted = Edit(session, path, doc =>
                {
                    doc.Range(0, 0).InsertBefore("甲");
                    return null;
                }, doc =>
                {
                    object range = WdSession.ComCall(doc, "Range", 0, 0);
                    WdSession.ComCall(range, "InsertBefore", "甲");
                    return null;
                });
                if (inserted != null)
                {
                    return inserted;
                }

                string firstError = ReadIds(session, channel, out List<string> first);
                string readLog = ReadStampLog(started);
                if (firstError != null)
                {
                    return firstError;
                }

                string firstStamp = AssertBookmarkStamp(readLog, 17);

                if (firstStamp != null || first.Count != 17 || !AllLegal(first))
                {
                    return (firstStamp ?? "第一次号不对") + " 号=" + Join(first);
                }

                string insertedAgain = Edit(session, path, doc =>
                {
                    doc.Range(0, 0).InsertBefore("乙");
                    return null;
                }, doc =>
                {
                    object range = WdSession.ComCall(doc, "Range", 0, 0);
                    WdSession.ComCall(range, "InsertBefore", "乙");
                    return null;
                });
                if (insertedAgain != null)
                {
                    return insertedAgain;
                }

                DateTime secondAt = DateTime.Now;
                string secondError = ReadIds(session, channel, out List<string> second);
                string secondLog = ReadStampLog(secondAt);
                if (secondError != null)
                {
                    return secondError;
                }

                string secondStamp = AssertBookmarkStamp(secondLog, 17);
                return secondStamp == null && Same(first, second)
                    ? null
                    : (secondStamp ?? "两次号不同") + " 前=" + Join(first) + " 后=" + Join(second);
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string BookmarkNew(WdSession session)
        {
            string path = null;
            try
            {
                string opened = OpenCopy(session, out path, out string channel);
                if (opened != null)
                {
                    return opened;
                }

                string beforeError = ReadIds(session, channel, out List<string> before);
                if (beforeError != null)
                {
                    return beforeError;
                }

                string added = Edit(session, path, doc =>
                {
                    Word.Table table = AddWordTable(doc, 1, 1);
                    table.Cell(1, 1).Range.Text = NewMark;
                    return null;
                }, doc =>
                {
                    AddLateTable(doc, 1, 1, NewMark);
                    return null;
                });
                if (added != null)
                {
                    return added;
                }

                string afterError = ReadIds(session, channel, out List<string> after);
                if (afterError != null)
                {
                    return afterError;
                }

                List<string> fresh = Except(after, before);
                if (before.Count != 17 || !ContainsAll(after, before) || fresh.Count != 1 || !Legal(fresh[0]))
                {
                    return "原号 " + before.Count + " 新号 " + Join(fresh);
                }

                string covered = "";
                string rangeError = Edit(session, path, doc =>
                {
                    Word.Table table = FindWordTable(doc, NewMark);
                    if (table == null)
                    {
                        return "COM 找不到新表";
                    }

                    if (!CoveringWordBookmark(doc, table, null, out string name))
                    {
                        return "新表没有盖住整表的 ewT_";
                    }

                    covered = "T_" + name.Substring(4);
                    return covered == fresh[0] ? null : "书签 " + name + " 不是新号 " + fresh[0];
                }, doc =>
                {
                    object table = FindLateTable(doc, NewMark);
                    if (table == null)
                    {
                        return "COM 找不到新表";
                    }

                    if (!CoveringLateBookmark(doc, table, null, out string name))
                    {
                        return "新表没有盖住整表的 ewT_";
                    }

                    covered = "T_" + name.Substring(4);
                    return covered == fresh[0] ? null : "书签 " + name + " 不是新号 " + fresh[0];
                });
                if (rangeError != null)
                {
                    return rangeError;
                }

                ToolResult deleted = session.DeleteTable(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["table_id"] = fresh[0]
                });
                string leftError = ReadIds(session, channel, out List<string> left);
                ToolResult body = session.GetContent(channel);
                string text = body.Success ? WdSession.Str(body, "document_content") : "";
                return deleted.Success
                    && leftError == null
                    && ContainsAll(left, before)
                    && left.IndexOf(fresh[0]) < 0
                    && text.IndexOf(NewMark, StringComparison.Ordinal) < 0
                    ? null
                    : "删新表失败 " + (deleted.Error ?? "") + " 剩余=" + Join(left);
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string ResolveOrder(WdSession session)
        {
            string path = null;
            try
            {
                string opened = OpenCopy(session, out path, out string channel);
                if (opened != null)
                {
                    return opened;
                }

                string readError = ReadIds(session, channel, out List<string> ids);
                if (readError != null)
                {
                    return readError;
                }

                if (ids.Count < 2 || !Legal(ids[1]))
                {
                    return "号不够 " + Join(ids);
                }

                int rows = 0;
                string sized = Edit(session, path, doc =>
                {
                    rows = doc.Tables[2].Rows.Count;
                    return null;
                }, doc =>
                {
                    object table = LateTable(doc, 2);
                    rows = Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(table, "Rows"), "Count"));
                    return null;
                });
                if (sized != null)
                {
                    return sized;
                }

                string extractPath = Path.Combine(
                    Path.GetTempPath(),
                    "ew-tbx-fmt-" + Guid.NewGuid().ToString("N") + ".xml");
                ToolResult extracted = session.ExtractTableFormat(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["path"] = extractPath,
                    ["table_selection"] = new Dictionary<string, object>
                    {
                        ["type"] = "by_id",
                        ["table_id"] = ids[1]
                    }
                });
                string gotId = NestedStr(extracted, "table_info", "table_id");
                string index = NestedStr(extracted, "table_info", "table_index");
                string gotRows = NestedStr(extracted, "table_info", "rows");
                try
                {
                    if (File.Exists(extractPath))
                    {
                        File.Delete(extractPath);
                    }
                }
                catch
                {
                }

                return extracted.Success
                    && gotId == ids[1]
                    && index == "2"
                    && gotRows == rows.ToString()
                    ? null
                    : "抽到 id=" + gotId + " index=" + index + " 行=" + gotRows
                        + " 期望 " + ids[1] + " index=2 行=" + rows
                        + " " + (extracted.Error ?? "");
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string Partial(WdSession session)
        {
            string path = null;
            try
            {
                string opened = OpenCopy(session, out path, out string channel);
                if (opened != null)
                {
                    return opened;
                }

                string beforeError = ReadIds(session, channel, out List<string> before);
                if (beforeError != null)
                {
                    return beforeError;
                }

                string added = Edit(session, path, doc =>
                {
                    Word.Table table = AddWordTable(doc, 2, 1);
                    table.Cell(1, 1).Range.Text = PartialTop;
                    table.Cell(2, 1).Range.Text = PartialBottom;
                    Word.Range slice = table.Cell(1, 1).Range.Duplicate;
                    slice.MoveEnd(Word.WdUnits.wdCharacter, -1);
                    if (slice.End > slice.Start)
                    {
                        slice.End = slice.Start + 1;
                    }

                    doc.Bookmarks.Add(PartialBookmark, slice);
                    return null;
                }, doc =>
                {
                    object table = AddLateTable(doc, 2, 1, null);
                    SetLateCell(table, 1, 1, PartialTop);
                    SetLateCell(table, 2, 1, PartialBottom);
                    object cell = WdSession.ComCall(table, "Cell", 1, 1);
                    object slice = WdSession.ComGet(cell, "Range");
                    WdSession.ComCall(slice, "MoveEnd", 1, -1);
                    int start = Convert.ToInt32(WdSession.ComGet(slice, "Start"));
                    int end = Convert.ToInt32(WdSession.ComGet(slice, "End"));
                    if (end > start)
                    {
                        WdSession.ComSet(slice, "End", start + 1);
                    }

                    object bookmarks = WdSession.ComGet(doc, "Bookmarks");
                    WdSession.ComCall(bookmarks, "Add", PartialBookmark, slice);
                    return null;
                });
                if (added != null)
                {
                    return added;
                }

                string afterError = ReadIds(session, channel, out List<string> after);
                if (afterError != null)
                {
                    return afterError;
                }

                List<string> fresh = Except(after, before);
                if (fresh.Count != 1 || fresh[0] == PartialId || !Legal(fresh[0]))
                {
                    return "半截被当成表号或新号不对 " + Join(fresh);
                }

                return Edit(session, path, doc =>
                {
                    if (!BookmarkExists(doc, PartialBookmark))
                    {
                        return "半截书签没放上";
                    }

                    Word.Table table = FindWordTable(doc, PartialBottom);
                    if (table == null)
                    {
                        return "找不到半截表";
                    }

                    if (!CoveringWordBookmark(doc, table, PartialBookmark, out string name))
                    {
                        return "没有另一条盖住整表的 ewT_";
                    }

                    return "T_" + name.Substring(4) == fresh[0] ? null : "整表书签 " + name + " 不是 " + fresh[0];
                }, doc =>
                {
                    if (!LateBookmarkExists(doc, PartialBookmark))
                    {
                        return "半截书签没放上";
                    }

                    object table = FindLateTable(doc, PartialBottom);
                    if (table == null)
                    {
                        return "找不到半截表";
                    }

                    if (!CoveringLateBookmark(doc, table, PartialBookmark, out string name))
                    {
                        return "没有另一条盖住整表的 ewT_";
                    }

                    return "T_" + name.Substring(4) == fresh[0] ? null : "整表书签 " + name + " 不是 " + fresh[0];
                });
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string Nested(WdSession session)
        {
            string path = null;
            try
            {
                string opened = OpenCopy(session, out path, out string channel);
                if (opened != null)
                {
                    return opened;
                }

                string beforeError = ReadIds(session, channel, out List<string> before);
                if (beforeError != null)
                {
                    return beforeError;
                }

                string added = Edit(session, path, AddNestedWord, AddNestedLate);
                if (added != null)
                {
                    return added;
                }

                string afterError = ReadIds(session, channel, out List<string> after);
                if (afterError != null)
                {
                    return afterError;
                }

                List<string> fresh = Except(after, before);
                if (fresh.Count != 2 || fresh[0] == fresh[1] || !Legal(fresh[0]) || !Legal(fresh[1]) || Overlaps(fresh, before))
                {
                    return "新号不对 " + Join(fresh);
                }

                string innerId = "";
                string outerId = "";
                string ranged = Edit(session, path, doc =>
                {
                    Word.Table inner = FindWordTable(doc, InnerMark);
                    Word.Table outer = FindWordTable(doc, OuterMark);
                    if (inner == null || outer == null)
                    {
                        return "找不到内表或外表";
                    }

                    if (inner.Range.Start == outer.Range.Start && inner.Range.End == outer.Range.End)
                    {
                        return "内表没有嵌进去";
                    }

                    if (inner.Range.End > outer.Range.End)
                    {
                        return "内表不在外表里";
                    }

                    if (!CoveringWordBookmark(doc, inner, null, out string name))
                    {
                        return "内表没有盖住自己的 ewT_";
                    }

                    innerId = "T_" + name.Substring(4);
                    if (!CoveringWordBookmark(doc, outer, null, out string outerName))
                    {
                        return "外表没有盖住自己的 ewT_";
                    }

                    outerId = "T_" + outerName.Substring(4);
                    bool innerRange = inner.Range.Start != outer.Range.Start || inner.Range.End != outer.Range.End;
                    return innerRange && innerId != outerId ? null : "内表书签盖住了外表";
                }, doc =>
                {
                    object inner = FindLateTable(doc, InnerMark);
                    object outer = FindLateTable(doc, OuterMark);
                    if (inner == null || outer == null)
                    {
                        return "找不到内表或外表";
                    }

                    int innerStart = RangePoint(inner, "Start");
                    int innerEnd = RangePoint(inner, "End");
                    int outerStart = RangePoint(outer, "Start");
                    int outerEnd = RangePoint(outer, "End");
                    if (innerStart == outerStart && innerEnd == outerEnd)
                    {
                        return "内表没有嵌进去";
                    }

                    if (innerEnd > outerEnd)
                    {
                        return "内表不在外表里";
                    }

                    if (!CoveringLateBookmark(doc, inner, null, out string name))
                    {
                        return "内表没有盖住自己的 ewT_";
                    }

                    innerId = "T_" + name.Substring(4);
                    if (!CoveringLateBookmark(doc, outer, null, out string outerName))
                    {
                        return "外表没有盖住自己的 ewT_";
                    }

                    outerId = "T_" + outerName.Substring(4);
                    return innerId != outerId ? null : "内表书签盖住了外表";
                });
                if (ranged != null)
                {
                    return ranged;
                }

                if (fresh.IndexOf(innerId) < 0 || fresh.IndexOf(outerId) < 0)
                {
                    return "读文号里没有内外表 " + innerId + " " + outerId + " 新号 " + Join(fresh);
                }

                ToolResult deleted = session.DeleteTable(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["table_id"] = innerId
                });
                string leftError = ReadIds(session, channel, out List<string> left);
                ToolResult body = session.GetContent(channel);
                string text = body.Success ? WdSession.Str(body, "document_content") : "";
                return deleted.Success
                    && leftError == null
                    && left.IndexOf(outerId) >= 0
                    && left.IndexOf(innerId) < 0
                    && text.IndexOf(OuterMark, StringComparison.Ordinal) >= 0
                    && text.IndexOf(InnerMark, StringComparison.Ordinal) < 0
                    ? null
                    : "删内表后外表不在 " + (deleted.Error ?? "") + " 剩余=" + Join(left);
            }
            finally
            {
                Close(session, path);
            }
        }

        private static string NoQuit(int wordBefore, int wpsBefore, bool wordWinBefore, bool wpsWinBefore)
        {
            bool wordOk = OfficeAlive.NotQuit("WINWORD", wordBefore, wordWinBefore, out string wordDetail);
            bool wpsOk = OfficeAlive.NotQuit("wps", wpsBefore, wpsWinBefore, out string wpsDetail);
            return wordOk && wpsOk ? null : wordDetail + " " + wpsDetail;
        }

        private static string OpenCopy(WdSession session, out string path, out string channel)
        {
            path = null;
            channel = null;
            if (!File.Exists(Template))
            {
                return "找不到模板 " + Template;
            }

            path = Path.Combine(Path.GetTempPath(), "ew-tbx-" + Guid.NewGuid().ToString("N") + ".docx");
            File.Copy(Template, path);
            ToolResult opened = session.Open(path, false, session.App);
            if (!opened.Success)
            {
                return opened.Error ?? "打开副本失败";
            }

            channel = WdSession.Str(opened, "channel_id");
            return string.IsNullOrEmpty(channel) ? "没有 channel_id" : null;
        }

        private static string ReadIds(WdSession session, string channel, out List<string> ids)
        {
            ids = new List<string>();
            ToolResult got = session.GetContent(channel);
            if (!got.Success)
            {
                return got.Error ?? "读文失败";
            }

            ids = CollectTableIds(WdSession.Str(got, "document_content"));
            return null;
        }

        private static List<string> CollectTableIds(string body)
        {
            var ids = new List<string>();
            if (string.IsNullOrEmpty(body))
            {
                return ids;
            }

            MatchCollection matches = TableIdRegex.Matches(body);
            for (int i = 0; i < matches.Count; i++)
            {
                ids.Add(matches[i].Groups[1].Value);
            }

            return ids;
        }

        private static string Edit(WdSession session, string path, Func<Word.Document, string> word, Func<object, string> wps)
        {
            string error = null;
            bool ok = session.IsWps
                ? session.TryWpsDoc(path, doc =>
                {
                    try
                    {
                        error = wps(doc);
                        return error == null;
                    }
                    catch (Exception ex)
                    {
                        error = ex.Message;
                        return false;
                    }
                })
                : session.OnWordDoc(path, doc =>
                {
                    try
                    {
                        error = word(doc);
                        return error == null;
                    }
                    catch (Exception ex)
                    {
                        error = ex.Message;
                        return false;
                    }
                });
            if (!ok && error == null)
            {
                error = "找不到打开的稿";
            }

            return error;
        }

        private static Word.Table AddWordTable(Word.Document doc, int rows, int cols)
        {
            int end = doc.Content.End;
            return doc.Tables.Add(doc.Range(end - 1, end - 1), rows, cols);
        }

        private static object AddLateTable(object doc, int rows, int cols, string cellText)
        {
            object content = WdSession.ComGet(doc, "Content");
            int end = Convert.ToInt32(WdSession.ComGet(content, "End"));
            object at = WdSession.ComCall(doc, "Range", end - 1, end - 1);
            object tables = WdSession.ComGet(doc, "Tables");
            object table = WdSession.ComCall(tables, "Add", at, rows, cols);
            if (!string.IsNullOrEmpty(cellText))
            {
                SetLateCell(table, 1, 1, cellText);
            }

            return table;
        }

        private static void SetLateCell(object table, int row, int col, string text)
        {
            object cell = WdSession.ComCall(table, "Cell", row, col);
            object range = WdSession.ComGet(cell, "Range");
            WdSession.ComSet(range, "Text", text ?? "");
        }

        private static string AddNestedWord(Word.Document doc)
        {
            try
            {
                if (TryNestWord(doc) == null)
                {
                    return null;
                }
            }
            catch
            {
            }

            return InsertNestedXml(doc, true);
        }

        private static string AddNestedLate(object doc)
        {
            try
            {
                if (TryNestLate(doc) == null)
                {
                    return null;
                }
            }
            catch
            {
            }

            return InsertNestedXml(doc, false);
        }

        private static string TryNestWord(Word.Document doc)
        {
            Word.Table outer = AddWordTable(doc, 2, 1);
            Word.Cell host = outer.Cell(1, 1);
            host.Range.Text = "外前。";
            Word.Range nestAt = host.Range;
            nestAt.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            nestAt.MoveEnd(Word.WdUnits.wdCharacter, -1);
            nestAt.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            Word.Table inner = doc.Tables.Add(nestAt, 1, 1);
            if (host.Tables.Count < 1)
            {
                outer.Delete();
                return "单元格里没有内表";
            }

            inner.Cell(1, 1).Range.Text = InnerMark;
            outer.Cell(2, 1).Range.Text = OuterMark;
            if (host.Tables.Count < 1)
            {
                outer.Delete();
                return "写字后内表丢了";
            }

            return null;
        }

        private static string TryNestLate(object doc)
        {
            object outer = AddLateTable(doc, 2, 1, null);
            object host = WdSession.ComCall(outer, "Cell", 1, 1);
            object hostRange = WdSession.ComGet(host, "Range");
            WdSession.ComSet(hostRange, "Text", "外前。");
            host = WdSession.ComCall(outer, "Cell", 1, 1);
            hostRange = WdSession.ComGet(host, "Range");
            WdSession.ComCall(hostRange, "Collapse", 0);
            WdSession.ComCall(hostRange, "MoveEnd", 1, -1);
            WdSession.ComCall(hostRange, "Collapse", 0);
            object tables = WdSession.ComGet(doc, "Tables");
            object inner = WdSession.ComCall(tables, "Add", hostRange, 1, 1);
            object hostTables = WdSession.ComGet(host, "Tables");
            int nests = Convert.ToInt32(WdSession.ComGet(hostTables, "Count"));
            if (nests < 1)
            {
                WdSession.ComCall(outer, "Delete");
                return "单元格里没有内表";
            }

            SetLateCell(inner, 1, 1, InnerMark);
            SetLateCell(outer, 2, 1, OuterMark);
            nests = Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(host, "Tables"), "Count"));
            if (nests < 1)
            {
                WdSession.ComCall(outer, "Delete");
                return "写字后内表丢了";
            }

            return null;
        }

        private static string InsertNestedXml(object doc, bool word)
        {
            object content = word
                ? ((Word.Document)doc).Content
                : WdSession.ComGet(doc, "Content");
            int end = Convert.ToInt32(word
                ? ((Word.Range)content).End
                : WdSession.ComGet(content, "End"));
            if (word)
            {
                Word.Range at = ((Word.Document)doc).Range(end - 1, end - 1);
                at.InsertParagraphAfter();
                end = ((Word.Document)doc).Content.End;
                at = ((Word.Document)doc).Range(end - 1, end - 1);
                at.InsertXML(NestedPackage());
            }
            else
            {
                object at = WdSession.ComCall(doc, "Range", end - 1, end - 1);
                WdSession.ComCall(at, "InsertParagraphAfter");
                end = Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(doc, "Content"), "End"));
                at = WdSession.ComCall(doc, "Range", end - 1, end - 1);
                WdSession.ComCall(at, "InsertXML", NestedPackage());
            }

            return null;
        }

        private static string NestedPackage()
        {
            const string inner = "内表字TBX";
            const string outer = "外表字TBX";
            string body =
                "<w:tbl><w:tblPr><w:tblW w:w=\"5000\" w:type=\"dxa\"/></w:tblPr>"
                + "<w:tblGrid><w:gridCol w:w=\"5000\"/></w:tblGrid><w:tr><w:tc>"
                + "<w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>"
                + "<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/></w:tblPr>"
                + "<w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>"
                + "<w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>"
                + "<w:p><w:r><w:t>" + inner + "</w:t></w:r></w:p>"
                + "</w:tc></w:tr></w:tbl><w:p/>"
                + "</w:tc></w:tr><w:tr><w:tc>"
                + "<w:tcPr><w:tcW w:w=\"5000\" w:type=\"dxa\"/></w:tcPr>"
                + "<w:p><w:r><w:t>" + outer + "</w:t></w:r></w:p>"
                + "</w:tc></w:tr></w:tbl>";
            return "<pkg:package xmlns:pkg=\"http://schemas.microsoft.com/office/2006/xmlPackage\">"
                + "<pkg:part pkg:name=\"/_rels/.rels\" pkg:contentType=\"application/vnd.openxmlformats-package.relationships+xml\">"
                + "<pkg:xmlData><Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
                + "</Relationships></pkg:xmlData></pkg:part>"
                + "<pkg:part pkg:name=\"/word/document.xml\" pkg:contentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\">"
                + "<pkg:xmlData><w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>"
                + body
                + "</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>";
        }

        private static Word.Table FindWordTable(Word.Document doc, string needle)
        {
            Word.Table best = null;
            int bestLen = int.MaxValue;
            WalkWordTables(doc.Tables, needle, ref best, ref bestLen, 0);
            return best;
        }

        private static void WalkWordTables(Word.Tables tables, string needle, ref Word.Table best, ref int bestLen, int depth)
        {
            if (tables == null || depth > 4)
            {
                return;
            }

            for (int i = 1; i <= tables.Count; i++)
            {
                Word.Table table = tables[i];
                string text = "";
                try
                {
                    text = table.Range.Text ?? "";
                }
                catch
                {
                    continue;
                }

                if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                {
                    continue;
                }

                ConsiderWordTable(table, needle, ref best, ref bestLen);
                int rows;
                int cols;
                try
                {
                    rows = table.Rows.Count;
                    cols = table.Columns.Count;
                }
                catch
                {
                    continue;
                }

                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        try
                        {
                            Word.Cell cell = table.Cell(r, c);
                            if (cell.Tables.Count > 0)
                            {
                                WalkWordTables(cell.Tables, needle, ref best, ref bestLen, depth + 1);
                            }
                        }
                        catch
                        {
                        }
                    }
                }
            }
        }

        private static void ConsiderWordTable(Word.Table table, string needle, ref Word.Table best, ref int bestLen)
        {
            string text = table.Range.Text ?? "";
            if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
            {
                return;
            }

            int len = table.Range.End - table.Range.Start;
            if (len < bestLen)
            {
                best = table;
                bestLen = len;
            }
        }

        private static object FindLateTable(object doc, string needle)
        {
            object best = null;
            int bestLen = int.MaxValue;
            WalkLateTables(WdSession.ComGet(doc, "Tables"), needle, ref best, ref bestLen, 0);
            return best;
        }

        private static void WalkLateTables(object tables, string needle, ref object best, ref int bestLen, int depth)
        {
            if (tables == null || depth > 4)
            {
                return;
            }

            int count = Convert.ToInt32(WdSession.ComGet(tables, "Count"));
            for (int i = 1; i <= count; i++)
            {
                object table = WdSession.ComCall(tables, "Item", i);
                string text;
                try
                {
                    text = Convert.ToString(WdSession.ComGet(WdSession.ComGet(table, "Range"), "Text")) ?? "";
                }
                catch
                {
                    continue;
                }

                if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
                {
                    continue;
                }

                ConsiderLateTable(table, needle, ref best, ref bestLen);
                int rows;
                int cols;
                try
                {
                    rows = Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(table, "Rows"), "Count"));
                    cols = Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(table, "Columns"), "Count"));
                }
                catch
                {
                    continue;
                }

                for (int r = 1; r <= rows; r++)
                {
                    for (int c = 1; c <= cols; c++)
                    {
                        try
                        {
                            object cell = WdSession.ComCall(table, "Cell", r, c);
                            object nested = WdSession.ComGet(cell, "Tables");
                            if (Convert.ToInt32(WdSession.ComGet(nested, "Count")) > 0)
                            {
                                WalkLateTables(nested, needle, ref best, ref bestLen, depth + 1);
                            }
                        }
                        catch
                        {
                        }
                    }
                }
            }
        }

        private static void ConsiderLateTable(object table, string needle, ref object best, ref int bestLen)
        {
            int start = RangePoint(table, "Start");
            int end = RangePoint(table, "End");
            string text = Convert.ToString(WdSession.ComGet(WdSession.ComGet(table, "Range"), "Text")) ?? "";
            if (text.IndexOf(needle, StringComparison.Ordinal) < 0)
            {
                return;
            }

            int len = end - start;
            if (len < bestLen)
            {
                best = table;
                bestLen = len;
            }
        }

        private static object LateTable(object doc, int index)
        {
            object tables = WdSession.ComGet(doc, "Tables");
            return WdSession.ComCall(tables, "Item", index);
        }

        private static int RangePoint(object table, string point)
        {
            object range = WdSession.ComGet(table, "Range");
            return Convert.ToInt32(WdSession.ComGet(range, point));
        }

        private static bool CoveringWordBookmark(Word.Document doc, Word.Table table, string exceptName, out string name)
        {
            name = null;
            int start = table.Range.Start;
            int end = table.Range.End;
            foreach (Word.Bookmark bookmark in doc.Bookmarks)
            {
                string current = bookmark.Name ?? "";
                if (!current.StartsWith("ewT_", StringComparison.Ordinal) || current == exceptName)
                {
                    continue;
                }

                if (bookmark.Range.Start == start && bookmark.Range.End == end)
                {
                    name = current;
                    return true;
                }
            }

            return false;
        }

        private static bool CoveringLateBookmark(object doc, object table, string exceptName, out string name)
        {
            name = null;
            int start = RangePoint(table, "Start");
            int end = RangePoint(table, "End");
            object bookmarks = WdSession.ComGet(doc, "Bookmarks");
            int count = Convert.ToInt32(WdSession.ComGet(bookmarks, "Count"));
            for (int i = 1; i <= count; i++)
            {
                object bookmark = WdSession.ComCall(bookmarks, "Item", i);
                string current = Convert.ToString(WdSession.ComGet(bookmark, "Name")) ?? "";
                if (!current.StartsWith("ewT_", StringComparison.Ordinal) || current == exceptName)
                {
                    continue;
                }

                object range = WdSession.ComGet(bookmark, "Range");
                int bStart = Convert.ToInt32(WdSession.ComGet(range, "Start"));
                int bEnd = Convert.ToInt32(WdSession.ComGet(range, "End"));
                if (bStart == start && bEnd == end)
                {
                    name = current;
                    return true;
                }
            }

            return false;
        }

        private static int CountWordBookmarks(Word.Document doc, string prefix)
        {
            int count = 0;
            foreach (Word.Bookmark bookmark in doc.Bookmarks)
            {
                if ((bookmark.Name ?? "").StartsWith(prefix, StringComparison.Ordinal))
                {
                    count++;
                }
            }

            return count;
        }

        private static int CountLateBookmarks(object doc, string prefix)
        {
            object bookmarks = WdSession.ComGet(doc, "Bookmarks");
            int count = Convert.ToInt32(WdSession.ComGet(bookmarks, "Count"));
            int found = 0;
            for (int i = 1; i <= count; i++)
            {
                object bookmark = WdSession.ComCall(bookmarks, "Item", i);
                string name = Convert.ToString(WdSession.ComGet(bookmark, "Name")) ?? "";
                if (name.StartsWith(prefix, StringComparison.Ordinal))
                {
                    found++;
                }
            }

            return found;
        }

        private static bool BookmarkExists(Word.Document doc, string name)
        {
            return doc.Bookmarks.Exists(name);
        }

        private static bool LateBookmarkExists(object doc, string name)
        {
            object bookmarks = WdSession.ComGet(doc, "Bookmarks");
            object exists = WdSession.ComCall(bookmarks, "Exists", name);
            return exists is bool flag && flag;
        }

        private static string AssertBookmarkStamp(string log, int tables)
        {
            List<StampHit> hits = ParseStamps(log);
            if (hits.Count == 0)
            {
                return "没有 CollectIdsFromWord " + Tail(log);
            }

            var detail = new StringBuilder();
            for (int i = 0; i < hits.Count; i++)
            {
                StampHit hit = hits[i];
                if (hit.Channel == "bookmark"
                    && hit.Elapsed < 2000
                    && hit.Tables == tables
                    && hit.Reuse == tables
                    && hit.WroteBookmark == 0)
                {
                    continue;
                }

                detail.Append(" elapsed=").Append(hit.Elapsed)
                    .Append(" tables=").Append(hit.Tables)
                    .Append(" channel=").Append(hit.Channel)
                    .Append(" 沿用=").Append(hit.Reuse)
                    .Append(" 写入书签=").Append(hit.WroteBookmark);
            }

            return detail.Length == 0 ? null : detail.ToString();
        }

        private static string AssertTitleStamp(string log)
        {
            List<StampHit> hits = ParseStamps(log);
            if (hits.Count == 0)
            {
                return "没有 CollectIdsFromWord " + Tail(log);
            }

            StampHit hit = hits[hits.Count - 1];
            return hit.Channel == "title" && hit.WroteBookmark == 0 && hit.WroteTitle > 0
                ? null
                : "channel=" + hit.Channel + " 写入Title=" + hit.WroteTitle + " 写入书签=" + hit.WroteBookmark;
        }

        private sealed class StampHit
        {
            public int Elapsed;
            public int Tables;
            public string Channel;
            public int Reuse;
            public int WroteBookmark;
            public int WroteTitle;
        }

        private static List<StampHit> ParseStamps(string text)
        {
            var hits = new List<StampHit>();
            if (string.IsNullOrEmpty(text))
            {
                return hits;
            }

            MatchCollection matches = CollectIdsRegex.Matches(text);
            for (int i = 0; i < matches.Count; i++)
            {
                Match match = matches[i];
                int from = i == 0 ? 0 : matches[i - 1].Index + matches[i - 1].Length;
                string window = text.Substring(from, match.Index - from);
                hits.Add(new StampHit
                {
                    Elapsed = int.Parse(match.Groups[1].Value),
                    Tables = int.Parse(match.Groups[2].Value),
                    Channel = match.Groups[3].Value,
                    Reuse = CountOf(window, "沿用书签"),
                    WroteBookmark = CountOf(window, "写入书签"),
                    WroteTitle = CountOf(window, "写入 Title") + CountOf(window, "沿用Title")
                });
            }

            return hits;
        }

        private static int CountOf(string text, string token)
        {
            if (string.IsNullOrEmpty(text) || string.IsNullOrEmpty(token))
            {
                return 0;
            }

            int count = 0;
            int at = 0;
            while ((at = text.IndexOf(token, at, StringComparison.Ordinal)) >= 0)
            {
                count++;
                at += token.Length;
            }

            return count;
        }

        private static string Tail(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "(空)";
            }

            return text.Length <= 240 ? text.Replace("\r", " ").Replace("\n", " ") : text.Substring(text.Length - 240).Replace("\r", " ").Replace("\n", " ");
        }

        private static void FlushLog()
        {
            try
            {
                DesktopToolPipe.Call("F_get_format_context", new Dictionary<string, object>(), 20000);
            }
            catch
            {
            }
        }

        private static string ReadStampLog(DateTime started)
        {
            FlushLog();
            string text = "";
            for (int i = 0; i < 8; i++)
            {
                text = ReadLogsSince(started);
                if (text.IndexOf("step=CollectIdsFromWord", StringComparison.Ordinal) >= 0)
                {
                    return text;
                }

                Thread.Sleep(250);
            }

            return text;
        }

        private static string ReadLogsSince(DateTime started)
        {
            var sb = new StringBuilder();
            foreach (string dir in LogDirs())
            {
                if (!Directory.Exists(dir))
                {
                    continue;
                }

                foreach (string file in Directory.GetFiles(dir, "*.log"))
                {
                    if (File.GetLastWriteTime(file) < started.AddSeconds(-2))
                    {
                        continue;
                    }

                    sb.Append(FilterSince(ReadFrom(file, 0), started));
                }
            }

            return sb.ToString();
        }

        private static string FilterSince(string text, DateTime started)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }

            var sb = new StringBuilder();
            DateTime floor = started.AddMilliseconds(-500);
            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                if (line.Length < 12 || !DateTime.TryParseExact(
                    line.Substring(0, 12),
                    "HH:mm:ss.fff",
                    System.Globalization.CultureInfo.InvariantCulture,
                    System.Globalization.DateTimeStyles.None,
                    out DateTime clock))
                {
                    continue;
                }

                DateTime when = floor.Date.Add(clock.TimeOfDay);
                if (when < floor)
                {
                    continue;
                }

                sb.AppendLine(line);
            }

            return sb.ToString();
        }

        private static string ReadFrom(string file, long start)
        {
            try
            {
                using (var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
                {
                    if (start < 0 || start > stream.Length)
                    {
                        start = 0;
                    }

                    stream.Seek(start, SeekOrigin.Begin);
                    using (var reader = new StreamReader(stream, Encoding.UTF8))
                    {
                        return reader.ReadToEnd();
                    }
                }
            }
            catch
            {
                return "";
            }
        }

        private static IEnumerable<string> LogDirs()
        {
            string root = RepoRoot();
            if (root == null)
            {
                yield break;
            }

            yield return Path.Combine(root, @"EasyWriteClient\Desktop\bin\logs");
            yield return Path.Combine(root, @"EasyWriteClient\Desktop\bin\Debug\net472\logs");
        }

        private static string RepoRoot()
        {
            DirectoryInfo dir = new DirectoryInfo(AppDomain.CurrentDomain.BaseDirectory);
            while (dir != null)
            {
                if (File.Exists(Path.Combine(dir.FullName, @"EasyWriteClient\Desktop\EasyWriteClient.Desktop.csproj")))
                {
                    return dir.FullName;
                }

                dir = dir.Parent;
            }

            return null;
        }

        private static void Close(WdSession session, string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return;
            }

            try
            {
                session.CloseDocByPath(path);
            }
            catch
            {
            }

            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
            }
        }

        private static bool Legal(string id)
        {
            return !string.IsNullOrEmpty(id)
                && Regex.IsMatch(id, @"^T_[A-Za-z0-9]+$")
                && id.IndexOf('/') < 0
                && id.IndexOf('+') < 0;
        }

        private static bool AllLegal(List<string> ids)
        {
            for (int i = 0; i < ids.Count; i++)
            {
                if (!Legal(ids[i]))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool Same(List<string> left, List<string> right)
        {
            if (left == null || right == null || left.Count != right.Count)
            {
                return false;
            }

            for (int i = 0; i < left.Count; i++)
            {
                if (left[i] != right[i])
                {
                    return false;
                }
            }

            return true;
        }

        private static bool ContainsAll(List<string> hay, List<string> needles)
        {
            var set = new HashSet<string>(hay);
            for (int i = 0; i < needles.Count; i++)
            {
                if (!set.Contains(needles[i]))
                {
                    return false;
                }
            }

            return true;
        }

        private static bool Overlaps(List<string> left, List<string> right)
        {
            var set = new HashSet<string>(right);
            for (int i = 0; i < left.Count; i++)
            {
                if (set.Contains(left[i]))
                {
                    return true;
                }
            }

            return false;
        }

        private static List<string> Except(List<string> after, List<string> before)
        {
            var set = new HashSet<string>(before);
            var fresh = new List<string>();
            for (int i = 0; i < after.Count; i++)
            {
                if (!set.Contains(after[i]))
                {
                    fresh.Add(after[i]);
                }
            }

            return fresh;
        }

        private static string Join(List<string> ids)
        {
            return ids == null ? "" : string.Join(",", ids.ToArray());
        }

        private static string NestedStr(ToolResult result, string parent, string child)
        {
            Dictionary<string, object> data = WdSession.Data(result);
            if (data == null || !data.ContainsKey(parent) || data[parent] == null)
            {
                return "";
            }

            object raw = data[parent];
            var nested = raw as Dictionary<string, object>;
            if (nested == null && raw is Newtonsoft.Json.Linq.JObject jo)
            {
                nested = jo.ToObject<Dictionary<string, object>>();
            }

            if (nested == null || !nested.ContainsKey(child) || nested[child] == null)
            {
                return "";
            }

            return Convert.ToString(nested[child]) ?? "";
        }

        private static void Case(TestRun run, string id, Func<string> body)
        {
            if (Only != null && !Only.Contains(id))
            {
                return;
            }

            try
            {
                string error = body();
                if (error == null)
                {
                    run.CaseOk(id);
                }
                else
                {
                    run.CaseFail(id, error);
                }
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.Message);
            }
        }

        private static HashSet<string> Pick(string filter)
        {
            if (string.IsNullOrWhiteSpace(filter)
                || filter.Equals("tbx", StringComparison.OrdinalIgnoreCase)
                || filter.Equals("tbx-", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            var picked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string part in filter.Split(','))
            {
                string id = part.Trim();
                if (id.StartsWith("tbx-", StringComparison.OrdinalIgnoreCase))
                {
                    picked.Add(id);
                }
            }

            return picked.Count == 0 ? null : picked;
        }
    }
}
