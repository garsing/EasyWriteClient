using System;
using System.Collections.Generic;
using WordAddIn1;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    /// <summary>目录更新改走样式。对照 docs/测试/word测试/目录更新改走样式。前缀 tys-。不进 tu-。</summary>
    internal static class TysCases
    {
        public const int Target = 8;

        private static readonly string[] HeadingNames = { "标题 1", "heading 1", "Heading 1" };
        private static readonly string[] TocNames = { "目录 1", "TOC 1" };

        private static HashSet<string> Only;

        public static void Run(TestRun run, string host, string filter)
        {
            Only = Pick(filter);
            if (Only != null)
            {
                run.TotalTarget = Only.Count;
            }

            var session = new WdSession(host);
            Case(run, "tys-insert-style", () => InsertStyle(session));
            Case(run, "tys-insert-shared", () => InsertShared(session));
            Case(run, "tys-update-cover", () => UpdateCover(session));
            Case(run, "tys-update-regen", () => UpdateRegen(session));
            Case(run, "tys-reset", () => ResetStyle(session));
            Case(run, "tys-get-layers", () => GetLayers(session));
            Case(run, "tys-get-first", () => GetFirst(session));
            Case(run, "tys-partial", () => PartialKey(session));
        }

        private static string InsertStyle(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null,
                    "<toc><format><level n=\"1\"><font font_size=\"16\"/></level></format></toc>", "start");
                if (inserted == null || !inserted.Success)
                {
                    return inserted == null ? "没有回包" : inserted.Error;
                }

                float style = ReadStyleSize(session, path);
                float seen = ReadResultSize(session, path, 1, 1);
                SetStyleSize(session, path, 11f);
                float followed = ReadResultSize(session, path, 1, 1);
                return Near(style, 16f) && Near(seen, 16f) && Near(followed, 11f)
                    ? null
                    : "样式=" + style + " 结果=" + seen + " 改样式后=" + followed;
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string InsertShared(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult first = Toc(channel, "insert", null, null, "start");
                ToolResult second = Toc(channel, "insert", null, null, "start");
                string id = WdSession.Str(first, "toc_id");
                if (!first.Success || !second.Success || id.Length == 0)
                {
                    return "插入两份失败 " + (first.Error ?? second.Error ?? "");
                }

                ToolResult updated = Toc(channel, "update", id,
                    "<toc><format><level n=\"1\"><font font_size=\"18\"/></level></format></toc>", null);
                float style = ReadStyleSize(session, path);
                float a = ReadResultSize(session, path, 1, 1);
                float b = ReadResultSize(session, path, 2, 1);
                return updated.Success && Near(style, 18f) && Near(a, 18f) && Near(b, 18f)
                    ? null
                    : "样式=" + style + " 第一份=" + a + " 第二份=" + b + " " + (updated.Error ?? "");
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string UpdateCover(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null, null, "start");
                string id = WdSession.Str(inserted, "toc_id");
                if (!inserted.Success || !SetResultSize(session, path, 1, 1, 22f))
                {
                    return "铺直接字号失败 " + (inserted.Error ?? "");
                }

                ToolResult updated = Toc(channel, "update", id,
                    "<toc><format><level n=\"1\"><font font_size=\"16\"/></level></format></toc>", null);
                float style = ReadStyleSize(session, path);
                float seen = ReadResultSize(session, path, 1, 1);
                string xml = WdSession.Str(Toc(channel, "get", id, null, null), "xml");
                return updated.Success && Near(style, 16f) && Near(seen, 22f) && xml.Contains("<levels>1-3</levels>")
                    ? null
                    : "样式=" + style + " 结果=" + seen + " " + xml;
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string UpdateRegen(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null, null, "start");
                string id = WdSession.Str(inserted, "toc_id");
                if (!inserted.Success || !SetResultSize(session, path, 1, 1, 22f))
                {
                    return "铺直接字号失败";
                }

                ToolResult updated = Toc(channel, "update", id, "<toc><content><levels>1-1</levels></content></toc>", null);
                float seen = ReadResultSize(session, path, 1, 1);
                string xml = WdSession.Str(Toc(channel, "get", id, null, null), "xml");
                return updated.Success && !Near(seen, 22f) && xml.Contains("<levels>1-1</levels>")
                    ? null
                    : "结果=" + seen + " " + xml;
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string ResetStyle(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null,
                    "<toc><format><level n=\"1\"><font font_size=\"20\"/></level></format></toc>", "start");
                string id = WdSession.Str(inserted, "toc_id");
                if (!inserted.Success || !SetResultSize(session, path, 1, 1, 22f))
                {
                    return "铺直接字号失败";
                }

                float blank = ReadBlankStyleSize(session, path);
                ToolResult reset = Toc(channel, "reset", id, null, null);
                float style = ReadStyleSize(session, path);
                float seen = ReadResultSize(session, path, 1, 1);
                string xml = WdSession.Str(Toc(channel, "get", id, null, null), "xml");
                return reset.Success && blank > 0 && Near(style, blank) && !Near(style, 20f)
                    && Near(seen, 22f) && xml.Contains("<levels>1-3</levels>")
                    ? null
                    : "自带=" + blank + " 样式=" + style + " 结果=" + seen + " " + xml;
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string GetLayers(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null, null, "start");
                string id = WdSession.Str(inserted, "toc_id");
                string xml = WdSession.Str(Toc(channel, "get", id, null, null), "xml");
                bool layers = xml.Contains("<level n=\"1\">")
                    && xml.Contains("<font")
                    && xml.Contains("<direct")
                    && xml.Contains("<style")
                    && xml.Contains("<final")
                    && xml.Contains("<paragraph")
                    && xml.Contains("paragraph_style");
                return inserted.Success && layers && xml.IndexOf("n=\"9\"", StringComparison.Ordinal) < 0
                    ? null
                    : xml;
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string GetFirst(WdSession session)
        {
            if (!Open(session, "第一章标题\r第二章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 2))
            {
                return "铺不出两级标题";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null, null, "start");
                string id = WdSession.Str(inserted, "toc_id");
                if (!inserted.Success || !SetResultSize(session, path, 1, 2, 28f))
                {
                    return "铺第二条直接字号失败";
                }

                ToolResult got = Toc(channel, "get", id, null, null);
                string xml = WdSession.Str(got, "xml");
                return got.Success && xml.Contains("<level n=\"1\">") && xml.IndexOf("28", StringComparison.Ordinal) < 0
                    ? null
                    : (got.Success ? xml : (got.Error ?? "get 失败"));
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static string PartialKey(WdSession session)
        {
            if (!Open(session, "第一章标题\r正文停留。", out string path, out string channel) || !StyleHeadings(session, path, 1))
            {
                return "铺不出带标题的临时稿";
            }

            try
            {
                ToolResult inserted = Toc(channel, "insert", null,
                    "<toc><format><level n=\"1\"><font font_size=\"16\"/></level></format></toc>", "start");
                string id = WdSession.Str(inserted, "toc_id");
                ToolResult updated = Toc(channel, "update", id,
                    "<toc><format><level n=\"1\"><font is_bold=\"true\"/></level></format></toc>", null);
                float style = ReadStyleSize(session, path);
                bool bold = ReadStyleBold(session, path);
                return inserted.Success && updated.Success && Near(style, 16f) && bold
                    ? null
                    : "样式=" + style + " 加粗=" + bold + " " + (updated.Error ?? "");
            }
            finally
            {
                session.CloseDocByPath(path);
            }
        }

        private static ToolResult Toc(string channel, string action, string tocId, string xml, string at)
        {
            var args = new Dictionary<string, object>();
            if (!string.IsNullOrEmpty(channel))
            {
                args["channel_id"] = channel;
            }

            if (action != null)
            {
                args["action"] = action;
            }

            if (!string.IsNullOrEmpty(tocId))
            {
                args["toc_id"] = tocId;
            }

            if (xml != null)
            {
                args["xml"] = xml;
            }

            if (!string.IsNullOrEmpty(at))
            {
                args["at"] = at;
            }

            return DesktopToolPipe.Call("F_toc", args);
        }

        private static bool Open(WdSession session, string plain, out string path, out string channel)
        {
            path = session.NewDocxPath();
            channel = null;
            ToolResult opened = session.Open(path, true, session.App);
            if (opened == null || !opened.Success)
            {
                return false;
            }

            channel = WdSession.Str(opened, "channel_id");
            return channel.Length > 0 && session.TypePlain(path, plain);
        }

        private static bool StyleHeadings(WdSession session, string path, int count)
        {
            if (session.IsWps)
            {
                return session.TryWpsDoc(path, doc =>
                {
                    object styles = WdSession.ComGet(doc, "Styles");
                    object style = null;
                    foreach (string name in HeadingNames)
                    {
                        try
                        {
                            style = WdSession.ComCall(styles, "Item", name);
                            if (style != null)
                            {
                                break;
                            }
                        }
                        catch (Exception)
                        {
                            style = null;
                        }
                    }

                    if (style == null)
                    {
                        return false;
                    }

                    object paragraphs = WdSession.ComGet(doc, "Paragraphs");
                    for (int i = 1; i <= count; i++)
                    {
                        object paragraph = WdSession.ComCall(paragraphs, "Item", i);
                        if (paragraph == null)
                        {
                            return false;
                        }

                        WdSession.ComSet(paragraph, "Style", style);
                    }

                    return true;
                });
            }

            return session.OnWordDoc(path, doc =>
            {
                if (doc.Paragraphs.Count < count)
                {
                    return false;
                }

                foreach (string name in HeadingNames)
                {
                    try
                    {
                        object style = doc.Styles[name];
                        for (int i = 1; i <= count; i++)
                        {
                            doc.Paragraphs[i].set_Style(ref style);
                        }

                        return true;
                    }
                    catch (Exception)
                    {
                    }
                }

                return false;
            });
        }

        private static float ReadStyleSize(WdSession session, string path)
        {
            float found = 0;
            WithStyles(session, path, (style, _) =>
            {
                found = Convert.ToSingle(session.IsWps ? WdSession.ComGet(WdSession.ComGet(style, "Font"), "Size") : ((Word.Style)style).Font.Size);
                return true;
            });
            return found;
        }

        private static bool ReadStyleBold(WdSession session, string path)
        {
            bool bold = false;
            WithStyles(session, path, (style, _) =>
            {
                int value = session.IsWps
                    ? Convert.ToInt32(WdSession.ComGet(WdSession.ComGet(style, "Font"), "Bold"))
                    : ((Word.Style)style).Font.Bold;
                bold = value != 0;
                return true;
            });
            return bold;
        }

        private static bool SetStyleSize(WdSession session, string path, float size)
        {
            return WithStyles(session, path, (style, _) =>
            {
                if (session.IsWps)
                {
                    WdSession.ComSet(WdSession.ComGet(style, "Font"), "Size", size);
                }
                else
                {
                    ((Word.Style)style).Font.Size = size;
                }

                return true;
            });
        }

        private static float ReadBlankStyleSize(WdSession session, string path)
        {
            float found = 0;
            if (session.IsWps)
            {
                session.TryWpsDoc(path, doc =>
                {
                    object app = WdSession.ComGet(doc, "Application");
                    object docs = WdSession.ComGet(app, "Documents");
                    object blank = WdSession.ComCall(docs, "Add");
                    try
                    {
                        object styles = WdSession.ComGet(blank, "Styles");
                        foreach (string name in TocNames)
                        {
                            try
                            {
                                object style = WdSession.ComCall(styles, "Item", name);
                                found = Convert.ToSingle(WdSession.ComGet(WdSession.ComGet(style, "Font"), "Size"));
                                if (found > 0)
                                {
                                    return true;
                                }
                            }
                            catch (Exception)
                            {
                            }
                        }

                        return false;
                    }
                    finally
                    {
                        WdSession.ComCall(blank, "Close", false);
                    }
                });
                return found;
            }

            session.OnWordDoc(path, doc =>
            {
                Word.Document blank = doc.Application.Documents.Add();
                try
                {
                    try
                    {
                        blank.ActiveWindow.Visible = false;
                    }
                    catch (Exception)
                    {
                    }

                    foreach (string name in TocNames)
                    {
                        try
                        {
                            found = blank.Styles[name].Font.Size;
                            if (found > 0)
                            {
                                return true;
                            }
                        }
                        catch (Exception)
                        {
                        }
                    }

                    return false;
                }
                finally
                {
                    blank.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
            });
            return found;
        }

        private static float ReadResultSize(WdSession session, string path, int fieldIndex, int paragraphIndex)
        {
            float found = 0;
            WithResult(session, path, fieldIndex, paragraphIndex, range =>
            {
                found = session.IsWps
                    ? Convert.ToSingle(WdSession.ComGet(WdSession.ComGet(range, "Font"), "Size"))
                    : ((Word.Range)range).Font.Size;
                return true;
            });
            return found;
        }

        private static bool SetResultSize(WdSession session, string path, int fieldIndex, int paragraphIndex, float size)
        {
            return WithResult(session, path, fieldIndex, paragraphIndex, range =>
            {
                if (session.IsWps)
                {
                    WdSession.ComSet(WdSession.ComGet(range, "Font"), "Size", size);
                }
                else
                {
                    ((Word.Range)range).Font.Size = size;
                }

                return true;
            });
        }

        private static bool WithStyles(WdSession session, string path, Func<object, bool, bool> action)
        {
            if (session.IsWps)
            {
                return session.TryWpsDoc(path, doc =>
                {
                    object styles = WdSession.ComGet(doc, "Styles");
                    foreach (string name in TocNames)
                    {
                        try
                        {
                            object style = WdSession.ComCall(styles, "Item", name);
                            if (style != null && action(style, true))
                            {
                                return true;
                            }
                        }
                        catch (Exception)
                        {
                        }
                    }

                    return false;
                });
            }

            return session.OnWordDoc(path, doc =>
            {
                foreach (string name in TocNames)
                {
                    try
                    {
                        if (action(doc.Styles[name], false))
                        {
                            return true;
                        }
                    }
                    catch (Exception)
                    {
                    }
                }

                return false;
            });
        }

        private static bool WithResult(WdSession session, string path, int fieldIndex, int paragraphIndex, Func<object, bool> action)
        {
            if (session.IsWps)
            {
                return session.TryWpsDoc(path, doc =>
                {
                    object fields = WdSession.ComGet(doc, "Fields");
                    int count = Convert.ToInt32(WdSession.ComGet(fields, "Count"));
                    int seen = 0;
                    for (int i = 1; i <= count; i++)
                    {
                        object field = WdSession.ComCall(fields, "Item", i);
                        int type = Convert.ToInt32(WdSession.ComGet(field, "Type"));
                        if (type != (int)Word.WdFieldType.wdFieldTOC)
                        {
                            continue;
                        }

                        seen++;
                        if (seen != fieldIndex)
                        {
                            continue;
                        }

                        object result = WdSession.ComGet(field, "Result");
                        object paragraphs = WdSession.ComGet(result, "Paragraphs");
                        object paragraph = WdSession.ComCall(paragraphs, "Item", paragraphIndex);
                        object range = WdSession.ComGet(paragraph, "Range");
                        return action(range);
                    }

                    return false;
                });
            }

            return session.OnWordDoc(path, doc =>
            {
                int seen = 0;
                foreach (Word.Field field in doc.Fields)
                {
                    if (field.Type != Word.WdFieldType.wdFieldTOC)
                    {
                        continue;
                    }

                    seen++;
                    if (seen != fieldIndex)
                    {
                        continue;
                    }

                    Word.Range range = field.Result.Paragraphs[paragraphIndex].Range;
                    return action(range);
                }

                return false;
            });
        }

        private static bool Near(float actual, float expect)
        {
            return actual > 0 && Math.Abs(actual - expect) < 0.6f;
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
                || filter.Equals("tys", StringComparison.OrdinalIgnoreCase)
                || filter.Equals("tys-", StringComparison.OrdinalIgnoreCase))
            {
                return null;
            }

            var picked = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string part in filter.Split(','))
            {
                string id = part.Trim();
                if (id.Length > 0)
                {
                    picked.Add(id);
                }
            }

            return picked.Count == 0 ? null : picked;
        }
    }
}
