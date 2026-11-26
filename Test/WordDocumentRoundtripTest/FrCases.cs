using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using WordAddIn1;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 句段分片先 Font.Reset 再套写明的键；几何码整格不 Reset。
    /// 对照 docs/测试/word测试/写字先Reset再套指明格式。
    /// </summary>
    internal static class FrCases
    {
        public const int Target = 9;

        private static readonly string[] Ids =
        {
            "fr-super-head", "fr-super-cite", "fr-super-tail", "fr-yellow",
            "fr-font-style",
            "fr-geo-keep", "fr-geo-plain",
            "fr-apply-keep",
            "fr-no-quit"
        };

        private const string Head = "误报较多";
        private const string Cite = "[1]";
        private const string Tail = "张敏和陈涛采用模型";
        private const string KeepText = "格内仍上标。";
        private const string PlainText = "格内无上标。";

        public static string IdFilter = "fr-";

        public static int Count(string filter)
        {
            int n = 0;
            foreach (string id in Ids)
            {
                if (Want(id, filter))
                {
                    n++;
                }
            }

            return n;
        }

        public static void Run(
            TestRun run,
            string host,
            string filter,
            int wordBefore,
            int wpsBefore,
            bool wordWinBefore,
            bool wpsWinBefore)
        {
            IdFilter = string.IsNullOrEmpty(filter) ? "fr-" : filter;
            var s = new WdSession(host);
            string warm = Warm(s);
            var paths = new List<string>();
            try
            {
                if (Want("fr-super-head") || Want("fr-super-cite") || Want("fr-super-tail")
                    || Want("fr-yellow") || Want("fr-font-style") || Want("fr-apply-keep"))
                {
                    if (!Open(s, "原句甲。\r楷体句。\r加粗套用句。", out string path, out string id))
                    {
                        FailWanted(run, "铺稿失败", "fr-super-head", "fr-super-cite", "fr-super-tail", "fr-yellow", "fr-font-style", "fr-apply-keep");
                    }
                    else
                    {
                        paths.Add(path);
                        if (!s.PaintNeedle(path, "加粗套用句。", 0, Font("Bold", -1), null))
                        {
                            FailWanted(run, "COM 铺加粗失败", "fr-apply-keep");
                        }
                        else
                        {
                            RunApply(run, s, id);
                        }

                        RunSuper(run, s, id);
                        RunFont(run, s, id);
                    }
                }

                if (Want("fr-geo-keep"))
                {
                    RunGeo(run, s, paths, "fr-geo-keep", KeepText, paintSuperscript: true);
                }

                if (Want("fr-geo-plain"))
                {
                    RunGeo(run, s, paths, "fr-geo-plain", PlainText, paintSuperscript: false);
                }

                RunNoQuit(run, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
            }
            finally
            {
                foreach (string path in paths)
                {
                    s.CloseDocByPath(path);
                }

                if (!string.IsNullOrEmpty(warm))
                {
                    s.CloseDocByPath(warm);
                }
            }
        }

        private static void RunSuper(TestRun run, WdSession s, string id)
        {
            if (!Want("fr-super-head") && !Want("fr-super-cite") && !Want("fr-super-tail") && !Want("fr-yellow"))
            {
                return;
            }

            string code = Code(s, id, "原句甲。");
            ToolResult wr = Replace(s, id, code, new[]
            {
                Piece(Head, Song()),
                Piece(Cite, Mark(Song(), "is_superscript")),
                Piece("。" + Tail + "。", Song())
            });
            if (!OkWrite(run, wr, "fr-super-head", "fr-super-cite", "fr-super-tail", "fr-yellow"))
            {
                return;
            }

            JObject head = Find(Runs(s, id, Head), Head);
            JObject cite = Find(Runs(s, id, Cite), Cite);
            JObject tail = Find(Runs(s, id, Tail), Tail);
            Check(run, "fr-super-head", Off(head, "is_superscript"), Dump(head));
            Check(run, "fr-super-cite", On(cite, "is_superscript"), Dump(cite));
            Check(run, "fr-super-tail", Off(tail, "is_superscript"), Dump(tail));
            Check(run, "fr-yellow", Contains(Str(head, "highlight_color_index"), "Yellow"), Dump(head));
        }

        private static void RunFont(TestRun run, WdSession s, string id)
        {
            if (!Want("fr-font-style"))
            {
                return;
            }

            string code = Code(s, id, "楷体句。");
            var kai = new Dictionary<string, object>
            {
                ["font_name"] = "楷体",
                ["font_size"] = 16
            };
            ToolResult wr = Replace(s, id, code, new[]
            {
                Piece("楷体前", kai),
                Piece("楷体后。", new Dictionary<string, object> { ["is_bold"] = false })
            });
            if (!OkWrite(run, wr, "fr-font-style"))
            {
                return;
            }

            JObject tail = Find(Runs(s, id, "楷体后"), "楷体后");
            string name = Str(tail, "font_name");
            int size = Num(tail, "font_size");
            bool keptKai = (Contains(name, "楷") || Contains(name, "Kai")) && size >= 15 && size <= 17;
            Check(run, "fr-font-style", !keptKai, Dump(tail));
        }

        private static void RunApply(TestRun run, WdSession s, string id)
        {
            if (!Want("fr-apply-keep"))
            {
                return;
            }

            string code = Code(s, id, "加粗套用句。");
            ToolResult wr = s.ApplyDocumentFormat(new Dictionary<string, object>
            {
                ["channel_id"] = id,
                ["target_codes"] = code,
                ["char_format"] = new Dictionary<string, object> { ["is_superscript"] = true }
            });
            if (!OkWrite(run, wr, "fr-apply-keep"))
            {
                return;
            }

            JObject cf = Find(Runs(s, id, "加粗套用句"), "加粗套用句");
            Check(run, "fr-apply-keep", On(cf, "is_superscript") && On(cf, "is_bold"), Dump(cf));
        }

        private static void RunGeo(
            TestRun run,
            WdSession s,
            List<string> paths,
            string caseId,
            string written,
            bool paintSuperscript)
        {
            if (!PlantEmpty(s, out string path, out string id, out string geo))
            {
                Check(run, caseId, false, "铺真空格失败");
                return;
            }

            paths.Add(path);
            if (paintSuperscript && !s.PaintFirstEmptyCellSuperscript(path))
            {
                Check(run, caseId, false, "COM 没铺上格内上标");
                return;
            }

            ToolResult wr = s.ProcessActions(id, new List<Dictionary<string, object>>
            {
                new Dictionary<string, object>
                {
                    ["type"] = "replace",
                    ["detail"] = new Dictionary<string, object>
                    {
                        ["original"] = new Dictionary<string, object> { ["codes"] = geo },
                        ["new"] = written,
                        ["format"] = new Dictionary<string, object>
                        {
                            ["char_format"] = Song()
                        }
                    }
                }
            });
            if (wr == null || !wr.Success)
            {
                Check(run, caseId, false, wr == null ? "null" : (wr.Error ?? "写入失败"));
                return;
            }

            JObject cf = Find(Runs(s, id, written.TrimEnd('。')), written.TrimEnd('。'));
            bool song = (Contains(Str(cf, "font_name"), "宋") || Contains(Str(cf, "font_name"), "SimSun"))
                && Num(cf, "font_size") == 12;
            bool yellow = Contains(Str(cf, "highlight_color_index"), "Yellow");
            bool superOk = paintSuperscript ? On(cf, "is_superscript") : Off(cf, "is_superscript");
            Check(run, caseId, song && yellow && superOk, Dump(cf));
        }

        private static bool PlantEmpty(WdSession s, out string path, out string id, out string geo)
        {
            path = s.NewDocxPath();
            id = null;
            geo = "";
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                return false;
            }

            id = WdSession.Str(opened, "channel_id");
            s.ActivateDoc(path);
            string xml = WmCases.WriteXml(
                "<TableConfig><General><TableFontColor>000000</TableFontColor></General><Table><Properties><ColWidths><float>120</float><float>180</float></ColWidths></Properties><Data>"
                + "<tr><td>题目</td><td></td></tr>"
                + "</Data></Table></TableConfig>");
            ToolResult created = s.CreateTableFromXml(WmCases.CreateArgs(id, xml));
            try
            {
                File.Delete(xml);
            }
            catch
            {
            }

            if (!created.Success)
            {
                s.CloseDocByPath(path);
                return false;
            }

            ToolResult got = s.GetContent(id);
            string body = got.Success ? WdSession.Str(got, "document_content") : "";
            Match m = Regex.Match(body ?? "", @"\[(T_[0-9A-Za-z]+_r[0-9]+_c[0-9]+)-start\]");
            if (!m.Success)
            {
                s.CloseDocByPath(path);
                return false;
            }

            geo = m.Groups[1].Value;
            return true;
        }

        private static void RunNoQuit(
            TestRun run,
            int wordBefore,
            int wpsBefore,
            bool wordWinBefore,
            bool wpsWinBefore)
        {
            if (!Want("fr-no-quit"))
            {
                return;
            }

            bool wordOk = OfficeAlive.NotQuit("WINWORD", wordBefore, wordWinBefore, out string wordDetail);
            bool wpsOk = OfficeAlive.NotQuit("wps", wpsBefore, wpsWinBefore, out string wpsDetail);
            Check(run, "fr-no-quit", wordOk && wpsOk, wordDetail + " " + wpsDetail);
        }

        private static bool Open(WdSession s, string plain, out string path, out string id)
        {
            path = s.NewDocxPath();
            id = null;
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                return false;
            }

            id = WdSession.Str(opened, "channel_id");
            return s.TypePlain(path, plain);
        }

        private static string Warm(WdSession s)
        {
            if (!s.IsWps)
            {
                return null;
            }

            string path = s.NewDocxPath();
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                return null;
            }

            s.ActivateDoc(path);
            s.GetContent(WdSession.Str(opened, "channel_id"));
            return path;
        }

        private static ToolResult Replace(WdSession s, string id, string code, Dictionary<string, object>[] pieces)
        {
            if (string.IsNullOrEmpty(code))
            {
                return new ToolResult { Success = false, Error = "抄不到 S_" };
            }

            return s.ProcessActions(id, new List<Dictionary<string, object>>
            {
                new Dictionary<string, object>
                {
                    ["type"] = "replace",
                    ["detail"] = new Dictionary<string, object>
                    {
                        ["original"] = new Dictionary<string, object> { ["codes"] = code },
                        ["new"] = new List<Dictionary<string, object>>(pieces)
                    }
                }
            });
        }

        private static Dictionary<string, object> Piece(string text, Dictionary<string, object> format)
        {
            return new Dictionary<string, object>
            {
                ["text"] = text,
                ["format"] = new Dictionary<string, object> { ["char_format"] = format }
            };
        }

        private static Dictionary<string, object> Song()
        {
            return new Dictionary<string, object>
            {
                ["font_name"] = "宋体",
                ["font_size"] = 12
            };
        }

        private static Dictionary<string, object> Mark(Dictionary<string, object> format, string key)
        {
            format[key] = true;
            return format;
        }

        private static Dictionary<string, object> Font(string key, object value)
        {
            return new Dictionary<string, object> { [key] = value };
        }

        private static string Code(WdSession s, string id, string sentence)
        {
            ToolResult got = s.GetContent(id);
            string body = got.Success ? WdSession.Str(got, "document_content") : "";
            int at = body.IndexOf(sentence, StringComparison.Ordinal);
            if (at < 0)
            {
                return "";
            }

            int mark = body.LastIndexOf("[S_", at, StringComparison.Ordinal);
            if (mark < 0)
            {
                return "";
            }

            Match m = Regex.Match(body.Substring(mark), @"\[S_([0-9a-zA-Z]{5})-start\]");
            return m.Success ? "S_" + m.Groups[1].Value : "";
        }

        private static JArray Runs(WdSession s, string id, string needle)
        {
            string code = Code(s, id, needle);
            JObject entry = null;
            if (!string.IsNullOrEmpty(code))
            {
                ToolResult got = s.GetFormatContext(new Dictionary<string, object>
                {
                    ["channel_id"] = id,
                    ["target_codes"] = code
                });
                JObject data = Data(got);
                JArray entries = data == null ? null : data["entries"] as JArray;
                if (entries != null && entries.Count > 0)
                {
                    entry = entries[0] as JObject;
                }
            }

            JArray runs = entry == null ? null : entry["runs"] as JArray;
            if (runs != null && runs.Count > 0)
            {
                return runs;
            }

            var one = new JObject();
            one["text"] = entry == null ? "" : (entry["text"] ?? entry["text_preview"] ?? "").ToString();
            one["char_format"] = entry == null ? new JObject() : (entry["char_format"] ?? new JObject());
            return new JArray(one);
        }

        private static JObject Find(JArray runs, string needle)
        {
            if (runs == null)
            {
                return null;
            }

            foreach (JToken token in runs)
            {
                JObject item = token as JObject;
                string text = item == null ? "" : (item["text"] ?? "").ToString();
                if (text.IndexOf(needle, StringComparison.Ordinal) >= 0)
                {
                    return item["char_format"] as JObject;
                }
            }

            return null;
        }

        private static bool On(JObject cf, string key)
        {
            if (cf == null || cf[key] == null || cf[key].Type == JTokenType.Null)
            {
                return false;
            }

            JToken token = cf[key];
            if (token.Type == JTokenType.Boolean)
            {
                return token.Value<bool>();
            }

            return bool.TryParse(token.ToString(), out bool parsed) && parsed;
        }

        private static bool Off(JObject cf, string key)
        {
            return cf != null && cf[key] != null && cf[key].Type != JTokenType.Null && !On(cf, key);
        }

        private static string Str(JObject cf, string key)
        {
            if (cf == null || cf[key] == null || cf[key].Type == JTokenType.Null)
            {
                return "";
            }

            return cf[key].ToString();
        }

        private static int Num(JObject cf, string key)
        {
            if (cf == null || cf[key] == null)
            {
                return int.MinValue;
            }

            try
            {
                return (int)Math.Round(cf[key].Value<double>());
            }
            catch
            {
                return int.TryParse(cf[key].ToString(), out int n) ? n : int.MinValue;
            }
        }

        private static bool Contains(string text, string needle)
        {
            return !string.IsNullOrEmpty(text)
                && text.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static JObject Data(ToolResult result)
        {
            if (result == null || result.Data == null)
            {
                return null;
            }

            try
            {
                return JObject.Parse(JsonConvert.SerializeObject(result.Data));
            }
            catch
            {
                return null;
            }
        }

        private static string Dump(JToken token)
        {
            return token == null ? "空" : token.ToString(Formatting.None);
        }

        private static bool OkWrite(TestRun run, ToolResult wr, params string[] ids)
        {
            if (wr != null && wr.Success)
            {
                return true;
            }

            string reason = wr == null ? "null" : (wr.Error ?? "失败");
            foreach (string id in ids)
            {
                if (Want(id))
                {
                    run.CaseFail(id, reason);
                }
            }

            return false;
        }

        private static void FailWanted(TestRun run, string reason, params string[] ids)
        {
            foreach (string id in ids)
            {
                if (Want(id))
                {
                    run.CaseFail(id, reason);
                }
            }
        }

        private static void Check(TestRun run, string id, bool ok, string reason)
        {
            if (!Want(id))
            {
                return;
            }

            if (ok)
            {
                run.CaseOk(id);
            }
            else
            {
                run.CaseFail(id, reason ?? "");
            }
        }

        private static bool Want(string id)
        {
            return Want(id, IdFilter);
        }

        private static bool Want(string id, string filter)
        {
            if (string.IsNullOrEmpty(filter) || filter == "fr" || filter == "fr-")
            {
                return true;
            }

            return id.StartsWith(filter, StringComparison.OrdinalIgnoreCase);
        }
    }
}
