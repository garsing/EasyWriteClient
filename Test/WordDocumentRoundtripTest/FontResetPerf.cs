using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;
using WordAddIn1;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 临时表上对比：17 个关掉的开关，和 Font.Reset 再写宋体、12 磅、浅黄。
    /// 不保存、不退出用户已经打开的 Word。
    /// </summary>
    internal static class FontResetPerf
    {
        public static int ShowSuperscript()
        {
            Word.Application app = null;
            try
            {
                app = Attach(out _);
                if (app == null)
                {
                    Console.WriteLine("连不上 Word");
                    return 1;
                }

                app.Visible = true;
                app.ScreenUpdating = true;
                Word.Document doc = app.Documents.Add();
                Word.Range start = doc.Range(0, 0);
                start.Text =
                    "两行都是先写正文，再插入上标 [1]，再插入后文。后文只指定宋体、12 磅，没有写关掉上标。\r"
                    + "一、不 Reset\r"
                    + "占位一\r"
                    + "二、后文这一片先 Font.Reset，再写宋体、12 磅和浅黄\r"
                    + "占位二\r";

                WriteStory(doc, "占位一", resetTail: false);
                WriteStory(doc, "占位二", resetTail: true);
                doc.Activate();
                try
                {
                    app.Activate();
                }
                catch
                {
                }

                Console.WriteLine("对照稿已打开，未关闭。");
                Console.WriteLine("不 Reset  " + DumpParagraphContaining(doc, "误报较多"));
                Console.WriteLine("Reset 后文 " + DumpParagraphContaining(doc, "张敏和陈涛采用模型", skipFirst: true));
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine("对照稿失败: " + ex.Message);
                return 1;
            }
        }

        private static void WriteStory(Word.Document doc, string placeholder, bool resetTail)
        {
            Word.Range hit = doc.Range(doc.Content.Start, doc.Content.End);
            object findText = placeholder;
            object missing = Type.Missing;
            bool found = hit.Find.Execute(
                ref findText,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing, ref missing, ref missing,
                ref missing, ref missing);
            if (!found)
            {
                throw new InvalidOperationException("找不到 " + placeholder);
            }

            Word.Range head = WritePiece(doc, hit, "误报较多", replace: true);
            ApplyNamed(head, superscript: false);
            Word.Range cite = WritePiece(doc, head, "[1]", replace: false);
            ApplyNamed(cite, superscript: true);
            Word.Range tail = WritePiece(doc, cite, "。张敏和陈涛采用模型。", replace: false);
            if (resetTail)
            {
                tail.Font.Reset();
            }

            ApplyNamed(tail, superscript: false);
            if (resetTail)
            {
                try
                {
                    tail.Font.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
                }
                catch
                {
                }

                tail.HighlightColorIndex = Word.WdColorIndex.wdYellow;
            }
        }

        private static Word.Range WritePiece(Word.Document doc, Word.Range cursor, string text, bool replace)
        {
            Word.Range writeAt = replace ? cursor : doc.Range(cursor.End, cursor.End);
            writeAt.Text = text;
            return doc.Range(writeAt.Start, writeAt.Start + text.Length);
        }

        private static void ApplyNamed(Word.Range range, bool superscript)
        {
            try
            {
                range.Font.NameFarEast = "宋体";
            }
            catch
            {
            }

            range.Font.Name = "宋体";
            range.Font.Size = 12;
            if (superscript)
            {
                range.Font.Superscript = 1;
            }
        }

        private static string DumpParagraphContaining(Word.Document doc, string marker, bool skipFirst = false)
        {
            bool skipped = false;
            foreach (Word.Paragraph paragraph in doc.Paragraphs)
            {
                string text = paragraph.Range.Text ?? "";
                if (text.IndexOf(marker, StringComparison.Ordinal) < 0)
                {
                    continue;
                }

                if (skipFirst && !skipped)
                {
                    skipped = true;
                    continue;
                }

                return DumpRange(doc, paragraph.Range);
            }

            return "找不到 " + marker;
        }

        private static string DumpRange(Word.Document doc, Word.Range para)
        {
            var parts = new List<string>();
            int end = para.End;
            for (int i = para.Start; i < end; i++)
            {
                Word.Range ch = doc.Range(i, i + 1);
                string text = ch.Text ?? "";
                if (text.Length == 0 || text == "\r")
                {
                    continue;
                }

                bool on = ch.Font.Superscript != 0 && ch.Font.Superscript != 9999999;
                string tag = on ? "=上标" : "=正文";
                if (parts.Count > 0 && parts[parts.Count - 1].EndsWith(tag, StringComparison.Ordinal))
                {
                    int eq = parts[parts.Count - 1].LastIndexOf('=');
                    parts[parts.Count - 1] = parts[parts.Count - 1].Substring(0, eq) + text + parts[parts.Count - 1].Substring(eq);
                }
                else
                {
                    parts.Add(text + tag);
                }
            }

            return string.Join(" | ", parts);
        }

        public static int Run()
        {
            Word.Application app = null;
            bool created = false;
            Word.Document doc = null;
            bool prevScreen = true;
            try
            {
                app = Attach(out created);
                if (app == null)
                {
                    Console.WriteLine("连不上 Word");
                    return 1;
                }

                prevScreen = app.ScreenUpdating;
                app.ScreenUpdating = false;
                app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                doc = app.Documents.Add();
                Word.Table table = doc.Tables.Add(doc.Range(0, 0), 8, 4);
                string sample = "实验文字";
                for (int r = 1; r <= 8; r++)
                {
                    for (int c = 1; c <= 4; c++)
                    {
                        table.Cell(r, c).Range.Text = sample;
                    }
                }

                var switches = new List<long>();
                var resets = new List<long>();
                var currentFull = new List<long>();
                var resetFull = new List<long>();
                int superAfterSwitches = 0;
                int superAfterReset = 0;
                int n = 0;
                for (int r = 1; r <= 8; r++)
                {
                    for (int c = 1; c <= 4; c++)
                    {
                        n++;
                        Word.Cell cell = table.Cell(r, c);
                        bool useReset = n % 2 == 0;
                        DirtySuperscript(cell, sample);
                        Word.Range target = FormatInheritHelper.TrimTrailingMarks(cell.Range);
                        if (target == null)
                        {
                            Console.WriteLine("收缩失败 r=" + r + " c=" + c);
                            return 1;
                        }

                        var sw = Stopwatch.StartNew();
                        if (n <= 16)
                        {
                            if (useReset)
                            {
                                ApplyResetOnly(target);
                            }
                            else
                            {
                                ApplySwitches(target);
                            }
                        }
                        else if (useReset)
                        {
                            ApplyResetFull(target);
                        }
                        else
                        {
                            ApplyCurrentFull(target);
                        }

                        sw.Stop();
                        int super = ReadSuper(target);
                        if (n <= 2)
                        {
                            continue;
                        }

                        if (n <= 16)
                        {
                            if (useReset)
                            {
                                resets.Add(sw.ElapsedMilliseconds);
                                if (super != 0)
                                {
                                    superAfterReset++;
                                }
                            }
                            else
                            {
                                switches.Add(sw.ElapsedMilliseconds);
                                if (super != 0)
                                {
                                    superAfterSwitches++;
                                }
                            }
                        }
                        else if (useReset)
                        {
                            resetFull.Add(sw.ElapsedMilliseconds);
                            if (super != 0)
                            {
                                superAfterReset++;
                            }
                        }
                        else
                        {
                            currentFull.Add(sw.ElapsedMilliseconds);
                            if (super != 0)
                            {
                                superAfterSwitches++;
                            }
                        }
                    }
                }

                Console.WriteLine("屏幕刷新已关。每格先写成上标，再计时。前 2 格预热不计入。");
                Print("只写17个开关", switches);
                Print("只 Font.Reset", resets);
                Print("现路径 17开关+宋体+12磅+字色+浅黄", currentFull);
                Print("Reset 再宋体+12磅+浅黄", resetFull);
                Console.WriteLine("结束后仍是上标的格: 开关路径 " + superAfterSwitches + "  Reset路径 " + superAfterReset);
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine("实验失败: " + ex.Message);
                return 1;
            }
            finally
            {
                if (doc != null)
                {
                    try
                    {
                        doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    catch
                    {
                    }
                }

                if (app != null)
                {
                    try
                    {
                        app.ScreenUpdating = prevScreen;
                        app.DisplayAlerts = Word.WdAlertLevel.wdAlertsAll;
                    }
                    catch
                    {
                    }
                }

                if (created && app != null)
                {
                    try
                    {
                        app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    catch
                    {
                    }
                }
            }
        }

        private static void DirtySuperscript(Word.Cell cell, string sample)
        {
            cell.Range.Text = sample;
            Word.Range target = FormatInheritHelper.TrimTrailingMarks(cell.Range);
            target.Font.NameFarEast = "楷体";
            target.Font.Size = 16;
            target.Font.Superscript = 1;
            target.Font.Bold = 1;
            cell.Range.Text = sample;
        }

        private static void ApplySwitches(Word.Range range)
        {
            Word.Font font = range.Font;
            font.Bold = 0;
            font.Italic = 0;
            font.Underline = Word.WdUnderline.wdUnderlineNone;
            font.StrikeThrough = 0;
            font.Superscript = 0;
            font.Subscript = 0;
            font.BoldBi = 0;
            font.ItalicBi = 0;
            font.DoubleStrikeThrough = 0;
            font.Shadow = 0;
            font.Outline = 0;
            font.Emboss = 0;
            font.Engrave = 0;
            font.SmallCaps = 0;
            font.AllCaps = 0;
            font.ContextualAlternates = 0;
            font.DisableCharacterSpaceGrid = false;
        }

        private static void ApplyResetOnly(Word.Range range)
        {
            range.Font.Reset();
        }

        private static void ApplyCurrentFull(Word.Range range)
        {
            var snapshot = new Dictionary<string, object>
            {
                ["font_name"] = "宋体",
                ["font_size"] = 12f
            };
            FormatInheritHelper.ApplyWrittenSnapshot(range, snapshot, charFormatOnly: true);
        }

        private static void ApplyResetFull(Word.Range range)
        {
            range.Font.Reset();
            Word.Font font = range.Font;
            try
            {
                font.NameFarEast = "宋体";
            }
            catch
            {
            }

            font.Name = "宋体";
            font.Size = 12;
            try
            {
                font.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
            }
            catch
            {
            }

            range.HighlightColorIndex = Word.WdColorIndex.wdYellow;
        }

        private static int ReadSuper(Word.Range range)
        {
            try
            {
                return range.Font.Superscript;
            }
            catch
            {
                return -2;
            }
        }

        private static void Print(string name, List<long> samples)
        {
            if (samples.Count == 0)
            {
                Console.WriteLine(name + " 无样本");
                return;
            }

            long sum = 0;
            long min = long.MaxValue;
            long max = 0;
            foreach (long ms in samples)
            {
                sum += ms;
                if (ms < min)
                {
                    min = ms;
                }

                if (ms > max)
                {
                    max = ms;
                }
            }

            Console.WriteLine(
                name
                + " n=" + samples.Count
                + " sum=" + sum
                + " avg=" + (sum / samples.Count)
                + " min=" + min
                + " max=" + max);
        }

        private static Word.Application Attach(out bool created)
        {
            created = false;
            try
            {
                return (Word.Application)Marshal.GetActiveObject("Word.Application");
            }
            catch
            {
                Word.Application app = new Word.Application();
                app.Visible = true;
                created = true;
                return app;
            }
        }
    }
}
