using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using Newtonsoft.Json.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// 一节的 sectPr。写入只走 COM。读取里 COM 没有的键从 WordOpenXML 的 w:sectPr 取。
    /// </summary>
    internal static class SectionPropertyIO
    {
        private static readonly XNamespace W =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static readonly HashSet<string> Reserved = new HashSet<string>(StringComparer.Ordinal)
        {
            "action", "section", "channel_id", "target"
        };

        private static readonly HashSet<string> KnownKeys = new HashSet<string>(StringComparer.Ordinal)
        {
            "type", "pgSz", "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols",
            "vAlign", "titlePg", "textDirection", "bidi", "rtlGutter", "noEndnote",
            "docGrid", "footnotePr", "endnotePr", "headerReference", "footerReference", "evenAndOddHeaders"
        };

        public static bool HasPropertyArgs(Dictionary<string, object> args)
        {
            if (args == null)
            {
                return false;
            }

            foreach (string key in args.Keys)
            {
                if (!Reserved.Contains(key))
                {
                    return true;
                }
            }

            return false;
        }

        public static Dictionary<string, object> Read(Word.Document doc, int sectionIndex)
        {
            Word.Section section = doc.Sections[sectionIndex];
            Word.PageSetup setup = section.PageSetup;
            var result = new Dictionary<string, object>(StringComparer.Ordinal);

            if (sectionIndex > 1)
            {
                result["type"] = SectionStartToType(setup.SectionStart);
            }

            var pgSz = new Dictionary<string, object>(StringComparer.Ordinal)
            {
                ["w"] = RoundPoint(setup.PageWidth),
                ["h"] = RoundPoint(setup.PageHeight),
                ["orient"] = setup.Orientation == Word.WdOrientation.wdOrientLandscape ? "landscape" : "portrait",
                ["code"] = (int)setup.PaperSize
            };
            result["pgSz"] = pgSz;

            var pgMar = new Dictionary<string, object>(StringComparer.Ordinal)
            {
                ["top"] = RoundPoint(setup.TopMargin),
                ["right"] = RoundPoint(setup.RightMargin),
                ["bottom"] = RoundPoint(setup.BottomMargin),
                ["left"] = RoundPoint(setup.LeftMargin),
                ["header"] = RoundPoint(setup.HeaderDistance),
                ["footer"] = RoundPoint(setup.FooterDistance),
                ["gutter"] = RoundPoint(setup.Gutter)
            };
            result["pgMar"] = pgMar;
            result["titlePg"] = ToBool(setup.DifferentFirstPageHeaderFooter);
            result["evenAndOddHeaders"] = ToBool(setup.OddAndEvenPagesHeaderFooter);
            result["vAlign"] = VAlignToString(setup.VerticalAlignment);
            result["cols"] = ReadColumns(setup);
            result["headerReference"] = ReadReferences(section, header: true);
            result["footerReference"] = ReadReferences(section, header: false);

            MergeXml(section, result);
            ApplyDocumentEndnote(doc, result);
            FillDefaults(result, sectionIndex);
            return result;
        }

        public static void Write(
            Word.Document doc,
            int sectionIndex,
            Dictionary<string, object> args,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            Word.Section section = doc.Sections[sectionIndex];
            bool typeFirst = args.TryGetValue("type", out object typeValue)
                && IsContinuousOrColumn(typeValue);
            if (typeFirst)
            {
                try
                {
                    WriteKey(doc, ref section, sectionIndex, "type", typeValue, succeeded, failed);
                }
                catch (Exception ex)
                {
                    Fail(failed, "type", ex.Message);
                }
            }

            foreach (KeyValuePair<string, object> pair in args)
            {
                if (typeFirst && pair.Key == "type")
                {
                    continue;
                }

                if (Reserved.Contains(pair.Key))
                {
                    continue;
                }

                if (!KnownKeys.Contains(pair.Key))
                {
                    Fail(failed, pair.Key, "未知的节属性");
                    continue;
                }

                try
                {
                    WriteKey(doc, ref section, sectionIndex, pair.Key, pair.Value, succeeded, failed);
                }
                catch (Exception ex)
                {
                    Fail(failed, pair.Key, ex.Message);
                }
            }
        }

        private static bool IsContinuousOrColumn(object value)
        {
            return value is string type && (type == "continuous" || type == "nextColumn");
        }

        public static void CopyExceptDocumentFlags(
            Word.Document doc,
            int fromSection,
            int toSection,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            Dictionary<string, object> source = Read(doc, fromSection);
            source.Remove("evenAndOddHeaders");
            source.Remove("headerReference");
            source.Remove("footerReference");
            if (toSection <= 1)
            {
                source.Remove("type");
            }

            Write(doc, toSection, source, succeeded, failed);
        }

        private static void WriteKey(
            Word.Document doc,
            ref Word.Section section,
            int sectionIndex,
            string key,
            object value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            switch (key)
            {
                case "type":
                    Word.WdSectionStart desired = TypeToSectionStart(RequireString(value, key));
                    if (section.PageSetup.SectionStart != desired)
                    {
                        section.PageSetup.SectionStart = desired;
                    }

                    if (sectionIndex > 1
                        && (desired == Word.WdSectionStart.wdSectionContinuous
                            || desired == Word.WdSectionStart.wdSectionNewColumn)
                        && section.PageSetup.SectionStart != desired)
                    {
                        section = ReplaceSectionBreak(doc, sectionIndex, desired);
                    }

                    succeeded.Add(key);
                    return;
                case "pgSz":
                    WritePgSz(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "pgMar":
                    WritePgMar(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "titlePg":
                    section.PageSetup.DifferentFirstPageHeaderFooter = ToWordBool(RequireBool(value, key));
                    succeeded.Add(key);
                    return;
                case "evenAndOddHeaders":
                    section.PageSetup.OddAndEvenPagesHeaderFooter = ToWordBool(RequireBool(value, key));
                    succeeded.Add(key);
                    return;
                case "vAlign":
                    section.PageSetup.VerticalAlignment = VAlignFromString(RequireString(value, key));
                    succeeded.Add(key);
                    return;
                case "cols":
                    WriteCols(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "headerReference":
                    WriteReferences(section, sectionIndex, header: true, AsDict(value), succeeded, failed);
                    return;
                case "footerReference":
                    WriteReferences(section, sectionIndex, header: false, AsDict(value), succeeded, failed);
                    return;
                case "paperSrc":
                    WritePaperSrc(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "pgBorders":
                    WritePageBorders(section, AsDict(value), succeeded, failed);
                    return;
                case "lnNumType":
                    WriteLineNumbers(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "pgNumType":
                    WritePageNumbers(section, AsDict(value), succeeded, failed);
                    return;
                case "rtlGutter":
                    section.PageSetup.GutterPos = RequireBool(value, key)
                        ? Word.WdGutterStyle.wdGutterPosRight
                        : Word.WdGutterStyle.wdGutterPosLeft;
                    succeeded.Add(key);
                    return;
                case "docGrid":
                    WriteDocGrid(section.PageSetup, AsDict(value), succeeded, failed);
                    return;
                case "footnotePr":
                    WriteNotes(section, endnote: false, AsDict(value), succeeded, failed);
                    return;
                case "endnotePr":
                    WriteNotes(section, endnote: true, AsDict(value), succeeded, failed);
                    return;
                case "textDirection":
                case "bidi":
                case "noEndnote":
                    Fail(failed, key, "COM 没有对应属性");
                    return;
                default:
                    Fail(failed, key, "未知的节属性");
                    return;
            }
        }

        private static void WritePgSz(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "pgSz", "需要对象");
                return;
            }

            if (value.ContainsKey("orient"))
            {
                try
                {
                    string orient = RequireString(value["orient"], "pgSz.orient");
                    setup.Orientation = string.Equals(orient, "landscape", StringComparison.Ordinal)
                        ? Word.WdOrientation.wdOrientLandscape
                        : string.Equals(orient, "portrait", StringComparison.Ordinal)
                            ? Word.WdOrientation.wdOrientPortrait
                            : throw new InvalidOperationException("orient 只能是 portrait 或 landscape");
                    succeeded.Add("pgSz.orient");
                }
                catch (Exception ex)
                {
                    Fail(failed, "pgSz.orient", ex.Message);
                }
            }

            WritePoint(setup, value, "w", "pgSz.w", (s, n) => s.PageWidth = (float)n, succeeded, failed);
            WritePoint(setup, value, "h", "pgSz.h", (s, n) => s.PageHeight = (float)n, succeeded, failed);
            if (value.ContainsKey("code"))
            {
                try
                {
                    int code = RequireInt(value["code"], "pgSz.code");
                    // 纸型没变就不要再赋。Word 上只要赋过 PaperSize，这一节之后再设连续或分栏会被弹回下一页。
                    if ((int)setup.PaperSize != code)
                    {
                        setup.PaperSize = (Word.WdPaperSize)code;
                    }

                    succeeded.Add("pgSz.code");
                }
                catch (Exception ex)
                {
                    Fail(failed, "pgSz.code", ex.Message);
                }
            }
        }

        private static void WritePgMar(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "pgMar", "需要对象");
                return;
            }

            WritePoint(setup, value, "top", "pgMar.top", (s, n) => s.TopMargin = (float)n, succeeded, failed);
            WritePoint(setup, value, "right", "pgMar.right", (s, n) => s.RightMargin = (float)n, succeeded, failed);
            WritePoint(setup, value, "bottom", "pgMar.bottom", (s, n) => s.BottomMargin = (float)n, succeeded, failed);
            WritePoint(setup, value, "left", "pgMar.left", (s, n) => s.LeftMargin = (float)n, succeeded, failed);
            WritePoint(setup, value, "header", "pgMar.header", (s, n) => s.HeaderDistance = (float)n, succeeded, failed);
            WritePoint(setup, value, "footer", "pgMar.footer", (s, n) => s.FooterDistance = (float)n, succeeded, failed);
            WritePoint(setup, value, "gutter", "pgMar.gutter", (s, n) => s.Gutter = (float)n, succeeded, failed);
        }

        private static void WritePoint(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            string field,
            string path,
            Action<Word.PageSetup, double> assign,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (!value.ContainsKey(field))
            {
                return;
            }

            try
            {
                assign(setup, RequireNumber(value[field], path));
                succeeded.Add(path);
            }
            catch (Exception ex)
            {
                Fail(failed, path, ex.Message);
            }
        }

        private static void WriteCols(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "cols", "需要对象");
                return;
            }

            Word.TextColumns columns = setup.TextColumns;
            if (value.ContainsKey("num"))
            {
                try
                {
                    columns.SetCount(RequireInt(value["num"], "cols.num"));
                    succeeded.Add("cols.num");
                }
                catch (Exception ex)
                {
                    Fail(failed, "cols.num", ex.Message);
                }
            }

            if (value.ContainsKey("space"))
            {
                try
                {
                    columns.Spacing = (float)RequireNumber(value["space"], "cols.space");
                    succeeded.Add("cols.space");
                }
                catch (Exception ex)
                {
                    Fail(failed, "cols.space", ex.Message);
                }
            }

            if (value.ContainsKey("sep"))
            {
                try
                {
                    columns.LineBetween = ToWordBool(RequireBool(value["sep"], "cols.sep"));
                    succeeded.Add("cols.sep");
                }
                catch (Exception ex)
                {
                    Fail(failed, "cols.sep", ex.Message);
                }
            }

            if (value.ContainsKey("equalWidth"))
            {
                try
                {
                    columns.EvenlySpaced = ToWordBool(RequireBool(value["equalWidth"], "cols.equalWidth"));
                    succeeded.Add("cols.equalWidth");
                }
                catch (Exception ex)
                {
                    Fail(failed, "cols.equalWidth", ex.Message);
                }
            }

            if (value.ContainsKey("col"))
            {
                try
                {
                    List<object> cols = AsList(value["col"]);
                    if (cols == null || cols.Count == 0)
                    {
                        Fail(failed, "cols.col", "需要数组");
                        return;
                    }

                    columns.EvenlySpaced = 0;
                    columns.SetCount(cols.Count);
                    for (int i = 0; i < cols.Count; i++)
                    {
                        Dictionary<string, object> col = AsDict(cols[i]);
                        if (col == null)
                        {
                            throw new InvalidOperationException("cols.col 需要对象");
                        }

                        Word.TextColumn one = columns[i + 1];
                        if (col.ContainsKey("w"))
                        {
                            one.Width = (float)RequireNumber(col["w"], "cols.col.w");
                        }

                        if (col.ContainsKey("space"))
                        {
                            one.SpaceAfter = (float)RequireNumber(col["space"], "cols.col.space");
                        }
                    }

                    succeeded.Add("cols.col");
                }
                catch (Exception ex)
                {
                    Fail(failed, "cols.col", ex.Message);
                }
            }
        }

        private static void WriteReferences(
            Word.Section section,
            int sectionIndex,
            bool header,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            string group = header ? "headerReference" : "footerReference";
            if (value == null)
            {
                Fail(failed, group, "需要对象");
                return;
            }

            WriteOneReference(section, sectionIndex, header, value, "default", Word.WdHeaderFooterIndex.wdHeaderFooterPrimary, succeeded, failed);
            WriteOneReference(section, sectionIndex, header, value, "first", Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage, succeeded, failed);
            WriteOneReference(section, sectionIndex, header, value, "even", Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages, succeeded, failed);
        }

        private static void WriteOneReference(
            Word.Section section,
            int sectionIndex,
            bool header,
            Dictionary<string, object> value,
            string field,
            Word.WdHeaderFooterIndex index,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (!value.ContainsKey(field))
            {
                return;
            }

            string path = (header ? "headerReference." : "footerReference.") + field;
            try
            {
                bool own = RequireBool(value[field], path);
                if (!own && sectionIndex <= 1)
                {
                    Fail(failed, path, "第 1 节没有前一节");
                    return;
                }

                Word.HeaderFooter story = header ? section.Headers[index] : section.Footers[index];
                story.LinkToPrevious = !own;
                succeeded.Add(path);
            }
            catch (Exception ex)
            {
                Fail(failed, path, ex.Message);
            }
        }

        private static Dictionary<string, object> ReadColumns(Word.PageSetup setup)
        {
            Word.TextColumns columns = setup.TextColumns;
            var result = new Dictionary<string, object>(StringComparer.Ordinal)
            {
                ["num"] = columns.Count,
                ["space"] = RoundPoint(columns.Spacing),
                ["sep"] = ToBool(columns.LineBetween),
                ["equalWidth"] = ToBool(columns.EvenlySpaced)
            };
            if (!ToBool(columns.EvenlySpaced) && columns.Count > 0)
            {
                var col = new List<object>();
                for (int i = 1; i <= columns.Count; i++)
                {
                    Word.TextColumn one = columns[i];
                    col.Add(new Dictionary<string, object>(StringComparer.Ordinal)
                    {
                        ["w"] = RoundPoint(one.Width),
                        ["space"] = RoundPoint(one.SpaceAfter)
                    });
                }

                result["col"] = col;
            }

            return result;
        }

        private static Dictionary<string, object> ReadReferences(Word.Section section, bool header)
        {
            var result = new Dictionary<string, object>(StringComparer.Ordinal);
            result["default"] = ReadOwn(section, header, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary);
            result["first"] = ReadOwn(section, header, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage);
            result["even"] = ReadOwn(section, header, Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages);
            return result;
        }

        private static bool ReadOwn(Word.Section section, bool header, Word.WdHeaderFooterIndex index)
        {
            try
            {
                Word.HeaderFooter story = header ? section.Headers[index] : section.Footers[index];
                return !story.LinkToPrevious;
            }
            catch (Exception)
            {
                return true;
            }
        }

        private static void WritePaperSrc(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "paperSrc", "需要对象");
                return;
            }

            WriteTray(setup, value, succeeded, failed, "first", true);
            WriteTray(setup, value, succeeded, failed, "other", false);
        }

        private static void WriteTray(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            string field,
            bool first)
        {
            if (!value.ContainsKey(field))
            {
                return;
            }

            string path = "paperSrc." + field;
            try
            {
                var tray = (Word.WdPaperTray)RequireInt(value[field], path);
                if (first)
                {
                    setup.FirstPageTray = tray;
                }
                else
                {
                    setup.OtherPagesTray = tray;
                }

                succeeded.Add(path);
            }
            catch (Exception ex)
            {
                Fail(failed, path, ex.Message);
            }
        }

        private static void WritePageBorders(
            Word.Section section,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "pgBorders", "需要对象");
                return;
            }

            WriteOneBorder(section, value, succeeded, failed, "top", Word.WdBorderType.wdBorderTop);
            WriteOneBorder(section, value, succeeded, failed, "left", Word.WdBorderType.wdBorderLeft);
            WriteOneBorder(section, value, succeeded, failed, "bottom", Word.WdBorderType.wdBorderBottom);
            WriteOneBorder(section, value, succeeded, failed, "right", Word.WdBorderType.wdBorderRight);
        }

        private static void WriteOneBorder(
            Word.Section section,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            string edge,
            Word.WdBorderType side)
        {
            if (!value.ContainsKey(edge))
            {
                return;
            }

            string path = "pgBorders." + edge;
            try
            {
                Dictionary<string, object> one = AsDict(value[edge]);
                if (one == null)
                {
                    throw new InvalidOperationException(path + " 需要对象");
                }

                Word.Border border = section.Borders[side];
                if (one.ContainsKey("val"))
                {
                    border.LineStyle = BorderStyle(RequireString(one["val"], path + ".val"));
                    succeeded.Add(path + ".val");
                }

                if (one.ContainsKey("sz"))
                {
                    border.LineWidth = BorderWidth(RequireNumber(one["sz"], path + ".sz"));
                    succeeded.Add(path + ".sz");
                }
            }
            catch (Exception ex)
            {
                Fail(failed, path, ex.Message);
            }
        }

        private static Word.WdLineStyle BorderStyle(string val)
        {
            switch (val)
            {
                case "single": return Word.WdLineStyle.wdLineStyleSingle;
                case "nil":
                case "none": return Word.WdLineStyle.wdLineStyleNone;
                case "dotted": return Word.WdLineStyle.wdLineStyleDot;
                case "dashed": return Word.WdLineStyle.wdLineStyleDashSmallGap;
                case "dashSmallGap": return Word.WdLineStyle.wdLineStyleDashSmallGap;
                case "dashDot": return Word.WdLineStyle.wdLineStyleDashDot;
                case "dashDotDot": return Word.WdLineStyle.wdLineStyleDashDotDot;
                case "double": return Word.WdLineStyle.wdLineStyleDouble;
                case "triple": return Word.WdLineStyle.wdLineStyleTriple;
                case "wave": return Word.WdLineStyle.wdLineStyleSingleWavy;
                default:
                    throw new InvalidOperationException("页边框 val 无法对应到 COM：" + val);
            }
        }

        private static Word.WdLineWidth BorderWidth(double points)
        {
            int eighths = (int)Math.Round(points * 8.0);
            Word.WdLineWidth best = Word.WdLineWidth.wdLineWidth100pt;
            int bestDelta = int.MaxValue;
            foreach (Word.WdLineWidth width in Enum.GetValues(typeof(Word.WdLineWidth)))
            {
                int delta = Math.Abs((int)width - eighths);
                if (delta < bestDelta)
                {
                    best = width;
                    bestDelta = delta;
                }
            }

            return best;
        }

        private static void WriteLineNumbers(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "lnNumType", "需要对象");
                return;
            }

            Word.LineNumbering lines = setup.LineNumbering;
            lines.Active = -1;
            if (value.ContainsKey("countBy"))
            {
                try
                {
                    lines.CountBy = RequireInt(value["countBy"], "lnNumType.countBy");
                    succeeded.Add("lnNumType.countBy");
                }
                catch (Exception ex)
                {
                    Fail(failed, "lnNumType.countBy", ex.Message);
                }
            }

            if (value.ContainsKey("start"))
            {
                try
                {
                    // start 是页边显示号。COM 按这个数写，文件里的 w:start 会少 1。
                    lines.StartingNumber = RequireInt(value["start"], "lnNumType.start");
                    succeeded.Add("lnNumType.start");
                }
                catch (Exception ex)
                {
                    Fail(failed, "lnNumType.start", ex.Message);
                }
            }

            if (value.ContainsKey("distance"))
            {
                try
                {
                    lines.DistanceFromText = (float)RequireNumber(value["distance"], "lnNumType.distance");
                    succeeded.Add("lnNumType.distance");
                }
                catch (Exception ex)
                {
                    Fail(failed, "lnNumType.distance", ex.Message);
                }
            }

            if (value.ContainsKey("restart"))
            {
                try
                {
                    lines.RestartMode = LineRestart(RequireString(value["restart"], "lnNumType.restart"));
                    succeeded.Add("lnNumType.restart");
                }
                catch (Exception ex)
                {
                    Fail(failed, "lnNumType.restart", ex.Message);
                }
            }
        }

        private static Word.WdNumberingRule LineRestart(string restart)
        {
            switch (restart)
            {
                case "newPage": return Word.WdNumberingRule.wdRestartPage;
                case "newSection": return Word.WdNumberingRule.wdRestartSection;
                case "continuous": return Word.WdNumberingRule.wdRestartContinuous;
                default:
                    throw new InvalidOperationException("lnNumType.restart 只能是 newPage、newSection、continuous");
            }
        }

        private static void WritePageNumbers(
            Word.Section section,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "pgNumType", "需要对象");
                return;
            }

            Word.PageNumbers pages = section.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary].PageNumbers;
            if (value.ContainsKey("start"))
            {
                try
                {
                    if (IsNull(value["start"]))
                    {
                        pages.RestartNumberingAtSection = false;
                    }
                    else
                    {
                        pages.RestartNumberingAtSection = true;
                        pages.StartingNumber = RequireInt(value["start"], "pgNumType.start");
                    }

                    succeeded.Add("pgNumType.start");
                }
                catch (Exception ex)
                {
                    Fail(failed, "pgNumType.start", ex.Message);
                }
            }

            if (value.ContainsKey("fmt"))
            {
                try
                {
                    pages.NumberStyle = PageNumberStyle(RequireString(value["fmt"], "pgNumType.fmt"));
                    succeeded.Add("pgNumType.fmt");
                }
                catch (Exception ex)
                {
                    Fail(failed, "pgNumType.fmt", ex.Message);
                }
            }

            if (value.ContainsKey("chapSep"))
            {
                try
                {
                    bool wps = WpsChartExtract.IsWpsDocument(section.Range.Document);
                    Word.WdSeparatorType separator = ChapterSeparator(
                        RequireString(value["chapSep"], "pgNumType.chapSep"), wps);
                    pages.IncludeChapterNumber = true;
                    pages.ChapterPageSeparator = separator;
                    succeeded.Add("pgNumType.chapSep");
                }
                catch (Exception ex)
                {
                    Fail(failed, "pgNumType.chapSep", ex.Message);
                }
            }
        }

        private static Word.WdPageNumberStyle PageNumberStyle(string fmt)
        {
            switch (fmt)
            {
                case "decimal": return Word.WdPageNumberStyle.wdPageNumberStyleArabic;
                case "upperRoman": return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman;
                case "lowerRoman": return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman;
                case "upperLetter": return Word.WdPageNumberStyle.wdPageNumberStyleUppercaseLetter;
                case "lowerLetter": return Word.WdPageNumberStyle.wdPageNumberStyleLowercaseLetter;
                case "decimalFullWidth": return Word.WdPageNumberStyle.wdPageNumberStyleArabicFullWidth;
                default:
                    throw new InvalidOperationException("pgNumType.fmt 无法对应到 COM：" + fmt);
            }
        }

        private static Word.WdSeparatorType ChapterSeparator(string sep, bool wps)
        {
            if (wps)
            {
                switch (sep)
                {
                    case "hyphen": return (Word.WdSeparatorType)1;
                    case "period": return (Word.WdSeparatorType)2;
                    case "colon": return (Word.WdSeparatorType)3;
                    case "emDash": return (Word.WdSeparatorType)4;
                    case "enDash":
                        throw new InvalidOperationException("WPS 不支持 pgNumType.chapSep=enDash");
                    default:
                        throw new InvalidOperationException("pgNumType.chapSep 无法对应到 COM：" + sep);
                }
            }

            switch (sep)
            {
                case "hyphen": return Word.WdSeparatorType.wdSeparatorHyphen;
                case "period": return Word.WdSeparatorType.wdSeparatorPeriod;
                case "colon": return Word.WdSeparatorType.wdSeparatorColon;
                case "emDash": return Word.WdSeparatorType.wdSeparatorEmDash;
                case "enDash": return Word.WdSeparatorType.wdSeparatorEnDash;
                default:
                    throw new InvalidOperationException("pgNumType.chapSep 无法对应到 COM：" + sep);
            }
        }

        private static void WriteDocGrid(
            Word.PageSetup setup,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            if (value == null)
            {
                Fail(failed, "docGrid", "需要对象");
                return;
            }

            if (value.ContainsKey("type"))
            {
                try
                {
                    setup.LayoutMode = GridMode(RequireString(value["type"], "docGrid.type"));
                    succeeded.Add("docGrid.type");
                }
                catch (Exception ex)
                {
                    Fail(failed, "docGrid.type", ex.Message);
                }
            }

            if (value.ContainsKey("linePitch"))
            {
                try
                {
                    double pitch = RequireNumber(value["linePitch"], "docGrid.linePitch");
                    if (pitch <= 0)
                    {
                        throw new InvalidOperationException("docGrid.linePitch 必须大于 0");
                    }

                    if (setup.LayoutMode == Word.WdLayoutMode.wdLayoutModeDefault)
                    {
                        setup.LayoutMode = Word.WdLayoutMode.wdLayoutModeLineGrid;
                    }

                    double inner = setup.PageHeight - setup.TopMargin - setup.BottomMargin;
                    if (inner < pitch)
                    {
                        inner = pitch;
                    }

                    setup.LinesPage = Math.Max(1, (int)Math.Round(inner / pitch));
                    succeeded.Add("docGrid.linePitch");
                }
                catch (Exception ex)
                {
                    Fail(failed, "docGrid.linePitch", ex.Message);
                }
            }

            if (value.ContainsKey("charSpace"))
            {
                Fail(failed, "docGrid.charSpace", "COM 没有对应属性");
            }
        }

        private static Word.WdLayoutMode GridMode(string type)
        {
            switch (type)
            {
                case "default": return Word.WdLayoutMode.wdLayoutModeDefault;
                case "lines": return Word.WdLayoutMode.wdLayoutModeLineGrid;
                case "linesAndChars": return Word.WdLayoutMode.wdLayoutModeGenko;
                case "snapToChars": return Word.WdLayoutMode.wdLayoutModeGrid;
                default:
                    throw new InvalidOperationException("docGrid.type 只能是 default、lines、linesAndChars、snapToChars");
            }
        }

        private static void WriteNotes(
            Word.Section section,
            bool endnote,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed)
        {
            string group = endnote ? "endnotePr" : "footnotePr";
            if (value == null)
            {
                Fail(failed, group, "需要对象");
                return;
            }

            if (endnote)
            {
                Word.EndnoteOptions notes = section.Range.EndnoteOptions;
                WriteNoteFields(group, value, succeeded, failed, notes.Location, notes);
            }
            else
            {
                Word.FootnoteOptions notes = section.Range.FootnoteOptions;
                WriteFootnoteFields(value, succeeded, failed, notes);
            }
        }

        private static void WriteFootnoteFields(
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            Word.FootnoteOptions notes)
        {
            if (value.ContainsKey("pos"))
            {
                try
                {
                    notes.Location = FootnotePos(RequireString(value["pos"], "footnotePr.pos"));
                    succeeded.Add("footnotePr.pos");
                }
                catch (Exception ex)
                {
                    Fail(failed, "footnotePr.pos", ex.Message);
                }
            }

            WriteSharedNoteFields("footnotePr", value, succeeded, failed, notes.NumberStyle, notes.StartingNumber, notes.NumberingRule, notes);
        }

        private static void WriteNoteFields(
            string group,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            Word.WdEndnoteLocation ignored,
            Word.EndnoteOptions notes)
        {
            if (value.ContainsKey("pos"))
            {
                try
                {
                    notes.Location = EndnotePos(RequireString(value["pos"], group + ".pos"));
                    succeeded.Add(group + ".pos");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".pos", ex.Message);
                }
            }

            if (value.ContainsKey("numFmt"))
            {
                try
                {
                    notes.NumberStyle = NoteStyle(RequireString(value["numFmt"], group + ".numFmt"));
                    succeeded.Add(group + ".numFmt");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numFmt", ex.Message);
                }
            }

            if (value.ContainsKey("numStart"))
            {
                try
                {
                    notes.StartingNumber = RequireInt(value["numStart"], group + ".numStart");
                    succeeded.Add(group + ".numStart");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numStart", ex.Message);
                }
            }

            if (value.ContainsKey("numRestart"))
            {
                try
                {
                    notes.NumberingRule = NoteRestart(RequireString(value["numRestart"], group + ".numRestart"));
                    succeeded.Add(group + ".numRestart");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numRestart", ex.Message);
                }
            }
        }

        private static void WriteSharedNoteFields(
            string group,
            Dictionary<string, object> value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            Word.WdNoteNumberStyle ignoredStyle,
            int ignoredStart,
            Word.WdNumberingRule ignoredRule,
            Word.FootnoteOptions notes)
        {
            if (value.ContainsKey("numFmt"))
            {
                try
                {
                    notes.NumberStyle = NoteStyle(RequireString(value["numFmt"], group + ".numFmt"));
                    succeeded.Add(group + ".numFmt");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numFmt", ex.Message);
                }
            }

            if (value.ContainsKey("numStart"))
            {
                try
                {
                    notes.StartingNumber = RequireInt(value["numStart"], group + ".numStart");
                    succeeded.Add(group + ".numStart");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numStart", ex.Message);
                }
            }

            if (value.ContainsKey("numRestart"))
            {
                try
                {
                    notes.NumberingRule = NoteRestart(RequireString(value["numRestart"], group + ".numRestart"));
                    succeeded.Add(group + ".numRestart");
                }
                catch (Exception ex)
                {
                    Fail(failed, group + ".numRestart", ex.Message);
                }
            }
        }

        private static Word.WdFootnoteLocation FootnotePos(string pos)
        {
            switch (pos)
            {
                case "pageBottom": return Word.WdFootnoteLocation.wdBottomOfPage;
                case "beneathText": return Word.WdFootnoteLocation.wdBeneathText;
                default:
                    throw new InvalidOperationException("footnotePr.pos 只能是 pageBottom、beneathText");
            }
        }

        private static Word.WdEndnoteLocation EndnotePos(string pos)
        {
            switch (pos)
            {
                case "sectEnd": return Word.WdEndnoteLocation.wdEndOfSection;
                case "docEnd": return Word.WdEndnoteLocation.wdEndOfDocument;
                default:
                    throw new InvalidOperationException("endnotePr.pos 只能是 sectEnd、docEnd");
            }
        }

        private static Word.WdNoteNumberStyle NoteStyle(string fmt)
        {
            switch (fmt)
            {
                case "decimal": return Word.WdNoteNumberStyle.wdNoteNumberStyleArabic;
                case "upperRoman": return Word.WdNoteNumberStyle.wdNoteNumberStyleUppercaseRoman;
                case "lowerRoman": return Word.WdNoteNumberStyle.wdNoteNumberStyleLowercaseRoman;
                case "upperLetter": return Word.WdNoteNumberStyle.wdNoteNumberStyleUppercaseLetter;
                case "lowerLetter": return Word.WdNoteNumberStyle.wdNoteNumberStyleLowercaseLetter;
                default:
                    throw new InvalidOperationException("numFmt 无法对应到 COM：" + fmt);
            }
        }

        private static Word.WdNumberingRule NoteRestart(string restart)
        {
            switch (restart)
            {
                case "continuous": return Word.WdNumberingRule.wdRestartContinuous;
                case "eachSect": return Word.WdNumberingRule.wdRestartSection;
                case "eachPage": return Word.WdNumberingRule.wdRestartPage;
                default:
                    throw new InvalidOperationException("numRestart 只能是 continuous、eachSect、eachPage");
            }
        }

        private static void MergeXml(Word.Section section, Dictionary<string, object> result)
        {
            XElement sect = TryReadSectPr(section);
            if (sect == null)
            {
                return;
            }

            PutIf(result, "paperSrc", ReadAttrs(sect.Element(W + "paperSrc"), Twips: false, Eighth: false, zeroOneIsBool: false));
            PutIf(result, "pgBorders", ReadBorders(sect.Element(W + "pgBorders")));
            PutIf(result, "lnNumType", ReadLineNumbering(sect.Element(W + "lnNumType")));
            PutIf(result, "pgNumType", ReadAttrs(sect.Element(W + "pgNumType"), Twips: false, Eighth: false));
            PutIf(result, "textDirection", ValOf(sect.Element(W + "textDirection")));
            PutBoolElement(result, "bidi", sect.Element(W + "bidi"));
            PutBoolElement(result, "rtlGutter", sect.Element(W + "rtlGutter"));
            PutBoolElement(result, "noEndnote", sect.Element(W + "noEndnote"));
            PutIf(result, "docGrid", ReadMeasureElement(sect.Element(W + "docGrid")));
            PutIf(result, "footnotePr", ReadNote(sect.Element(W + "footnotePr"), endnote: false));
            PutIf(result, "endnotePr", ReadNote(sect.Element(W + "endnotePr"), endnote: true));
        }

        private static void ApplyDocumentEndnote(Word.Document doc, Dictionary<string, object> result)
        {
            Dictionary<string, object> documentNote = ReadDocumentEndnote(doc);
            if (documentNote == null)
            {
                return;
            }

            var merged = new Dictionary<string, object>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, object> pair in documentNote)
            {
                merged[pair.Key] = pair.Value;
            }

            if (result.TryGetValue("endnotePr", out object existing) && existing is Dictionary<string, object> sectionNote)
            {
                foreach (KeyValuePair<string, object> pair in sectionNote)
                {
                    merged[pair.Key] = pair.Value;
                }
            }

            result["endnotePr"] = merged;
        }

        private static Dictionary<string, object> ReadDocumentEndnote(Word.Document doc)
        {
            try
            {
                XElement settings = OpenXmlPackage.LoadFull(doc).FindPartRoot("settings.xml", OpenXmlPackage.W + "settings");
                if (settings == null)
                {
                    return null;
                }

                foreach (XElement note in settings.Elements(W + "endnotePr"))
                {
                    Dictionary<string, object> read = ReadNote(note, endnote: true);
                    if (read != null)
                    {
                        return read;
                    }
                }
            }
            catch (Exception)
            {
            }

            return null;
        }

        private static void FillDefaults(Dictionary<string, object> result, int sectionIndex)
        {
            if (sectionIndex > 1 && !result.ContainsKey("type"))
            {
                result["type"] = "nextPage";
            }

            if (!result.ContainsKey("textDirection"))
            {
                result["textDirection"] = "lrTb";
            }

            EnsureBool(result, "bidi", false);
            EnsureBool(result, "rtlGutter", false);
            EnsureBool(result, "noEndnote", false);
            if (!result.ContainsKey("docGrid"))
            {
                result["docGrid"] = new Dictionary<string, object>(StringComparer.Ordinal)
                {
                    ["type"] = "default"
                };
            }
        }

        private static XElement TryReadSectPr(Word.Section section)
        {
            try
            {
                Word.Range range = FindSectPrRange(section);
                string xml = range.WordOpenXML;
                if (!TrySliceSectPr(xml, out _, out _, out string slice))
                {
                    return null;
                }

                XElement box = XElement.Parse(
                    "<root xmlns:w=\"" + W.NamespaceName + "\">" + slice + "</root>");
                return box.Elements().FirstOrDefault();
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static Word.Range FindSectPrRange(Word.Section section)
        {
            Word.Paragraphs paragraphs = section.Range.Paragraphs;
            for (int i = paragraphs.Count; i >= 1; i--)
            {
                Word.Range range = paragraphs[i].Range;
                string xml = range.WordOpenXML;
                if (!string.IsNullOrEmpty(xml) && xml.IndexOf("sectPr", StringComparison.Ordinal) >= 0)
                {
                    return range;
                }
            }

            return section.Range;
        }

        private static bool TrySliceSectPr(string xml, out int start, out int end, out string slice)
        {
            start = 0;
            end = 0;
            slice = null;
            if (string.IsNullOrEmpty(xml))
            {
                return false;
            }

            int at = xml.LastIndexOf("<w:sectPr", StringComparison.Ordinal);
            if (at < 0)
            {
                at = xml.LastIndexOf("<sectPr", StringComparison.Ordinal);
            }

            if (at < 0)
            {
                return false;
            }

            int close = xml.IndexOf("</w:sectPr>", at, StringComparison.Ordinal);
            int token = "</w:sectPr>".Length;
            if (close < 0)
            {
                close = xml.IndexOf("</sectPr>", at, StringComparison.Ordinal);
                token = "</sectPr>".Length;
            }

            if (close < 0)
            {
                int selfClose = xml.IndexOf("/>", at, StringComparison.Ordinal);
                if (selfClose < 0)
                {
                    return false;
                }

                close = selfClose;
                token = 2;
            }

            start = at;
            end = close + token;
            slice = xml.Substring(start, end - start);
            return true;
        }

        private static Dictionary<string, object> ReadBorders(XElement borders)
        {
            if (borders == null)
            {
                return null;
            }

            Dictionary<string, object> result = ReadAttrs(borders, Twips: false, Eighth: false)
                ?? new Dictionary<string, object>(StringComparer.Ordinal);
            foreach (string edge in new[] { "top", "left", "bottom", "right" })
            {
                Dictionary<string, object> one = ReadAttrs(borders.Element(W + edge), Twips: false, Eighth: true);
                if (one != null)
                {
                    result[edge] = one;
                }
            }

            return result.Count == 0 ? null : result;
        }

        private static Dictionary<string, object> ReadMeasureElement(XElement element)
        {
            return ReadAttrs(element, Twips: true, Eighth: false);
        }

        private static Dictionary<string, object> ReadLineNumbering(XElement element)
        {
            Dictionary<string, object> result = ReadAttrs(element, Twips: true, Eighth: false, zeroOneIsBool: false);
            if (result == null)
            {
                return null;
            }

            if (result.TryGetValue("start", out object start) && start is int stored)
            {
                result["start"] = stored + 1;
            }
            else
            {
                result["start"] = 1;
            }

            return result;
        }

        private static Dictionary<string, object> ReadNote(XElement element, bool endnote)
        {
            if (element == null)
            {
                return null;
            }

            var result = new Dictionary<string, object>(StringComparer.Ordinal);
            string pos = ValOf(element.Element(W + "pos"));
            if (!string.IsNullOrEmpty(pos))
            {
                result["pos"] = pos;
            }

            string fmt = ValOf(element.Element(W + "numFmt"));
            if (!string.IsNullOrEmpty(fmt))
            {
                result["numFmt"] = fmt;
            }

            string start = ValOf(element.Element(W + "numStart"));
            if (int.TryParse(start, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n))
            {
                result["numStart"] = n;
            }

            string restart = ValOf(element.Element(W + "numRestart"));
            if (!string.IsNullOrEmpty(restart))
            {
                result["numRestart"] = restart;
            }

            if (!endnote && result.Count == 0)
            {
                return null;
            }

            return result.Count == 0 ? null : result;
        }

        private static Dictionary<string, object> ReadAttrs(XElement element, bool Twips, bool Eighth, bool zeroOneIsBool = true)
        {
            if (element == null)
            {
                return null;
            }

            var result = new Dictionary<string, object>(StringComparer.Ordinal);
            foreach (XAttribute attr in element.Attributes())
            {
                if (attr.IsNamespaceDeclaration || attr.Name.Namespace != W)
                {
                    continue;
                }

                string name = attr.Name.LocalName;
                if (Eighth && (name == "sz" || name == "space")
                    && int.TryParse(attr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int eighth))
                {
                    result[name] = eighth / 8.0;
                }
                else if (Twips && IsTwipName(name)
                    && int.TryParse(attr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
                {
                    result[name] = Math.Round(twips / 20.0, 2);
                }
                else if (zeroOneIsBool && (attr.Value == "0" || attr.Value == "1" || attr.Value == "true" || attr.Value == "false"))
                {
                    result[name] = attr.Value == "1" || attr.Value == "true";
                }
                else if (int.TryParse(attr.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int integer))
                {
                    result[name] = integer;
                }
                else
                {
                    result[name] = attr.Value;
                }
            }

            return result.Count == 0 ? null : result;
        }

        private static void PutIf(Dictionary<string, object> result, string key, object value)
        {
            if (value != null)
            {
                result[key] = value;
            }
        }

        private static void PutBoolElement(Dictionary<string, object> result, string key, XElement element)
        {
            if (element == null)
            {
                return;
            }

            string val = (string)element.Attribute(W + "val");
            result[key] = string.IsNullOrEmpty(val) || val == "1" || val == "true" || val == "on";
        }

        private static void EnsureBool(Dictionary<string, object> result, string key, bool value)
        {
            if (!result.ContainsKey(key))
            {
                result[key] = value;
            }
        }

        private static string ValOf(XElement element)
        {
            return element == null ? null : (string)element.Attribute(W + "val");
        }

        private static Word.Section ReplaceSectionBreak(
            Word.Document doc,
            int sectionIndex,
            Word.WdSectionStart start)
        {
            Word.Section section = doc.Sections[sectionIndex];
            int startPos = section.Range.Start;
            if (startPos <= doc.Content.Start)
            {
                throw new InvalidOperationException("找不到这一节开头的分节符");
            }

            // 这个符在前一节末尾，上面是前一节的版式。删掉后前一节会改用这一节的版式，插完类型再写回去。
            Dictionary<string, object> previous = Read(doc, sectionIndex - 1);
            previous.Remove("type");
            previous.Remove("evenAndOddHeaders");
            previous.Remove("endnotePr");
            previous.Remove("textDirection");
            previous.Remove("bidi");
            previous.Remove("noEndnote");

            doc.Range(startPos - 1, startPos).Delete();
            Word.Range point = doc.Range(startPos - 1, startPos - 1);
            object kind = Word.WdBreakType.wdSectionBreakContinuous;
            point.InsertBreak(ref kind);
            Word.Section refreshed = doc.Sections[sectionIndex];
            if (start == Word.WdSectionStart.wdSectionNewColumn)
            {
                refreshed.PageSetup.SectionStart = start;
            }

            if (refreshed.PageSetup.SectionStart != start)
            {
                throw new InvalidOperationException("分节类型没有写上");
            }

            RestorePreviousBreakProperties(doc, sectionIndex - 1, previous);
            refreshed = doc.Sections[sectionIndex];
            if (refreshed.PageSetup.SectionStart != start)
            {
                throw new InvalidOperationException("写回前一节版式后，分节类型没有留下");
            }

            return refreshed;
        }

        private static void RestorePreviousBreakProperties(
            Word.Document doc,
            int previousIndex,
            Dictionary<string, object> previous)
        {
            Word.Section section = doc.Sections[previousIndex];
            Word.PageSetup setup = section.PageSetup;
            if (previous.TryGetValue("titlePg", out object titlePg))
            {
                setup.DifferentFirstPageHeaderFooter = ToWordBool(RequireBool(titlePg, "titlePg"));
            }

            if (previous.TryGetValue("vAlign", out object vAlign))
            {
                setup.VerticalAlignment = VAlignFromString(RequireString(vAlign, "vAlign"));
            }

            if (previous.TryGetValue("cols", out object colsObj))
            {
                Dictionary<string, object> cols = AsDict(colsObj);
                if (cols != null && cols.ContainsKey("num"))
                {
                    setup.TextColumns.SetCount(RequireInt(cols["num"], "cols.num"));
                }

                if (cols != null && cols.ContainsKey("sep"))
                {
                    setup.TextColumns.LineBetween = ToWordBool(RequireBool(cols["sep"], "cols.sep"));
                }
            }

            var ignored = new List<string>();
            var failed = new List<Dictionary<string, object>>();
            if (previous.TryGetValue("headerReference", out object header))
            {
                WriteReferences(section, previousIndex, true, AsDict(header), ignored, failed);
            }

            if (previous.TryGetValue("footerReference", out object footer))
            {
                WriteReferences(section, previousIndex, false, AsDict(footer), ignored, failed);
            }

            if (previous.TryGetValue("pgMar", out object marObj))
            {
                Dictionary<string, object> mar = AsDict(marObj);
                if (mar != null)
                {
                    if (mar.ContainsKey("top")) setup.TopMargin = (float)RequireNumber(mar["top"], "pgMar.top");
                    if (mar.ContainsKey("bottom")) setup.BottomMargin = (float)RequireNumber(mar["bottom"], "pgMar.bottom");
                    if (mar.ContainsKey("left")) setup.LeftMargin = (float)RequireNumber(mar["left"], "pgMar.left");
                    if (mar.ContainsKey("right")) setup.RightMargin = (float)RequireNumber(mar["right"], "pgMar.right");
                    if (mar.ContainsKey("header")) setup.HeaderDistance = (float)RequireNumber(mar["header"], "pgMar.header");
                    if (mar.ContainsKey("footer")) setup.FooterDistance = (float)RequireNumber(mar["footer"], "pgMar.footer");
                    if (mar.ContainsKey("gutter")) setup.Gutter = (float)RequireNumber(mar["gutter"], "pgMar.gutter");
                }
            }

            // 页宽、页高、方向写在纸型后面会把刚落下的连续或分栏打回下一页。标准纸型只赋 PaperSize。
            if (!previous.TryGetValue("pgSz", out object szObj))
            {
                return;
            }

            Dictionary<string, object> sz = AsDict(szObj);
            if (sz == null || !sz.ContainsKey("code"))
            {
                return;
            }

            int code = RequireInt(sz["code"], "pgSz.code");
            if ((int)setup.PaperSize != code)
            {
                setup.PaperSize = (Word.WdPaperSize)code;
            }
        }

        private static string SectionStartToType(Word.WdSectionStart start)
        {
            if (start == Word.WdSectionStart.wdSectionContinuous)
            {
                return "continuous";
            }

            if (start == Word.WdSectionStart.wdSectionNewColumn)
            {
                return "nextColumn";
            }

            if (start == Word.WdSectionStart.wdSectionEvenPage)
            {
                return "evenPage";
            }

            if (start == Word.WdSectionStart.wdSectionOddPage)
            {
                return "oddPage";
            }

            return "nextPage";
        }

        private static Word.WdSectionStart TypeToSectionStart(string type)
        {
            if (type == "continuous")
            {
                return Word.WdSectionStart.wdSectionContinuous;
            }

            if (type == "nextColumn")
            {
                return Word.WdSectionStart.wdSectionNewColumn;
            }

            if (type == "evenPage")
            {
                return Word.WdSectionStart.wdSectionEvenPage;
            }

            if (type == "oddPage")
            {
                return Word.WdSectionStart.wdSectionOddPage;
            }

            if (type == "nextPage")
            {
                return Word.WdSectionStart.wdSectionNewPage;
            }

            throw new InvalidOperationException("type 只能是 nextPage、nextColumn、continuous、evenPage、oddPage");
        }

        private static string VAlignToString(Word.WdVerticalAlignment value)
        {
            if (value == Word.WdVerticalAlignment.wdAlignVerticalCenter)
            {
                return "center";
            }

            if (value == Word.WdVerticalAlignment.wdAlignVerticalJustify)
            {
                return "both";
            }

            if (value == Word.WdVerticalAlignment.wdAlignVerticalBottom)
            {
                return "bottom";
            }

            return "top";
        }

        private static Word.WdVerticalAlignment VAlignFromString(string value)
        {
            if (value == "center")
            {
                return Word.WdVerticalAlignment.wdAlignVerticalCenter;
            }

            if (value == "both")
            {
                return Word.WdVerticalAlignment.wdAlignVerticalJustify;
            }

            if (value == "bottom")
            {
                return Word.WdVerticalAlignment.wdAlignVerticalBottom;
            }

            if (value == "top")
            {
                return Word.WdVerticalAlignment.wdAlignVerticalTop;
            }

            throw new InvalidOperationException("vAlign 只能是 top、center、both、bottom");
        }

        private static bool IsTwipName(string name)
        {
            return name == "w" || name == "h" || name == "top" || name == "right" || name == "bottom"
                || name == "left" || name == "header" || name == "footer" || name == "gutter"
                || name == "space" || name == "distance" || name == "linePitch" || name == "charSpace";
        }

        private static double RoundPoint(float value)
        {
            return Math.Round(value, 2);
        }

        private static bool ToBool(int value)
        {
            return value != 0;
        }

        private static int ToWordBool(bool value)
        {
            return value ? -1 : 0;
        }

        private static bool IsNull(object value)
        {
            if (value == null || value is DBNull)
            {
                return true;
            }

            return value is JValue token && token.Type == JTokenType.Null;
        }

        private static string RequireString(object value, string path)
        {
            if (IsNull(value))
            {
                throw new InvalidOperationException(path + " 不能为空");
            }

            string text = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? "";
            if (text.Length == 0)
            {
                throw new InvalidOperationException(path + " 不能为空");
            }

            return text;
        }

        private static bool RequireBool(object value, string path)
        {
            if (value is bool flag)
            {
                return flag;
            }

            string text = RequireString(value, path);
            if (text == "1" || string.Equals(text, "true", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            if (text == "0" || string.Equals(text, "false", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }

            throw new InvalidOperationException(path + " 需要布尔值");
        }

        private static double RequireNumber(object value, string path)
        {
            if (value is double d)
            {
                return d;
            }

            if (value is float f)
            {
                return f;
            }

            if (value is int i)
            {
                return i;
            }

            if (value is long l)
            {
                return l;
            }

            string text = RequireString(value, path);
            if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed))
            {
                return parsed;
            }

            throw new InvalidOperationException(path + " 需要数字");
        }

        private static int RequireInt(object value, string path)
        {
            return (int)Math.Round(RequireNumber(value, path));
        }

        private static Dictionary<string, object> AsDict(object raw)
        {
            if (raw is Dictionary<string, object> dict)
            {
                return dict;
            }

            if (raw is JObject obj)
            {
                var copy = new Dictionary<string, object>(StringComparer.Ordinal);
                foreach (JProperty property in obj.Properties())
                {
                    copy[property.Name] = property.Value;
                }

                return copy;
            }

            if (raw is IDictionary generic)
            {
                var copy = new Dictionary<string, object>(StringComparer.Ordinal);
                foreach (DictionaryEntry entry in generic)
                {
                    copy[Convert.ToString(entry.Key)] = entry.Value;
                }

                return copy;
            }

            return null;
        }

        private static List<object> AsList(object raw)
        {
            if (raw is List<object> list)
            {
                return list;
            }

            if (raw is JArray array)
            {
                return array.ToObject<List<object>>() ?? new List<object>();
            }

            if (raw is IEnumerable sequence && !(raw is string))
            {
                return sequence.Cast<object>().ToList();
            }

            return new List<object>();
        }

        private static void Fail(List<Dictionary<string, object>> failed, string key, string message)
        {
            failed.Add(new Dictionary<string, object>
            {
                ["key"] = key ?? "",
                ["message"] = message ?? ""
            });
        }
    }
}
