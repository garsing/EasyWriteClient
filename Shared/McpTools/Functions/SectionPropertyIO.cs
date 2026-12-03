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
    /// 一节的 sectPr。COM 能写的走 PageSetup / TextColumns / HeaderFooter，其余改该节 WordOpenXML 里的 w:sectPr。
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
            "vAlign", "titlePg", "textDirection", "bidi", "rtlGutter", "formProt", "noEndnote",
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
            var xmlMutations = new List<Action<XElement>>();
            var xmlKeys = new List<string>();

            foreach (KeyValuePair<string, object> pair in args)
            {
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
                    WriteKey(doc, section, sectionIndex, pair.Key, pair.Value, succeeded, failed, xmlMutations, xmlKeys);
                }
                catch (Exception ex)
                {
                    Fail(failed, pair.Key, ex.Message);
                }
            }

            if (xmlMutations.Count == 0)
            {
                return;
            }

            try
            {
                ApplyXml(section, xmlMutations);
                succeeded.AddRange(xmlKeys);
            }
            catch (Exception ex)
            {
                foreach (string key in xmlKeys)
                {
                    Fail(failed, key, ex.Message);
                }
            }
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
            Word.Section section,
            int sectionIndex,
            string key,
            object value,
            List<string> succeeded,
            List<Dictionary<string, object>> failed,
            List<Action<XElement>> xmlMutations,
            List<string> xmlKeys)
        {
            switch (key)
            {
                case "type":
                    section.PageSetup.SectionStart = TypeToSectionStart(RequireString(value, key));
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
                    WriteCols(section.PageSetup, AsDict(value), succeeded, failed, xmlMutations, xmlKeys);
                    return;
                case "headerReference":
                    WriteReferences(section, sectionIndex, header: true, AsDict(value), succeeded, failed);
                    return;
                case "footerReference":
                    WriteReferences(section, sectionIndex, header: false, AsDict(value), succeeded, failed);
                    return;
                default:
                    xmlMutations.Add(sect => WriteXmlElement(sect, key, value));
                    xmlKeys.Add(key);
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
                    setup.PaperSize = (Word.WdPaperSize)RequireInt(value["code"], "pgSz.code");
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
            List<Dictionary<string, object>> failed,
            List<Action<XElement>> xmlMutations,
            List<string> xmlKeys)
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
                xmlMutations.Add(sect => WriteXmlElement(sect, "cols", value));
                xmlKeys.Add("cols.col");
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

        private static void MergeXml(Word.Section section, Dictionary<string, object> result)
        {
            XElement sect = TryReadSectPr(section);
            if (sect == null)
            {
                return;
            }

            PutIf(result, "paperSrc", ReadAttrs(sect.Element(W + "paperSrc"), Twips: false, Eighth: false));
            PutIf(result, "pgBorders", ReadBorders(sect.Element(W + "pgBorders")));
            PutIf(result, "lnNumType", ReadMeasureElement(sect.Element(W + "lnNumType")));
            PutIf(result, "pgNumType", ReadAttrs(sect.Element(W + "pgNumType"), Twips: false, Eighth: false));
            PutIf(result, "textDirection", ValOf(sect.Element(W + "textDirection")));
            PutBoolElement(result, "bidi", sect.Element(W + "bidi"));
            PutBoolElement(result, "rtlGutter", sect.Element(W + "rtlGutter"));
            PutBoolElement(result, "formProt", sect.Element(W + "formProt"));
            PutBoolElement(result, "noEndnote", sect.Element(W + "noEndnote"));
            PutIf(result, "docGrid", ReadMeasureElement(sect.Element(W + "docGrid")));
            PutIf(result, "footnotePr", ReadNote(sect.Element(W + "footnotePr"), endnote: false));
            PutIf(result, "endnotePr", ReadNote(sect.Element(W + "endnotePr"), endnote: true));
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
            EnsureBool(result, "formProt", false);
            EnsureBool(result, "noEndnote", false);
            if (!result.ContainsKey("docGrid"))
            {
                result["docGrid"] = new Dictionary<string, object>(StringComparer.Ordinal)
                {
                    ["type"] = "default"
                };
            }
        }

        private static void ApplyXml(Word.Section section, List<Action<XElement>> mutations)
        {
            Word.Range range = FindSectPrRange(section);
            string xml = range.WordOpenXML ?? "";
            if (!TrySliceSectPr(xml, out int start, out int end, out string slice))
            {
                throw new InvalidOperationException("这一节的 XML 里没有 sectPr");
            }

            XElement box = XElement.Parse(
                "<root xmlns:w=\"" + W.NamespaceName + "\">" + slice + "</root>");
            XElement sect = box.Elements().First();
            foreach (Action<XElement> mutation in mutations)
            {
                mutation(sect);
            }

            string rebuilt = sect.ToString(SaveOptions.DisableFormatting);
            string patched = xml.Substring(0, start) + rebuilt + xml.Substring(end);
            range.InsertXML(patched);
        }

        private static void WriteXmlElement(XElement sect, string key, object value)
        {
            if (key == "textDirection")
            {
                UpsertVal(sect, "textDirection", RequireString(value, key));
                return;
            }

            if (key == "footnotePr" || key == "endnotePr")
            {
                WriteNote(sect, key, AsDict(value));
                return;
            }

            if (key == "bidi" || key == "rtlGutter" || key == "formProt" || key == "noEndnote" || key == "titlePg")
            {
                UpsertOnOff(sect, key, RequireBool(value, key));
                return;
            }

            Dictionary<string, object> dict = AsDict(value);
            if (dict == null)
            {
                throw new InvalidOperationException(key + " 需要对象");
            }

            XElement element = sect.Element(W + key);
            if (element == null)
            {
                element = new XElement(W + key);
                sect.Add(element);
            }

            foreach (KeyValuePair<string, object> pair in dict)
            {
                if (pair.Key == "top" || pair.Key == "left" || pair.Key == "bottom" || pair.Key == "right")
                {
                    Dictionary<string, object> edge = AsDict(pair.Value);
                    if (edge == null)
                    {
                        continue;
                    }

                    XElement edgeEl = element.Element(W + pair.Key);
                    if (edgeEl == null)
                    {
                        edgeEl = new XElement(W + pair.Key);
                        element.Add(edgeEl);
                    }

                    WriteAttrs(edgeEl, edge, eighth: true);
                    continue;
                }

                if (pair.Key == "col")
                {
                    foreach (XElement old in element.Elements(W + "col").ToList())
                    {
                        old.Remove();
                    }

                    foreach (object item in AsList(pair.Value))
                    {
                        Dictionary<string, object> col = AsDict(item);
                        if (col == null)
                        {
                            continue;
                        }

                        var colEl = new XElement(W + "col");
                        WriteAttrs(colEl, col, eighth: false);
                        element.Add(colEl);
                    }

                    continue;
                }

                if (IsNull(pair.Value))
                {
                    element.Attribute(W + pair.Key)?.Remove();
                    continue;
                }

                WriteAttrs(element, new Dictionary<string, object> { [pair.Key] = pair.Value }, eighth: false);
            }
        }

        private static void WriteAttrs(XElement element, Dictionary<string, object> attrs, bool eighth)
        {
            foreach (KeyValuePair<string, object> pair in attrs)
            {
                if (IsNull(pair.Value))
                {
                    element.Attribute(W + pair.Key)?.Remove();
                    continue;
                }

                string raw;
                if (eighth && (pair.Key == "sz" || pair.Key == "space"))
                {
                    raw = ToEighths(RequireNumber(pair.Value, pair.Key)).ToString(CultureInfo.InvariantCulture);
                }
                else if (!eighth && IsTwipName(pair.Key))
                {
                    raw = ToTwips(RequireNumber(pair.Value, pair.Key)).ToString(CultureInfo.InvariantCulture);
                }
                else if (pair.Value is bool flag)
                {
                    raw = flag ? "1" : "0";
                }
                else
                {
                    raw = Convert.ToString(pair.Value, CultureInfo.InvariantCulture);
                }

                element.SetAttributeValue(W + pair.Key, raw);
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

            Dictionary<string, object> result = ReadAttrs(borders, Twips: false, Eighth: false);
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

        private static Dictionary<string, object> ReadAttrs(XElement element, bool Twips, bool Eighth)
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
                else if (attr.Value == "0" || attr.Value == "1" || attr.Value == "true" || attr.Value == "false")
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

        private static void WriteNote(XElement sect, string key, Dictionary<string, object> value)
        {
            if (value == null)
            {
                throw new InvalidOperationException(key + " 需要对象");
            }

            XElement element = sect.Element(W + key);
            if (element == null)
            {
                element = new XElement(W + key);
                sect.Add(element);
            }

            foreach (string child in new[] { "pos", "numFmt", "numStart", "numRestart" })
            {
                if (!value.ContainsKey(child))
                {
                    continue;
                }

                if (IsNull(value[child]))
                {
                    element.Element(W + child)?.Remove();
                    continue;
                }

                UpsertVal(element, child, Convert.ToString(value[child], CultureInfo.InvariantCulture));
            }
        }

        private static void UpsertVal(XElement sect, string name, string val)
        {
            XElement element = sect.Element(W + name);
            if (element == null)
            {
                element = new XElement(W + name);
                sect.Add(element);
            }

            element.SetAttributeValue(W + "val", val);
        }

        private static void UpsertOnOff(XElement sect, string name, bool on)
        {
            UpsertVal(sect, name, on ? "1" : "0");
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

        private static int ToTwips(double points)
        {
            return (int)Math.Round(points * 20.0);
        }

        private static int ToEighths(double points)
        {
            return (int)Math.Round(points * 8.0);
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
