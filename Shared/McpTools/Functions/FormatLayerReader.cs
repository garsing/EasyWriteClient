using System;
using System.Collections.Generic;
using System.Linq;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>给定一个段落 Range，返回字符三层和段落三层。格式工具和目录 get 都走这里。</summary>
    public static class FormatLayerReader
    {
        private static readonly XNamespace W =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static bool TryReadParagraph(
            Word.Range range,
            out Dictionary<string, object> fontLayers,
            out Dictionary<string, object> paragraphLayers,
            out string error)
        {
            fontLayers = null;
            paragraphLayers = null;
            error = null;
            if (range == null)
            {
                error = "范围为空";
                return false;
            }

            if (!CharFormatRunReader.TryRead(range, out List<Dictionary<string, object>> runs, out error))
            {
                return false;
            }

            fontLayers = FirstTextLayers(runs);
            Word.Range paragraph = range;
            try
            {
                if (range.Paragraphs != null && range.Paragraphs.Count > 0)
                {
                    paragraph = range.Paragraphs[1].Range;
                }
            }
            catch (Exception)
            {
                paragraph = range;
            }

            if (!TryParagraphLayers(paragraph, out paragraphLayers, out error))
            {
                return false;
            }

            return true;
        }

        private static Dictionary<string, object> FirstTextLayers(List<Dictionary<string, object>> runs)
        {
            if (runs != null)
            {
                foreach (Dictionary<string, object> run in runs)
                {
                    run.TryGetValue("text", out object text);
                    string value = text == null ? "" : text.ToString();
                    if (string.IsNullOrWhiteSpace(value))
                    {
                        continue;
                    }

                    if (run.TryGetValue("format_layers", out object layers) && layers is Dictionary<string, object> map)
                    {
                        return map;
                    }
                }
            }

            return new Dictionary<string, object>
            {
                ["direct"] = new Dictionary<string, object>(),
                ["style"] = new List<Dictionary<string, object>>(),
                ["final"] = new Dictionary<string, object>()
            };
        }

        private static bool TryParagraphLayers(
            Word.Range paragraph,
            out Dictionary<string, object> layers,
            out string error)
        {
            layers = null;
            error = null;
            string raw;
            try
            {
                raw = paragraph.WordOpenXML;
            }
            catch (Exception ex)
            {
                error = "读取段落 OOXML 失败: " + ex.Message;
                return false;
            }

            if (string.IsNullOrEmpty(raw))
            {
                error = "段落 OOXML 为空";
                return false;
            }

            XDocument xml;
            try
            {
                xml = XDocument.Parse(raw);
            }
            catch (Exception ex)
            {
                error = "段落 OOXML 解析失败: " + ex.Message;
                return false;
            }

            XElement body = xml.Descendants(W + "p").FirstOrDefault();
            if (body == null)
            {
                error = "段落 OOXML 里没有 w:p";
                return false;
            }

            Dictionary<string, ParaFormatOoxmlReader.StyleRec> styles = ParaFormatOoxmlReader.LoadStyles(xml);
            Dictionary<string, object> defaults = ParaFormatOoxmlReader.LoadDocDefaults(xml);
            ParaFormatOoxmlReader.ReadLayers(body, styles, defaults, out Dictionary<string, object> direct, out Dictionary<string, object> style, out Dictionary<string, object> final);
            layers = new Dictionary<string, object>
            {
                ["direct"] = direct,
                ["style"] = style,
                ["final"] = final
            };
            return true;
        }
    }
}
