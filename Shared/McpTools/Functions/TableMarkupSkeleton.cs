using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// 只抽表骨架：<c>table/tr/td</c> 嵌套与 WordReader 一致（跳过纵向合并延续格）。
    /// 给 NestedTableParentFinder 指路，不进 ReadWord。
    /// </summary>
    public static class TableMarkupSkeleton
    {
        public const string IdPrefix = "T_sk";

        private static readonly XNamespace W =
            "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        public static XElement BodyFromDocument(Word.Document document)
        {
            if (document == null)
            {
                return null;
            }

            try
            {
                string xml = document.Content.WordOpenXML;
                if (string.IsNullOrEmpty(xml))
                {
                    return null;
                }

                XDocument doc = XDocument.Parse(xml);
                return doc.Descendants(W + "body").FirstOrDefault();
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[TableResolve] 表骨架 WordOpenXML 失败: {ex.Message}");
                return null;
            }
        }

        public static string FromDocument(Word.Document document)
        {
            return FromBody(BodyFromDocument(document));
        }

        public static string FromOpenXml(string xml)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return "";
            }

            try
            {
                XDocument doc = XDocument.Parse(xml);
                XElement body = doc.Descendants(W + "body").FirstOrDefault();
                if (body == null)
                {
                    return "";
                }

                return FromBody(body);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine($"[TableResolve] 表骨架解析失败: {ex.Message}");
                return "";
            }
        }

        public static string FromBody(XElement body)
        {
            if (body == null)
            {
                return "";
            }

            var sb = new StringBuilder();
            int n = 0;
            AppendElement(body, sb, ref n, null);
            return sb.ToString();
        }

        /// <summary>
        /// 与 <see cref="FromBody"/> 同一条顺序：跳过 <c>w:del</c> 和名字以 Pr 结尾的元素，嵌套表在父格里按出现顺序。
        /// </summary>
        public static List<XElement> ListBodyTables(XElement body)
        {
            var tables = new List<XElement>();
            if (body == null)
            {
                return tables;
            }

            int n = 0;
            AppendElement(body, null, ref n, tables);
            return tables;
        }

        private static void AppendElement(XElement element, StringBuilder sb, ref int n, List<XElement> tables)
        {
            if (element == null)
            {
                return;
            }

            string local = element.Name.LocalName;
            if (string.Equals(local, "del", StringComparison.OrdinalIgnoreCase)
                || local.EndsWith("Pr", StringComparison.Ordinal))
            {
                return;
            }

            if (element.Name == W + "tbl")
            {
                tables?.Add(element);
                AppendTable(element, sb, ref n, tables);
                return;
            }

            foreach (XElement child in element.Elements())
            {
                AppendElement(child, sb, ref n, tables);
            }
        }

        private static void AppendTable(XElement table, StringBuilder sb, ref int n, List<XElement> tables)
        {
            int id = n;
            n++;
            if (sb != null)
            {
                sb.Append("<table id=\"").Append(IdPrefix).Append(id).Append("\">");
            }
            List<XElement> rows = table.Elements(W + "tr").ToList();
            Dictionary<(int row, int col), int> rowspanMap =
                TableFormatExtractor.CalculateAllRowspansFromXml(rows, W);
            for (int rowIdx = 0; rowIdx < rows.Count; rowIdx++)
            {
                if (sb != null)
                {
                    sb.Append("<tr>");
                }
                int logicalCol = 0;
                foreach (XElement cell in rows[rowIdx].Elements(W + "tc"))
                {
                    ReadCellSpans(cell, rowIdx, logicalCol, rowspanMap, out int colspan, out int rowspan, out bool vContinue);
                    if (vContinue)
                    {
                        logicalCol += colspan;
                        continue;
                    }

                    if (sb != null)
                    {
                        sb.Append("<td");
                        if (colspan > 1)
                        {
                            sb.Append(" colspan=\"").Append(colspan).Append("\"");
                        }

                        if (rowspan > 1)
                        {
                            sb.Append(" rowspan=\"").Append(rowspan).Append("\"");
                        }

                        sb.Append(">");
                    }

                    AppendElement(cell, sb, ref n, tables);
                    if (sb != null)
                    {
                        sb.Append("</td>");
                    }
                    logicalCol += colspan;
                }

                if (sb != null)
                {
                    sb.Append("</tr>");
                }
            }

            if (sb != null)
            {
                sb.Append("</table>");
            }
        }

        private static void ReadCellSpans(
            XElement cell,
            int rowIdx,
            int logicalCol,
            Dictionary<(int row, int col), int> rowspanMap,
            out int colspan,
            out int rowspan,
            out bool vContinue)
        {
            colspan = 1;
            rowspan = 1;
            vContinue = false;
            XElement tcPr = cell.Element(W + "tcPr");
            XElement gridSpan = tcPr?.Element(W + "gridSpan");
            if (gridSpan != null)
            {
                string val = TableFormatExtractor.GetValAttributeFromXml(gridSpan);
                if (!string.IsNullOrEmpty(val) && int.TryParse(val, out int parsed) && parsed > 1)
                {
                    colspan = parsed;
                }
            }

            XElement vMerge = tcPr?.Element(W + "vMerge");
            if (vMerge == null)
            {
                return;
            }

            string mergeVal = TableFormatExtractor.GetValAttributeFromXml(vMerge);
            if (string.Equals(mergeVal, "restart", StringComparison.OrdinalIgnoreCase))
            {
                if (rowspanMap != null
                    && rowspanMap.TryGetValue((rowIdx, logicalCol), out int calculated)
                    && calculated > 1)
                {
                    rowspan = calculated;
                }

                return;
            }

            vContinue = true;
        }
    }
}
