using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;

namespace WordAddIn1
{
    public static class TableMarkupParser
    {
        public static TableMarkupParseResult Parse(string xml)
        {
            if (string.IsNullOrWhiteSpace(xml))
            {
                return Fail("未提供 XML 内容");
            }

            XDocument doc;
            try
            {
                doc = XDocument.Parse(xml, LoadOptions.PreserveWhitespace);
            }
            catch (Exception ex)
            {
                return Fail("XML 解析失败: " + ex.Message);
            }

            if (doc.Root == null || !string.Equals(doc.Root.Name.LocalName, "table", StringComparison.Ordinal))
            {
                return Fail(TableMarkupCatalog.RejectOldXml);
            }

            return new TableMarkupParseResult
            {
                Success = true,
                Table = ReadTable(doc.Root)
            };
        }

        private static TableMarkupTable ReadTable(XElement element)
        {
            var table = new TableMarkupTable();
            CopyAttrs(element, table.Attrs);
            XElement grid = element.Elements().FirstOrDefault(e => e.Name.LocalName == "tblGrid");
            if (grid != null)
            {
                foreach (XElement col in grid.Elements().Where(e => e.Name.LocalName == "gridCol"))
                {
                    string width = Attr(col, "width");
                    if (TableMarkupCatalog.TryParsePoints(width, out float points))
                    {
                        table.ColWidths.Add(points);
                    }
                }

                table.HasGrid = table.ColWidths.Count > 0;
            }

            foreach (XElement tr in element.Elements().Where(e => e.Name.LocalName == "tr"))
            {
                var row = new TableMarkupRow();
                CopyAttrs(tr, row.Attrs);
                foreach (XElement td in tr.Elements().Where(e => e.Name.LocalName == "td" || e.Name.LocalName == "th"))
                {
                    var cell = new TableMarkupCell();
                    CopyAttrs(td, cell.Attrs);
                    cell.ColSpan = IntAttr(td, "colspan", 1);
                    cell.RowSpan = IntAttr(td, "rowspan", 1);
                    cell.Attrs.Remove("colspan");
                    cell.Attrs.Remove("rowspan");
                    cell.HostParts.Add("");
                    foreach (XNode node in td.Nodes())
                    {
                        XElement nested = node as XElement;
                        if (nested != null && nested.Name.LocalName == "table")
                        {
                            bool stub = !nested.Elements().Any(e => e.Name.LocalName == "tr");
                            string nestedId = Attr(nested, "id");
                            if (stub)
                            {
                                if (!string.IsNullOrEmpty(nestedId))
                                {
                                    cell.NestedIds.Add(nestedId);
                                }
                            }
                            else
                            {
                                cell.Nested.Add(ReadTable(nested));
                            }

                            cell.HostParts.Add("");
                            continue;
                        }

                        XText text = node as XText;
                        string chunk = text != null
                            ? text.Value
                            : node.ToString(SaveOptions.DisableFormatting);
                        cell.HostParts[cell.HostParts.Count - 1] += chunk ?? "";
                    }

                    cell.Text = cell.HostParts[0];
                    if (cell.NestedIds.Count == 0 && cell.Nested.Count == 0)
                    {
                        cell.HostParts.Clear();
                    }

                    row.Cells.Add(cell);
                }

                table.Rows.Add(row);
            }

            return table;
        }

        private static void CopyAttrs(XElement element, Dictionary<string, string> attrs)
        {
            foreach (XAttribute attr in element.Attributes())
            {
                string name = attr.Name.LocalName;
                if (name == "band-size-row" || name == "band-size-col" || name == "hidden"
                    || name == "cnf" || name == "div-id" || name == "headers")
                {
                    continue;
                }

                attrs[name] = attr.Value;
            }
        }

        private static string Attr(XElement element, string name)
        {
            return element.Attribute(name)?.Value;
        }

        private static int IntAttr(XElement element, string name, int fallback)
        {
            string raw = Attr(element, name);
            return int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int n) && n > 0 ? n : fallback;
        }

        private static TableMarkupParseResult Fail(string error)
        {
            return new TableMarkupParseResult { Success = false, Error = error };
        }
    }
}
