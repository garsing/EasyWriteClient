using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Net;
using System.Text;
using System.Xml.Linq;

namespace WordAddIn1
{
    public sealed class TableMarkupFont
    {
        public string Name { get; set; }

        public float Size { get; set; }

        public string Color { get; set; }
    }

    /// <summary>从 w:tbl 抽出 &lt;table&gt; 稿。等于默认的格式属性不写。</summary>
    public static class TableMarkupReader
    {
        private static readonly XNamespace W = TableMarkupCatalog.W;

        private static readonly string[] TableBorders =
        {
            "top", "left", "bottom", "right", "insideH", "insideV", "start", "end"
        };

        private static readonly string[] CellBorders =
        {
            "top", "left", "bottom", "right", "insideH", "insideV", "tl2br", "tr2bl", "start", "end"
        };

        public static string ReadXml(XElement tbl, TableMarkupFont wholeTable, TableMarkupFont documentDefault)
        {
            return ReadXml(tbl, wholeTable, documentDefault, wpsDefaults: false);
        }

        public static string ReadXml(
            XElement tbl,
            TableMarkupFont wholeTable,
            TableMarkupFont documentDefault,
            bool wpsDefaults)
        {
            TableMarkupTable model = Read(tbl, wholeTable, documentDefault, nestedChildIds: null, wpsDefaults);
            return Serialize(model);
        }

        public static TableMarkupTable Read(XElement tbl, TableMarkupFont wholeTable, TableMarkupFont documentDefault)
        {
            return Read(tbl, wholeTable, documentDefault, nestedChildIds: null, wpsDefaults: false);
        }

        public static TableMarkupTable Read(
            XElement tbl,
            TableMarkupFont wholeTable,
            TableMarkupFont documentDefault,
            Queue<string> nestedChildIds)
        {
            return Read(tbl, wholeTable, documentDefault, nestedChildIds, wpsDefaults: false);
        }

        public static TableMarkupTable Read(
            XElement tbl,
            TableMarkupFont wholeTable,
            TableMarkupFont documentDefault,
            Queue<string> nestedChildIds,
            bool wpsDefaults)
        {
            var table = new TableMarkupTable();
            if (tbl == null)
            {
                return table;
            }

            ReadTableProperties(tbl.Element(W + "tblPr"), table.Attrs, wholeTable, documentDefault, wpsDefaults);
            ReadGrid(tbl.Element(W + "tblGrid"), table);
            bool rightToLeft = tbl.Element(W + "tblPr")?.Element(W + "bidiVisual") != null;
            ReadRows(tbl, table, rightToLeft, nestedChildIds ?? new Queue<string>(), wpsDefaults);
            return table;
        }

        public static string Serialize(TableMarkupTable table)
        {
            var sb = new StringBuilder();
            WriteTable(sb, table, 0);
            return sb.ToString();
        }

        private static void ReadTableProperties(
            XElement tblPr,
            Dictionary<string, string> attrs,
            TableMarkupFont wholeTable,
            TableMarkupFont documentDefault,
            bool wpsDefaults)
        {
            if (wholeTable != null)
            {
                TableMarkupFont fallback = documentDefault ?? new TableMarkupFont();
                TableMarkupCatalog.SetIf(attrs, "font-name", wholeTable.Name, fallback.Name);
                if (wholeTable.Size > 0 && Math.Abs(wholeTable.Size - fallback.Size) > 0.05f)
                {
                    attrs["font-size"] = TableMarkupCatalog.FormatPoints(wholeTable.Size);
                }

                string color = TableMarkupCatalog.FormatColor(wholeTable.Color);
                string defColor = TableMarkupCatalog.FormatColor(fallback.Color);
                TableMarkupCatalog.SetIf(attrs, "font-color", color, defColor);
            }

            if (tblPr == null)
            {
                return;
            }

            string style = TableMarkupCatalog.Val(tblPr.Element(W + "tblStyle"), W);
            if (!TableMarkupCatalog.IsDefaultTableStyle(style, wpsDefaults))
            {
                attrs["style"] = style;
            }

            ReadWidth(attrs, "width", tblPr.Element(W + "tblW"), wpsDefaults);
            string layout = TableMarkupCatalog.Val(tblPr.Element(W + "tblLayout"), W);
            if (!TableMarkupCatalog.IsOmittedLayout(layout, wpsDefaults))
            {
                attrs["layout"] = layout;
            }

            string align = TableMarkupCatalog.Val(tblPr.Element(W + "jc"), W);
            TableMarkupCatalog.SetIf(attrs, "align", MapAlign(align), "left");
            ReadWidth(attrs, "indent", tblPr.Element(W + "tblInd"), wpsDefaults);
            ReadMargins(attrs, tblPr.Element(W + "tblCellMar"), wpsDefaults);
            ReadWidth(attrs, "cell-spacing", tblPr.Element(W + "tblCellSpacing"), wpsDefaults);
            ReadShading(attrs, tblPr.Element(W + "shd"));
            bool rightToLeft = tblPr.Element(W + "bidiVisual") != null;
            ReadBorders(attrs, tblPr.Element(W + "tblBorders"), TableBorders, omitDefaultGrid: true, rightToLeft);
            ReadLook(attrs, tblPr.Element(W + "tblLook"));
            if (tblPr.Element(W + "bidiVisual") != null)
            {
                attrs["bidi"] = "1";
            }

            string caption = TableMarkupCatalog.Val(tblPr.Element(W + "tblCaption"), W);
            TableMarkupCatalog.SetIf(attrs, "caption", caption, null);
            string description = TableMarkupCatalog.Val(tblPr.Element(W + "tblDescription"), W);
            TableMarkupCatalog.SetIf(attrs, "description", description, null);
            string overlap = TableMarkupCatalog.Val(tblPr.Element(W + "tblOverlap"), W);
            if (!TableMarkupCatalog.IsOmittedOverlap(overlap, wpsDefaults))
            {
                attrs["overlap"] = overlap;
            }

            ReadFloat(attrs, tblPr.Element(W + "tblpPr"));
        }

        private static void ReadGrid(XElement grid, TableMarkupTable table)
        {
            if (grid == null)
            {
                return;
            }

            foreach (XElement col in grid.Elements(W + "gridCol"))
            {
                string raw = TableMarkupCatalog.Attr(col, W, "w");
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
                {
                    table.ColWidths.Add(TableMarkupCatalog.TwipsToPoints(twips));
                }
            }

            table.HasGrid = table.ColWidths.Count > 0;
        }

        private static void ReadRows(
            XElement tbl,
            TableMarkupTable table,
            bool rightToLeft,
            Queue<string> nestedChildIds,
            bool wpsDefaults)
        {
            List<XElement> rows = tbl.Elements(W + "tr").ToList();
            Dictionary<(int row, int col), int> rowspans =
                TableFormatExtractor.CalculateAllRowspansFromXml(rows, W);
            for (int r = 0; r < rows.Count; r++)
            {
                XElement tr = rows[r];
                var row = new TableMarkupRow();
                ReadRowProperties(tr.Element(W + "trPr"), row.Attrs, wpsDefaults);
                int col = GridBefore(tr.Element(W + "trPr"));
                foreach (XElement tc in tr.Elements(W + "tc"))
                {
                    XElement tcPr = tc.Element(W + "tcPr");
                    int span = GridSpan(tcPr);
                    string vMerge = TableMarkupCatalog.Val(tcPr?.Element(W + "vMerge"), W);
                    bool cont = tcPr?.Element(W + "vMerge") != null
                        && !string.Equals(vMerge, "restart", StringComparison.OrdinalIgnoreCase);
                    if (cont)
                    {
                        col += span;
                        continue;
                    }

                    var cell = new TableMarkupCell();
                    cell.ColSpan = span;
                    if (rowspans.TryGetValue((r, col), out int rs) && rs > 1)
                    {
                        cell.RowSpan = rs;
                    }

                    ReadCellProperties(tcPr, cell.Attrs, rightToLeft, wpsDefaults);
                    ReadCellHostAndNested(tc, tbl, cell, nestedChildIds);

                    row.Cells.Add(cell);
                    col += span;
                }

                table.Rows.Add(row);
            }
        }

        private static void ReadCellHostAndNested(
            XElement tc,
            XElement ownerTbl,
            TableMarkupCell cell,
            Queue<string> nestedChildIds)
        {
            cell.HostParts.Add("");
            foreach (XElement node in tc.Descendants())
            {
                if (node.Name == W + "tbl")
                {
                    XElement parentTbl = node.Ancestors(W + "tbl").FirstOrDefault();
                    if (parentTbl != ownerTbl)
                    {
                        continue;
                    }

                    string nestedId = nestedChildIds != null && nestedChildIds.Count > 0
                        ? nestedChildIds.Dequeue()
                        : "";
                    cell.NestedIds.Add(nestedId ?? "");
                    cell.HostParts.Add("");
                    continue;
                }

                if (node.Name != W + "p")
                {
                    continue;
                }

                XElement paraTbl = node.Ancestors(W + "tbl").FirstOrDefault();
                if (paraTbl != ownerTbl)
                {
                    continue;
                }

                string html = ReadParagraphHtml(node);
                if (html.Length == 0)
                {
                    continue;
                }

                int last = cell.HostParts.Count - 1;
                if (cell.HostParts[last].Length > 0)
                {
                    cell.HostParts[last] += "\n";
                }

                cell.HostParts[last] += html;
            }

            cell.Text = cell.HostParts.Count > 0 ? cell.HostParts[0] : "";
            if (cell.NestedIds.Count == 0 && cell.HostParts.Count == 1)
            {
                cell.HostParts.Clear();
            }
        }

        private static IEnumerable<XElement> DirectNestedTables(XElement tc, XElement ownerTbl)
        {
            foreach (XElement nested in tc.Descendants(W + "tbl"))
            {
                XElement parentTbl = nested.Ancestors(W + "tbl").FirstOrDefault();
                if (parentTbl == ownerTbl)
                {
                    yield return nested;
                }
            }
        }

        private static void ReadRowProperties(XElement trPr, Dictionary<string, string> attrs, bool wpsDefaults)
        {
            if (trPr == null)
            {
                return;
            }

            XElement height = trPr.Element(W + "trHeight");
            if (height != null)
            {
                string rule = TableMarkupCatalog.Attr(height, W, "hRule");
                if (string.IsNullOrEmpty(rule))
                {
                    rule = "atLeast";
                }

                string formatted = null;
                string raw = TableMarkupCatalog.Attr(height, W, "val");
                if (int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
                {
                    formatted = TableMarkupCatalog.FormatPoints(TableMarkupCatalog.TwipsToPoints(twips));
                }

                if (!TableMarkupCatalog.IsOmittedRowHeight(rule, formatted))
                {
                    attrs["height-rule"] = rule;
                    if (formatted != null)
                    {
                        attrs["height"] = formatted;
                    }
                }
            }

            if (trPr.Element(W + "tblHeader") != null)
            {
                attrs["header"] = "1";
            }

            if (trPr.Element(W + "cantSplit") != null)
            {
                attrs["cant-split"] = "1";
            }

            string align = TableMarkupCatalog.Val(trPr.Element(W + "jc"), W);
            TableMarkupCatalog.SetIf(attrs, "align", MapAlign(align), "left");
            ReadWidth(attrs, "cell-spacing", trPr.Element(W + "tblCellSpacing"), wpsDefaults);
            ReadCount(attrs, "grid-before", trPr.Element(W + "gridBefore"));
            ReadCount(attrs, "grid-after", trPr.Element(W + "gridAfter"));
            ReadWidth(attrs, "width-before", trPr.Element(W + "wBefore"), wpsDefaults);
            ReadWidth(attrs, "width-after", trPr.Element(W + "wAfter"), wpsDefaults);
        }

        private static void ReadCellProperties(
            XElement tcPr,
            Dictionary<string, string> attrs,
            bool rightToLeft,
            bool wpsDefaults)
        {
            if (tcPr == null)
            {
                return;
            }

            ReadWidth(attrs, "width", tcPr.Element(W + "tcW"), wpsDefaults);
            ReadShading(attrs, tcPr.Element(W + "shd"));
            string valign = TableMarkupCatalog.Val(tcPr.Element(W + "vAlign"), W);
            TableMarkupCatalog.SetIf(attrs, "valign", valign, "top");
            string direction = TableMarkupCatalog.Val(tcPr.Element(W + "textDirection"), W);
            TableMarkupCatalog.SetIf(attrs, "text-direction", direction, "lrTb");
            ReadMargins(attrs, tcPr.Element(W + "tcMar"), wpsDefaults);
            if (tcPr.Element(W + "noWrap") != null)
            {
                attrs["no-wrap"] = "1";
            }

            if (tcPr.Element(W + "tcFitText") != null)
            {
                attrs["fit-text"] = "1";
            }

            if (tcPr.Element(W + "hideMark") != null)
            {
                attrs["hide-mark"] = "1";
            }

            ReadBorders(attrs, tcPr.Element(W + "tcBorders"), CellBorders, omitDefaultGrid: false, rightToLeft);
        }

        private static string ReadParagraphHtml(XElement p)
        {
            var para = new StringBuilder();
            foreach (XElement run in p.Elements(W + "r"))
            {
                string text = string.Concat(run.Descendants(W + "t").Select(t => (string)t));
                if (text.Length == 0)
                {
                    continue;
                }

                XElement rPr = run.Element(W + "rPr");
                bool bold = rPr?.Element(W + "b") != null
                    && !string.Equals(TableMarkupCatalog.Val(rPr.Element(W + "b"), W), "0", StringComparison.Ordinal);
                bool italic = rPr?.Element(W + "i") != null
                    && !string.Equals(TableMarkupCatalog.Val(rPr.Element(W + "i"), W), "0", StringComparison.Ordinal);
                string color = TableMarkupCatalog.FormatColor(TableMarkupCatalog.Val(rPr?.Element(W + "color"), W));
                if (bold || italic || color != null)
                {
                    para.Append("<span style=\"");
                    if (color != null)
                    {
                        para.Append("color:").Append(color).Append(';');
                    }

                    if (bold)
                    {
                        para.Append("font-weight:bold;");
                    }

                    if (italic)
                    {
                        para.Append("font-style:italic;");
                    }

                    para.Append("\">").Append(WebUtility.HtmlEncode(text)).Append("</span>");
                }
                else
                {
                    para.Append(WebUtility.HtmlEncode(text));
                }
            }

            return para.ToString();
        }

        private static string ReadCellText(XElement tc)
        {
            var sb = new StringBuilder();
            bool anyPara = false;
            foreach (XElement p in tc.Elements(W + "p"))
            {
                string html = ReadParagraphHtml(p);
                if (html.Length == 0)
                {
                    continue;
                }

                if (anyPara)
                {
                    sb.Append('\n');
                }

                sb.Append(html);
                anyPara = true;
            }

            return sb.ToString();
        }

        private static void ReadBorders(
            Dictionary<string, string> attrs,
            XElement borders,
            string[] names,
            bool omitDefaultGrid,
            bool rightToLeft)
        {
            if (borders == null)
            {
                return;
            }

            var formatted = new Dictionary<string, string>();
            foreach (string name in names)
            {
                XElement edge = borders.Element(W + name);
                if (edge == null)
                {
                    continue;
                }

                formatted[name] = TableMarkupCatalog.BorderText(
                    TableMarkupCatalog.Val(edge, W),
                    TableMarkupCatalog.Attr(edge, W, "sz"),
                    TableMarkupCatalog.Attr(edge, W, "color"),
                    TableMarkupCatalog.Attr(edge, W, "space"));
            }

            FoldSide(formatted, "left", rightToLeft ? "end" : "start");
            FoldSide(formatted, "right", rightToLeft ? "start" : "end");

            if (omitDefaultGrid && (IsDefaultGrid(formatted) || IsAllNil(formatted)))
            {
                return;
            }

            foreach (KeyValuePair<string, string> pair in formatted)
            {
                if (pair.Value == "nil" && !omitDefaultGrid)
                {
                    continue;
                }

                attrs["border-" + BorderKey(pair.Key)] = pair.Value;
            }
        }

        private static readonly string[] TableEdgeNames = { "top", "left", "bottom", "right", "insideH", "insideV" };

        private static bool IsDefaultGrid(Dictionary<string, string> formatted)
        {
            return AllTableEdgesMatch(formatted, TableMarkupCatalog.IsDefaultGridBorder);
        }

        private static bool IsAllNil(Dictionary<string, string> formatted)
        {
            return AllTableEdgesMatch(formatted, text => text == "nil");
        }

        private static bool AllTableEdgesMatch(Dictionary<string, string> formatted, Func<string, bool> ok)
        {
            if (formatted == null || formatted.Count < TableEdgeNames.Length)
            {
                return false;
            }

            foreach (string name in TableEdgeNames)
            {
                if (!formatted.TryGetValue(name, out string text) || !ok(text))
                {
                    return false;
                }
            }

            return true;
        }

        private static void FoldSide(Dictionary<string, string> formatted, string physical, string logical)
        {
            if (formatted.ContainsKey(physical))
            {
                formatted.Remove(logical);
                return;
            }

            if (formatted.TryGetValue(logical, out string text))
            {
                formatted[physical] = text;
            }

            formatted.Remove(logical);
        }

        private static string BorderKey(string ooxmlName)
        {
            switch (ooxmlName)
            {
                case "insideH": return "inside-h";
                case "insideV": return "inside-v";
                case "tl2br": return "tl2br";
                case "tr2bl": return "tr2bl";
                default: return ooxmlName;
            }
        }

        private static void ReadShading(Dictionary<string, string> attrs, XElement shd)
        {
            if (shd == null)
            {
                return;
            }

            string fill = TableMarkupCatalog.FormatColor(TableMarkupCatalog.Attr(shd, W, "fill"));
            TableMarkupCatalog.SetIf(attrs, "fill", fill, null);
            string style = TableMarkupCatalog.Val(shd, W);
            TableMarkupCatalog.SetIf(attrs, "fill-style", style, "clear");
            string color = TableMarkupCatalog.FormatColor(TableMarkupCatalog.Attr(shd, W, "color"));
            TableMarkupCatalog.SetIf(attrs, "fill-color", color, null);
        }

        private static void ReadMargins(Dictionary<string, string> attrs, XElement mar, bool wpsDefaults)
        {
            if (mar == null)
            {
                return;
            }

            ReadWidth(attrs, "margin-top", mar.Element(W + "top"), wpsDefaults);
            ReadWidth(attrs, "margin-left", mar.Element(W + "left"), wpsDefaults);
            ReadWidth(attrs, "margin-bottom", mar.Element(W + "bottom"), wpsDefaults);
            ReadWidth(attrs, "margin-right", mar.Element(W + "right"), wpsDefaults);
        }

        private static void ReadWidth(Dictionary<string, string> attrs, string key, XElement element, bool wpsDefaults)
        {
            if (element == null)
            {
                return;
            }

            string formatted = TableMarkupCatalog.FormatWidth(
                TableMarkupCatalog.Attr(element, W, "type"),
                TableMarkupCatalog.Attr(element, W, "w"));
            if (key == "width" && formatted == "auto")
            {
                return;
            }

            if ((key == "indent" || key.StartsWith("margin", StringComparison.Ordinal) || key == "cell-spacing"
                    || key == "width-before" || key == "width-after")
                && TableMarkupCatalog.IsOmittedLength(formatted, wpsDefaults))
            {
                return;
            }

            string omit = key == "width" && formatted == "0" ? formatted : null;
            TableMarkupCatalog.SetIf(attrs, key, formatted, omit);
        }

        private static void ReadLook(Dictionary<string, string> attrs, XElement look)
        {
            if (look == null)
            {
                return;
            }

            var on = new List<string>();
            AddLook(on, look, "firstRow", "header");
            AddLook(on, look, "lastRow", "total");
            AddLook(on, look, "firstColumn", "first-col");
            AddLook(on, look, "lastColumn", "last-col");
            if (TableMarkupCatalog.Attr(look, W, "noHBand") == "0")
            {
                on.Add("band-row");
            }

            if (TableMarkupCatalog.Attr(look, W, "noVBand") == "0")
            {
                on.Add("band-col");
            }

            if (on.Count == 0)
            {
                AddLookFromVal(on, TableMarkupCatalog.Attr(look, W, "val"));
            }

            if (!TableMarkupCatalog.IsOmittedLook(on))
            {
                attrs["look"] = string.Join(" ", on);
            }
        }

        private static void AddLook(List<string> on, XElement look, string attr, string token)
        {
            if (TableMarkupCatalog.Attr(look, W, attr) == "1")
            {
                on.Add(token);
            }
        }

        private static void AddLookFromVal(List<string> on, string raw)
        {
            if (string.IsNullOrWhiteSpace(raw)
                || !int.TryParse(raw, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out int bits)
                || bits == 0)
            {
                return;
            }

            if ((bits & 0x0020) != 0)
            {
                on.Add("header");
            }

            if ((bits & 0x0040) != 0)
            {
                on.Add("total");
            }

            if ((bits & 0x0080) != 0)
            {
                on.Add("first-col");
            }

            if ((bits & 0x0100) != 0)
            {
                on.Add("last-col");
            }

            if ((bits & 0x0200) == 0)
            {
                on.Add("band-row");
            }

            if ((bits & 0x0400) == 0)
            {
                on.Add("band-col");
            }
        }

        private static void ReadFloat(Dictionary<string, string> attrs, XElement pPr)
        {
            if (pPr == null)
            {
                return;
            }

            attrs["wrap"] = "around";
            Copy(attrs, "x-anchor", TableMarkupCatalog.Attr(pPr, W, "horzAnchor"));
            Copy(attrs, "y-anchor", TableMarkupCatalog.Attr(pPr, W, "vertAnchor"));
            Copy(attrs, "x-spec", TableMarkupCatalog.Attr(pPr, W, "tblpXSpec"));
            Copy(attrs, "y-spec", TableMarkupCatalog.Attr(pPr, W, "tblpYSpec"));
            CopyTwips(attrs, "x", TableMarkupCatalog.Attr(pPr, W, "tblpX"));
            CopyTwips(attrs, "y", TableMarkupCatalog.Attr(pPr, W, "tblpY"));
            CopyTwips(attrs, "from-left", TableMarkupCatalog.Attr(pPr, W, "leftFromText"), omitWrapFrom: true);
            CopyTwips(attrs, "from-right", TableMarkupCatalog.Attr(pPr, W, "rightFromText"), omitWrapFrom: true);
            CopyTwips(attrs, "from-top", TableMarkupCatalog.Attr(pPr, W, "topFromText"), omitWrapFrom: true);
            CopyTwips(attrs, "from-bottom", TableMarkupCatalog.Attr(pPr, W, "bottomFromText"), omitWrapFrom: true);
        }

        private static void Copy(Dictionary<string, string> attrs, string key, string value)
        {
            if (!string.IsNullOrEmpty(value))
            {
                attrs[key] = value;
            }
        }

        private static void CopyTwips(Dictionary<string, string> attrs, string key, string raw)
        {
            CopyTwips(attrs, key, raw, omitWrapFrom: false);
        }

        private static void CopyTwips(Dictionary<string, string> attrs, string key, string raw, bool omitWrapFrom)
        {
            if (!int.TryParse(raw, NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips))
            {
                return;
            }

            string formatted = TableMarkupCatalog.FormatPoints(TableMarkupCatalog.TwipsToPoints(twips));
            if (omitWrapFrom && TableMarkupCatalog.IsOmittedWrapFromText(formatted))
            {
                return;
            }

            attrs[key] = formatted;
        }

        private static void ReadCount(Dictionary<string, string> attrs, string key, XElement element)
        {
            string val = TableMarkupCatalog.Val(element, W);
            if (!string.IsNullOrEmpty(val) && val != "0")
            {
                attrs[key] = val;
            }
        }

        private static int GridBefore(XElement trPr)
        {
            string val = TableMarkupCatalog.Val(trPr?.Element(W + "gridBefore"), W);
            return int.TryParse(val, out int n) ? n : 0;
        }

        private static int GridSpan(XElement tcPr)
        {
            string val = TableMarkupCatalog.Val(tcPr?.Element(W + "gridSpan"), W);
            return int.TryParse(val, out int n) && n > 0 ? n : 1;
        }

        private static string MapAlign(string jc)
        {
            if (string.Equals(jc, "center", StringComparison.OrdinalIgnoreCase)
                || string.Equals(jc, "right", StringComparison.OrdinalIgnoreCase)
                || string.Equals(jc, "left", StringComparison.OrdinalIgnoreCase))
            {
                return jc.ToLowerInvariant();
            }

            return null;
        }

        private static void WriteTable(StringBuilder sb, TableMarkupTable table, int indent)
        {
            string pad = new string(' ', indent);
            sb.Append(pad).Append("<table");
            WriteAttrs(sb, table.Attrs);
            sb.Append(">\n");
            if (table.HasGrid)
            {
                sb.Append(pad).Append("  <tblGrid>\n");
                foreach (float width in table.ColWidths)
                {
                    sb.Append(pad).Append("    <gridCol width=\"")
                        .Append(TableMarkupCatalog.FormatPoints(width)).Append("\"/>\n");
                }

                sb.Append(pad).Append("  </tblGrid>\n");
            }

            foreach (TableMarkupRow row in table.Rows)
            {
                sb.Append(pad).Append("  <tr");
                WriteAttrs(sb, row.Attrs);
                sb.Append(">\n");
                foreach (TableMarkupCell cell in row.Cells)
                {
                    sb.Append(pad).Append("    <td");
                    if (cell.ColSpan > 1)
                    {
                        sb.Append(" colspan=\"").Append(cell.ColSpan.ToString(CultureInfo.InvariantCulture)).Append('"');
                    }

                    if (cell.RowSpan > 1)
                    {
                        sb.Append(" rowspan=\"").Append(cell.RowSpan.ToString(CultureInfo.InvariantCulture)).Append('"');
                    }

                    WriteAttrs(sb, cell.Attrs);
                    bool empty = HostEmpty(cell)
                        && cell.Nested.Count == 0
                        && cell.NestedIds.Count == 0;
                    if (empty)
                    {
                        sb.Append("/>\n");
                        continue;
                    }

                    sb.Append(">");
                    WriteCellInner(sb, cell, indent, pad);
                    sb.Append("</td>\n");
                }

                sb.Append(pad).Append("  </tr>\n");
            }

            sb.Append(pad).Append("</table>\n");
        }

        private static bool HostEmpty(TableMarkupCell cell)
        {
            if (!string.IsNullOrEmpty(cell.Text))
            {
                return false;
            }

            foreach (string part in cell.HostParts)
            {
                if (!string.IsNullOrEmpty(part))
                {
                    return false;
                }
            }

            return true;
        }

        private static void WriteCellInner(StringBuilder sb, TableMarkupCell cell, int indent, string pad)
        {
            if (cell.NestedIds.Count > 0)
            {
                var parts = new List<string>();
                if (cell.HostParts.Count > 0)
                {
                    parts.AddRange(cell.HostParts);
                }
                else
                {
                    parts.Add(cell.Text ?? "");
                }
                while (parts.Count < cell.NestedIds.Count + 1)
                {
                    parts.Add("");
                }

                for (int i = 0; i < cell.NestedIds.Count; i++)
                {
                    sb.Append(parts[i]);
                    sb.Append("<table");
                    if (!string.IsNullOrEmpty(cell.NestedIds[i]))
                    {
                        sb.Append(" id=\"").Append(WebUtility.HtmlEncode(cell.NestedIds[i])).Append('"');
                    }

                    sb.Append("/>");
                }

                sb.Append(parts[cell.NestedIds.Count]);
                return;
            }

            sb.Append(cell.Text);
            foreach (TableMarkupTable nested in cell.Nested)
            {
                sb.Append("\n");
                WriteTable(sb, nested, indent + 6);
                sb.Append(pad).Append("    ");
            }
        }

        private static void WriteAttrs(StringBuilder sb, Dictionary<string, string> attrs)
        {
            foreach (KeyValuePair<string, string> pair in attrs)
            {
                sb.Append(' ').Append(pair.Key).Append("=\"").Append(EscapeAttr(pair.Value)).Append('"');
            }
        }

        private static string EscapeAttr(string value)
        {
            return WebUtility.HtmlEncode(value ?? "");
        }
    }
}
