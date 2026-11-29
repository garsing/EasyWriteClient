using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public static class TableMarkupExtract
    {
        public static string FromTable(Word.Table table, Word.Document document, out int rows, out int cols)
        {
            return FromTable(table, document, tableId: null, out rows, out cols);
        }

        public static string FromTable(
            Word.Table table,
            Word.Document document,
            string tableId,
            out int rows,
            out int cols)
        {
            if (table == null)
            {
                throw new InvalidOperationException("表格不可用");
            }

            string raw = table.Range.WordOpenXML;
            if (string.IsNullOrEmpty(raw))
            {
                throw new InvalidOperationException("无法获取表格的 XML 内容");
            }

            XDocument xml = XDocument.Parse(raw);
            XElement tbl = xml.Descendants(TableMarkupCatalog.W + "tbl").FirstOrDefault();
            if (tbl == null)
            {
                throw new InvalidOperationException("无法找到表格元素");
            }

            Queue<string> nestedIds = DirectNestedIds(document, tableId);
            bool wps = WpsChartExtract.IsWpsDocument(document);
            TableMarkupTable model = TableMarkupReader.Read(
                tbl,
                WholeFont(table),
                DocumentFont(document),
                nestedIds,
                wps);
            FillLiveLayout(model, table, wps);
            FillLiveOverlap(model, table, wps);
            rows = model.Rows.Count;
            cols = model.ColumnCount;
            return TableMarkupReader.Serialize(model);
        }

        private static void FillLiveOverlap(TableMarkupTable model, Word.Table table, bool wps)
        {
            if (model == null || model.Attrs.ContainsKey("overlap") || table == null)
            {
                return;
            }

            try
            {
                object live;
                try
                {
                    live = ((dynamic)table).AllowOverlap;
                }
                catch (Exception)
                {
                    live = ((dynamic)table.Rows).AllowOverlap;
                }

                bool allow = live != null && Convert.ToInt32(live, CultureInfo.InvariantCulture) != 0;
                if (wps)
                {
                    if (!allow)
                    {
                        model.Attrs["overlap"] = "never";
                    }
                }
                else if (allow)
                {
                    model.Attrs["overlap"] = "overlap";
                }
            }
            catch (Exception)
            {
            }
        }

        private static void FillLiveLayout(TableMarkupTable model, Word.Table table, bool wps)
        {
            if (model == null || model.Attrs.ContainsKey("layout") || table == null)
            {
                return;
            }

            try
            {
                bool autoFit = table.AllowAutoFit;
                if (wps && autoFit)
                {
                    model.Attrs["layout"] = "autofit";
                }
            }
            catch (Exception)
            {
            }
        }

        private static Queue<string> DirectNestedIds(Word.Document document, string tableId)
        {
            string markup = DocumentState.GetNumberedTableMarkup();
            if (string.IsNullOrEmpty(markup) && document != null)
            {
                markup = TableMarkupSkeleton.FromDocument(document);
            }

            return new Queue<string>(NestedTableParentFinder.ListDirectChildIds(markup, tableId));
        }

        private static TableMarkupFont DocumentFont(Word.Document document)
        {
            var font = new TableMarkupFont { Name = "", Size = 0, Color = "" };
            try
            {
                Word.Style normal = document.Styles[Word.WdBuiltinStyle.wdStyleNormal];
                font.Name = FirstName(normal.Font);
                font.Size = normal.Font.Size > 0 && normal.Font.Size < 1000 ? normal.Font.Size : 0;
            }
            catch (Exception)
            {
            }

            return font;
        }

        private static TableMarkupFont WholeFont(Word.Table table)
        {
            try
            {
                Word.Font font = StyleFont(table) ?? table.Range.Font;
                if (font == null)
                {
                    return null;
                }

                return new TableMarkupFont
                {
                    Name = FirstName(font),
                    Size = font.Size > 0 && font.Size < 1000 ? font.Size : 0,
                    Color = ColorHex(font.Color)
                };
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static Word.Font StyleFont(Word.Table table)
        {
            try
            {
                Word.Style style = table.get_Style() as Word.Style;
                if (style != null)
                {
                    return style.Font;
                }
            }
            catch (Exception)
            {
            }

            try
            {
                object raw = ((dynamic)table).Style;
                var style = raw as Word.Style;
                if (style != null)
                {
                    return style.Font;
                }

                if (raw != null)
                {
                    return ((dynamic)raw).Font as Word.Font;
                }
            }
            catch (Exception)
            {
            }

            return null;
        }

        private static string FirstName(Word.Font font)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(font.NameFarEast))
                {
                    return font.NameFarEast;
                }
            }
            catch (Exception)
            {
            }

            try
            {
                return font.Name ?? "";
            }
            catch (Exception)
            {
                return "";
            }
        }

        private static string ColorHex(Word.WdColor color)
        {
            int bgr = (int)color;
            if (bgr < 0)
            {
                return "";
            }

            int r = bgr & 0xFF;
            int g = (bgr >> 8) & 0xFF;
            int b = (bgr >> 16) & 0xFF;
            return r.ToString("X2") + g.ToString("X2") + b.ToString("X2");
        }
    }
}
