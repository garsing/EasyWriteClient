using System;
using System.Linq;
using System.Xml.Linq;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    public static class TableMarkupExtract
    {
        public static string FromTable(Word.Table table, Word.Document document, out int rows, out int cols)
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

            TableMarkupTable model = TableMarkupReader.Read(tbl, WholeFont(table), DocumentFont(document));
            rows = model.Rows.Count;
            cols = model.ColumnCount;
            return TableMarkupReader.Serialize(model);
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
                Word.Style style = table.get_Style() as Word.Style;
                if (style == null)
                {
                    return null;
                }

                Word.Font font = style.Table.Condition((Word.WdConditionCode)12).Font;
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
