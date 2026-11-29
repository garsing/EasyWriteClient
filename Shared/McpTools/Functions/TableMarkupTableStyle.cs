using System;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// Word 的 Table.Style 是样式对象；WPS 常是名字字符串。套用和抽出都先解析成 Style。
    /// </summary>
    internal static class TableMarkupTableStyle
    {
        public static Word.Style Resolve(Word.Table table)
        {
            if (table == null)
            {
                return null;
            }

            Word.Document document = null;
            try
            {
                document = table.Range.Document;
            }
            catch (Exception)
            {
            }

            object raw = null;
            try
            {
                raw = table.get_Style();
            }
            catch (Exception)
            {
                try
                {
                    raw = ((dynamic)table).Style;
                }
                catch (Exception)
                {
                }
            }

            return Resolve(document, raw);
        }

        public static Word.Style Resolve(Word.Document document, object raw)
        {
            var style = raw as Word.Style;
            if (style != null)
            {
                return style;
            }

            if (document == null || raw == null)
            {
                return null;
            }

            string name = raw as string ?? Convert.ToString(raw);
            if (string.IsNullOrWhiteSpace(name))
            {
                return null;
            }

            try
            {
                return document.Styles[name];
            }
            catch (Exception)
            {
            }

            try
            {
                return FindByName(document.Styles, name);
            }
            catch (Exception)
            {
            }

            return null;
        }

        public static string NameOf(Word.Table table)
        {
            Word.Style style = Resolve(table);
            if (style != null)
            {
                try
                {
                    if (!string.IsNullOrWhiteSpace(style.NameLocal))
                    {
                        return style.NameLocal;
                    }
                }
                catch (Exception)
                {
                }
            }

            try
            {
                object raw = table.get_Style();
                if (raw is string name && !string.IsNullOrWhiteSpace(name))
                {
                    return name;
                }

                return Convert.ToString(raw);
            }
            catch (Exception)
            {
                return null;
            }
        }

        public static void Assign(Word.Table table, Word.Style style)
        {
            if (table == null || style == null)
            {
                return;
            }

            try
            {
                table.set_Style(style);
                return;
            }
            catch (Exception)
            {
            }

            string name = null;
            try
            {
                name = style.NameLocal;
            }
            catch (Exception)
            {
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                throw new InvalidOperationException("无法把表格套到新样式");
            }

            try
            {
                table.set_Style(name);
                return;
            }
            catch (Exception)
            {
            }

            try
            {
                ((dynamic)table).Style = name;
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException("无法把表格套到新样式: " + ex.Message);
            }
        }

        public static bool UsedByOtherTables(Word.Document document, Word.Table self, Word.Style style)
        {
            if (document == null || style == null)
            {
                return false;
            }

            string name = null;
            try
            {
                name = style.NameLocal;
            }
            catch (Exception)
            {
            }

            if (string.IsNullOrWhiteSpace(name))
            {
                return false;
            }

            int used = 0;
            foreach (Word.Table other in document.Tables)
            {
                try
                {
                    if (string.Equals(NameOf(other), name, StringComparison.Ordinal))
                    {
                        used++;
                    }
                }
                catch (Exception)
                {
                }

                if (used > 1)
                {
                    return true;
                }
            }

            return false;
        }

        private static Word.Style FindByName(Word.Styles styles, string name)
        {
            int n = styles.Count;
            for (int i = 1; i <= n; i++)
            {
                Word.Style item;
                try
                {
                    item = styles[i];
                }
                catch (Exception)
                {
                    continue;
                }

                try
                {
                    if (string.Equals(item.NameLocal, name, StringComparison.OrdinalIgnoreCase))
                    {
                        return item;
                    }
                }
                catch (Exception)
                {
                }
            }

            return null;
        }
    }
}
