using System;
using System.Collections.Generic;
using System.Globalization;

namespace WordAddIn1
{
    public static class TableMarkupValidate
    {
        public const string LineStyles =
            "nil、single、dotted、dashed、dashSmallGap、dashDot、dashDotDot、double、triple、thinThickSmallGap、thickThinSmallGap、thinThickThinSmallGap、thinThickMediumGap、thickThinMediumGap、thinThickThinMediumGap、thinThickLargeGap、thickThinLargeGap、thinThickThinLargeGap、wave、doubleWave、dashDotStroked、threeDEmboss、threeDEngrave、outset、inset";

        public const string FillStyles =
            "clear、solid、nil、pct5、pct10、pct12、pct15、pct20、pct25、pct30、pct35、pct37、pct40、pct45、pct50、pct55、pct60、pct62、pct65、pct70、pct75、pct80、pct85、pct87、pct90、pct95、horzStripe、vertStripe、reverseDiagStripe、diagStripe、horzCross、diagCross、thinHorzStripe、thinVertStripe、thinReverseDiagStripe、thinDiagStripe、thinHorzCross、thinDiagCross";

        private static readonly HashSet<string> LineStyleSet = Split(LineStyles);
        private static readonly HashSet<string> FillStyleSet = Split(FillStyles);
        private static readonly HashSet<string> LookTokens = Split("header、total、first-col、last-col、band-row、band-col");
        private static readonly HashSet<string> Directions = Split("lrTb、tbRl、btLr、lrTbV、tbRlV");
        private static readonly string[] PositionKeys =
        {
            "x", "y", "x-spec", "y-spec", "x-anchor", "y-anchor",
            "from-left", "from-right", "from-top", "from-bottom"
        };

        private static readonly string[] BorderKeys =
        {
            "border-top", "border-left", "border-bottom", "border-right",
            "border-inside-h", "border-inside-v", "border-tl2br", "border-tr2bl"
        };

        public static bool IsLineStyle(string val)
        {
            return val != null && (val == "nil" || LineStyleSet.Contains(val));
        }

        public static bool IsFillStyle(string val)
        {
            return val != null && FillStyleSet.Contains(val);
        }

        public static string Check(TableMarkupTable table)
        {
            var errors = new List<string>();
            Walk(table, errors);
            if (errors.Count == 0)
            {
                return null;
            }

            return string.Join("\n", errors);
        }

        private static void Walk(TableMarkupTable table, List<string> errors)
        {
            if (table == null)
            {
                return;
            }

            CheckAttrs(table.Attrs, "表", true, errors);
            for (int r = 0; r < table.Rows.Count; r++)
            {
                TableMarkupRow row = table.Rows[r];
                string rowPlace = "第" + (r + 1).ToString(CultureInfo.InvariantCulture) + "行";
                CheckAttrs(row.Attrs, rowPlace, false, errors);
                int c = 0;
                foreach (TableMarkupCell cell in row.Cells)
                {
                    c++;
                    string cellPlace = rowPlace + "第" + c.ToString(CultureInfo.InvariantCulture) + "格";
                    CheckAttrs(cell.Attrs, cellPlace, false, errors);
                    for (int i = 0; i < cell.Nested.Count; i++)
                    {
                        Walk(cell.Nested[i], errors);
                    }
                }
            }
        }

        private static void CheckAttrs(Dictionary<string, string> attrs, string place, bool tableLevel, List<string> errors)
        {
            if (attrs == null)
            {
                return;
            }

            Reject(attrs, place, "grid-before", errors);
            Reject(attrs, place, "grid-after", errors);
            Reject(attrs, place, "width-before", errors);
            Reject(attrs, place, "width-after", errors);
            Reject(attrs, place, "hide-mark", errors);
            if (!tableLevel && attrs.ContainsKey("cell-spacing"))
            {
                errors.Add(place + " cell-spacing 不支持。没有这个键");
            }

            if (attrs.TryGetValue("look", out string look))
            {
                foreach (string token in look.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    if (!LookTokens.Contains(token))
                    {
                        errors.Add(place + " look 的值 " + token + " 不合法。合法值：header、total、first-col、last-col、band-row、band-col");
                    }
                }
            }

            if (attrs.TryGetValue("bidi", out string bidi) && bidi != "1" && bidi != "0")
            {
                errors.Add(place + " bidi 的值 " + bidi + " 不合法。合法值：\"1\"、\"0\"");
            }

            if (attrs.TryGetValue("text-direction", out string direction) && !Directions.Contains(direction))
            {
                errors.Add(place + " text-direction 的值 " + direction + " 不合法。合法值：lrTb、tbRl、btLr、lrTbV、tbRlV");
            }

            if (attrs.TryGetValue("fill-style", out string fillStyle) && !IsFillStyle(fillStyle))
            {
                errors.Add(place + " fill-style 的值 " + fillStyle + " 不合法。合法值：" + FillStyles);
            }

            CheckChoice(attrs, place, "align", new[] { "left", "center", "right" }, errors);
            CheckChoice(attrs, place, "valign", new[] { "top", "center", "bottom" }, errors);
            CheckChoice(attrs, place, "x-anchor", new[] { "margin", "page", "text" }, errors);
            CheckChoice(attrs, place, "y-anchor", new[] { "margin", "page", "text" }, errors);
            CheckChoice(attrs, place, "x-spec", new[] { "left", "center", "right", "inside", "outside" }, errors);
            CheckChoice(attrs, place, "y-spec", new[] { "inline", "top", "center", "bottom", "inside", "outside" }, errors);
            CheckSwitch(attrs, place, "no-wrap", errors);
            CheckSwitch(attrs, place, "fit-text", errors);

            bool positioned = false;
            foreach (string key in PositionKeys)
            {
                if (attrs.ContainsKey(key))
                {
                    positioned = true;
                    break;
                }
            }

            if (attrs.ContainsKey("x") && attrs.ContainsKey("x-spec"))
            {
                errors.Add(place + " x 与 x-spec 不能一起写。没有这种写法");
            }

            if (attrs.ContainsKey("y") && attrs.ContainsKey("y-spec"))
            {
                errors.Add(place + " y 与 y-spec 不能一起写。没有这种写法");
            }

            if (positioned
                && attrs.TryGetValue("wrap", out string wrap)
                && string.Equals(wrap, "none", StringComparison.OrdinalIgnoreCase))
            {
                errors.Add(place + " wrap 的值 none 与定位不能一起写。有定位就是环绕");
            }

            foreach (string key in BorderKeys)
            {
                if (!attrs.TryGetValue(key, out string text))
                {
                    continue;
                }

                if (!TableMarkupCatalog.TryParseBorder(text, out string val, out _, out _, out _))
                {
                    errors.Add(place + " " + key + " 无法解析: " + text);
                    continue;
                }

                if (!IsLineStyle(val))
                {
                    errors.Add(place + " " + key + " 的线型 " + val + " 不合法。合法值：" + LineStyles);
                }
            }
        }

        private static void Reject(Dictionary<string, string> attrs, string place, string key, List<string> errors)
        {
            if (attrs.ContainsKey(key))
            {
                errors.Add(place + " " + key + " 不支持。没有这个键");
            }
        }

        private static void CheckChoice(Dictionary<string, string> attrs, string place, string key, string[] legal, List<string> errors)
        {
            if (!attrs.TryGetValue(key, out string value))
            {
                return;
            }

            for (int i = 0; i < legal.Length; i++)
            {
                if (string.Equals(value, legal[i], StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }
            }

            errors.Add(place + " " + key + " 的值 " + value + " 不合法。合法值：" + string.Join("、", legal));
        }

        private static void CheckSwitch(Dictionary<string, string> attrs, string place, string key, List<string> errors)
        {
            if (attrs.TryGetValue(key, out string value) && value != "1" && value != "0")
            {
                errors.Add(place + " " + key + " 的值 " + value + " 不合法。合法值：\"1\"、\"0\"");
            }
        }

        private static HashSet<string> Split(string text)
        {
            var set = new HashSet<string>(StringComparer.Ordinal);
            foreach (string part in text.Split('、'))
            {
                if (part.Length > 0)
                {
                    set.Add(part);
                }
            }

            return set;
        }
    }
}
