using System;
using System.Collections;
using System.Collections.Generic;
using WordAddIn1;
using WordAddIn1.SpreadsheetHost;

namespace ExcelWorkbookRoundtripTest
{
    /// <summary>
    /// OOXML 静态格式。前缀 xlo-。不并进已绿的 xlf-。
    /// 一条用例一个属性或一个合法值。渠道负例不开簿。
    /// </summary>
    internal static class XloCases
    {
        private static readonly List<Spec> Specs = Build();

        public static int Target => Specs.Count;

        public static void Run(TestRun run, bool et, string filter)
        {
            var session = new XlSession(et);
            foreach (Spec spec in Specs)
            {
                if (!Want(filter, spec.Id))
                {
                    continue;
                }

                if (spec.Kind == "no-channel")
                {
                    ChannelRegistry.ClearAll();
                    ToolResult noCh = session.ApplyFormat(null, "利润表", "A1", Font("b", "1"));
                    ExpectFail(run, spec.Id, noCh, "打开");
                    continue;
                }

                if (spec.Kind == "wrong-kind")
                {
                    var req = new SpreadsheetFormatRequest
                    {
                        SheetName = "利润表",
                        RangeA1 = "A1",
                        Format = new SpreadsheetFormatPatch { Bold = "1" }
                    };
                    if (SpreadsheetHostAdapter.TryApplyFormat(new FakeWordChannel(), req, out _, out ToolResult wrong))
                    {
                        run.CaseFail(spec.Id, "word 渠道应失败");
                    }
                    else
                    {
                        ExpectFail(run, spec.Id, wrong, "F_apply_document_format");
                    }

                    continue;
                }

                Book(run, session, spec);
            }
        }

        private static void Book(TestRun run, XlSession session, Spec spec)
        {
            string path = session.NewXlsxPath();
            ToolResult opened = session.Open(path, true);
            if (!opened.Success)
            {
                run.CaseFail(spec.Id, "打开失败: " + opened.Error);
                return;
            }

            string channelId = Str(opened, "channel_id");
            if (!session.TryGetChannel(channelId, out IOperationChannel channel))
            {
                run.CaseFail(spec.Id, "渠道不在注册表");
                session.CloseBook(channelId);
                return;
            }

            string err;
            try
            {
                err = Body(session, spec, channelId, channel);
            }
            catch (Exception ex)
            {
                err = ex.Message;
            }

            session.CloseBook(channelId);
            if (err == null)
            {
                run.CaseOk(spec.Id);
            }
            else
            {
                run.CaseFail(spec.Id, err);
            }
        }

        private static string Body(XlSession session, Spec spec, string id, IOperationChannel channel)
        {
            string sheet = session.FirstSheetName(channel);
            switch (spec.Kind)
            {
                case "reject":
                    return Reject(session, id, channel, sheet, spec);
                case "flag":
                    if (session.Et && (spec.Applied == "font.outline" || spec.Applied == "font.shadow"))
                    {
                        return EtHostGap(session, id, channel, sheet, spec.Format, spec.Applied);
                    }

                    return Flag(session, id, sheet, spec);
                case "contains":
                    return ContainsText(session, id, sheet, spec);
                case "text":
                    return Text(session, id, sheet, spec);
                case "num":
                    return Number(session, id, sheet, spec);
                case "rgb":
                    return Rgb(session, id, sheet, spec);
                case "theme":
                    return session.Et
                        ? EtFontTint(session, id, channel, sheet, spec)
                        : Theme(session, id, sheet, spec);
                case "indexed":
                    return Indexed(session, id, sheet, spec);
                case "absent":
                    return Absent(session, id, sheet, spec.Format, spec.Group, spec.Key);
                case "edge":
                    return Edge(session, id, sheet, spec);
                case "diag":
                    return Diag(session, id, sheet, spec.Text == "up");
                case "clear":
                    return Clear(session, id, sheet, spec);
                case "partial":
                    return Partial(session, id, sheet);
                case "collapse":
                    return Collapse(session, id, sheet, spec);
                case "apply":
                    return ApplyOnly(session, id, channel, sheet, spec);
                case "blank":
                    return Blank(session, id, sheet);
                case "cells":
                    return Cells(session, id, sheet);
                case "column":
                    return Column(session, id, sheet);
                case "column-row":
                    return ColumnIgnoresRow(session, id, sheet);
                case "columns":
                    return Columns(session, id, sheet);
                case "sample":
                    return Sample(session, id, sheet);
                case "value":
                    return ValueStays(session, id, channel, sheet);
                case "oversize":
                    return Oversize(session, id, sheet);
                default:
                    return "未知用例种类 " + spec.Kind;
            }
        }

        private static string Reject(XlSession session, string id, IOperationChannel channel, string sheet, Spec spec)
        {
            if (!session.SeedCell(channel, sheet, "A1", "甲"))
            {
                return "铺底失败";
            }

            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (applied.Success)
            {
                return "应失败";
            }

            if (!Has(applied.Error, spec.Error) || (spec.Error2 != null && !Has(applied.Error, spec.Error2)))
            {
                return applied.Error;
            }

            if (spec.Error3 != null && !Has(applied.Error, spec.Error3))
            {
                return applied.Error;
            }

            if (spec.Error4 != null && !Has(applied.Error, spec.Error4))
            {
                return applied.Error;
            }

            ToolResult read = session.Read(id, sheet, "A1");
            return read.Success && Has(Str(read, "table"), "甲") ? null : (read.Error ?? "表被改了");
        }

        private static string Flag(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, spec.Range, spec.Format);
            if (!OkApplied(applied, spec.Applied))
            {
                return applied.Success ? "applied_fields 无 " + spec.Applied : applied.Error;
            }

            Dictionary<string, object> format = CellFormat(session, id, sheet, "A1");
            return FlagOn(format, spec.Group, spec.Key) ? null : spec.Group + "." + spec.Key + " 没读回";
        }

        private static string ContainsText(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            string got = Str(Child(CellFormat(session, id, sheet, "A1"), spec.Group), spec.Key);
            return Has(got, spec.Text) ? null : got;
        }

        private static string Text(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> format = CellFormat(session, id, sheet, "A1");
            string got = Str(Child(format, spec.Group), spec.Key);
            if (!string.Equals(got, spec.Text, StringComparison.OrdinalIgnoreCase))
            {
                return got;
            }

            if (spec.Id == "xlo-fill-mediumGray")
            {
                string bg = Str(Child(Child(format, "fill"), "bgColor"), "rgb");
                return HexEq(bg, "D9D9D9") ? null : "bg " + bg;
            }

            return null;
        }

        private static string Number(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, spec.Range, spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            double got = Num(Child(CellFormat(session, id, sheet, "A1"), spec.Group), spec.Key);
            return Near(got, spec.Number, spec.Tol) ? null : got.ToString();
        }

        private static string Rgb(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> format = CellFormat(session, id, sheet, "A1");
            if (spec.Group == "fill"
                && !string.Equals(Str(Child(format, "fill"), "patternType"), "solid", StringComparison.OrdinalIgnoreCase))
            {
                return "patternType " + Str(Child(format, "fill"), "patternType");
            }

            string got = Str(Child(Child(format, spec.Group), spec.Key), "rgb");
            return HexEq(got, spec.Text) ? null : got;
        }

        private static string EtFontTint(XlSession session, string id, IOperationChannel channel, string sheet, Spec spec)
        {
            return EtHostGap(session, id, channel, sheet, spec.Format, "font.color.tint");
        }

        private static string EtHostGap(XlSession session, string id, IOperationChannel channel, string sheet, Dictionary<string, object> format, string token)
        {
            if (!session.SeedCell(channel, sheet, "A1", "甲"))
            {
                return "铺底失败";
            }

            ToolResult applied = session.ApplyFormat(id, sheet, "A1", format);
            if (applied.Success
                || !Has(applied.Error, token)
                || !Has(applied.Error, "写不了")
                || !Has(applied.Error, "已写入：（无）"))
            {
                return applied.Success ? "应失败" : applied.Error;
            }

            ToolResult read = session.Read(id, sheet, "A1");
            return read.Success && Has(Str(read, "table"), "甲") ? null : (read.Error ?? "表被改了");
        }

        private static string Theme(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> color = Child(Child(CellFormat(session, id, sheet, "A1"), spec.Group), spec.Key);
            if (!Near(Num(color, "theme"), spec.Number, 0.01))
            {
                return "theme " + Str(color, "theme");
            }

            return Near(Num(color, "tint"), -0.25, 0.05) ? null : "tint " + Str(color, "tint");
        }

        private static string Indexed(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            string got = Str(Child(Child(CellFormat(session, id, sheet, "A1"), "font"), "color"), "rgb");
            return string.IsNullOrEmpty(got) ? "索引色没读回 rgb" : null;
        }

        private static string Absent(XlSession session, string id, string sheet, Dictionary<string, object> format, string group, string key)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> wire = CellFormat(session, id, sheet, "A1");
            if (key == "*")
            {
                return wire.ContainsKey(group) ? group + " 不该出现" : null;
            }

            return Child(wire, group).ContainsKey(key) ? group + "." + key + " 不该出现" : null;
        }

        private static string Edge(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", Border(spec.Key, spec.Text, spec.Text == "thin"));
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> border = Child(CellFormat(session, id, sheet, "A1"), "border");
            Dictionary<string, object> edge = border.ContainsKey(spec.Key)
                ? border[spec.Key] as Dictionary<string, object>
                : null;
            string style = edge == null ? "" : Str(edge, "style");
            if (!string.Equals(style, spec.Text, StringComparison.OrdinalIgnoreCase))
            {
                return spec.Key + " " + style;
            }

            if (spec.Text == "thin")
            {
                string rgb = Str(Child(edge, "color"), "rgb");
                if (!HexEq(rgb, "000000"))
                {
                    return "边颜色 " + rgb;
                }
            }

            foreach (string other in new[] { "left", "right", "top", "bottom" })
            {
                if (other != spec.Key && border.ContainsKey(other))
                {
                    return "没写的边 " + other;
                }
            }

            return null;
        }

        private static string Diag(XlSession session, string id, string sheet, bool up)
        {
            var format = new Dictionary<string, object>
            {
                ["border"] = new Dictionary<string, object>
                {
                    ["diagonal"] = new Dictionary<string, object> { ["style"] = "thin" },
                    [up ? "diagonalUp" : "diagonalDown"] = "1"
                }
            };
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> border = Child(CellFormat(session, id, sheet, "A1"), "border");
            string style = Str(Child(border, "diagonal"), "style");
            if (!string.Equals(style, "thin", StringComparison.OrdinalIgnoreCase))
            {
                return "对角线 " + style;
            }

            string flag = up ? "diagonalUp" : "diagonalDown";
            return string.Equals(Str(border, flag), "1", StringComparison.Ordinal) ? null : flag + " 没读回";
        }

        private static string Clear(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult first = session.ApplyFormat(id, sheet, "A1", spec.First);
            if (!first.Success)
            {
                return first.Error;
            }

            return Absent(session, id, sheet, spec.Format, spec.Group, spec.Key);
        }

        private static string Partial(XlSession session, string id, string sheet)
        {
            ToolResult first = session.ApplyFormat(id, sheet, "A1", Fill("solid", "FFF2CC", null));
            if (!first.Success)
            {
                return first.Error;
            }

            ToolResult second = session.ApplyFormat(id, sheet, "A1", Font("b", "1"));
            if (!second.Success || AppliedHas(second, "font.b") == false || AppliedHas(second, "fill.fgColor"))
            {
                return second.Success ? "第二次不该再报填充" : second.Error;
            }

            Dictionary<string, object> format = CellFormat(session, id, sheet, "A1");
            if (!FlagOn(format, "font", "b"))
            {
                return "粗体丢了";
            }

            return HexEq(Str(Child(Child(format, "fill"), "fgColor"), "rgb"), "FFF2CC") ? null : "底色丢了";
        }

        private static string Collapse(XlSession session, string id, string sheet, Spec spec)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> detail = CellFormat(session, id, sheet, "A1");
            if (Num(Child(detail, spec.Group), "outlineLevel") < 1)
            {
                return "大纲没留在 A1";
            }

            string summary = spec.Text == "row" ? "A2" : "B1";
            if (FlagOn(detail, spec.Group, "collapsed") || FlagOn(CellFormat(session, id, sheet, summary), spec.Group, "collapsed"))
            {
                return null;
            }

            return "A1 和 " + summary + " 都没有 collapsed";
        }

        private static string ApplyOnly(XlSession session, string id, IOperationChannel channel, string sheet, Spec spec)
        {
            if (!session.SeedCell(channel, sheet, "A1", "一二三四五六七八九十"))
            {
                return "铺底失败";
            }

            ToolResult applied = session.ApplyFormat(id, sheet, "A1", spec.Format);
            if (!OkApplied(applied, spec.Applied))
            {
                return applied.Success ? "applied_fields 无 " + spec.Applied : applied.Error;
            }

            return null;
        }

        private static string Blank(XlSession session, string id, string sheet)
        {
            Dictionary<string, object> font = Child(CellFormat(session, id, sheet, "A1"), "font");
            if (string.IsNullOrWhiteSpace(Str(font, "name")))
            {
                return "空白格应写出字体名";
            }

            return Num(font, "sz") > 0 ? null : "空白格应写出字号";
        }

        private static string Cells(XlSession session, string id, string sheet)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1:B2", new Dictionary<string, object>
            {
                ["col"] = new Dictionary<string, object> { ["width"] = 16 },
                ["row"] = new Dictionary<string, object> { ["ht"] = 24 }
            });
            if (!applied.Success)
            {
                return applied.Error;
            }

            ToolResult got = session.GetFormat(id, sheet, "A1:B2");
            if (!got.Success)
            {
                return got.Error;
            }

            if (!string.Equals(Str(got, "mode"), "cells", StringComparison.Ordinal))
            {
                return "mode " + Str(got, "mode");
            }

            if (Items(got).Count != 4)
            {
                return "items " + Items(got).Count;
            }

            Dictionary<string, object> format = Fmt(ItemNamed(got, "A1"));
            if (!Near(Num(Child(format, "col"), "width"), 16, 0.3))
            {
                return "A1 列宽";
            }

            if (!Near(Num(Child(format, "row"), "ht"), 24, 0.5))
            {
                return "A1 行高";
            }

            return ItemNamed(got, "B2") == null ? "缺 B2" : null;
        }

        private static string Column(XlSession session, string id, string sheet)
        {
            ToolResult width = session.ApplyFormat(id, sheet, "A1:A50", new Dictionary<string, object>
            {
                ["col"] = new Dictionary<string, object> { ["width"] = 15 }
            });
            if (!width.Success)
            {
                return width.Error;
            }

            ToolResult bold = session.ApplyFormat(id, sheet, "A1", Font("b", "1"));
            if (!bold.Success)
            {
                return bold.Error;
            }

            ToolResult got = session.GetFormat(id, sheet, "A1:A50");
            if (!got.Success)
            {
                return got.Error;
            }

            if (!string.Equals(Str(got, "mode"), "column", StringComparison.Ordinal))
            {
                return "mode " + Str(got, "mode");
            }

            Dictionary<string, object> item = ItemCol(got, "A");
            Dictionary<string, object> format = Fmt(item);
            if (format.ContainsKey("row"))
            {
                return "列汇总不该带 row";
            }

            if (!Near(Num(Child(format, "col"), "width"), 15, 0.3) || !FlagOn(format, "font", "b"))
            {
                return "列汇总格式不对";
            }

            if (!IsTrue(item, "mixed") || !ListHas(item, "mixed_fields", "font.b") || !ListHas(item, "diff_addrs", "A2"))
            {
                return "差异地址或字段没列出来";
            }

            return null;
        }

        private static string ColumnIgnoresRow(XlSession session, string id, string sheet)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1", new Dictionary<string, object>
            {
                ["row"] = new Dictionary<string, object> { ["ht"] = 30 }
            });
            if (!applied.Success)
            {
                return applied.Error;
            }

            ToolResult got = session.GetFormat(id, sheet, "A1:A50");
            if (!got.Success)
            {
                return got.Error;
            }

            Dictionary<string, object> item = ItemCol(got, "A");
            if (Fmt(item).ContainsKey("row"))
            {
                return "列汇总不该带 row";
            }

            return IsTrue(item, "mixed") || ListCount(item, "diff_addrs") > 0
                ? "行高不该算进列差异"
                : null;
        }

        private static string Columns(XlSession session, string id, string sheet)
        {
            ToolResult bold = session.ApplyFormat(id, sheet, "A1", Font("b", "1"));
            if (!bold.Success)
            {
                return bold.Error;
            }

            ToolResult got = session.GetFormat(id, sheet, "A1:C20");
            if (!got.Success)
            {
                return got.Error;
            }

            if (!string.Equals(Str(got, "mode"), "columns", StringComparison.Ordinal) || Items(got).Count != 3)
            {
                return "mode " + Str(got, "mode") + " items " + Items(got).Count;
            }

            Dictionary<string, object> columnA = ItemCol(got, "A");
            return IsTrue(columnA, "mixed") && ListHas(columnA, "diff_addrs", "A2")
                ? null
                : "A 列差异没列出来";
        }

        private static string Sample(XlSession session, string id, string sheet)
        {
            ToolResult applied = session.ApplyFormat(id, sheet, "A1:D1", new Dictionary<string, object>
            {
                ["font"] = new Dictionary<string, object>
                {
                    ["name"] = "微软雅黑",
                    ["sz"] = 11,
                    ["b"] = "1",
                    ["color"] = RgbColor("000000")
                },
                ["fill"] = new Dictionary<string, object>
                {
                    ["patternType"] = "solid",
                    ["fgColor"] = RgbColor("FFF2CC")
                },
                ["border"] = new Dictionary<string, object>
                {
                    ["bottom"] = new Dictionary<string, object>
                    {
                        ["style"] = "thin",
                        ["color"] = RgbColor("000000")
                    }
                },
                ["alignment"] = new Dictionary<string, object>
                {
                    ["horizontal"] = "center",
                    ["vertical"] = "center"
                },
                ["numFmt"] = new Dictionary<string, object> { ["formatCode"] = "0.00%" },
                ["col"] = new Dictionary<string, object> { ["width"] = 14, ["customWidth"] = "1" },
                ["row"] = new Dictionary<string, object> { ["ht"] = 20, ["customHeight"] = "1" }
            });
            if (!applied.Success)
            {
                return applied.Error;
            }

            Dictionary<string, object> format = CellFormat(session, id, sheet, "A1");
            Dictionary<string, object> font = Child(format, "font");
            if (!Has(Str(font, "name"), "微软雅黑") || !FlagOn(format, "font", "b"))
            {
                return "字体";
            }

            if (!HexEq(Str(Child(Child(format, "fill"), "fgColor"), "rgb"), "FFF2CC"))
            {
                return "底色";
            }

            if (!string.Equals(Str(Child(Child(format, "border"), "bottom"), "style"), "thin", StringComparison.OrdinalIgnoreCase))
            {
                return "底边";
            }

            Dictionary<string, object> alignment = Child(format, "alignment");
            if (!string.Equals(Str(alignment, "horizontal"), "center", StringComparison.OrdinalIgnoreCase)
                || !string.Equals(Str(alignment, "vertical"), "center", StringComparison.OrdinalIgnoreCase))
            {
                return "对齐";
            }

            if (!Has(Str(Child(format, "numFmt"), "formatCode"), "%"))
            {
                return "数字格式";
            }

            if (!Near(Num(Child(format, "col"), "width"), 14, 0.3) || !Near(Num(Child(format, "row"), "ht"), 20, 0.5))
            {
                return "列宽或行高";
            }

            Dictionary<string, object> d1 = CellFormat(session, id, sheet, "D1");
            return Near(Num(Child(d1, "col"), "width"), 14, 0.3) ? null : "D 列宽";
        }

        private static string ValueStays(XlSession session, string id, IOperationChannel channel, string sheet)
        {
            if (!session.SeedCell(channel, sheet, "A1", 0.15))
            {
                return "铺底失败";
            }

            ToolResult applied = session.ApplyFormat(id, sheet, "A1", new Dictionary<string, object>
            {
                ["numFmt"] = new Dictionary<string, object> { ["formatCode"] = "0.00%" }
            });
            if (!applied.Success)
            {
                return applied.Error;
            }

            object raw = session.ReadValue2(channel, sheet, "A1");
            double n;
            try
            {
                n = Convert.ToDouble(raw);
            }
            catch
            {
                return "Value2 不是数 " + raw;
            }

            return Math.Abs(n - 0.15) < 0.0001 ? null : "值被改成 " + raw;
        }

        private static string Oversize(XlSession session, string id, string sheet)
        {
            ToolResult got = session.GetFormat(id, sheet, "A1:A101");
            return got.Success ? "超限应失败" : (Has(got.Error, "过大") ? null : got.Error);
        }

        private static List<Spec> Build()
        {
            var list = new List<Spec>
            {
                new Spec { Id = "xlo-neg-no-channel", Kind = "no-channel" },
                new Spec { Id = "xlo-neg-wrong-kind", Kind = "wrong-kind" },
                Reject("xlo-old-together", new Dictionary<string, object>
                {
                    ["font_name"] = "宋体",
                    ["fill_color"] = "#FFF2CC",
                    ["bold"] = true,
                    ["column_width"] = 14
                }, "font.name", "fill.fgColor", "font.b", "col.width"),
                Reject("xlo-old-font-size", new Dictionary<string, object> { ["font_size"] = 14 }, "font.sz"),
                Reject("xlo-old-font-color", new Dictionary<string, object> { ["font_color"] = "#FF0000" }, "font.color"),
                Reject("xlo-old-number-format", new Dictionary<string, object> { ["number_format"] = "0.00" }, "numFmt.formatCode"),
                Reject("xlo-old-row-height", new Dictionary<string, object> { ["row_height"] = 20 }, "row.ht"),
                Reject("xlo-old-h-align", new Dictionary<string, object> { ["horizontal_align"] = "center" }, "alignment.horizontal"),
                Reject("xlo-old-v-align", new Dictionary<string, object> { ["vertical_align"] = "center" }, "alignment.vertical"),
                Reject("xlo-old-border-string", new Dictionary<string, object>
                {
                    ["border"] = new Dictionary<string, object>
                    {
                        ["bottom"] = new Dictionary<string, object> { ["style"] = "thin", ["color"] = "#000000" }
                    }
                }, "颜色须为对象"),
                Reject("xlo-bool-b", Font("b", true), "\"1\"", "\"0\""),
                Reject("xlo-num-switch", Font("b", 1), "\"1\"", "\"0\""),
                Reject("xlo-border-single", Border("bottom", "single", false), "thin", "none"),
                Reject("xlo-border-css", Border("bottom", "1.5pt solid", false), "不合法", "thin"),
                Reject("xlo-border-none-color", new Dictionary<string, object>
                {
                    ["border"] = new Dictionary<string, object>
                    {
                        ["bottom"] = new Dictionary<string, object>
                        {
                            ["style"] = "none",
                            ["color"] = RgbColor("000000")
                        }
                    }
                }, "不要写颜色"),
                Reject("xlo-diagonal-no-dir", new Dictionary<string, object>
                {
                    ["border"] = new Dictionary<string, object>
                    {
                        ["diagonal"] = new Dictionary<string, object> { ["style"] = "thin" }
                    }
                }, "diagonalUp"),
                Reject("xlo-empty", new Dictionary<string, object>(), "未指定任何格式字段"),
                Reject("xlo-unknown-root", new Dictionary<string, object> { ["wrap_text"] = "1" }, "不合法", "font"),
                Reject("xlo-unknown-font", Font("rFont", "宋体"), "font.rFont", "name"),
                Reject("xlo-sz-zero", Font("sz", 0), "正数"),
                Reject("xlo-width-neg", Group("col", "width", -1), "正数"),
                Reject("xlo-ht-zero", Group("row", "ht", 0), "正数"),
                Reject("xlo-rotation-181", Group("alignment", "textRotation", 181), "0～180"),
                Reject("xlo-indent-neg", Group("alignment", "indent", -1), "非负整数"),
                Reject("xlo-outline-8", Group("col", "outlineLevel", 8), "0～7"),
                Reject("xlo-code-empty", Group("numFmt", "formatCode", ""), "不能为空"),
                Reject("xlo-color-both", Font("color", new Dictionary<string, object>
                {
                    ["rgb"] = "#FF0000",
                    ["theme"] = 1
                }), "四选一"),
                Reject("xlo-rgb-bad", Font("color", RgbColor("GG0000")), "#RRGGBB"),
                Reject("xlo-tint-range", Font("color", new Dictionary<string, object>
                {
                    ["theme"] = 4,
                    ["tint"] = 2
                }), "-1 到 1"),
                Reject("xlo-fill-both", new Dictionary<string, object>
                {
                    ["fill"] = new Dictionary<string, object>
                    {
                        ["patternType"] = "solid",
                        ["gradientFill"] = new Dictionary<string, object>()
                    }
                }, "不要同时写", "gradientFill")
            };

            AddHost(list, "xlo-host-scheme", Font("scheme", "minor"), "font.scheme");
            AddHost(list, "xlo-host-family", Font("family", 2), "font.family");
            AddHost(list, "xlo-host-charset", Font("charset", 134), "font.charset");
            AddHost(list, "xlo-host-condense", Font("condense", "1"), "font.condense");
            AddHost(list, "xlo-host-extend", Font("extend", "1"), "font.extend");
            AddHost(list, "xlo-host-gradient", new Dictionary<string, object>
            {
                ["fill"] = new Dictionary<string, object>
                {
                    ["gradientFill"] = new Dictionary<string, object>
                    {
                        ["type"] = "linear",
                        ["degree"] = 90,
                        ["stop"] = new object[]
                        {
                            new Dictionary<string, object> { ["position"] = 0, ["color"] = RgbColor("FFFFFF") },
                            new Dictionary<string, object> { ["position"] = 1, ["color"] = RgbColor("000000") }
                        }
                    }
                }
            }, "fill.gradientFill");
            AddHost(list, "xlo-host-relative", Group("alignment", "relativeIndent", -1), "alignment.relativeIndent");
            AddHost(list, "xlo-host-justify-last", Group("alignment", "justifyLastLine", "1"), "alignment.justifyLastLine");
            AddHost(list, "xlo-host-quote", new Dictionary<string, object> { ["quotePrefix"] = "1" }, "quotePrefix");
            AddHost(list, "xlo-host-phonetic", Group("col", "phonetic", "1"), "col.phonetic");
            AddHost(list, "xlo-host-ph", Group("row", "ph", "1"), "row.ph");
            AddHost(list, "xlo-host-thick-top", Group("row", "thickTop", "1"), "row.thickTop");
            AddHost(list, "xlo-host-thick-bot", Group("row", "thickBot", "1"), "row.thickBot");
            AddHost(list, "xlo-host-dark-grid", Fill("darkGrid", null, null), "darkGrid");
            AddHost(list, "xlo-host-dark-trellis", Fill("darkTrellis", null, null), "darkTrellis");
            AddHost(list, "xlo-host-light-trellis", Fill("lightTrellis", null, null), "lightTrellis");

            list.Add(new Spec { Id = "xlo-font-name", Kind = "contains", Format = Font("name", "微软雅黑"), Group = "font", Key = "name", Text = "微软雅黑" });
            list.Add(new Spec { Id = "xlo-font-sz", Kind = "num", Format = Font("sz", 14), Group = "font", Key = "sz", Number = 14, Tol = 0.05 });
            list.Add(new Spec { Id = "xlo-font-b", Kind = "flag", Format = Font("b", "1"), Group = "font", Key = "b", Applied = "font.b" });
            list.Add(new Spec { Id = "xlo-font-i", Kind = "flag", Format = Font("i", "1"), Group = "font", Key = "i", Applied = "font.i" });
            list.Add(new Spec { Id = "xlo-font-strike", Kind = "flag", Format = Font("strike", "1"), Group = "font", Key = "strike", Applied = "font.strike" });
            list.Add(TextSpec("xlo-font-u-single", Font("u", "single"), "font", "u", "single"));
            list.Add(TextSpec("xlo-font-u-double", Font("u", "double"), "font", "u", "double"));
            list.Add(TextSpec("xlo-font-u-single-acc", Font("u", "singleAccounting"), "font", "u", "singleAccounting"));
            list.Add(TextSpec("xlo-font-u-double-acc", Font("u", "doubleAccounting"), "font", "u", "doubleAccounting"));
            list.Add(ClearSpec("xlo-font-u-none", Font("u", "single"), Font("u", "none"), "font", "u"));
            list.Add(TextSpec("xlo-font-super", Font("vertAlign", "superscript"), "font", "vertAlign", "superscript"));
            list.Add(TextSpec("xlo-font-sub", Font("vertAlign", "subscript"), "font", "vertAlign", "subscript"));
            list.Add(ClearSpec("xlo-font-baseline", Font("vertAlign", "superscript"), Font("vertAlign", "baseline"), "font", "vertAlign"));
            list.Add(new Spec { Id = "xlo-font-rgb", Kind = "rgb", Format = Font("color", RgbColor("FF0000")), Group = "font", Key = "color", Text = "FF0000" });
            list.Add(new Spec
            {
                Id = "xlo-font-theme",
                Kind = "theme",
                Format = Font("color", new Dictionary<string, object> { ["theme"] = 4, ["tint"] = -0.25 }),
                Group = "font",
                Key = "color",
                Number = 4
            });
            list.Add(new Spec { Id = "xlo-font-indexed", Kind = "indexed", Format = Font("color", new Dictionary<string, object> { ["indexed"] = 3 }) });
            list.Add(new Spec { Id = "xlo-font-auto", Kind = "absent", Format = Font("color", new Dictionary<string, object> { ["auto"] = "1" }), Group = "font", Key = "color" });
            list.Add(new Spec { Id = "xlo-font-outline", Kind = "flag", Format = Font("outline", "1"), Group = "font", Key = "outline", Applied = "font.outline" });
            list.Add(new Spec { Id = "xlo-font-shadow", Kind = "flag", Format = Font("shadow", "1"), Group = "font", Key = "shadow", Applied = "font.shadow" });
            list.Add(ClearSpec("xlo-font-unbold", Font("b", "1"), Font("b", "0"), "font", "b"));

            list.Add(new Spec { Id = "xlo-fill-solid", Kind = "rgb", Format = Fill("solid", "FFF2CC", null), Group = "fill", Key = "fgColor", Text = "FFF2CC" });
            list.Add(new Spec { Id = "xlo-fill-mediumGray", Kind = "text", Format = Fill("mediumGray", null, "D9D9D9"), Group = "fill", Key = "patternType", Text = "mediumGray" });
            foreach (string pattern in new[]
            {
                "darkGray", "lightGray", "darkHorizontal", "darkVertical", "darkDown", "darkUp",
                "lightHorizontal", "lightVertical", "lightDown", "lightUp", "lightGrid", "gray125", "gray0625"
            })
            {
                list.Add(new Spec
                {
                    Id = "xlo-fill-" + pattern,
                    Kind = "text",
                    Format = Fill(pattern, null, null),
                    Group = "fill",
                    Key = "patternType",
                    Text = pattern
                });
            }

            list.Add(ClearSpec("xlo-fill-none", Fill("solid", "FFF2CC", null), Fill("none", null, null), "fill", "*"));

            foreach (string style in new[]
            {
                "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed",
                "dashDot", "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"
            })
            {
                list.Add(new Spec { Id = "xlo-border-" + style, Kind = "edge", Key = "bottom", Text = style });
            }

            list.Add(ClearSpec("xlo-border-none", Border("bottom", "thin", false), Border("bottom", "none", false), "border", "bottom"));
            list.Add(new Spec { Id = "xlo-border-left", Kind = "edge", Key = "left", Text = "dashed" });
            list.Add(new Spec { Id = "xlo-border-right", Kind = "edge", Key = "right", Text = "dotted" });
            list.Add(new Spec { Id = "xlo-border-top", Kind = "edge", Key = "top", Text = "double" });
            list.Add(new Spec { Id = "xlo-border-diag-down", Kind = "diag", Text = "down" });
            list.Add(new Spec { Id = "xlo-border-diag-up", Kind = "diag", Text = "up" });

            foreach (string horizontal in new[] { "left", "center", "right", "fill", "justify", "centerContinuous", "distributed" })
            {
                list.Add(TextSpec("xlo-h-" + horizontal, Group("alignment", "horizontal", horizontal), "alignment", "horizontal", horizontal));
            }

            list.Add(ClearSpec("xlo-h-general", Group("alignment", "horizontal", "center"), Group("alignment", "horizontal", "general"), "alignment", "horizontal"));
            foreach (string vertical in new[] { "top", "center", "justify", "distributed" })
            {
                list.Add(TextSpec("xlo-v-" + vertical, Group("alignment", "vertical", vertical), "alignment", "vertical", vertical));
            }

            list.Add(ClearSpec("xlo-v-bottom", Group("alignment", "vertical", "top"), Group("alignment", "vertical", "bottom"), "alignment", "vertical"));
            list.Add(new Spec { Id = "xlo-rot-90", Kind = "num", Format = Group("alignment", "textRotation", 90), Group = "alignment", Key = "textRotation", Number = 90, Tol = 0.01 });
            list.Add(new Spec { Id = "xlo-rot-135", Kind = "num", Format = Group("alignment", "textRotation", 135), Group = "alignment", Key = "textRotation", Number = 135, Tol = 0.01 });
            list.Add(ClearSpec("xlo-rot-0", Group("alignment", "textRotation", 90), Group("alignment", "textRotation", 0), "alignment", "textRotation"));
            list.Add(new Spec { Id = "xlo-wrap", Kind = "flag", Format = Group("alignment", "wrapText", "1"), Group = "alignment", Key = "wrapText", Applied = "alignment.wrapText" });
            list.Add(new Spec { Id = "xlo-shrink", Kind = "flag", Format = Group("alignment", "shrinkToFit", "1"), Group = "alignment", Key = "shrinkToFit", Applied = "alignment.shrinkToFit" });
            list.Add(new Spec { Id = "xlo-indent", Kind = "num", Format = Group("alignment", "indent", 2), Group = "alignment", Key = "indent", Number = 2, Tol = 0.01 });
            list.Add(new Spec { Id = "xlo-read-1", Kind = "num", Format = Group("alignment", "readingOrder", 1), Group = "alignment", Key = "readingOrder", Number = 1, Tol = 0.01 });
            list.Add(new Spec { Id = "xlo-read-2", Kind = "num", Format = Group("alignment", "readingOrder", 2), Group = "alignment", Key = "readingOrder", Number = 2, Tol = 0.01 });

            list.Add(TextSpec("xlo-code-percent", Group("numFmt", "formatCode", "0.00%"), "numFmt", "formatCode", "0.00%"));
            list.Add(ClearSpec("xlo-code-general", Group("numFmt", "formatCode", "0.00"), Group("numFmt", "formatCode", "General"), "numFmt", "*"));
            list.Add(new Spec { Id = "xlo-code-keep-value", Kind = "value" });
            list.Add(TextSpec("xlo-lock-off", Group("protection", "locked", "0"), "protection", "locked", "0"));
            list.Add(new Spec { Id = "xlo-hidden-formula", Kind = "flag", Format = Group("protection", "hidden", "1"), Group = "protection", Key = "hidden", Applied = "protection.hidden" });

            list.Add(new Spec { Id = "xlo-col-width", Kind = "num", Range = "A1:D1", Format = Group("col", "width", 14), Group = "col", Key = "width", Number = 14, Tol = 0.3 });
            list.Add(ClearSpec("xlo-col-standard", Group("col", "width", 18), Group("col", "customWidth", "0"), "col", "width"));
            list.Add(new Spec { Id = "xlo-col-bestfit", Kind = "apply", Format = Group("col", "bestFit", "1"), Applied = "col.bestFit" });
            list.Add(new Spec { Id = "xlo-col-hidden", Kind = "flag", Format = Group("col", "hidden", "1"), Group = "col", Key = "hidden", Applied = "col.hidden" });
            list.Add(new Spec { Id = "xlo-col-outline", Kind = "num", Format = Group("col", "outlineLevel", 2), Group = "col", Key = "outlineLevel", Number = 2, Tol = 0.01 });
            list.Add(new Spec
            {
                Id = "xlo-col-collapsed",
                Kind = "collapse",
                Format = new Dictionary<string, object>
                {
                    ["col"] = new Dictionary<string, object> { ["outlineLevel"] = 1, ["collapsed"] = "1" }
                },
                Group = "col",
                Text = "col"
            });
            list.Add(new Spec { Id = "xlo-row-ht", Kind = "num", Range = "A1:A3", Format = Group("row", "ht", 22), Group = "row", Key = "ht", Number = 22, Tol = 0.5 });
            list.Add(ClearSpec("xlo-row-standard", Group("row", "ht", 28), Group("row", "customHeight", "0"), "row", "ht"));
            list.Add(new Spec { Id = "xlo-row-hidden", Kind = "flag", Format = Group("row", "hidden", "1"), Group = "row", Key = "hidden", Applied = "row.hidden" });
            list.Add(new Spec { Id = "xlo-row-outline", Kind = "num", Format = Group("row", "outlineLevel", 2), Group = "row", Key = "outlineLevel", Number = 2, Tol = 0.01 });
            list.Add(new Spec
            {
                Id = "xlo-row-collapsed",
                Kind = "collapse",
                Format = new Dictionary<string, object>
                {
                    ["row"] = new Dictionary<string, object> { ["outlineLevel"] = 1, ["collapsed"] = "1" }
                },
                Group = "row",
                Text = "row"
            });

            list.Add(new Spec { Id = "xlo-blank-font", Kind = "blank" });
            list.Add(new Spec { Id = "xlo-get-cells", Kind = "cells" });
            list.Add(new Spec { Id = "xlo-get-column", Kind = "column" });
            list.Add(new Spec { Id = "xlo-get-column-row", Kind = "column-row" });
            list.Add(new Spec { Id = "xlo-get-columns", Kind = "columns" });
            list.Add(new Spec { Id = "xlo-partial", Kind = "partial" });
            list.Add(new Spec { Id = "xlo-sample", Kind = "sample" });
            list.Add(new Spec { Id = "xlo-get-oversize", Kind = "oversize" });

            if (list.Count < 70)
            {
                throw new InvalidOperationException("xlo 用例不足 70");
            }

            return list;
        }

        private static void AddHost(List<Spec> list, string id, Dictionary<string, object> format, string error)
        {
            list.Add(Reject(id, format, error));
        }

        private static Spec Reject(string id, Dictionary<string, object> format, string error, string error2 = null, string error3 = null, string error4 = null)
        {
            return new Spec { Id = id, Kind = "reject", Format = format, Error = error, Error2 = error2, Error3 = error3, Error4 = error4 };
        }

        private static Spec TextSpec(string id, Dictionary<string, object> format, string group, string key, string text)
        {
            return new Spec { Id = id, Kind = "text", Format = format, Group = group, Key = key, Text = text };
        }

        private static Spec ClearSpec(string id, Dictionary<string, object> first, Dictionary<string, object> second, string group, string key)
        {
            return new Spec { Id = id, Kind = "clear", First = first, Format = second, Group = group, Key = key };
        }

        private static Dictionary<string, object> Font(string key, object value)
        {
            return Group("font", key, value);
        }

        private static Dictionary<string, object> Group(string group, string key, object value)
        {
            return new Dictionary<string, object>
            {
                [group] = new Dictionary<string, object> { [key] = value }
            };
        }

        private static Dictionary<string, object> Fill(string pattern, string fg, string bg)
        {
            var fill = new Dictionary<string, object> { ["patternType"] = pattern };
            if (fg != null)
            {
                fill["fgColor"] = RgbColor(fg);
            }

            if (bg != null)
            {
                fill["bgColor"] = RgbColor(bg);
            }

            return new Dictionary<string, object> { ["fill"] = fill };
        }

        private static Dictionary<string, object> Border(string edge, string style, bool withColor)
        {
            var one = new Dictionary<string, object> { ["style"] = style };
            if (withColor)
            {
                one["color"] = RgbColor("000000");
            }

            return new Dictionary<string, object>
            {
                ["border"] = new Dictionary<string, object> { [edge] = one }
            };
        }

        private static Dictionary<string, object> RgbColor(string hex)
        {
            return new Dictionary<string, object> { ["rgb"] = "#" + hex };
        }

        private static Dictionary<string, object> CellFormat(XlSession session, string id, string sheet, string range)
        {
            return Fmt(ItemAt(session.GetFormat(id, sheet, range), 0));
        }

        private static bool OkApplied(ToolResult result, string field)
        {
            return result != null && result.Success && (field == null || AppliedHas(result, field));
        }

        private static bool Want(string filter, string id)
        {
            if (string.IsNullOrEmpty(filter)
                || string.Equals(filter, "xlo", StringComparison.OrdinalIgnoreCase)
                || string.Equals(filter, "xlo-", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return id.StartsWith(filter, StringComparison.OrdinalIgnoreCase);
        }

        private static void ExpectFail(TestRun run, string id, ToolResult result, string mustContain)
        {
            if (result != null && !result.Success && Has(result.Error, mustContain))
            {
                run.CaseOk(id);
                return;
            }

            run.CaseFail(id, result == null ? "无回包" : (result.Success ? "应失败" : result.Error));
        }

        private static bool Has(string text, string part)
        {
            return !string.IsNullOrEmpty(text)
                && text.IndexOf(part, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static Dictionary<string, object> Data(ToolResult result)
        {
            return result?.Data as Dictionary<string, object>;
        }

        private static string Str(ToolResult result, string key)
        {
            return Str(Data(result), key);
        }

        private static string Str(Dictionary<string, object> data, string key)
        {
            if (data == null || !data.ContainsKey(key) || data[key] == null)
            {
                return "";
            }

            return Convert.ToString(data[key]) ?? "";
        }

        private static bool AppliedHas(ToolResult result, string field)
        {
            Dictionary<string, object> data = Data(result);
            if (data == null || !data.ContainsKey("applied_fields") || !(data["applied_fields"] is IEnumerable raw))
            {
                return false;
            }

            foreach (object one in raw)
            {
                if (string.Equals(Convert.ToString(one), field, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static List<Dictionary<string, object>> Items(ToolResult result)
        {
            var list = new List<Dictionary<string, object>>();
            Dictionary<string, object> data = Data(result);
            if (data == null || !data.ContainsKey("items") || !(data["items"] is IEnumerable raw))
            {
                return list;
            }

            foreach (object one in raw)
            {
                if (one is Dictionary<string, object> item)
                {
                    list.Add(item);
                }
            }

            return list;
        }

        private static Dictionary<string, object> ItemAt(ToolResult result, int index)
        {
            List<Dictionary<string, object>> items = Items(result);
            return index >= 0 && index < items.Count ? items[index] : null;
        }

        private static Dictionary<string, object> ItemNamed(ToolResult result, string addr)
        {
            foreach (Dictionary<string, object> one in Items(result))
            {
                if (string.Equals(Str(one, "addr"), addr, StringComparison.Ordinal))
                {
                    return one;
                }
            }

            return null;
        }

        private static Dictionary<string, object> ItemCol(ToolResult result, string col)
        {
            foreach (Dictionary<string, object> one in Items(result))
            {
                if (string.Equals(Str(one, "col"), col, StringComparison.OrdinalIgnoreCase))
                {
                    return one;
                }
            }

            return null;
        }

        private static Dictionary<string, object> Fmt(Dictionary<string, object> item)
        {
            if (item == null || !item.ContainsKey("format"))
            {
                return new Dictionary<string, object>();
            }

            return item["format"] as Dictionary<string, object> ?? new Dictionary<string, object>();
        }

        private static Dictionary<string, object> Child(Dictionary<string, object> data, string key)
        {
            if (data == null || !data.ContainsKey(key))
            {
                return new Dictionary<string, object>();
            }

            return data[key] as Dictionary<string, object> ?? new Dictionary<string, object>();
        }

        private static bool FlagOn(Dictionary<string, object> format, string group, string key)
        {
            return string.Equals(Str(Child(format, group), key), "1", StringComparison.Ordinal);
        }

        private static bool IsTrue(Dictionary<string, object> data, string key)
        {
            if (data == null || !data.ContainsKey(key) || data[key] == null)
            {
                return false;
            }

            try
            {
                return Convert.ToBoolean(data[key]);
            }
            catch
            {
                return false;
            }
        }

        private static bool ListHas(Dictionary<string, object> data, string key, string part)
        {
            if (data == null || !data.ContainsKey(key) || !(data[key] is IEnumerable raw))
            {
                return false;
            }

            foreach (object one in raw)
            {
                if (string.Equals(Convert.ToString(one), part, StringComparison.OrdinalIgnoreCase))
                {
                    return true;
                }
            }

            return false;
        }

        private static int ListCount(Dictionary<string, object> data, string key)
        {
            if (data == null || !data.ContainsKey(key) || !(data[key] is IEnumerable raw))
            {
                return 0;
            }

            int n = 0;
            foreach (object unused in raw)
            {
                n++;
            }

            return n;
        }

        private static double Num(Dictionary<string, object> data, string key)
        {
            if (data == null || !data.ContainsKey(key) || data[key] == null)
            {
                return 0;
            }

            try
            {
                return Convert.ToDouble(data[key]);
            }
            catch
            {
                return 0;
            }
        }

        private static bool Near(double left, double right, double tol)
        {
            return Math.Abs(left - right) <= tol;
        }

        private static bool HexEq(string raw, string rgb)
        {
            string text = (raw ?? "").Replace("#", "").Trim();
            return string.Equals(text, rgb, StringComparison.OrdinalIgnoreCase);
        }

        private sealed class Spec
        {
            public string Id;
            public string Kind;
            public Dictionary<string, object> Format;
            public Dictionary<string, object> First;
            public string Group;
            public string Key;
            public string Text;
            public double Number;
            public double Tol;
            public string Error;
            public string Error2;
            public string Error3;
            public string Error4;
            public string Applied;
            public string Range = "A1";
        }
    }
}
