using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Newtonsoft.Json;
using WordAddIn1;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 表格稿按标签。对照 docs/测试/word测试/表格稿按标签。抽出、建表、套回走产品工具。
    /// </summary>
    internal static class TmCases
    {
        public const int Target = 106;

        public const int DumpTarget = 14;

        private const string W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private const string Grid2 = "<tblGrid><gridCol width=\"80\"/><gridCol width=\"80\"/></tblGrid>";

        private static readonly string[] Ids =
        {
            "tm-reject-config", "tm-reject-create", "tm-reject-root", "tm-reject-xml", "tm-reject-empty", "tm-reject-missing",
            "tm-omit-grid", "tm-omit-align", "tm-omit-style", "tm-omit-font", "tm-omit-zero", "tm-keep-text", "tm-keep-three", "tm-omit-none",
            "tm-omit-look", "tm-omit-pad", "tm-omit-from", "tm-omit-layout-com", "tm-omit-indent-nest",
            "tm-font-name", "tm-font-size", "tm-font-color", "tm-style",
            "tm-width-pt", "tm-width-pct", "tm-width-auto", "tm-layout-fixed", "tm-align-center", "tm-align-right", "tm-indent",
            "tm-margins", "tm-spacing", "tm-fill", "tm-fill-style", "tm-border-start", "tm-look", "tm-bidi", "tm-caption", "tm-overlap", "tm-wrap",
            "tm-grid", "tm-row-h", "tm-row-exact", "tm-row-auto", "tm-row-header", "tm-row-nosplit", "tm-row-align", "tm-row-spacing",
            "tm-cell-width", "tm-colspan", "tm-rowspan", "tm-cell-fill", "tm-cell-fill-style", "tm-valign",
            "tm-dir-tbrl", "tm-dir-btlr", "tm-dir-tbrlv", "tm-cell-margins", "tm-cell-flags", "tm-cell-borders", "tm-span", "tm-nested",
            "tm-nested-around",
            "tm-apply-font", "tm-apply-omit", "tm-apply-text", "tm-apply-clear", "tm-apply-rows", "tm-apply-merge", "tm-apply-warn", "tm-apply-share", "tm-apply-span", "tm-apply-theme",
            "tm-create-sample", "tm-create-nest",
            "tm-apply-nest-font", "tm-apply-nest-host", "tm-apply-nest-around", "tm-apply-nest-miss", "tm-apply-nest-badid", "tm-apply-nest-full",
            "tm-w-look", "tm-w-look-clear", "tm-w-bidi", "tm-w-dir", "tm-w-dir-v", "tm-w-dir-lr", "tm-w-dir-btlrv",
            "tm-w-flags", "tm-w-margins", "tm-w-diag", "tm-w-inside", "tm-w-fill", "tm-w-cell-fill",
            "tm-w-row-align", "tm-w-width-pct", "tm-w-width-auto", "tm-w-pos", "tm-w-axis",
            "tm-w-space", "tm-w-dash", "tm-w-dash-small", "tm-w-snap",
            "tm-w-bad-line", "tm-w-bad-key", "tm-w-wrap-none"
        };

        public static int Count(string filter)
        {
            int n = 0;
            foreach (string id in Ids)
            {
                if (Want(filter, id))
                {
                    n++;
                }
            }

            return n;
        }

        public static void Run(TestRun run, string host, string filter)
        {
            var s = new WdSession(host);
            if (Ids.Length != Target)
            {
                run.CaseFail("tm-count", "Ids " + Ids.Length + " 与 Target " + Target + " 不一致");
                return;
            }

            if (string.Equals(filter, "tm-dump-defaults", StringComparison.OrdinalIgnoreCase))
            {
                DumpAllInjected(run, s);
                return;
            }

            foreach (string id in Ids)
            {
                if (!Want(filter, id))
                {
                    continue;
                }

                try
                {
                    RunOne(run, s, id);
                }
                catch (Exception ex)
                {
                    run.CaseFail(id, ex.GetType().Name + ": " + ex.Message);
                }
            }
        }

        private static bool Want(string filter, string id)
        {
            if (string.IsNullOrEmpty(filter)
                || string.Equals(filter, "tm", StringComparison.OrdinalIgnoreCase)
                || string.Equals(filter, "tm-", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return id.StartsWith(filter, StringComparison.OrdinalIgnoreCase);
        }

        private static void RunOne(TestRun run, WdSession s, string id)
        {
            switch (id)
            {
                case "tm-reject-config":
                    RejectApply(run, s, id, "<TableConfig><General/></TableConfig>", "重新抽出");
                    return;
                case "tm-reject-create":
                    RejectCreate(run, s, id, "<TableConfig><General/></TableConfig>");
                    return;
                case "tm-reject-root":
                    RejectApply(run, s, id, "<document/>", null);
                    return;
                case "tm-reject-xml":
                    RejectApply(run, s, id, "<table>", null);
                    return;
                case "tm-reject-empty":
                    RejectApply(run, s, id, "", null);
                    return;
                case "tm-reject-missing":
                    RejectMissing(run, s, id);
                    return;
                case "tm-omit-grid":
                    Read(run, s, id, GridTbl(DefaultBorders()), xml => !Has(xml, "border-"));
                    return;
                case "tm-omit-align":
                    Read(run, s, id, GridTbl(""), xml => Absent(xml, "align", "layout", "overlap", "wrap"));
                    return;
                case "tm-omit-style":
                    Read(run, s, id, GridTbl("<w:tblStyle w:val=\"TableGrid\"/>"), xml => !Has(xml, "style="));
                    return;
                case "tm-omit-font":
                    Read(run, s, id, GridTbl(""), xml => Absent(xml, "font-name", "font-size", "font-color"));
                    return;
                case "tm-omit-zero":
                    Read(run, s, id, GridTbl(""), xml => Absent(xml, "indent=", "margin-top", "margin-left", "cell-spacing"));
                    return;
                case "tm-keep-text":
                    Read(run, s, id, GridTbl(""), xml => xml.Contains("甲") && xml.Contains("乙") && xml.Contains("丙") && (xml.Contains("<td/>") || xml.Contains("<td></td>") || xml.Contains("<td />")));
                    return;
                case "tm-keep-three":
                    Read(run, s, id, ThreeLine(), xml =>
                        xml.Contains("border-top=\"single 1.5")
                        && xml.Contains("border-bottom=\"single 1.5")
                        && xml.Contains("border-inside-h=\"nil\"")
                        && xml.Contains("border-bottom=\"single 0.75")
                        && !xml.Contains("ThreeLine") && !xml.Contains("<Style"));
                    return;
                case "tm-omit-none":
                    Read(run, s, id, GridTbl("<w:tblBorders>" + Edge("top", "nil", "0") + Edge("left", "nil", "0") + Edge("bottom", "nil", "0") + Edge("right", "nil", "0") + Edge("insideH", "nil", "0") + Edge("insideV", "nil", "0") + "</w:tblBorders>"), xml => !Has(xml, "border-"));
                    return;
                case "tm-omit-look":
                    Read(run, s, id, GridTbl("<w:tblLook w:val=\"04A0\" w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"1\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/>"),
                        xml => Absent(xml, "look="));
                    return;
                case "tm-omit-pad":
                    Read(run, s, id, GridTbl("<w:tblCellMar>" + Mar("top", 0) + Mar("right", 108) + Mar("bottom", 0) + Mar("left", 108) + "</w:tblCellMar>"),
                        xml => Absent(xml, "margin-left", "margin-right"));
                    return;
                case "tm-omit-from":
                    Read(run, s, id, GridTbl("<w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\" w:vertAnchor=\"text\" w:tblpY=\"1\"/>"),
                        xml => xml.Contains("wrap=\"around\"") && Absent(xml, "from-left", "from-right"));
                    return;
                case "tm-omit-layout-com":
                    ReadComGrid(run, s, id, xml => Absent(xml, "layout"));
                    return;
                case "tm-omit-indent-nest":
                    Read(run, s, id, GridTbl("<w:tblInd w:w=\"5\" w:type=\"dxa\"/>"),
                        xml => s.IsWps ? Absent(xml, "indent=") : HasAttr(xml, "indent", "0.25"));
                    return;
                case "tm-font-name":
                    ReadStyleFont(run, s, id, "黑体", 0, 0, xml => HasAttr(xml, "font-name", "黑体"));
                    return;
                case "tm-font-size":
                    ReadStyleFont(run, s, id, null, 14f, 0, xml => HasAttr(xml, "font-size", "14"));
                    return;
                case "tm-font-color":
                    ReadStyleFont(run, s, id, null, 0, (int)Word.WdColor.wdColorRed, xml => HasAttr(xml, "font-color", "#FF0000"));
                    return;
                case "tm-style":
                    ReadStyled(run, s, id, "宋体", "21", "000000",
                        xml => s.IsWps ? Absent(xml, "style=") : HasAttr(xml, "style", "EwFont"));
                    return;
                case "tm-width-pt":
                    Read(run, s, id, GridTbl("<w:tblW w:w=\"8000\" w:type=\"dxa\"/>"), xml => HasAttr(xml, "width", "400") && !xml.Contains("8000"));
                    return;
                case "tm-width-pct":
                    Read(run, s, id, GridTbl("<w:tblW w:w=\"2500\" w:type=\"pct\"/>"), xml => HasAttr(xml, "width", "50%"));
                    return;
                case "tm-width-auto":
                    Read(run, s, id, GridTbl("<w:tblW w:w=\"0\" w:type=\"auto\"/>"), xml => !Has(xml, "width=\"auto\""));
                    return;
                case "tm-layout-fixed":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table layout=\"fixed\"><tblGrid><gridCol width=\"160\"/><gridCol width=\"120\"/></tblGrid></table>",
                        true, (xml, raw) => Absent(xml, "layout"));
                    return;
                case "tm-align-center":
                    Read(run, s, id, GridTbl("<w:jc w:val=\"center\"/>"), xml => HasAttr(xml, "align", "center"));
                    return;
                case "tm-align-right":
                    Read(run, s, id, GridTbl("<w:jc w:val=\"right\"/>"), xml => HasAttr(xml, "align", "right"));
                    return;
                case "tm-indent":
                    Read(run, s, id, GridTbl("<w:tblInd w:w=\"240\" w:type=\"dxa\"/>"), xml => HasAttr(xml, "indent", "12"));
                    return;
                case "tm-margins":
                    Read(run, s, id, GridTbl("<w:tblCellMar>" + Mar("top", 40) + Mar("right", 80) + Mar("bottom", 120) + Mar("left", 160) + "</w:tblCellMar>"),
                        xml => HasAttr(xml, "margin-top", "2") && HasAttr(xml, "margin-right", "4") && HasAttr(xml, "margin-bottom", "6") && HasAttr(xml, "margin-left", "8"));
                    return;
                case "tm-spacing":
                    Read(run, s, id, GridTbl("<w:tblCellSpacing w:w=\"60\" w:type=\"dxa\"/>"), xml => HasAttr(xml, "cell-spacing", "3"));
                    return;
                case "tm-fill":
                    Read(run, s, id, GridTbl("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"F5F5F5\"/>"), xml => HasAttr(xml, "fill", "#F5F5F5"));
                    return;
                case "tm-fill-style":
                    Read(run, s, id, GridTbl("<w:shd w:val=\"pct50\" w:color=\"00FF00\" w:fill=\"auto\"/>"), xml => HasAttr(xml, "fill-style", "pct50") && HasAttr(xml, "fill-color", "#00FF00"));
                    return;
                case "tm-border-start":
                    Read(run, s, id, GridTbl("<w:tblBorders>" + Edge("start", "dashed", "6", "0000FF") + Edge("end", "nil", "0") + "</w:tblBorders>"),
                        xml => xml.Contains("border-left=\"dashed 0.75 #0000FF\"") && xml.Contains("border-right=\"nil\"") && !xml.Contains("border-start") && !xml.Contains("border-end"));
                    return;
                case "tm-look":
                    Read(run, s, id, GridTbl("<w:tblLook w:firstRow=\"1\" w:lastRow=\"0\" w:firstColumn=\"0\" w:lastColumn=\"0\" w:noHBand=\"0\" w:noVBand=\"1\"/>"),
                        xml => s.IsWps
                            ? Absent(xml, "look=")
                            : (xml.Contains("look=\"") && xml.Contains("header") && xml.Contains("band-row") && !xml.Contains("header=\"1\"")));
                    return;
                case "tm-bidi":
                    Read(run, s, id, GridTbl("<w:bidiVisual/>"), xml => HasAttr(xml, "bidi", "1"));
                    return;
                case "tm-caption":
                    ReadHost(run, s, id, GridTbl("<w:tblCaption w:val=\"利润表\"/><w:tblDescription w:val=\"单位万元\"/>"),
                        xml => xml.Contains("caption=\"ew:T_") && xml.Contains("利润表\"") && HasAttr(xml, "description", "单位万元"));
                    return;
                case "tm-overlap":
                    ApplyPaint(run, s, id, "<table wrap=\"around\" overlap=\"overlap\"/>",
                        t => t.Rows.WrapAroundText = -1,
                        t => WdSession.ComSet(WdSession.ComGet(t, "Rows"), "WrapAroundText", -1),
                        xml => s.IsWps ? Absent(xml, "overlap") : HasAttr(xml, "overlap", "overlap"));
                    return;
                case "tm-wrap":
                    ApplyPaint(run, s, id, "<table/>",
                        t => t.Rows.WrapAroundText = -1,
                        t => WdSession.ComSet(WdSession.ComGet(t, "Rows"), "WrapAroundText", -1),
                        xml => xml.Contains("wrap=\"around\""));
                    return;
                case "tm-grid":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table layout=\"fixed\"><tblGrid><gridCol width=\"160\"/><gridCol width=\"120\"/></tblGrid></table>",
                        true, (xml, raw) => xml.Contains("width=\"160\"") && xml.Contains("width=\"120\"") && !xml.Contains("3200"));
                    return;
                case "tm-row-h":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table><tblGrid><gridCol width=\"80\"/><gridCol width=\"80\"/></tblGrid><tr height=\"22\" height-rule=\"atLeast\"><td>甲</td><td>乙</td></tr><tr><td>丙</td><td>丁</td></tr></table>",
                        true, (xml, raw) => xml.Contains("height=\"22\"") && xml.Contains("height-rule=\"atLeast\""));
                    return;
                case "tm-row-exact":
                    Read(run, s, id, GridTblRows("<w:trHeight w:val=\"360\" w:hRule=\"exact\"/>"), xml => xml.Contains("height=\"18\"") && xml.Contains("height-rule=\"exact\""));
                    return;
                case "tm-row-auto":
                    Read(run, s, id, GridTblRows("<w:trHeight w:val=\"0\" w:hRule=\"auto\"/>"),
                        xml => Absent(xml, "height-rule", "height=\"0\""));
                    return;
                case "tm-row-header":
                    Read(run, s, id, GridTblRows("<w:tblHeader/>"), xml => xml.Contains("header=\"1\""));
                    return;
                case "tm-row-nosplit":
                    Read(run, s, id, GridTblRows("<w:cantSplit/>"), xml => xml.Contains("cant-split=\"1\""));
                    return;
                case "tm-row-align":
                    Read(run, s, id, GridTblRows("<w:jc w:val=\"right\"/>"), xml => xml.Contains("<tr align=\"right\"") && !HasAttr(xml, "align", "center"));
                    return;
                case "tm-row-spacing":
                    Read(run, s, id, GridTblRows("<w:tblCellSpacing w:w=\"40\" w:type=\"dxa\"/>"),
                        xml => HasAttr(xml, "cell-spacing", "2") && xml.Contains("甲") && xml.Contains("乙")
                            && (s.IsWps
                                ? HasAttr(xml, "layout", "autofit") && !xml.Contains("丙") && !xml.Contains("丁")
                                : AttrNear(xml, "indent", 4.5f) && xml.Contains("丙") && xml.Contains("丁")));
                    return;
                case "tm-cell-width":
                    Read(run, s, id, GridTblCellPr("<w:tcW w:w=\"1800\" w:type=\"dxa\"/>"), xml => xml.Contains("width=\"90\""));
                    return;
                case "tm-colspan":
                    Read(run, s, id, Tbl("", TwoCol(), "<w:tr>" + CellPr("甲", "<w:gridSpan w:val=\"2\"/>") + "</w:tr>" + Row(Cell("丙"), Cell("丁"))),
                        xml => xml.Contains("colspan=\"2\"") && Count(xml, "<td") == 3);
                    return;
                case "tm-rowspan":
                    Read(run, s, id, Tbl("", TwoCol(),
                        "<w:tr>" + CellPr("费用", "<w:vMerge w:val=\"restart\"/>") + Cell("右") + "</w:tr><w:tr>" + CellPr("", "<w:vMerge/>") + Cell("下") + "</w:tr>"),
                        xml => xml.Contains("rowspan=\"2\"") && Count(xml, "<td") == 3 && xml.Contains("右") && xml.Contains("下"));
                    return;
                case "tm-cell-fill":
                    Read(run, s, id, GridTblCellPr("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"F5F5F5\"/>"),
                        xml => xml.Contains("<td") && xml.Contains("fill=\"#F5F5F5\"") && !xml.Contains("<table fill="));
                    return;
                case "tm-cell-fill-style":
                    Read(run, s, id, GridTblCellPr("<w:shd w:val=\"solid\" w:color=\"0000FF\" w:fill=\"auto\"/>"),
                        xml => xml.Contains("fill-style=\"solid\"") && xml.Contains("fill-color=\"#0000FF\""));
                    return;
                case "tm-valign":
                    Read(run, s, id, Tbl("", TwoCol(),
                        "<w:tr>" + CellPr("中", "<w:vAlign w:val=\"center\"/>") + CellPr("底", "<w:vAlign w:val=\"bottom\"/>") + "</w:tr><w:tr>" + CellPr("顶", "<w:vAlign w:val=\"top\"/>") + Cell("丁") + "</w:tr>"),
                        xml => xml.Contains("valign=\"center\"") && xml.Contains("valign=\"bottom\"") && !xml.Contains("valign=\"top\""));
                    return;
                case "tm-dir-tbrl":
                    Read(run, s, id, Tbl("", TwoCol(), "<w:tr>" + CellPr("直", "<w:textDirection w:val=\"tbRl\"/>") + CellPr("横", "<w:textDirection w:val=\"lrTb\"/>") + "</w:tr>"),
                        xml => xml.Contains("text-direction=\"tbRl\"") && !xml.Contains("text-direction=\"lrTb\""));
                    return;
                case "tm-dir-btlr":
                    Read(run, s, id, GridTblCellPr("<w:textDirection w:val=\"btLr\"/>"), xml => xml.Contains("text-direction=\"btLr\""));
                    return;
                case "tm-dir-tbrlv":
                    Read(run, s, id, GridTblCellPr("<w:textDirection w:val=\"tbRlV\"/>"), xml => xml.Contains("text-direction=\"tbRlV\""));
                    return;
                case "tm-cell-margins":
                    Read(run, s, id, GridTblCellPr("<w:tcMar>" + Mar("top", 20) + Mar("right", 40) + Mar("bottom", 60) + Mar("left", 80) + "</w:tcMar>"),
                        xml => xml.Contains("margin-top=\"1\"") && xml.Contains("margin-right=\"2\"") && xml.Contains("margin-bottom=\"3\"") && xml.Contains("margin-left=\"4\""));
                    return;
                case "tm-cell-flags":
                    Read(run, s, id, GridTblCellPr("<w:noWrap/><w:tcFitText w:val=\"1\"/><w:hideMark/>"),
                        xml => xml.Contains("no-wrap=\"1\"") && xml.Contains("fit-text=\"1\"")
                            && !xml.Contains("hide-mark"));
                    return;
                case "tm-cell-borders":
                    Read(run, s, id, GridTblCellPr("<w:tcBorders>" + Edge("top", "double", "4", "000000") + Edge("tl2br", "single", "4", "FF0000") + Edge("tr2bl", "single", "4", "FF0000") + Edge("start", "nil", "0") + Edge("end", "single", "8", "000000") + Edge("insideH", "nil", "0") + "</w:tcBorders>"),
                        xml => xml.Contains("border-top=\"double") && xml.Contains("border-tl2br=\"single 0.5 #FF0000\"") && xml.Contains("border-tr2bl=\"single 0.5 #FF0000\"")
                            && xml.Contains("border-right=\"single 1") && !xml.Contains("border-start") && !xml.Contains("border-end"));
                    return;
                case "tm-span":
                    Read(run, s, id, Tbl("", TwoCol(), "<w:tr>" + CellRuns("费用", Run("30", true, true, "FF0000")) + Cell("乙") + "</w:tr>"),
                        xml => xml.Contains("费用") && xml.Contains("font-weight:bold") && xml.Contains("font-style:italic") && xml.Contains("color:#FF0000") && xml.Contains(">30</span>"));
                    return;
                case "tm-nested":
                    NestedRead(run, s, id, "外", "子甲");
                    return;
                case "tm-nested-around":
                    NestedAroundExtract(run, s, id);
                    return;
                case "tm-apply-font":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" }, "<table font-name=\"黑体\"/>", true,
                        (xml, raw) => xml.Contains("font-name=\"黑体\"") && xml.Contains("甲") && !raw.Contains("not-a-border"));
                    return;
                case "tm-apply-omit":
                    ApplyPaint(run, s, id, "<table font-size=\"12\"/>",
                        t => t.Rows.Alignment = Microsoft.Office.Interop.Word.WdRowAlignment.wdAlignRowCenter,
                        t => WdSession.ComSet(WdSession.ComGet(t, "Rows"), "Alignment", (int)Word.WdRowAlignment.wdAlignRowCenter),
                        xml => xml.Contains("align=\"center\""));
                    return;
                case "tm-apply-text":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table><tblGrid><gridCol width=\"80\"/><gridCol width=\"80\"/></tblGrid><tr><td>一</td><td>二</td></tr><tr><td>三</td><td>四</td></tr></table>",
                        true, (xml, raw) => xml.Contains("一") && xml.Contains("四") && !xml.Contains(">甲<"));
                    return;
                case "tm-apply-clear":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table><tblGrid><gridCol width=\"80\"/><gridCol width=\"80\"/></tblGrid><tr><td/><td>乙</td></tr><tr><td>丙</td><td>丁</td></tr></table>",
                        true, (xml, raw) => Regex.IsMatch(xml ?? "", "<td[^>]*/>|<td[^>]*>\\s*</td>") && xml.Contains("乙") && !xml.Contains(">甲<"));
                    return;
                case "tm-apply-rows":
                    ApplyFailUntouched(run, s, id, "<table><tr><td>一</td><td>二</td></tr><tr><td>三</td><td>四</td></tr><tr><td>五</td><td>六</td></tr></table>");
                    return;
                case "tm-apply-merge":
                    ApplyFailUntouched(run, s, id, "<table><tr><td colspan=\"2\">并</td></tr><tr><td>丙</td><td>丁</td></tr></table>");
                    return;
                case "tm-apply-warn":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" }, "<table align=\"center\" border-top=\"not-a-border\"/>", false,
                        (xml, raw) => xml.Contains("甲") && !xml.Contains("align=\"center\"") && raw.Contains("无法解析"));
                    return;
                case "tm-w-look":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" }, "<table look=\"header\"/>", true,
                        (xml, raw) => s.IsWps
                            ? Absent(xml, "look=") && xml.Contains("甲")
                            : xml.Contains("look=\"header\"") && Wrote(raw, "look")
                                && Absent(xml, "band-row", "band-col", "first-col", "last-col", "total"));
                    return;
                case "tm-w-look-clear":
                    ApplyChain(run, s, id, new[] { "<table look=\"total\"/>", "<table look=\"\"/>" },
                        (xml, raw) => Absent(xml, "look=") && xml.Contains("甲")
                            && (s.IsWps || Wrote(raw, "look")));
                    return;
                case "tm-w-bidi":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" }, "<table bidi=\"1\"/>", true,
                        (xml, raw) => s.IsWps
                            ? Absent(xml, "bidi=") && xml.Contains("甲") && FailedHas(raw, "bidi")
                            : HasAttr(xml, "bidi", "1") && Wrote(raw, "bidi"));
                    return;
                case "tm-w-dir":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" text-direction=\"tbRl\"", " text-direction=\"btLr\"", " text-direction=\"lrTbV\"", ""),
                        true, (xml, raw) => xml.Contains("text-direction=\"tbRl\"") && xml.Contains("text-direction=\"btLr\"")
                            && xml.Contains("text-direction=\"lrTbV\"") && !xml.Contains("text-direction=\"btLrV\"")
                            && Wrote(raw, "text-direction"));
                    return;
                case "tm-w-dir-v":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" text-direction=\"tbRlV\"", "", "", ""),
                        true, (xml, raw) => xml.Contains("text-direction=\"tbRlV\"") && Wrote(raw, "text-direction"));
                    return;
                case "tm-w-dir-lr":
                    ApplyChain(run, s, id, new[]
                        {
                            GridCells(" text-direction=\"tbRl\"", "", "", ""),
                            GridCells(" text-direction=\"lrTb\"", "", "", "")
                        },
                        (xml, raw) => Absent(xml, "text-direction") && Wrote(raw, "text-direction") && xml.Contains("甲"));
                    return;
                case "tm-w-dir-btlrv":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" text-direction=\"btLrV\"", "", "", ""),
                        false, (xml, raw) => xml.Contains("甲") && Absent(xml, "text-direction")
                            && raw.Contains("btLrV") && raw.Contains("不合法"));
                    return;
                case "tm-w-flags":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" no-wrap=\"1\" fit-text=\"1\"", "", "", ""),
                        true, (xml, raw) => s.IsWps
                            ? xml.Contains("fit-text=\"1\"") && Absent(xml, "no-wrap=") && Absent(xml, "hide-mark")
                                && FailedHas(raw, "no-wrap")
                            : xml.Contains("no-wrap=\"1\"") && xml.Contains("fit-text=\"1\"")
                                && Absent(xml, "hide-mark") && Wrote(raw, "no-wrap", "fit-text"));
                    return;
                case "tm-w-margins":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" margin-top=\"1\" margin-right=\"2\" margin-bottom=\"3\" margin-left=\"4\"", "", "", ""),
                        true, (xml, raw) => xml.Contains("margin-top=\"1\"") && xml.Contains("margin-right=\"2\"")
                            && xml.Contains("margin-bottom=\"3\"") && xml.Contains("margin-left=\"4\"")
                            && Wrote(raw, "margin-top"));
                    return;
                case "tm-w-diag":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" border-tl2br=\"single 0.5 #FF0000\" border-tr2bl=\"single 0.5 #0000FF\"", "", "", ""),
                        true, (xml, raw) => xml.Contains("border-tl2br=\"single 0.5 #FF0000\"")
                            && xml.Contains("border-tr2bl=\"single 0.5 #0000FF\"")
                            && Wrote(raw, "border-tl2br", "border-tr2bl"));
                    return;
                case "tm-w-inside":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table border-inside-h=\"dotted 0.75 #0000FF\" border-inside-v=\"dashed 0.75 #0000FF\"/>",
                        true, (xml, raw) => xml.Contains("border-inside-h=\"dotted 0.75 #0000FF\"")
                            && xml.Contains("border-inside-v=\"dashed 0.75 #0000FF\"")
                            && Wrote(raw, "border-inside-h", "border-inside-v"));
                    return;
                case "tm-w-fill":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table fill-style=\"pct50\" fill-color=\"#00FF00\"/>",
                        true, (xml, raw) => HasAttr(xml, "fill-style", "pct50") && HasAttr(xml, "fill-color", "#00FF00")
                            && Wrote(raw, "fill-style", "fill-color"));
                    return;
                case "tm-w-cell-fill":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" fill-style=\"horzStripe\" fill-color=\"#0000FF\"", "", "", ""),
                        true, (xml, raw) => xml.Contains("fill-style=\"horzStripe\"") && xml.Contains("fill-color=\"#0000FF\"")
                            && !xml.Contains("<table fill-style=") && Wrote(raw, "fill-style"));
                    return;
                case "tm-w-row-align":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table>" + Grid2 + "<tr align=\"right\"><td>甲</td><td>乙</td></tr><tr><td>丙</td><td>丁</td></tr></table>",
                        true, (xml, raw) => xml.Contains("<tr align=\"right\"") && !HasAttr(xml, "align", "center") && Wrote(raw, "align"));
                    return;
                case "tm-w-width-pct":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        GridCells(" width=\"50%\"", "", "", ""),
                        true, (xml, raw) => xml.Contains("width=\"50%\"") && Wrote(raw, "width"));
                    return;
                case "tm-w-width-auto":
                    ApplyChain(run, s, id, new[]
                        {
                            GridCells(" width=\"90\"", "", " width=\"90\"", ""),
                            GridCells(" width=\"auto\"", "", " width=\"auto\"", "")
                        },
                        (xml, raw) => !xml.Contains("width=\"90\"") && Wrote(raw, "width") && xml.Contains("甲"));
                    return;
                case "tm-w-pos":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table x=\"36\" y=\"48\" x-anchor=\"page\" y-anchor=\"text\" from-left=\"6\" from-right=\"8\" from-top=\"4\" from-bottom=\"10\"/>",
                        true, (xml, raw) => xml.Contains("wrap=\"around\"") && AttrNear(xml, "x", 36f) && AttrNear(xml, "y", 48f)
                            && HasAttr(xml, "x-anchor", "page") && HasAttr(xml, "y-anchor", "text")
                            && HasAttr(xml, "from-left", "6") && HasAttr(xml, "from-right", "8")
                            && HasAttr(xml, "from-top", "4") && HasAttr(xml, "from-bottom", "10")
                            && Wrote(raw, "position"));
                    return;
                case "tm-w-axis":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table x=\"36\" x-spec=\"left\" y=\"48\" y-spec=\"inline\"/>",
                        false, (xml, raw) => xml.Contains("甲") && !HasAttr(xml, "x-spec", "left")
                            && !HasAttr(xml, "y-spec", "inline")
                            && raw.Contains("不能一起写") && raw.Contains("没有这种写法"));
                    return;
                case "tm-w-space":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table border-top=\"single 1 #000000 4\"/>",
                        false, (xml, raw) => xml.Contains("甲") && !xml.Contains("border-top=\"single 1")
                            && raw.Contains("无法解析"));
                    return;
                case "tm-w-dash":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table border-top=\"dashed 0.75 #000000\"/>",
                        true, (xml, raw) => xml.Contains("border-top=\"dashed 0.75") && !xml.Contains("dashSmallGap") && Wrote(raw, "border-top"));
                    return;
                case "tm-w-dash-small":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table border-top=\"dashSmallGap 0.75 #000000\"/>",
                        true, (xml, raw) => xml.Contains("border-top=\"dashSmallGap 0.75") && Wrote(raw, "border-top"));
                    return;
                case "tm-w-snap":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table border-top=\"single 1.2 #000000\"/>",
                        true, (xml, raw) => xml.Contains("border-top=\"single 1 #000000\"") && !xml.Contains("1.2")
                            && raw.Contains("1.2") && raw.Contains("最接近") && Wrote(raw, "border-top"));
                    return;
                case "tm-w-bad-line":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table align=\"center\" border-top=\"apples 1 #000000\"/>",
                        false, (xml, raw) => xml.Contains("甲") && !xml.Contains("align=\"center\"")
                            && raw.Contains("apples") && raw.Contains("不合法"));
                    return;
                case "tm-w-bad-key":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table>" + Grid2
                            + "<tr grid-before=\"1\" grid-after=\"1\" width-before=\"20\" width-after=\"20\" cell-spacing=\"2\">"
                            + "<td hide-mark=\"1\">甲</td><td>乙</td></tr><tr><td>丙</td><td>丁</td></tr></table>",
                        false, (xml, raw) => xml.Contains("甲") && xml.Contains("丁") && Absent(xml, "hide-mark", "grid-before")
                            && raw.Contains("grid-before") && raw.Contains("grid-after")
                            && raw.Contains("width-before") && raw.Contains("width-after")
                            && raw.Contains("cell-spacing") && raw.Contains("hide-mark") && raw.Contains("不支持"));
                    return;
                case "tm-w-wrap-none":
                    ApplyThen(run, s, id, new[] { "甲", "乙", "丙", "丁" },
                        "<table wrap=\"none\" x=\"36\"/>",
                        false, (xml, raw) => xml.Contains("甲") && !HasAttr(xml, "x", "36") && raw.Contains("环绕"));
                    return;
                case "tm-apply-share":
                    Share(run, s, id);
                    return;
                case "tm-apply-span":
                    BoldSurvives(run, s, id);
                    return;
                case "tm-apply-theme":
                    Theme(run, s, id);
                    return;
                case "tm-create-sample":
                    Create(run, s, id, SampleXml(), xml =>
                        xml.Contains("width=\"160\"") && xml.Contains("width=\"120\"") && xml.Contains("height=\"22\"")
                        && xml.Contains("header=\"1\"") && xml.Contains("border-bottom=\"single 0.75")
                        && xml.Contains("fill=\"#F5F5F5\"") && xml.Contains("rowspan=\"2\"")
                        && xml.Contains("font-weight:bold") && xml.Contains("费用") && xml.Contains("30"));
                    return;
                case "tm-create-nest":
                    NestedCreate(run, s, id,
                        "<table><tblGrid><gridCol width=\"120\"/></tblGrid><tr><td>外<table><tblGrid><gridCol width=\"40\"/></tblGrid><tr><td>内</td></tr></table></td></tr></table>",
                        "外", "内");
                    return;
                case "tm-apply-nest-font":
                    NestedApply(run, s, id, "<table font-name=\"黑体\"/>", true,
                        (outer, inner, innerId) => outer.Contains("外") && outer.Contains("id=\"" + innerId + "\"")
                            && !outer.Contains(">内<") && inner.Contains("内"));
                    return;
                case "tm-apply-nest-host":
                    NestedApply(run, s, id, null, true,
                        (outer, inner, innerId) => outer.Contains("外2") && outer.Contains("fill=\"#F5F5F5\"")
                            && outer.Contains("id=\"" + innerId + "\"") && !outer.Contains(">内<") && inner.Contains("内"),
                        innerId => "<table><tr><td fill=\"#F5F5F5\">外2<table id=\"" + innerId + "\"/></td></tr></table>");
                    return;
                case "tm-apply-nest-around":
                    NestedApplyAround(run, s, id);
                    return;
                case "tm-apply-nest-miss":
                    NestedApplyFail(run, s, id, innerId => "<table><tr><td>外2</td></tr></table>");
                    return;
                case "tm-apply-nest-badid":
                    NestedApplyFail(run, s, id, innerId => "<table><tr><td>外<table id=\"T_other\"/></td></tr></table>");
                    return;
                case "tm-apply-nest-full":
                    NestedApplyFail(run, s, id, innerId => "<table><tr><td>外<table><tr><td>内改</td></tr></table></td></tr></table>");
                    return;
                default:
                    run.CaseFail(id, "没有实现");
                    return;
            }
        }

        private static void RejectApply(TestRun run, WdSession s, string id, string xml, string needle)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, xml));
                string again = Extract(s, channel, tableId);
                bool text = again.Contains("甲") || Content(s, channel).Contains("甲");
                bool msg = needle == null || (applied.Error ?? "").Contains(needle);
                run.CaseOkFail(id, !applied.Success && msg && text, applied.Success ? "不该成功 " + again : (applied.Error ?? "无错误"));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void RejectCreate(TestRun run, WdSession s, string id, string xml)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                ToolResult created = s.CreateTableFromXml(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["path"] = WriteFile(xml)
                });
                string body = Content(s, channel);
                run.CaseOkFail(id, !created.Success && body.IndexOf("id=\"T_", StringComparison.Ordinal) < 0, created.Success ? "旧稿建出了表" : (created.Error ?? ""));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void RejectMissing(TestRun run, WdSession s, string id)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, "T_missing_tm", "<table align=\"center\"/>"));
                run.CaseOkFail(id, !applied.Success, applied.Success ? "不存在的表不该成功" : (applied.Error ?? ""));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void Read(TestRun run, WdSession s, string id, string tbl, Func<string, bool> ok)
        {
            ReadDoc(run, s, id, tbl, null, ok);
        }

        private static void ReadComGrid(TestRun run, WdSession s, string id, Func<string, bool> ok)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                string xml = Extract(s, channel, tableId);
                run.CaseOkFail(id, !string.IsNullOrEmpty(xml) && ok(xml), string.IsNullOrEmpty(xml) ? "抽出失败" : Trim(xml));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ReadHost(TestRun run, WdSession s, string id, string tbl, Func<string, bool> ok)
        {
            string path;
            try
            {
                path = WriteHostDocx(s.App, tbl);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.Message);
                return;
            }

            OpenExtract(run, s, id, path, ok);
        }

        private static void ReadDoc(TestRun run, WdSession s, string id, string tbl, string styles, Func<string, bool> ok)
        {
            string path = WriteDocx(tbl, styles);
            OpenExtract(run, s, id, path, ok);
        }

        private static void OpenExtract(TestRun run, WdSession s, string id, string path, Func<string, bool> ok)
        {
            string channel = null;
            try
            {
                ToolResult opened = s.Open(path, false, s.App);
                if (!opened.Success)
                {
                    run.CaseFail(id, opened.Error ?? "打开失败");
                    return;
                }

                channel = WdSession.Str(opened, "channel_id");
                string tableId = FirstTable(Content(s, channel));
                if (string.IsNullOrEmpty(tableId))
                {
                    run.CaseFail(id, "没有 T_ " + Trim(Content(s, channel)));
                    return;
                }

                string xml = Extract(s, channel, tableId);
                run.CaseOkFail(id, !string.IsNullOrEmpty(xml) && ok(xml), string.IsNullOrEmpty(xml) ? "抽出失败" : Trim(xml));
            }
            finally
            {
                if (channel != null)
                {
                    s.CloseDocByPath(path);
                }

                TryDelete(path);
            }
        }

        private static void ReadStyleFont(TestRun run, WdSession s, string id, string name, float size, int color, Func<string, bool> ok)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                bool painted = s.PaintFirstTableStyleFont(path, name, size, color);
                string xml = Extract(s, channel, tableId);
                run.CaseOkFail(id, painted && ok(xml ?? ""), painted ? Trim(xml) : "COM 设样式字体失败");
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ReadStyled(TestRun run, WdSession s, string id, string font, string sz, string color, Func<string, bool> ok)
        {
            string styles = "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<w:styles xmlns:w=\"" + W + "\">"
                + "<w:style w:type=\"table\" w:styleId=\"EwFont\"><w:name w:val=\"EwFont\"/>"
                + "<w:tblStylePr w:type=\"wholeTable\"><w:rPr>"
                + "<w:rFonts w:ascii=\"" + font + "\" w:hAnsi=\"" + font + "\" w:eastAsia=\"" + font + "\"/>"
                + "<w:sz w:val=\"" + sz + "\"/><w:szCs w:val=\"" + sz + "\"/>"
                + "<w:color w:val=\"" + color + "\"/>"
                + "</w:rPr></w:tblStylePr></w:style></w:styles>";
            ReadDoc(run, s, id, GridTbl("<w:tblStyle w:val=\"EwFont\"/>"), styles, ok);
        }

        private static string GridCells(string a, string b, string c, string d)
        {
            return "<table>" + Grid2
                + "<tr><td" + a + ">甲</td><td" + b + ">乙</td></tr>"
                + "<tr><td" + c + ">丙</td><td" + d + ">丁</td></tr></table>";
        }

        private static bool Wrote(string raw, params string[] keys)
        {
            string text = raw ?? "";
            if (text.IndexOf("\"failed\":[]", StringComparison.Ordinal) < 0
                && text.IndexOf("\"failed\": []", StringComparison.Ordinal) < 0)
            {
                return false;
            }

            foreach (string key in keys)
            {
                if ((raw ?? "").IndexOf(key, StringComparison.Ordinal) < 0)
                {
                    return false;
                }
            }

            return true;
        }

        private static bool FailedHas(string raw, string key)
        {
            string text = raw ?? "";
            if (text.IndexOf("\"failed\":[]", StringComparison.Ordinal) >= 0
                || text.IndexOf("\"failed\": []", StringComparison.Ordinal) >= 0)
            {
                return false;
            }

            return text.IndexOf("\"failed\":", StringComparison.Ordinal) >= 0
                && text.IndexOf(key, StringComparison.Ordinal) >= 0;
        }

        private static void ApplyChain(TestRun run, WdSession s, string id, string[] markups, Func<string, string, bool> ok)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                ToolResult last = null;
                foreach (string markup in markups)
                {
                    last = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, markup));
                    if (last == null || !last.Success)
                    {
                        run.CaseFail(id, last == null ? "没有结果" : (last.Error ?? "套回失败"));
                        return;
                    }
                }

                string xml = Extract(s, channel, tableId);
                string raw = JsonConvert.SerializeObject(last.Data ?? last.Error);
                run.CaseOkFail(id, ok(xml ?? "", raw ?? ""), (last.Error ?? "") + " " + Trim(xml));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ApplyThen(TestRun run, WdSession s, string id, string[] cells, string markup, bool expectOk, Func<string, string, bool> ok)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, cells, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, markup));
                string xml = Extract(s, channel, tableId);
                string raw = JsonConvert.SerializeObject(applied.Data ?? applied.Error);
                bool pass = applied.Success == expectOk && ok(xml ?? "", raw ?? "");
                run.CaseOkFail(id, pass, (applied.Error ?? "") + " " + Trim(xml));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ApplyPaint(
            TestRun run,
            WdSession s,
            string id,
            string markup,
            Action<Microsoft.Office.Interop.Word.Table> paint,
            Action<object> wps,
            Func<string, bool> ok)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                bool painted = s.EditFirstTable(path, paint, wps);
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, markup));
                string xml = Extract(s, channel, tableId);
                run.CaseOkFail(id, painted && applied.Success && ok(xml ?? ""), (applied.Error ?? "") + " " + Trim(xml));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void ApplyFailUntouched(TestRun run, WdSession s, string id, string markup)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, markup));
                string body = Content(s, channel);
                run.CaseOkFail(id, !applied.Success && body.Contains("甲") && body.Contains("丁"), applied.Success ? "不该成功" : (applied.Error ?? "字丢了"));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void Share(TestRun run, WdSession s, string id)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                if (!s.AddTable(path, 1, 1, new[] { "甲" })
                    || !s.AppendText(path, "\r")
                    || !s.AddTable(path, 1, 1, new[] { "乙" }))
                {
                    run.CaseFail(id, "建两张表失败");
                    return;
                }

                string body = Content(s, channel);
                MatchCollection ids = Regex.Matches(body, "id=\"(T_[^\"]+)\"");
                if (ids.Count < 2)
                {
                    run.CaseFail(id, "不够两张表 " + Trim(body));
                    return;
                }

                string first = ids[0].Groups[1].Value;
                string second = ids[1].Groups[1].Value;
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, first, "<table font-name=\"楷体\"/>"));
                string a = Extract(s, channel, first);
                string b = Extract(s, channel, second);
                run.CaseOkFail(id, applied.Success && a.Contains("font-name=\"楷体\"") && !b.Contains("font-name=\"楷体\""),
                    (applied.Error ?? "") + " A=" + Trim(a) + " B=" + Trim(b));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void BoldSurvives(TestRun run, WdSession s, string id)
        {
            string path, channel, tableId, err;
            if (!OpenGrid(s, new[] { "甲", "乙", "丙", "丁" }, out path, out channel, out tableId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                bool painted = s.SetFirstCellBold(path, 1);
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, tableId, "<table font-name=\"黑体\"/>"));
                bool bold;
                bool got = s.TryFirstCellBold(path, out bold);
                run.CaseOkFail(id, painted && applied.Success && got && bold, (applied.Error ?? "") + " bold=" + bold);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void Theme(TestRun run, WdSession s, string id)
        {
            Read(run, s, id, GridTbl("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"auto\" w:themeFill=\"accent1\"/>"),
                xml => Regex.IsMatch(xml ?? "", "fill=\"#[0-9A-Fa-f]{6}\""));
        }

        private static void NestedRead(TestRun run, WdSession s, string id, string outerText, string innerText)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                if (!s.AddTable(path, 1, 1, new[] { outerText }))
                {
                    run.CaseFail(id, "COM 建外表失败");
                    return;
                }

                if (!s.AddNestedInFirstCell(path, 1, 2, new[] { innerText, "子乙" }, null))
                {
                    run.CaseFail(id, "COM 建内表失败");
                    return;
                }

                string tableId = FirstTable(Content(s, channel));
                string fail;
                if (!CheckNestedExtract(s, channel, tableId, outerText, innerText, out fail))
                {
                    run.CaseFail(id, fail);
                    return;
                }

                run.CaseOk(id);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void NestedCreate(TestRun run, WdSession s, string id, string markup, string outerText, string innerText)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                ToolResult created = s.CreateTableFromXml(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["path"] = WriteFile(markup)
                });
                string tableId = WdSession.Str(created, "table_id");
                if (string.IsNullOrEmpty(tableId))
                {
                    tableId = FirstTable(Content(s, channel));
                }

                string fail;
                if (!created.Success)
                {
                    run.CaseFail(id, created.Error ?? "建表失败");
                    return;
                }

                if (!CheckNestedExtract(s, channel, tableId, outerText, innerText, out fail))
                {
                    run.CaseFail(id, fail);
                    return;
                }

                run.CaseOk(id);
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void NestedAroundExtract(TestRun run, WdSession s, string id)
        {
            string path, channel, outerId, innerId, err;
            if (!TryOpenNested(s, "前", "内", "后", out path, out channel, out outerId, out innerId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                string outer = Extract(s, channel, outerId);
                int before = (outer ?? "").IndexOf("前", StringComparison.Ordinal);
                int stub = (outer ?? "").IndexOf("<table id=\"" + innerId + "\"", StringComparison.Ordinal);
                int after = (outer ?? "").IndexOf("后", StringComparison.Ordinal);
                string inner = Extract(s, channel, innerId);
                bool ok = before >= 0 && stub > before && after > stub
                    && !(outer ?? "").Contains("内")
                    && (inner ?? "").Contains("内");
                run.CaseOkFail(id, ok, Trim(outer) + " | " + Trim(inner));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void NestedApply(
            TestRun run,
            WdSession s,
            string id,
            string xml,
            bool expectSuccess,
            Func<string, string, string, bool> ok,
            Func<string, string> xmlFromInner = null)
        {
            string path, channel, outerId, innerId, err;
            if (!TryOpenNested(s, "外", "内", "", out path, out channel, out outerId, out innerId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                string markup = xmlFromInner != null ? xmlFromInner(innerId) : xml;
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, outerId, markup));
                if (applied.Success != expectSuccess)
                {
                    run.CaseFail(id, expectSuccess ? (applied.Error ?? "套用失败") : "不该成功 " + Trim(Extract(s, channel, outerId)));
                    return;
                }

                string outer = Extract(s, channel, outerId);
                string inner = Extract(s, channel, innerId);
                run.CaseOkFail(id, ok(outer ?? "", inner ?? "", innerId), (applied.Error ?? "") + " " + Trim(outer) + " | " + Trim(inner));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void NestedApplyAround(TestRun run, WdSession s, string id)
        {
            string path, channel, outerId, innerId, err;
            if (!TryOpenNested(s, "前", "内", "后", out path, out channel, out outerId, out innerId, out err))
            {
                run.CaseFail(id, err);
                return;
            }

            try
            {
                string markup = "<table><tr><td>前2<table id=\"" + innerId + "\"/>后2</td></tr></table>";
                ToolResult applied = s.ApplyTableFormatFromXml(ApplyArgs(channel, outerId, markup));
                string outer = Extract(s, channel, outerId);
                string inner = Extract(s, channel, innerId);
                int before = (outer ?? "").IndexOf("前2", StringComparison.Ordinal);
                int stub = (outer ?? "").IndexOf("<table id=\"" + innerId + "\"", StringComparison.Ordinal);
                int after = (outer ?? "").IndexOf("后2", StringComparison.Ordinal);
                bool ok = applied.Success && before >= 0 && stub > before && after > stub
                    && (inner ?? "").Contains("内") && !(inner ?? "").Contains("前2");
                run.CaseOkFail(id, ok, (applied.Error ?? "") + " " + Trim(outer) + " | " + Trim(inner));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void NestedApplyFail(TestRun run, WdSession s, string id, Func<string, string> xmlFromInner)
        {
            NestedApply(run, s, id, null, false,
                (outer, inner, innerId) => outer.Contains("外") && inner.Contains("内") && !inner.Contains("内改") && !outer.Contains("外2"),
                xmlFromInner);
        }

        private static bool TryOpenNested(
            WdSession s,
            string before,
            string innerText,
            string after,
            out string path,
            out string channel,
            out string outerId,
            out string innerId,
            out string err)
        {
            path = null;
            channel = null;
            outerId = null;
            innerId = null;
            err = null;
            if (!OpenBlank(s, out path, out channel))
            {
                err = "打不开空稿";
                return false;
            }

            if (!s.AddTable(path, 1, 1, new[] { before }))
            {
                err = "COM 建外表失败";
                s.CloseDocByPath(path);
                return false;
            }

            if (!s.AddNestedInFirstCell(path, 1, 1, new[] { innerText }, after))
            {
                err = "COM 建内表失败";
                s.CloseDocByPath(path);
                return false;
            }

            outerId = FirstTable(Content(s, channel));
            if (string.IsNullOrEmpty(outerId))
            {
                err = "没有外表 T_";
                s.CloseDocByPath(path);
                return false;
            }

            string extracted = Extract(s, channel, outerId);
            Match stub = Regex.Match(extracted ?? "", "<table id=\"(T_[^\"]+)\"\\s*/>");
            if (!stub.Success)
            {
                err = "抽出没有内表桩 " + Trim(extracted);
                s.CloseDocByPath(path);
                return false;
            }

            innerId = stub.Groups[1].Value;
            return true;
        }

        private static bool CheckNestedExtract(
            WdSession s,
            string channel,
            string outerId,
            string outerText,
            string innerText,
            out string fail)
        {
            fail = "";
            string outer = string.IsNullOrEmpty(outerId) ? "" : Extract(s, channel, outerId);
            Match stub = Regex.Match(outer ?? "", "<table id=\"(T_[^\"]+)\"\\s*/>");
            if (string.IsNullOrEmpty(outer)
                || !outer.Contains(outerText)
                || outer.Contains(innerText)
                || !stub.Success)
            {
                fail = "外表抽出应含「" + outerText + "」和内表编号、不含「" + innerText + "」 " + Trim(outer);
                return false;
            }

            string inner = Extract(s, channel, stub.Groups[1].Value);
            if (string.IsNullOrEmpty(inner) || !inner.Contains(innerText) || inner.Contains("<table id="))
            {
                fail = "按内表编号抽出应含「" + innerText + "」 " + Trim(inner);
                return false;
            }

            return true;
        }

        private static void Create(TestRun run, WdSession s, string id, string markup, Func<string, bool> ok)
        {
            string path, channel;
            if (!OpenBlank(s, out path, out channel))
            {
                run.CaseFail(id, "打不开空稿");
                return;
            }

            try
            {
                ToolResult created = s.CreateTableFromXml(new Dictionary<string, object>
                {
                    ["channel_id"] = channel,
                    ["path"] = WriteFile(markup)
                });
                string tableId = WdSession.Str(created, "table_id");
                if (string.IsNullOrEmpty(tableId))
                {
                    tableId = FirstTable(Content(s, channel));
                }

                string xml = string.IsNullOrEmpty(tableId) ? "" : Extract(s, channel, tableId);
                run.CaseOkFail(id, created.Success && ok(xml ?? ""), (created.Error ?? "") + " " + Trim(xml));
            }
            finally
            {
                s.CloseDocByPath(path);
            }
        }

        private static void DumpAllInjected(TestRun run, WdSession s)
        {
            var seen = new SortedSet<string>(StringComparer.Ordinal);
            DumpInsert(run, s, "tm-dump-insert-empty", GridTbl(""), seen);
            DumpInsert(run, s, "tm-dump-insert-bare", BareTbl(), seen);
            DumpInsert(run, s, "tm-dump-insert-1x1", Tbl("", OneCol(), Row(Cell("甲"))), seen);
            DumpInsert(run, s, "tm-dump-insert-grid", GridTbl(DefaultBorders()), seen);
            DumpInsert(run, s, "tm-dump-insert-nil", GridTbl(NilBorders()), seen);
            DumpInsert(run, s, "tm-dump-insert-three", ThreeLine(), seen);
            DumpInsert(run, s, "tm-dump-insert-tablegrid", GridTbl("<w:tblStyle w:val=\"TableGrid\"/>"), seen);
            DumpInsertHost(run, s, "tm-dump-insert-host", GridTbl(""), seen);
            DumpCom(run, s, "tm-dump-com-2x2", 2, 2, new[] { "甲", "乙", "丙", "丁" }, null, seen);
            DumpCom(run, s, "tm-dump-com-1x1", 1, 1, new[] { "甲" }, null, seen);
            DumpCom(run, s, "tm-dump-com-wrap", 2, 2, new[] { "甲", "乙", "丙", "丁" }, t =>
            {
                t.Rows.WrapAroundText = -1;
            }, seen);
            DumpCom(run, s, "tm-dump-com-style", 2, 2, new[] { "甲", "乙", "丙", "丁" }, TrySetTableGridStyle, seen);
            DumpCom(run, s, "tm-dump-com-save", 2, 2, new[] { "甲", "乙", "丙", "丁" }, t => t.Range.Document.Save(), seen);
            DumpComNested(run, s, "tm-dump-com-nested", seen);
            Console.WriteLine("==== " + s.App + " 注入键去重（不含 caption / 列宽数字）====");
            foreach (string line in seen)
            {
                Console.WriteLine(line);
            }
        }

        private static void DumpInsert(TestRun run, WdSession s, string id, string tbl, SortedSet<string> seen)
        {
            string path = null;
            string channel = null;
            try
            {
                path = WriteDocx(tbl, null);
                ToolResult opened = s.Open(path, false, s.App);
                if (!opened.Success)
                {
                    run.CaseFail(id, opened.Error ?? "打开失败");
                    return;
                }

                channel = WdSession.Str(opened, "channel_id");
                DumpOpenTable(run, s, id, path, seen);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (channel != null)
                {
                    s.CloseDocByPath(path);
                }

                TryDelete(path);
            }
        }

        private static void DumpInsertHost(TestRun run, WdSession s, string id, string tbl, SortedSet<string> seen)
        {
            string path = null;
            string channel = null;
            try
            {
                path = WriteHostDocx(s.App, tbl);
                ToolResult opened = s.Open(path, false, s.App);
                if (!opened.Success)
                {
                    run.CaseFail(id, opened.Error ?? "打开失败");
                    return;
                }

                channel = WdSession.Str(opened, "channel_id");
                DumpOpenTable(run, s, id, path, seen);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (channel != null)
                {
                    s.CloseDocByPath(path);
                }

                TryDelete(path);
            }
        }

        private static void DumpCom(
            TestRun run,
            WdSession s,
            string id,
            int rows,
            int cols,
            string[] cells,
            Action<Word.Table> paint,
            SortedSet<string> seen)
        {
            string path = null;
            string channel = null;
            try
            {
                if (!OpenBlank(s, out path, out channel))
                {
                    run.CaseFail(id, "打不开空稿");
                    return;
                }

                if (!s.AddTable(path, rows, cols, cells))
                {
                    run.CaseFail(id, "COM 建表失败");
                    return;
                }

                if (paint != null)
                {
                    bool painted = s.EditFirstTable(path, paint, table =>
                    {
                        if (string.Equals(id, "tm-dump-com-wrap", StringComparison.Ordinal))
                        {
                            WdSession.ComSet(WdSession.ComGet(table, "Rows"), "WrapAroundText", -1);
                        }
                    });
                    if (!painted && !s.IsWps)
                    {
                        run.CaseFail(id, "COM 铺属性失败");
                        return;
                    }
                }

                DumpOpenTable(run, s, id, path, seen);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (channel != null)
                {
                    s.CloseDocByPath(path);
                }

                TryDelete(path);
            }
        }

        private static void DumpComNested(TestRun run, WdSession s, string id, SortedSet<string> seen)
        {
            string path = null;
            string channel = null;
            try
            {
                if (!OpenBlank(s, out path, out channel))
                {
                    run.CaseFail(id, "打不开空稿");
                    return;
                }

                if (!s.AddTable(path, 1, 1, new[] { "外" }))
                {
                    run.CaseFail(id, "外表失败");
                    return;
                }

                bool nested = s.AddNestedInFirstCell(path, 1, 2, new[] { "子甲", "子乙" }, null);

                if (!nested)
                {
                    run.CaseFail(id, "内表失败");
                    return;
                }

                DumpOpenTable(run, s, id, path, seen);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, ex.GetType().Name + ": " + ex.Message);
            }
            finally
            {
                if (channel != null)
                {
                    s.CloseDocByPath(path);
                }

                TryDelete(path);
            }
        }

        private static object InvokeItem(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(
                name,
                System.Reflection.BindingFlags.InvokeMethod | System.Reflection.BindingFlags.GetProperty,
                null,
                target,
                args);
        }

        private static void TrySetTableGridStyle(Word.Table table)
        {
            string[] names = { "Table Grid", "TableGrid", "网格型", "普通表格" };
            foreach (string name in names)
            {
                try
                {
                    table.set_Style(name);
                    return;
                }
                catch
                {
                }
            }
        }

        private static void DumpOpenTable(TestRun run, WdSession s, string id, string path, SortedSet<string> seen)
        {
            var live = new List<string>();
            string raw = null;
            bool got = s.EditFirstTable(
                path,
                table =>
                {
                    raw = table.Range.WordOpenXML;
                    CollectLive(table, live);
                },
                table =>
                {
                    object range = WdSession.ComGet(table, "Range");
                    raw = Convert.ToString(WdSession.ComGet(range, "WordOpenXML"));
                    CollectLive(table, live);
                });
            if (!got || string.IsNullOrEmpty(raw))
            {
                run.CaseFail(id, "取不到 WordOpenXML");
                return;
            }

            Console.WriteLine("---- " + id + " " + s.App + " ----");
            foreach (string line in live)
            {
                Console.WriteLine(line);
                RememberDump(seen, line);
            }

            foreach (string line in FlattenTableProps(raw))
            {
                Console.WriteLine(line);
                RememberDump(seen, line);
            }

            run.CaseOk(id);
        }

        private static void CollectLive(object table, List<string> live)
        {
            live.Add("com/AllowAutoFit=" + ComText(table, "AllowAutoFit"));
            live.Add("com/AllowOverlap=" + ComText(table, "AllowOverlap"));
            object rows = WdSession.ComGet(table, "Rows");
            live.Add("com/Rows.AllowOverlap=" + ComText(rows, "AllowOverlap"));
            live.Add("com/WrapAroundText=" + ComText(rows, "WrapAroundText"));
            live.Add("com/LeftIndent=" + ComText(rows, "LeftIndent"));
            live.Add("com/TopPadding=" + ComText(table, "TopPadding"));
            live.Add("com/BottomPadding=" + ComText(table, "BottomPadding"));
            live.Add("com/LeftPadding=" + ComText(table, "LeftPadding"));
            live.Add("com/RightPadding=" + ComText(table, "RightPadding"));
            live.Add("com/Spacing=" + ComText(table, "Spacing"));
            object style = WdSession.ComGet(table, "Style");
            string styleName = ComText(style, "NameLocal");
            if (styleName == "(无)" || styleName.StartsWith("(失败", StringComparison.Ordinal))
            {
                styleName = Convert.ToString(style) ?? "(无)";
            }

            live.Add("com/Style=" + styleName);
        }

        private static string ComText(object target, string name)
        {
            if (target == null)
            {
                return "(无)";
            }

            try
            {
                object value = WdSession.ComGet(target, name);
                return value == null ? "(空)" : Convert.ToString(value, CultureInfo.InvariantCulture);
            }
            catch (Exception ex)
            {
                return "(失败 " + ex.GetType().Name + ")";
            }
        }

        private static void RememberDump(SortedSet<string> seen, string line)
        {
            if (string.IsNullOrEmpty(line)
                || line.IndexOf("tblCaption", StringComparison.Ordinal) >= 0
                || line.IndexOf("gridCol w=", StringComparison.Ordinal) >= 0
                || Regex.IsMatch(line, @"tc\[\d+\]\.tcPr/tcW"))
            {
                return;
            }

            seen.Add(line);
        }

        private static string BareTbl()
        {
            return "<w:tbl><w:tblGrid>" + TwoCol() + "</w:tblGrid>"
                + Row(Cell("甲"), Cell("乙")) + Row(Cell("丙"), Cell("")) + "</w:tbl>";
        }

        private static string NilBorders()
        {
            return "<w:tblBorders>"
                + Edge("top", "nil", "0") + Edge("left", "nil", "0") + Edge("bottom", "nil", "0")
                + Edge("right", "nil", "0") + Edge("insideH", "nil", "0") + Edge("insideV", "nil", "0")
                + "</w:tblBorders>";
        }

        private static List<string> FlattenTableProps(string wordOpenXml)
        {
            var lines = new List<string>();
            List<XElement> tables = XDocument.Parse(wordOpenXml).Descendants(XName.Get("tbl", W)).ToList();
            if (tables.Count == 0)
            {
                lines.Add("(没有 w:tbl)");
                return lines;
            }

            for (int t = 0; t < tables.Count; t++)
            {
                XElement tbl = tables[t];
                string head = tables.Count == 1 ? "" : "tbl[" + t + "].";
                WalkProps(head + "tblPr", tbl.Element(XName.Get("tblPr", W)), lines);
                WalkProps(head + "tblGrid", tbl.Element(XName.Get("tblGrid", W)), lines);
                int row = 0;
                foreach (XElement tr in tbl.Elements(XName.Get("tr", W)))
                {
                    WalkProps(head + "tr[" + row + "].trPr", tr.Element(XName.Get("trPr", W)), lines);
                    int col = 0;
                    foreach (XElement tc in tr.Elements(XName.Get("tc", W)))
                    {
                        WalkProps(head + "tr[" + row + "].tc[" + col + "].tcPr", tc.Element(XName.Get("tcPr", W)), lines);
                        col++;
                    }

                    row++;
                }
            }

            return lines;
        }

        private static void WalkProps(string prefix, XElement node, List<string> lines)
        {
            if (node == null)
            {
                lines.Add(prefix + " (无)");
                return;
            }

            bool any = false;
            foreach (XElement child in node.Elements())
            {
                string local = child.Name.LocalName;
                if (SkipDumpName(local))
                {
                    continue;
                }

                any = true;
                var parts = new List<string>();
                foreach (XAttribute attr in child.Attributes())
                {
                    if (!SkipDumpName(attr.Name.LocalName))
                    {
                        parts.Add(attr.Name.LocalName + "=" + attr.Value);
                    }
                }

                string extra = parts.Count == 0 ? "" : " " + string.Join(" ", parts);
                lines.Add(prefix + "/" + local + extra);
                if (child.HasElements)
                {
                    WalkProps(prefix + "/" + local, child, lines);
                }
            }

            if (!any)
            {
                lines.Add(prefix + " (空)");
            }
        }

        private static bool SkipDumpName(string local)
        {
            if (string.IsNullOrEmpty(local))
            {
                return true;
            }

            return local.StartsWith("rsid", StringComparison.OrdinalIgnoreCase)
                || string.Equals(local, "paraId", StringComparison.OrdinalIgnoreCase)
                || string.Equals(local, "textId", StringComparison.OrdinalIgnoreCase)
                || local.IndexOf("Change", StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static bool OpenBlank(WdSession s, out string path, out string channel)
        {
            path = s.NewDocxPath();
            channel = null;
            ToolResult opened = s.Open(path, true, s.App);
            if (!opened.Success)
            {
                return false;
            }

            channel = WdSession.Str(opened, "channel_id");
            return !string.IsNullOrEmpty(channel);
        }

        private static bool OpenGrid(WdSession s, string[] cells, out string path, out string channel, out string tableId, out string error)
        {
            tableId = null;
            error = null;
            if (!OpenBlank(s, out path, out channel))
            {
                error = "打不开空稿";
                return false;
            }

            if (!s.AddTable(path, 2, 2, cells))
            {
                error = "COM 建表失败";
                s.CloseDocByPath(path);
                return false;
            }

            tableId = FirstTable(Content(s, channel));
            if (string.IsNullOrEmpty(tableId))
            {
                error = "没有 T_";
                s.CloseDocByPath(path);
                return false;
            }

            return true;
        }

        private static string Extract(WdSession s, string channel, string tableId)
        {
            ToolResult extracted = s.ExtractTableFormat(new Dictionary<string, object>
            {
                ["channel_id"] = channel,
                ["path"] = Path.Combine(Path.GetTempPath(), "ew-tm-out-" + Guid.NewGuid().ToString("N") + ".xml"),
                ["table_selection"] = new Dictionary<string, object>
                {
                    ["type"] = "by_id",
                    ["table_id"] = tableId
                }
            });
            if (!extracted.Success)
            {
                return "";
            }

            return WdSession.Str(extracted, "format_content");
        }

        private static string Content(WdSession s, string channel)
        {
            ToolResult got = s.GetContent(channel, null);
            return got.Success ? WdSession.Str(got, "document_content") : "";
        }

        private static string FirstTable(string body)
        {
            Match m = Regex.Match(body ?? "", "id=\"(T_[^\"]+)\"");
            return m.Success ? m.Groups[1].Value : "";
        }

        private static Dictionary<string, object> ApplyArgs(string channel, string tableId, string xml)
        {
            return new Dictionary<string, object>
            {
                ["channel_id"] = channel,
                ["table_id"] = tableId,
                ["xml_content"] = xml ?? ""
            };
        }

        private static string WriteFile(string xml)
        {
            string path = Path.Combine(Path.GetTempPath(), "ew-tm-" + Guid.NewGuid().ToString("N") + ".xml");
            File.WriteAllText(path, xml ?? "", new UTF8Encoding(false));
            return path;
        }

        private static string WriteHostDocx(string host, string tbl)
        {
            string shell = HostShell(host);
            int body = shell.IndexOf("<w:body", StringComparison.Ordinal);
            int gt = body < 0 ? -1 : shell.IndexOf('>', body);
            int end = gt < 0 ? -1 : shell.IndexOf("</w:body>", gt, StringComparison.Ordinal);
            if (end < 0)
            {
                throw new InvalidOperationException("宿主稿里没有正文");
            }

            int sectAt = shell.LastIndexOf("<w:sectPr", end, StringComparison.Ordinal);
            string sect = sectAt > gt ? shell.Substring(sectAt, end - sectAt) : "";
            string packed = shell.Substring(0, gt + 1) + tbl + sect + shell.Substring(end);
            string path = Path.Combine(Path.GetTempPath(), "ew-tm-" + Guid.NewGuid().ToString("N") + ".docx");
            FlatToDocx(packed, path);
            return path;
        }

        private static string HostShell(string host)
        {
            object app = string.Equals(host, "wps", StringComparison.OrdinalIgnoreCase)
                ? Marshal.GetActiveObject("KWPS.Application")
                : Marshal.GetActiveObject("Word.Application");
            dynamic application = app;
            dynamic doc = null;
            object alerts = application.DisplayAlerts;
            try
            {
                application.DisplayAlerts = 0;
                doc = application.Documents.Add();
                return (string)doc.Content.WordOpenXML;
            }
            finally
            {
                if (doc != null)
                {
                    doc.Close(0);
                }

                application.DisplayAlerts = alerts;
            }
        }

        private static void FlatToDocx(string flat, string path)
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }

            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            XDocument xml = XDocument.Parse(flat);
            var contentTypes = new StringBuilder();
            contentTypes.Append("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            contentTypes.Append("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            contentTypes.Append("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            foreach (XElement part in xml.Root.Elements(pkg + "part"))
            {
                string partName = (string)part.Attribute(pkg + "name");
                string contentType = (string)part.Attribute(pkg + "contentType");
                if (string.IsNullOrEmpty(partName) || partName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                contentTypes.Append("<Override PartName=\"").Append(partName)
                    .Append("\" ContentType=\"").Append(contentType).Append("\"/>");
            }

            contentTypes.Append("</Types>");
            using (FileStream stream = File.Create(path))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create))
            {
                ZipArchiveEntry types = zip.CreateEntry("[Content_Types].xml");
                using (Stream typesStream = types.Open())
                {
                    byte[] typeBytes = new UTF8Encoding(false).GetBytes(contentTypes.ToString());
                    typesStream.Write(typeBytes, 0, typeBytes.Length);
                }

                foreach (XElement part in xml.Root.Elements(pkg + "part"))
                {
                    string name = (string)part.Attribute(pkg + "name");
                    if (string.IsNullOrEmpty(name))
                    {
                        continue;
                    }

                    ZipArchiveEntry entry = zip.CreateEntry(name.TrimStart('/'));
                    using (Stream entryStream = entry.Open())
                    {
                        XElement data = part.Element(pkg + "xmlData");
                        if (data != null)
                        {
                            XElement inner = null;
                            foreach (XNode node in data.Nodes())
                            {
                                XElement element = node as XElement;
                                if (element != null)
                                {
                                    inner = element;
                                    break;
                                }
                            }

                            if (inner == null)
                            {
                                continue;
                            }

                            byte[] bytes = new UTF8Encoding(false).GetBytes(inner.ToString(SaveOptions.DisableFormatting));
                            entryStream.Write(bytes, 0, bytes.Length);
                            continue;
                        }

                        XElement binary = part.Element(pkg + "binaryData");
                        if (binary == null)
                        {
                            continue;
                        }

                        var b64 = new StringBuilder();
                        foreach (char ch in binary.Value)
                        {
                            if (!char.IsWhiteSpace(ch))
                            {
                                b64.Append(ch);
                            }
                        }

                        byte[] raw = Convert.FromBase64String(b64.ToString());
                        entryStream.Write(raw, 0, raw.Length);
                    }
                }
            }
        }

        private static string WriteDocx(string tbl, string styles)
        {
            string path = Path.Combine(Path.GetTempPath(), "ew-tm-" + Guid.NewGuid().ToString("N") + ".docx");
            if (File.Exists(path))
            {
                File.Delete(path);
            }

            using (FileStream stream = File.Create(path))
            using (var zip = new ZipArchive(stream, ZipArchiveMode.Create))
            {
                Put(zip, "[Content_Types].xml", ContentTypes(styles != null));
                Put(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>"
                    + "</Relationships>");
                Put(zip, "word/_rels/document.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">"
                    + (styles == null ? "" : "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>")
                    + "</Relationships>");
                Put(zip, "word/document.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                    + "<w:document xmlns:w=\"" + W + "\"><w:body>" + tbl + "<w:p/></w:body></w:document>");
                if (styles != null)
                {
                    Put(zip, "word/styles.xml", styles);
                }
            }

            return path;
        }

        private static string ContentTypes(bool styles)
        {
            return "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>"
                + "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">"
                + "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>"
                + "<Default Extension=\"xml\" ContentType=\"application/xml\"/>"
                + "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>"
                + (styles ? "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" : "")
                + "</Types>";
        }

        private static void Put(ZipArchive zip, string name, string text)
        {
            ZipArchiveEntry entry = zip.CreateEntry(name);
            using (Stream stream = entry.Open())
            {
                byte[] bytes = new UTF8Encoding(false).GetBytes(text);
                stream.Write(bytes, 0, bytes.Length);
            }
        }

        private static string GridTbl(string pr)
        {
            return Tbl(pr, TwoCol(), Row(Cell("甲"), Cell("乙")) + Row(Cell("丙"), Cell("")));
        }

        private static string GridTblRows(string trPr)
        {
            return Tbl("", TwoCol(), "<w:tr><w:trPr>" + trPr + "</w:trPr>" + Cell("甲") + Cell("乙") + "</w:tr>" + Row(Cell("丙"), Cell("丁")));
        }

        private static string GridTblCellPr(string tcPr)
        {
            return Tbl("", TwoCol(), "<w:tr>" + CellPr("甲", tcPr) + Cell("乙") + "</w:tr>");
        }

        private static string ThreeLine()
        {
            string borders = "<w:tblBorders>"
                + Edge("top", "single", "12", "000000")
                + Edge("left", "nil", "0")
                + Edge("bottom", "single", "12", "000000")
                + Edge("right", "nil", "0")
                + Edge("insideH", "nil", "0")
                + Edge("insideV", "nil", "0")
                + "</w:tblBorders>";
            return Tbl(borders, TwoCol(), "<w:tr>" + CellPr("甲", "<w:tcBorders>" + Edge("bottom", "single", "6", "000000") + "</w:tcBorders>") + Cell("乙") + "</w:tr>");
        }

        private static string DefaultBorders()
        {
            return "<w:tblBorders>"
                + Edge("top", "single", "4") + Edge("left", "single", "4") + Edge("bottom", "single", "4")
                + Edge("right", "single", "4") + Edge("insideH", "single", "4") + Edge("insideV", "single", "4")
                + "</w:tblBorders>";
        }

        private static string Tbl(string pr, string grid, string rows)
        {
            return "<w:tbl><w:tblPr>" + (pr ?? "") + "</w:tblPr><w:tblGrid>" + grid + "</w:tblGrid>" + rows + "</w:tbl>";
        }

        private static string TwoCol()
        {
            return "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/>";
        }

        private static string OneCol()
        {
            return "<w:gridCol w:w=\"2000\"/>";
        }

        private static string Row(params string[] cells)
        {
            return "<w:tr>" + string.Concat(cells) + "</w:tr>";
        }

        private static string Cell(string text)
        {
            return "<w:tc><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";
        }

        private static string CellPr(string text, string tcPr)
        {
            return "<w:tc><w:tcPr>" + tcPr + "</w:tcPr><w:p><w:r><w:t>" + text + "</w:t></w:r></w:p></w:tc>";
        }

        private static string CellRuns(string plain, string run)
        {
            return "<w:tc><w:p><w:r><w:t>" + plain + "</w:t></w:r>" + run + "</w:p></w:tc>";
        }

        private static string Run(string text, bool bold, bool italic, string color)
        {
            return "<w:r><w:rPr>"
                + (bold ? "<w:b/>" : "")
                + (italic ? "<w:i/>" : "")
                + (color == null ? "" : "<w:color w:val=\"" + color + "\"/>")
                + "</w:rPr><w:t>" + text + "</w:t></w:r>";
        }

        private static string Edge(string name, string val, string sz)
        {
            return Edge(name, val, sz, "auto");
        }

        private static string Edge(string name, string val, string sz, string color)
        {
            return "<w:" + name + " w:val=\"" + val + "\" w:sz=\"" + sz + "\" w:space=\"0\" w:color=\"" + color + "\"/>";
        }

        private static string Mar(string side, int twips)
        {
            return "<w:" + side + " w:w=\"" + twips.ToString() + "\" w:type=\"dxa\"/>";
        }

        private static string SampleXml()
        {
            return "<table font-name=\"宋体\" font-size=\"10.5\" width=\"400\" align=\"center\""
                + " border-top=\"single 1.5 #000000\" border-bottom=\"single 1.5 #000000\""
                + " border-left=\"nil\" border-right=\"nil\" border-inside-h=\"nil\" border-inside-v=\"nil\">"
                + "<tblGrid><gridCol width=\"160\"/><gridCol width=\"120\"/><gridCol width=\"120\"/></tblGrid>"
                + "<tr height=\"22\" height-rule=\"atLeast\" header=\"1\">"
                + "<td border-bottom=\"single 0.75 #000000\">项目</td>"
                + "<td border-bottom=\"single 0.75 #000000\">收入</td>"
                + "<td border-bottom=\"single 0.75 #000000\">费用</td></tr>"
                + "<tr><td>收入</td><td fill=\"#F5F5F5\">100</td><td rowspan=\"2\">费用</td></tr>"
                + "<tr><td>合计</td><td><span style=\"font-weight:bold\">30</span></td></tr>"
                + "</table>";
        }

        private static bool Has(string xml, string token)
        {
            return (xml ?? "").IndexOf(token, StringComparison.Ordinal) >= 0;
        }

        private static bool HasAttr(string xml, string name, string value)
        {
            return (xml ?? "").IndexOf(name + "=\"" + value + "\"", StringComparison.Ordinal) >= 0;
        }

        private static bool AttrNear(string xml, string name, float expect)
        {
            Match match = Regex.Match(xml ?? "", name + "=\"([0-9.]+)\"");
            float got;
            return match.Success
                && float.TryParse(match.Groups[1].Value, NumberStyles.Float, CultureInfo.InvariantCulture, out got)
                && Math.Abs(got - expect) <= 0.1f;
        }

        private static bool Absent(string xml, params string[] tokens)
        {
            foreach (string token in tokens)
            {
                if (Has(xml, token))
                {
                    return false;
                }
            }

            return true;
        }

        private static int Count(string xml, string token)
        {
            int n = 0;
            int i = 0;
            while (!string.IsNullOrEmpty(xml) && (i = xml.IndexOf(token, i, StringComparison.Ordinal)) >= 0)
            {
                n++;
                i += token.Length;
            }

            return n;
        }

        private static string Trim(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return "";
            }

            text = text.Replace("\r", " ").Replace("\n", " ");
            return text.Length <= 280 ? text : text.Substring(0, 280);
        }

        private static void TryDelete(string path)
        {
            try
            {
                if (!string.IsNullOrEmpty(path) && File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch
            {
            }
        }
    }

    internal static class TestRunTm
    {
        public static void CaseOkFail(this TestRun run, string name, bool ok, string reason)
        {
            if (ok)
            {
                run.CaseOk(name);
            }
            else
            {
                run.CaseFail(name, reason);
            }
        }
    }
}
