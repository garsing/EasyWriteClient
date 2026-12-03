using System;
using System.Collections.Generic;
using System.Diagnostics;
using WordAddIn1;

namespace WordDocumentRoundtripTest
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;
            var stdout = new System.IO.StreamWriter(Console.OpenStandardOutput(), Console.OutputEncoding) { AutoFlush = true };
            Console.SetOut(stdout);
            string host = GetHost(args);
            string caseFilter = GetArg(args, "--case=");
            string docPath = GetArg(args, "--doc=");
            if (string.Equals(caseFilter, "ckpt-sect", StringComparison.OrdinalIgnoreCase))
            {
                return CkptSectProbe.Run(docPath);
            }

            if (caseFilter.StartsWith("rs-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "rs", StringComparison.OrdinalIgnoreCase))
            {
                return RsCases.Run(caseFilter, docPath, host);
            }
            if (caseFilter.StartsWith("mx-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "mx", StringComparison.OrdinalIgnoreCase))
            {
                return MxOccupyProbe.Run();
            }
            if (caseFilter.StartsWith("xid-", StringComparison.OrdinalIgnoreCase))
            {
                return RunXiDesktop(args);
            }

            if (caseFilter.StartsWith("xie-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "xie", StringComparison.OrdinalIgnoreCase))
            {
                return RunXie(args, caseFilter);
            }

            if (caseFilter.StartsWith("px-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "px", StringComparison.OrdinalIgnoreCase))
            {
                return RunPx(args, caseFilter);
            }

            if (caseFilter.StartsWith("xlk-", StringComparison.OrdinalIgnoreCase)
                || caseFilter.StartsWith("pk-", StringComparison.OrdinalIgnoreCase))
            {
                return RunOfficeCkpt(args, caseFilter);
            }
            bool runFindStale = caseFilter.StartsWith("fs-", StringComparison.OrdinalIgnoreCase);
            bool runLayout = !runFindStale
                && (caseFilter.StartsWith("lb-", StringComparison.OrdinalIgnoreCase)
                    || caseFilter.StartsWith("wc-lb-", StringComparison.OrdinalIgnoreCase));
            if (string.Equals(caseFilter, "wps-chart-rewrite-copyback", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS：存副本改 OOXML 再复制回用户窗口");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunRewriteCopyBack();
            }

            if (string.Equals(caseFilter, "wps-chart-ooxml-read-dead", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 贴图 Series 废了时，另存副本用 OOXML 读数");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunOoxmlReadWhenSeriesDead();
            }

            if (string.Equals(caseFilter, "wps-chart-click-wake", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 贴图后取屏幕坐标，模拟点击看能不能唤醒 Series");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunClickWakeAfterPaste();
            }

            if (string.Equals(caseFilter, "wps-chart-wake-paste", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 贴图后唤醒 Series，不关用户窗口");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunWakeAfterPaste();
            }

            if (string.Equals(caseFilter, "wps-chart-auto-copy", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("把带图稿的图用 COM 复制到空稿");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunAutoCopyToBlank();
            }

            if (string.Equals(caseFilter, "wps-chart-inspect-blank", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("检查手动粘贴后的空稿是否仍是活图");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunInspectManualDest();
            }

            if (string.Equals(caseFilter, "wps-chart-manual-samples", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 文字图：打开两份样例供手动复制");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunManualSamples();
            }

            if (string.Equals(caseFilter, "wps-chart-why-dead", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 文字图：插入后 Series 废了是包丢了还是 COM 废了");
                Console.WriteLine("不 Quit 用户 WPS / Word；只动临时稿");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.RunWhyDead();
            }

            if (string.Equals(caseFilter, "wps-chart-ooxml-probe", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 文字图 OOXML / InsertFile 探针（wps-chart-ooxml-probe）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine("不 Quit 用户 WPS / Word；只动临时稿");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WhWpsChartOoxmlProbe.Run();
            }

            if (string.Equals(caseFilter, "wa-rollback-live", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 改字回滚探针（wa-rollback-live）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                return RollbackLiveProbe.Run(host);
            }

            if (string.Equals(caseFilter, "ckpt-skip-parse", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                return ContractSkipCkptProbe.Run();
            }

            if (string.Equals(caseFilter, "wt-opt-perf", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表格展示优化耗时探针（wt-opt-perf）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WtCases.RunOptimizePerfProbe(host);
            }

            if (string.Equals(caseFilter, "wt-wps-empty-slots", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("WPS 巩固表空槽回包（wt-wps-empty-slots）");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                WtCases.RunEmptySlotDump(host);
                return 0;
            }

            if (string.Equals(caseFilter, "wt-before-tbl-join", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表前（句后）建表是否并表（wt-before-tbl-join）");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                WtCases.RunBeforeTblJoinProbe(host);
                return 0;
            }

            if (string.Equals(caseFilter, "wt-after-tbl-join", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表后建表是否并表（wt-after-tbl-join）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                WtCases.RunAfterTblJoinProbe(host);
                return 0;
            }

            if (string.Equals(caseFilter, "wt-create-after-two", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 两句后建表短套（wt-create-after-two）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeTwo = OfficeAlive.Count("WINWORD");
                int wpsBeforeTwo = OfficeAlive.Count("wps");
                bool wordWinBeforeTwo = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeTwo = OfficeAlive.HasWindow("wps");
                var twoRun = new TestRun();
                WtCases.RunCreateAfterTwoOnly(
                    twoRun, host, wordBeforeTwo, wpsBeforeTwo, wordWinBeforeTwo, wpsWinBeforeTwo);
                Console.WriteLine("正式用例 通过 " + twoRun.CasesPassed
                    + "  失败 " + twoRun.CasesFailed
                    + "  跳过 " + twoRun.CasesSkipped);
                return twoRun.CasesFailed == 0 ? 0 : 1;
            }

            if (string.Equals(caseFilter, "font-reset-perf", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("临时表：17 个开关与 Font.Reset 计时");
                return FontResetPerf.Run();
            }

            if (string.Equals(caseFilter, "font-reset-show", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("打开对照稿：上标后再插入，后文 Reset");
                return FontResetPerf.ShowSuperscript();
            }

            if (string.Equals(caseFilter, "cf-super-bleed", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("分片上标是否粘到后文");
                return SuperBleedProbe.Run();
            }

            if (string.Equals(caseFilter, "cf-super-bleed-show", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("打开对照稿：旧路径与新路径");
                return SuperBleedProbe.Show();
            }

            if (caseFilter.StartsWith("tm-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "tm", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表格稿按标签（tm-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                WdSession.SweepBeforeRun(host);
                var tmRun = new TestRun
                {
                    TotalTarget = string.Equals(caseFilter, "tm-dump-defaults", StringComparison.OrdinalIgnoreCase)
                        ? TmCases.DumpTarget
                        : TmCases.Count(caseFilter)
                };
                var tmSw = Stopwatch.StartNew();
                try
                {
                    TmCases.Run(tmRun, host, caseFilter);
                }
                finally
                {
                    tmSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + tmRun.CasesPassed
                    + "  失败 " + tmRun.CasesFailed
                    + "  跳过 " + tmRun.CasesSkipped
                    + "  （目标 " + tmRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + tmSw.Elapsed.TotalSeconds.ToString("F1"));
                return tmRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("fr-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "fr", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 写字先 Reset 再套指明格式（fr-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeFr = OfficeAlive.Count("WINWORD");
                int wpsBeforeFr = OfficeAlive.Count("wps");
                bool wordWinBeforeFr = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeFr = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var frRun = new TestRun { TotalTarget = FrCases.Count(caseFilter) };
                var frSw = Stopwatch.StartNew();
                try
                {
                    FrCases.Run(
                        frRun, host, caseFilter,
                        wordBeforeFr, wpsBeforeFr, wordWinBeforeFr, wpsWinBeforeFr);
                }
                finally
                {
                    frSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + frRun.CasesPassed
                    + "  失败 " + frRun.CasesFailed
                    + "  跳过 " + frRun.CasesSkipped
                    + "  （目标 " + frRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + frSw.Elapsed.TotalSeconds.ToString("F1"));
                return frRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("cd-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "cd", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 写入未指定字符格式按默认（cd-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeCd = OfficeAlive.Count("WINWORD");
                int wpsBeforeCd = OfficeAlive.Count("wps");
                bool wordWinBeforeCd = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeCd = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var cdRun = new TestRun { TotalTarget = CdCases.Count(caseFilter) };
                var cdSw = Stopwatch.StartNew();
                try
                {
                    CdCases.Run(
                        cdRun, host, caseFilter,
                        wordBeforeCd, wpsBeforeCd, wordWinBeforeCd, wpsWinBeforeCd);
                }
                finally
                {
                    cdSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + cdRun.CasesPassed
                    + "  失败 " + cdRun.CasesFailed
                    + "  跳过 " + cdRun.CasesSkipped
                    + "  （目标 " + cdRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + cdSw.Elapsed.TotalSeconds.ToString("F1"));
                return cdRun.CasesFailed == 0 ? 0 : 1;
            }

            if (string.Equals(caseFilter, "rp-paras", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("Range.Paragraphs 是否只含圈定范围");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                return RpParaProbe.Run(host);
            }

            if (caseFilter.StartsWith("ce-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "ce", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("ce- 已停用：写回不再 ClearExtra，不再断言 [autonum] 日志。");
                return 0;
            }

            if (string.Equals(caseFilter, "fs-sent-find", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "fs-para-find", StringComparison.OrdinalIgnoreCase))
            {
                return FsSentFind.Run(
                    host,
                    docPath,
                    string.Equals(caseFilter, "fs-para-find", StringComparison.OrdinalIgnoreCase));
            }

            if (string.Equals(caseFilter, "wu-locate-doc", StringComparison.OrdinalIgnoreCase))
            {
                bool paragraph = string.Equals(
                    GetArg(args, "--level="),
                    "paragraph",
                    StringComparison.OrdinalIgnoreCase);
                return WuLocateDoc.Run(host, docPath, paragraph);
            }

            if (string.Equals(caseFilter, "wu-para-vacuum-op", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("真空格：段码 P_ 是否单独存在，P_ Range 能否操作");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                return WuCases.RunParaVacuumOp(host);
            }

            if (string.Equals(caseFilter, "an-scan-liststring", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("遍历宿主 ListGalleries，打印 COM ListString");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                var scan = new WdSession(host);
                WdSession.SweepBeforeRun(host);
                try
                {
                    List<string> marks = scan.ScanListGalleryMarks();
                    Console.WriteLine("UNIQUE_COUNT=" + marks.Count);
                    foreach (string m in marks)
                    {
                        string hex = "";
                        foreach (char ch in m)
                        {
                            hex += ((int)ch).ToString("X4") + " ";
                        }

                        Console.WriteLine("MARK\t" + m + "\tU+" + hex.Trim());
                    }
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                return 0;
            }

            if (caseFilter.StartsWith("an-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "an", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 读文列表编号进 display（an）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeAn = OfficeAlive.Count("WINWORD");
                int wpsBeforeAn = OfficeAlive.Count("wps");
                bool wordWinBeforeAn = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeAn = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var anRun = new TestRun { TotalTarget = AnCases.Target };
                var anSw = Stopwatch.StartNew();
                try
                {
                    AnCases.IdFilter = caseFilter;
                    AnCases.Run(
                        anRun, host, wordBeforeAn, wpsBeforeAn, wordWinBeforeAn, wpsWinBeforeAn);
                }
                finally
                {
                    anSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine("正式用例 通过 " + anRun.CasesPassed
                    + "  失败 " + anRun.CasesFailed
                    + "  跳过 " + anRun.CasesSkipped
                    + "  （目标 " + AnCases.Target + "）");
                Console.WriteLine("ELAPSED_SEC=" + anSw.Elapsed.TotalSeconds.ToString("F1"));
                return anRun.CasesFailed == 0 ? 0 : 1;
            }

            if ((caseFilter.StartsWith("xi-", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(caseFilter, "xi", StringComparison.OrdinalIgnoreCase))
                && !caseFilter.StartsWith("xid-", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 抽图副本与抽取图片（xi-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                var xiRun = new TestRun { TotalTarget = XiCases.Target };
                var xiSw = Stopwatch.StartNew();
                XiCases.Run(xiRun, host);
                xiSw.Stop();
                Console.WriteLine("正式用例 通过 " + xiRun.CasesPassed
                    + "  失败 " + xiRun.CasesFailed
                    + "  跳过 " + xiRun.CasesSkipped
                    + "  （目标 " + XiCases.Target + "）");
                Console.WriteLine("ELAPSED_SEC=" + xiSw.Elapsed.TotalSeconds.ToString("F1"));
                return xiRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wy-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wy", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 写后带回 display 与部分成功（wy）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                var wyRun = new TestRun { TotalTarget = WyCases.Target };
                WyCases.Run(wyRun, host);
                Console.WriteLine("正式用例 通过 " + wyRun.CasesPassed
                    + "  失败 " + wyRun.CasesFailed
                    + "  跳过 " + wyRun.CasesSkipped
                    + "  （目标 " + WyCases.Target + "）");
                return wyRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wu-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wu", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 编码时原文消歧短套（wu）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeWu = OfficeAlive.Count("WINWORD");
                int wpsBeforeWu = OfficeAlive.Count("wps");
                bool wordWinBeforeWu = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeWu = OfficeAlive.HasWindow("wps");
                var wuRun = new TestRun();
                WuCases.Run(
                    wuRun, host, wordBeforeWu, wpsBeforeWu, wordWinBeforeWu, wpsWinBeforeWu);
                Console.WriteLine("正式用例 通过 " + wuRun.CasesPassed
                    + "  失败 " + wuRun.CasesFailed
                    + "  跳过 " + wuRun.CasesSkipped);
                return wuRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wl-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wl", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 一批定位 Range 重叠双方不写、同码不拦（wl-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeWl = OfficeAlive.Count("WINWORD");
                int wpsBeforeWl = OfficeAlive.Count("wps");
                bool wordWinBeforeWl = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeWl = OfficeAlive.HasWindow("wps");
                var wlRun = new TestRun { TotalTarget = WlCases.Target };
                WlCases.Run(
                    wlRun, host, wordBeforeWl, wpsBeforeWl, wordWinBeforeWl, wpsWinBeforeWl);
                Console.WriteLine("正式用例 通过 " + wlRun.CasesPassed
                    + "  失败 " + wlRun.CasesFailed
                    + "  跳过 " + wlRun.CasesSkipped
                    + "  （目标 " + WlCases.Target + "）");
                return wlRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wm-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wm", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 多格几何码路径（wm-）：用 [几何码路径] 日志断言集合/单步");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeWm = OfficeAlive.Count("WINWORD");
                int wpsBeforeWm = OfficeAlive.Count("wps");
                bool wordWinBeforeWm = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeWm = OfficeAlive.HasWindow("wps");
                var wmRun = new TestRun { TotalTarget = WmCases.Target };
                WmCases.Run(
                    wmRun, host, wordBeforeWm, wpsBeforeWm, wordWinBeforeWm, wpsWinBeforeWm);
                Console.WriteLine("正式用例 通过 " + wmRun.CasesPassed
                    + "  失败 " + wmRun.CasesFailed
                    + "  跳过 " + wmRun.CasesSkipped
                    + "  （目标 " + WmCases.Target + "）");
                return wmRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wt-plan-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-plan", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 多格几何码规划短套（wt-plan）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforePlan = OfficeAlive.Count("WINWORD");
                int wpsBeforePlan = OfficeAlive.Count("wps");
                bool wordWinBeforePlan = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforePlan = OfficeAlive.HasWindow("wps");
                var planRun = new TestRun();
                WtCases.RunGeoPlan(
                    planRun, host, wordBeforePlan, wpsBeforePlan, wordWinBeforePlan, wpsWinBeforePlan);
                Console.WriteLine("正式用例 通过 " + planRun.CasesPassed
                    + "  失败 " + planRun.CasesFailed
                    + "  跳过 " + planRun.CasesSkipped);
                return planRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wt-st-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-st", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表格盖戳与定位短套（wt-st）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeSt = OfficeAlive.Count("WINWORD");
                int wpsBeforeSt = OfficeAlive.Count("wps");
                bool wordWinBeforeSt = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeSt = OfficeAlive.HasWindow("wps");
                var stRun = new TestRun();
                WtStCases.Run(
                    stRun, host, wordBeforeSt, wpsBeforeSt, wordWinBeforeSt, wpsWinBeforeSt);
                Console.WriteLine("正式用例 通过 " + stRun.CasesPassed
                    + "  失败 " + stRun.CasesFailed
                    + "  跳过 " + stRun.CasesSkipped
                    + "  （目标 " + WtStCases.Target + "）");
                return stRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wt-id-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-id", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表格编号短套（wt-id）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeId = OfficeAlive.Count("WINWORD");
                int wpsBeforeId = OfficeAlive.Count("wps");
                bool wordWinBeforeId = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeId = OfficeAlive.HasWindow("wps");
                var idRun = new TestRun();
                WtIdCases.Run(
                    idRun, host, wordBeforeId, wpsBeforeId, wordWinBeforeId, wpsWinBeforeId);
                Console.WriteLine("正式用例 通过 " + idRun.CasesPassed
                    + "  失败 " + idRun.CasesFailed
                    + "  跳过 " + idRun.CasesSkipped);
                return idRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wt-ec-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-ec", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 空格码填空短套（wt-ec），含几何码不得带 in_table");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeEc = OfficeAlive.Count("WINWORD");
                int wpsBeforeEc = OfficeAlive.Count("wps");
                bool wordWinBeforeEc = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeEc = OfficeAlive.HasWindow("wps");
                var ecRun = new TestRun();
                WtCases.RunEmptyCell(
                    ecRun, host, wordBeforeEc, wpsBeforeEc, wordWinBeforeEc, wpsWinBeforeEc);
                WtCases.RunGeoInTableSidecar(
                    ecRun, host, wordBeforeEc, wpsBeforeEc, wordWinBeforeEc, wpsWinBeforeEc);
                Console.WriteLine("正式用例 通过 " + ecRun.CasesPassed
                    + "  失败 " + ecRun.CasesFailed
                    + "  跳过 " + ecRun.CasesSkipped);
                return ecRun.CasesFailed == 0 ? 0 : 1;
            }

            if (string.Equals(caseFilter, "wt-nested-after", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-nested-create-id", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-nested-after-ins", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-nested-after-in-cell", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-nested-del-inner", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "wt-nested-del-keep-outer", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 嵌套表表后插入短套（wt-nested-after）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeN = OfficeAlive.Count("WINWORD");
                int wpsBeforeN = OfficeAlive.Count("wps");
                bool wordWinBeforeN = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeN = OfficeAlive.HasWindow("wps");
                var nestedRun = new TestRun();
                WtCases.RunNestedAfterOnly(
                    nestedRun, host, wordBeforeN, wpsBeforeN, wordWinBeforeN, wpsWinBeforeN);
                Console.WriteLine("正式用例 通过 " + nestedRun.CasesPassed
                    + "  失败 " + nestedRun.CasesFailed
                    + "  跳过 " + nestedRun.CasesSkipped);
                return nestedRun.CasesFailed == 0 ? 0 : 1;
            }

            if (string.Equals(caseFilter, "wt-create-after", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 句后建表短套（wt-create-after）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                int wordBeforeAfter = OfficeAlive.Count("WINWORD");
                int wpsBeforeAfter = OfficeAlive.Count("wps");
                bool wordWinBeforeAfter = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeAfter = OfficeAlive.HasWindow("wps");
                var afterRun = new TestRun();
                WtCases.RunCreateAfterOnly(
                    afterRun, host, wordBeforeAfter, wpsBeforeAfter, wordWinBeforeAfter, wpsWinBeforeAfter);
                Console.WriteLine("正式用例 通过 " + afterRun.CasesPassed
                    + "  失败 " + afterRun.CasesFailed
                    + "  跳过 " + afterRun.CasesSkipped);
                return afterRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("pc-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "pc", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 格末段削 \\a 后改写（pc-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("本套测表内最后一段 replace / insert / delete，需加载已削格末的客户端。");
                Console.WriteLine();
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforePc = OfficeAlive.Count("WINWORD");
                int wpsBeforePc = OfficeAlive.Count("wps");
                bool wordWinBeforePc = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforePc = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var pcRun = new TestRun { TotalTarget = PcCases.Target };
                var pcSw = Stopwatch.StartNew();
                try
                {
                    PcCases.Run(
                        pcRun,
                        host,
                        caseFilter,
                        wordBeforePc,
                        wpsBeforePc,
                        wordWinBeforePc,
                        wpsWinBeforePc);
                }
                finally
                {
                    pcSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + pcRun.CasesPassed
                    + "  失败 " + pcRun.CasesFailed
                    + "  跳过 " + pcRun.CasesSkipped
                    + "  （目标 " + pcRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + pcSw.Elapsed.TotalSeconds.ToString("F1"));
                return pcRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("pw-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "pw", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 一批同 P_ 按 Range 写（pw-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("同码不相交照写；Range 相交双方不写。需已放开同码拦截的客户端。");
                Console.WriteLine();
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforePw = OfficeAlive.Count("WINWORD");
                int wpsBeforePw = OfficeAlive.Count("wps");
                bool wordWinBeforePw = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforePw = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var pwRun = new TestRun { TotalTarget = PwCases.Target };
                var pwSw = Stopwatch.StartNew();
                try
                {
                    PwCases.Run(
                        pwRun,
                        host,
                        caseFilter,
                        wordBeforePw,
                        wpsBeforePw,
                        wordWinBeforePw,
                        wpsWinBeforePw);
                }
                finally
                {
                    pwSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + pwRun.CasesPassed
                    + "  失败 " + pwRun.CasesFailed
                    + "  跳过 " + pwRun.CasesSkipped
                    + "  （目标 " + pwRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + pwSw.Elapsed.TotalSeconds.ToString("F1"));
                return pwRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("ts-", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 句子内按字符串定位（ts-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine();
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforeText = OfficeAlive.Count("WINWORD");
                int wpsBeforeText = OfficeAlive.Count("wps");
                bool wordWinBeforeText = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeText = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                TsCases.IdFilter = caseFilter.StartsWith("ts-x", StringComparison.OrdinalIgnoreCase)
                    ? caseFilter
                    : null;
                var textRun = new TestRun
                {
                    TotalTarget = TsCases.IdFilter == null ? TsCases.Target : 30
                };
                var textSw = Stopwatch.StartNew();
                try
                {
                    TsCases.Run(
                        textRun,
                        host,
                        wordBeforeText,
                        wpsBeforeText,
                        wordWinBeforeText,
                        wpsWinBeforeText);
                }
                finally
                {
                    textSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + textRun.CasesPassed
                    + "  失败 " + textRun.CasesFailed
                    + "  跳过 " + textRun.CasesSkipped
                    + "  （目标 " + TsCases.Target + "）");
                Console.WriteLine("ELAPSED_SEC=" + textSw.Elapsed.TotalSeconds.ToString("F1"));
                return textRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wb-", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 一次调用改多个格式（wb-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine();
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforeBatch = OfficeAlive.Count("WINWORD");
                int wpsBeforeBatch = OfficeAlive.Count("wps");
                bool wordWinBeforeBatch = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeBatch = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var batchRun = new TestRun { TotalTarget = WbCases.Target };
                var batchSw = Stopwatch.StartNew();
                try
                {
                    WbCases.Run(
                        batchRun,
                        host,
                        wordBeforeBatch,
                        wpsBeforeBatch,
                        wordWinBeforeBatch,
                        wpsWinBeforeBatch);
                }
                finally
                {
                    batchSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + batchRun.CasesPassed
                    + "  失败 " + batchRun.CasesFailed
                    + "  跳过 " + batchRun.CasesSkipped
                    + "  （目标 " + WbCases.Target + "）");
                Console.WriteLine("ELAPSED_SEC=" + batchSw.Elapsed.TotalSeconds.ToString("F1"));
                return batchRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("wr-", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 一次调用读多个格式（wr-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine();
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforeRead = OfficeAlive.Count("WINWORD");
                int wpsBeforeRead = OfficeAlive.Count("wps");
                bool wordWinBeforeRead = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeRead = OfficeAlive.HasWindow("wps");
                WdSession.SweepBeforeRun(host);
                var readRun = new TestRun { TotalTarget = WrCases.Target };
                var readSw = Stopwatch.StartNew();
                try
                {
                    WrCases.Run(
                        readRun,
                        host,
                        wordBeforeRead,
                        wpsBeforeRead,
                        wordWinBeforeRead,
                        wpsWinBeforeRead);
                }
                finally
                {
                    readSw.Stop();
                    WdSession.SweepAfterRun(host);
                }

                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + readRun.CasesPassed
                    + "  失败 " + readRun.CasesFailed
                    + "  跳过 " + readRun.CasesSkipped
                    + "  （目标 " + WrCases.Target + "）");
                Console.WriteLine("ELAPSED_SEC=" + readSw.Elapsed.TotalSeconds.ToString("F1"));
                return readRun.CasesFailed == 0 ? 0 : 1;
            }

            if (string.Equals(caseFilter, "wf-tbl-after", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 从文件插换短套（wf-tbl-after）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                if (!DesktopToolPipe.TryWaitUntilAvailable(8000))
                {
                    Console.WriteLine("连不上易写 Desktop。");
                    return 1;
                }

                var tableRun = new TestRun();
                WfCases.RunTableOnly(tableRun, host);
                return tableRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("ul-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "ul", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 统一定位（ul-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。不进 wa-、ds-、tu-。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var locateRun = new TestRun { TotalTarget = UlCases.Target };
                var locateWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    UlCases.Run(locateRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                locateWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + locateRun.CasesPassed
                    + "  失败 " + locateRun.CasesFailed
                    + "  跳过 " + locateRun.CasesSkipped
                    + "  （目标 " + locateRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + locateWatch.Elapsed.TotalSeconds.ToString("F1"));
                return locateRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("tu-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "tu", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 目录工具（tu-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。不进 tc- 90，也不进 ds- 91。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var tuRun = new TestRun { TotalTarget = TuCases.Target };
                var tuWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    TuCases.Run(tuRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                tuWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + tuRun.CasesPassed
                    + "  失败 " + tuRun.CasesFailed
                    + "  跳过 " + tuRun.CasesSkipped
                    + "  （目标 " + tuRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + tuWatch.Elapsed.TotalSeconds.ToString("F1"));
                return tuRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("tc-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "tc", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 目录（tc-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var tocRun = new TestRun { TotalTarget = TcCases.Target };
                var tocWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    TcCases.Run(tocRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                tocWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + tocRun.CasesPassed
                    + "  失败 " + tocRun.CasesFailed
                    + "  跳过 " + tocRun.CasesSkipped
                    + "  （目标 " + tocRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + tocWatch.Elapsed.TotalSeconds.ToString("F1"));
                return tocRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("au-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "au", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 自动编号只作读文标记（au-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var autonumRun = new TestRun { TotalTarget = AuCases.Target };
                var autonumWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    AuCases.Run(autonumRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                autonumWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + autonumRun.CasesPassed
                    + "  失败 " + autonumRun.CasesFailed
                    + "  跳过 " + autonumRun.CasesSkipped
                    + "  （目标 " + autonumRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + autonumWatch.Elapsed.TotalSeconds.ToString("F1"));
                return autonumRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("tbx-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "tbx", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 表书签钉号改走 OOXML（tbx-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿和副本。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                int wordBeforeTbx = OfficeAlive.Count("WINWORD");
                int wpsBeforeTbx = OfficeAlive.Count("wps");
                bool wordWinBeforeTbx = OfficeAlive.HasWindow("WINWORD");
                bool wpsWinBeforeTbx = OfficeAlive.HasWindow("wps");
                var tbxRun = new TestRun { TotalTarget = TbxCases.Target };
                var tbxWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    TbxCases.Run(
                        tbxRun, host, caseFilter,
                        wordBeforeTbx, wpsBeforeTbx, wordWinBeforeTbx, wpsWinBeforeTbx);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                tbxWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + tbxRun.CasesPassed
                    + "  失败 " + tbxRun.CasesFailed
                    + "  跳过 " + tbxRun.CasesSkipped
                    + "  （目标 " + tbxRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + tbxWatch.Elapsed.TotalSeconds.ToString("F1"));
                return tbxRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("tys-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "tys", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 目录更新改走样式（tys-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var styleRun = new TestRun { TotalTarget = TysCases.Target };
                var styleWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    TysCases.Run(styleRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                styleWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + styleRun.CasesPassed
                    + "  失败 " + styleRun.CasesFailed
                    + "  跳过 " + styleRun.CasesSkipped
                    + "  （目标 " + styleRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + styleWatch.Elapsed.TotalSeconds.ToString("F1"));
                return styleRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("fd-", StringComparison.OrdinalIgnoreCase)
                || string.Equals(caseFilter, "fd", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 格式属性恢复默认（fd-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var defaultRun = new TestRun { TotalTarget = FdCases.Target };
                var defaultWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    FdCases.Run(defaultRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                defaultWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + defaultRun.CasesPassed
                    + "  失败 " + defaultRun.CasesFailed
                    + "  跳过 " + defaultRun.CasesSkipped
                    + "  （目标 " + defaultRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + defaultWatch.Elapsed.TotalSeconds.ToString("F1"));
                return defaultRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("fq-", StringComparison.OrdinalIgnoreCase)
                || caseFilter.StartsWith("fl-", StringComparison.OrdinalIgnoreCase))
            {
                bool search = caseFilter.StartsWith("fq-", StringComparison.OrdinalIgnoreCase);
                Console.WriteLine(search ? "文字 格式搜索（fq-）" : "文字 字符格式来源三层（fl-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var layerRun = new TestRun { TotalTarget = search ? FqCases.Target : FlCases.Target };
                var layerWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    if (search)
                    {
                        FqCases.Run(layerRun, host, caseFilter);
                    }
                    else
                    {
                        FlCases.Run(layerRun, host, caseFilter);
                    }
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                layerWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + layerRun.CasesPassed
                    + "  失败 " + layerRun.CasesFailed
                    + "  跳过 " + layerRun.CasesSkipped
                    + "  （目标 " + layerRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + layerWatch.Elapsed.TotalSeconds.ToString("F1"));
                return layerRun.CasesFailed == 0 ? 0 : 1;
            }

            if (caseFilter.StartsWith("ds-", StringComparison.OrdinalIgnoreCase))
            {
                Console.WriteLine("文字 样式工具（ds-）");
                Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
                Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
                Console.WriteLine("不 Quit 用户 Word / WPS。只关本夹临时稿。");
                if (!DesktopLauncher.EnsureAvailable())
                {
                    Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                    return 1;
                }

                var styleRun = new TestRun { TotalTarget = DsCases.Target };
                var styleWatch = Stopwatch.StartNew();
                WdSession.SweepBeforeRun(host);
                try
                {
                    DsCases.Run(styleRun, host, caseFilter);
                }
                finally
                {
                    WdSession.SweepAfterRun(host);
                }

                styleWatch.Stop();
                Console.WriteLine();
                Console.WriteLine("正式用例 通过 " + styleRun.CasesPassed
                    + "  失败 " + styleRun.CasesFailed
                    + "  跳过 " + styleRun.CasesSkipped
                    + "  （目标 " + styleRun.TotalTarget + "）");
                Console.WriteLine("ELAPSED_SEC=" + styleWatch.Elapsed.TotalSeconds.ToString("F1"));
                return styleRun.CasesFailed == 0 ? 0 : 1;
            }

            bool runActions = !runFindStale && !runLayout
                && caseFilter.StartsWith("wa-", StringComparison.OrdinalIgnoreCase);
            bool runFromFile = !runFindStale && !runLayout && !runActions
                && caseFilter.StartsWith("wf-", StringComparison.OrdinalIgnoreCase);
            bool runWriteFmt = !runFindStale && !runLayout && !runActions && !runFromFile
                && caseFilter.StartsWith("wl-", StringComparison.OrdinalIgnoreCase);
            bool runCharFmt = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt
                && caseFilter.StartsWith("cf-", StringComparison.OrdinalIgnoreCase);
            bool runSection = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt
                && !runCharFmt
                && caseFilter.StartsWith("sc-", StringComparison.OrdinalIgnoreCase);
            bool runParaFmt = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt
                && !runCharFmt && !runSection
                && caseFilter.StartsWith("pf-", StringComparison.OrdinalIgnoreCase);
            bool runFormat = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt
                && !runCharFmt && !runParaFmt
                && caseFilter.StartsWith("wg-", StringComparison.OrdinalIgnoreCase);
            bool runTable = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && caseFilter.StartsWith("wt-", StringComparison.OrdinalIgnoreCase);
            bool runPptChart = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && caseFilter.StartsWith("wh-ppt", StringComparison.OrdinalIgnoreCase);
            bool runChart = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && !runPptChart
                && caseFilter.StartsWith("wh-", StringComparison.OrdinalIgnoreCase);
            bool runImage = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && !runChart
                && (caseFilter.StartsWith("wi-", StringComparison.OrdinalIgnoreCase)
                    || caseFilter.StartsWith("wp-", StringComparison.OrdinalIgnoreCase));
            bool runCkpt = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && !runChart && !runImage
                && (caseFilter.StartsWith("wk-", StringComparison.OrdinalIgnoreCase)
                    || caseFilter.StartsWith("wv-", StringComparison.OrdinalIgnoreCase));
            bool runNotes = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && !runChart && !runImage && !runCkpt
                && caseFilter.StartsWith("wn-", StringComparison.OrdinalIgnoreCase);
            bool runContent = !runFindStale && !runLayout && !runActions && !runFromFile && !runWriteFmt && !runFormat
                && !runTable
                && !runChart && !runImage && !runCkpt && !runNotes
                && caseFilter.StartsWith("wc-", StringComparison.OrdinalIgnoreCase);

            if (runFindStale)
            {
                Console.WriteLine("Find stale 探针（fs-）：游标推进，看是不是只在进表后返回游标前");
            }
            else if (runLayout)
            {
                Console.WriteLine("分页/分节 读入+写入（lb-）");
            }
            else if (runActions)
            {
                Console.WriteLine("文字 改字（wa-）");
            }
            else if (runFromFile)
            {
                Console.WriteLine("文字 从文件插换（wf-）");
            }
            else if (runWriteFmt)
            {
                Console.WriteLine("文字 写入套格式切块（wl-）：用 [写入套格式] 日志断言前/中/后缀");
            }
            else if (runCharFmt)
            {
                Console.WriteLine("文字 字符格式读写（cf-）");
            }
            else if (runSection)
            {
                Console.WriteLine("文字 节处理（sc-）");
            }
            else if (runParaFmt)
            {
                Console.WriteLine("文字 段落格式读写（pf-）");
            }
            else if (runFormat)
            {
                Console.WriteLine("文字 套格式（wg-）");
            }
            else if (runTable)
            {
                Console.WriteLine("文字 表格（wt-）");
            }
            else if (runChart)
            {
                Console.WriteLine("文字 图表（wh-）");
            }
            else if (runImage)
            {
                Console.WriteLine("文字 插图与页图（wi-/wp-）");
            }
            else if (runCkpt)
            {
                Console.WriteLine(WkCases.IsCaretOnly(caseFilter)
                    ? "文字 检查点光标/视口（wk-rst-caret）"
                    : "文字 检查点与溯源（wk-/wv-）");
            }
            else if (runNotes)
            {
                Console.WriteLine("文字 批注（wn-）");
            }
            else
            {
                Console.WriteLine(runContent ? "文字 读编码（wc-）" : "文字 打开 + 页数（wd-）");
            }

            Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
            Console.WriteLine(host == "wps" ? "宿主 WPS 文字" : "宿主 Word");
            Console.WriteLine();

            if (!runFindStale && !DesktopLauncher.EnsureAvailable())
            {
                Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                return 1;
            }

            int wordBefore = OfficeAlive.Count("WINWORD");
            int wpsBefore = OfficeAlive.Count("wps");
            bool wordWinBefore = OfficeAlive.HasWindow("WINWORD");
            bool wpsWinBefore = OfficeAlive.HasWindow("wps");
            WdSession.SweepBeforeRun(host);
            var run = new TestRun
            {
                TotalTarget = SuiteTarget(
                    caseFilter,
                    runFindStale,
                    runLayout,
                    runActions,
                    runFromFile,
                    runWriteFmt,
                    runFormat,
                    runTable,
                    runPptChart,
                    runChart,
                    runImage,
                    runCkpt,
                    runNotes,
                    runContent)
            };
            var sw = Stopwatch.StartNew();
            try
            {
                if (runFindStale)
                {
                    FindStaleCases.Run(run, host, caseFilter, docPath);
                }
                else if (runLayout)
                {
                    LbCases.Run(run, host);
                }
                else if (runActions)
                {
                    WaCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runFromFile)
                {
                    WfCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runWriteFmt)
                {
                    WlCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runCharFmt)
                {
                    CfCases.Run(run, host);
                }
                else if (runSection)
                {
                    ScCases.Run(run, host, caseFilter);
                }
                else if (runParaFmt)
                {
                    PfCases.Run(run, host);
                }
                else if (runFormat)
                {
                    WgCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runTable)
                {
                    WtCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runPptChart)
                {
                    if (string.Equals(caseFilter, "wh-ppt-style-sweep", StringComparison.OrdinalIgnoreCase))
                    {
                        WhPptSuite.StyleSweep(run, host);
                    }
                    else
                    {
                        WhPptSuite.Run(run, host, caseFilter, GetArg(args, "--wh-from="), GetArg(args, "--wh-ids="), GetArg(args, "--wh-from-id="));
                    }
                }
                else if (runChart)
                {
                    WhCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore, GetArg(args, "--wh-part="));
                }
                else if (runImage)
                {
                    WiCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runCkpt)
                {
                    WkCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore, caseFilter);
                }
                else if (runNotes)
                {
                    WnCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else if (runContent)
                {
                    WcCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
                else
                {
                    WdCases.Run(run, host, wordBefore, wpsBefore, wordWinBefore, wpsWinBefore);
                }
            }
            finally
            {
                sw.Stop();
                WdSession.SweepAfterRun(host);
            }
            int target = SuiteTarget(
                caseFilter,
                runFindStale,
                runLayout,
                runActions,
                runFromFile,
                runWriteFmt,
                runFormat,
                runTable,
                runPptChart,
                runChart,
                runImage,
                runCkpt,
                runNotes,
                runContent);
            Console.WriteLine();
            Console.WriteLine("正式用例 通过 " + run.CasesPassed
                + "  失败 " + run.CasesFailed
                + "  跳过 " + run.CasesSkipped
                + "  （目标 " + target + "）");
            Console.WriteLine("ELAPSED_SEC=" + sw.Elapsed.TotalSeconds.ToString("F1"));
            return run.CasesFailed == 0 ? 0 : 1;
        }

        private static int RunXiDesktop(string[] args)
        {
            string host = OfficeCkptSession.NormalizeExcelHost(GetArg(args, "--host="));
            Console.WriteLine("表格 贴图 Desktop（xid-）");
            Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
            Console.WriteLine(host == "et" ? "宿主 WPS 表格" : "宿主 Excel");
            Console.WriteLine();
            if (!DesktopLauncher.EnsureAvailable())
            {
                Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                return 1;
            }

            var s = new OfficeCkptSession(host);
            s.SweepLeftovers();
            var run = new TestRun { TotalTarget = XiDesktopCases.Target };
            var sw = Stopwatch.StartNew();
            XiDesktopCases.Run(run, host);
            sw.Stop();
            Console.WriteLine();
            Console.WriteLine("正式用例 通过 " + run.CasesPassed
                + "  失败 " + run.CasesFailed
                + "  跳过 " + run.CasesSkipped
                + "  （目标 " + run.TotalTarget + "）");
            Console.WriteLine("ELAPSED_SEC=" + sw.Elapsed.TotalSeconds.ToString("F1"));
            return run.CasesFailed == 0 ? 0 : 1;
        }

        private static int RunOfficeCkpt(string[] args, string caseFilter)
        {
            bool runXlk = caseFilter.StartsWith("xlk-", StringComparison.OrdinalIgnoreCase);
            string rawHost = GetArg(args, "--host=");
            string host = runXlk
                ? OfficeCkptSession.NormalizeExcelHost(rawHost)
                : OfficeCkptSession.NormalizePptHost(rawHost);
            Console.WriteLine(runXlk ? "表格 检查点（xlk-）" : "演示 检查点（pk-）");
            Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
            if (runXlk)
            {
                Console.WriteLine(host == "et" ? "宿主 WPS 表格" : "宿主 Excel");
            }
            else
            {
                Console.WriteLine(host == "wpp" ? "宿主 WPS 演示" : "宿主 PowerPoint");
            }

            Console.WriteLine();
            if (!DesktopLauncher.EnsureAvailable())
            {
                Console.WriteLine("连不上易写 Desktop（已尝试自动拉起）。请手动打开易写应用，再跑本套。");
                return 1;
            }

            var s = new OfficeCkptSession(host);
            s.SweepLeftovers();
            bool winBefore = OfficeAlive.HasWindow(s.ProcName);
            var run = new TestRun { TotalTarget = runXlk ? XlkCases.Target : PkCases.Target };
            var sw = Stopwatch.StartNew();
            if (runXlk)
            {
                XlkCases.Run(run, host, winBefore);
            }
            else
            {
                PkCases.Run(run, host, winBefore);
            }

            sw.Stop();
            Console.WriteLine();
            Console.WriteLine("正式用例 通过 " + run.CasesPassed
                + "  失败 " + run.CasesFailed
                + "  跳过 " + run.CasesSkipped
                + "  （目标 " + run.TotalTarget + "）");
            Console.WriteLine("ELAPSED_SEC=" + sw.Elapsed.TotalSeconds.ToString("F1"));
            return run.CasesFailed == 0 ? 0 : 1;
        }

        private static int SuiteTarget(
            string caseFilter,
            bool runFindStale,
            bool runLayout,
            bool runActions,
            bool runFromFile,
            bool runWriteFmt,
            bool runFormat,
            bool runTable,
            bool runPptChart,
            bool runChart,
            bool runImage,
            bool runCkpt,
            bool runNotes,
            bool runContent)
        {
            if (caseFilter != null && caseFilter.StartsWith("cf-", StringComparison.OrdinalIgnoreCase))
            {
                return CfCases.Target;
            }

            if (caseFilter != null && caseFilter.StartsWith("sc-", StringComparison.OrdinalIgnoreCase))
            {
                return ScCases.Count(caseFilter);
            }

            if (caseFilter != null && caseFilter.StartsWith("pf-", StringComparison.OrdinalIgnoreCase))
            {
                return PfCases.Target;
            }

            if (runFindStale)
            {
                return FindStaleCases.Target;
            }

            if (runLayout)
            {
                return LbCases.Target;
            }

            if (runActions)
            {
                return WaCases.Target;
            }

            if (runFromFile)
            {
                return WfCases.Target;
            }

            if (runWriteFmt)
            {
                return WlCases.Target;
            }

            if (runFormat)
            {
                return WgCases.Target;
            }

            if (runTable)
            {
                return WtCases.Target;
            }

            if (runPptChart)
            {
                return WhPptSuite.Target;
            }

            if (runChart)
            {
                return WhCases.Target;
            }

            if (runImage)
            {
                return WiCases.Target;
            }

            if (runCkpt)
            {
                return WkCases.IsCaretOnly(caseFilter) ? WkCases.CaretTarget : WkCases.Target;
            }

            if (runNotes)
            {
                return WnCases.Target;
            }

            if (runContent)
            {
                return WcCases.Target;
            }

            return 30;
        }

        private static int RunXie(string[] args, string caseFilter)
        {
            string host = OfficeCkptSession.NormalizeExcelHost(GetArg(args, "--host="));
            Console.WriteLine("表格 图片导出（xie-）");
            Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
            Console.WriteLine(host == "et" ? "宿主 WPS 表格" : "宿主 Excel");
            if (!DesktopLauncher.EnsureAvailable())
            {
                Console.WriteLine("连不上易写 Desktop。");
                return 1;
            }

            var xieRun = new TestRun { TotalTarget = XieCases.Target };
            var xieSw = Stopwatch.StartNew();
            XieCases.IdFilter = caseFilter;
            XieCases.Run(xieRun, host);
            xieSw.Stop();
            Console.WriteLine("正式用例 通过 " + xieRun.CasesPassed
                + "  失败 " + xieRun.CasesFailed
                + "  跳过 " + xieRun.CasesSkipped
                + "  （目标 " + xieRun.TotalTarget + "）");
            Console.WriteLine("ELAPSED_SEC=" + xieSw.Elapsed.TotalSeconds.ToString("F1"));
            return xieRun.CasesFailed == 0 ? 0 : 1;
        }

        private static int RunPx(string[] args, string caseFilter)
        {
            string hostArg = GetArg(args, "--host=");
            string app = string.Equals(hostArg, "wpp", StringComparison.OrdinalIgnoreCase)
                || string.Equals(hostArg, "wps", StringComparison.OrdinalIgnoreCase)
                ? "wpp"
                : "ppt";
            Console.WriteLine("演示 读页图片落盘（px-）");
            Console.WriteLine("经 Desktop 管道 " + DesktopToolPipe.PipeName + " 调本机已开的易写");
            Console.WriteLine(app == "wpp" ? "宿主 WPP" : "宿主 PPT");
            if (!DesktopLauncher.EnsureAvailable())
            {
                Console.WriteLine("连不上易写 Desktop。");
                return 1;
            }

            var pxRun = new TestRun { TotalTarget = PxCases.Target };
            var pxSw = Stopwatch.StartNew();
            PxCases.IdFilter = caseFilter;
            PxCases.Run(pxRun, app);
            pxSw.Stop();
            Console.WriteLine("正式用例 通过 " + pxRun.CasesPassed
                + "  失败 " + pxRun.CasesFailed
                + "  跳过 " + pxRun.CasesSkipped
                + "  （目标 " + pxRun.TotalTarget + "）");
            Console.WriteLine("ELAPSED_SEC=" + pxSw.Elapsed.TotalSeconds.ToString("F1"));
            return pxRun.CasesFailed == 0 ? 0 : 1;
        }

        private static string GetHost(string[] args)
        {
            string v = GetArg(args, "--host=");
            if (string.Equals(v, "wps", StringComparison.OrdinalIgnoreCase))
            {
                return "wps";
            }

            return "word";
        }

        private static string GetArg(string[] args, string prefix)
        {
            if (args == null || string.IsNullOrEmpty(prefix))
            {
                return "";
            }

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i] ?? "";
                if (a.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                {
                    return a.Substring(prefix.Length).Trim();
                }
            }

            return "";
        }
    }
}
