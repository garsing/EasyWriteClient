using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using WordAddIn1;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 分节符回滚。复制真实稿到临时目录，走 DocumentRestoreHelper。
    /// 不改原文件，不 Quit 用户已经开着的 Word。
    /// </summary>
    internal static class RsCases
    {
        internal const string DefaultDoc =
            @"D:\documents\易写\易写产品试用\2. 体验素材\1-公司类信贷业务调查模板（长安跨越2） (1).docx";

        private const string BodyMarker = "该客户系我行新客户";

        public static int Run(string caseFilter, string docPath, string host)
        {
            string sourcePath = string.IsNullOrWhiteSpace(docPath) ? DefaultDoc : docPath;
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine("FAIL 找不到稿 " + sourcePath);
                return 1;
            }

            var ids = new[] { "rs-real-once", "rs-real-twice", "rs-real-two" };
            var run = new TestRun();
            foreach (string id in ids)
            {
                if (Want(caseFilter, id))
                {
                    run.TotalTarget++;
                }
            }

            if (run.TotalTarget == 0)
            {
                Console.WriteLine("没有匹配的 rs- 用例");
                return 1;
            }

            bool wps = string.Equals(host, "wps", StringComparison.OrdinalIgnoreCase);
            string proc = wps ? "wps" : "WINWORD";
            Console.WriteLine("分节符回滚 " + (wps ? "WPS " : "Word ") + sourcePath);
            int hostBefore = OfficeAlive.Count(proc);
            bool created = false;
            Word.Application app = Acquire(wps, out created);
            if (app == null)
            {
                Console.WriteLine(wps ? "FAIL 没有 WPS" : "FAIL 没有 Word");
                return 1;
            }

            bool prevUpdating = true;
            Word.WdAlertLevel prevAlerts = Word.WdAlertLevel.wdAlertsAll;
            try
            {
                prevUpdating = app.ScreenUpdating;
                prevAlerts = app.DisplayAlerts;
                app.ScreenUpdating = false;
                app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
            }
            catch (Exception ex)
            {
                Console.WriteLine("改 Word 显示状态失败，继续: " + ex.Message);
            }

            var watch = Stopwatch.StartNew();
            try
            {
                if (Want(caseFilter, "rs-real-once"))
                {
                    RunRestore(run, app, sourcePath, "rs-real-once", times: 1, splitBody: false);
                }

                if (Want(caseFilter, "rs-real-twice"))
                {
                    RunRestore(run, app, sourcePath, "rs-real-twice", times: 2, splitBody: false);
                }

                if (Want(caseFilter, "rs-real-two"))
                {
                    RunRestore(run, app, sourcePath, "rs-real-two", times: 2, splitBody: true);
                }
            }
            finally
            {
                try
                {
                    app.ScreenUpdating = prevUpdating;
                    app.DisplayAlerts = prevAlerts;
                }
                catch
                {
                }

                if (created && OfficeAlive.Count(proc) > hostBefore)
                {
                    try
                    {
                        app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    catch
                    {
                    }
                }
            }

            watch.Stop();
            Console.WriteLine(
                "分节符回滚 通过=" + run.CasesPassed
                + " 失败=" + run.CasesFailed
                + " 跳过=" + run.CasesSkipped
                + " 耗时=" + watch.Elapsed.TotalSeconds.ToString("0.0") + "秒");
            return run.CasesFailed == 0 && run.CasesPassed == run.TotalTarget ? 0 : 1;
        }

        private static bool Want(string filter, string id)
        {
            if (string.IsNullOrEmpty(filter)
                || string.Equals(filter, "rs", StringComparison.OrdinalIgnoreCase)
                || string.Equals(filter, "rs-", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return id.StartsWith(filter, StringComparison.OrdinalIgnoreCase);
        }

        private static void RunRestore(
            TestRun run,
            Word.Application app,
            string originalPath,
            string id,
            int times,
            bool splitBody)
        {
            string dir = Path.Combine(Path.GetTempPath(), "rs-" + id + "-" + DateTime.Now.ToString("HHmmssfff"));
            Directory.CreateDirectory(dir);
            string checkpoint = Path.Combine(dir, "checkpoint.docx");
            string targetPath = Path.Combine(dir, "target.docx");
            File.Copy(originalPath, checkpoint, true);

            try
            {
                if (splitBody && !SplitBeforeBody(app, checkpoint))
                {
                    run.CaseFail(id, "没能在「" + BodyMarker + "」前插入分节符");
                    return;
                }

                File.Copy(checkpoint, targetPath, true);
                int expectedSections = CountSections(app, checkpoint);
                Shot after = null;
                string error = null;
                for (int n = 1; n <= times; n++)
                {
                    Shot shot = RestoreOnce(app, checkpoint, targetPath, out string onceError);
                    if (!string.IsNullOrEmpty(onceError))
                    {
                        error = onceError;
                        after = shot ?? after;
                        break;
                    }

                    after = shot;
                }

                if (after == null)
                {
                    run.CaseFail(id, "没有打开目标稿");
                    return;
                }

                if (!string.IsNullOrEmpty(error))
                {
                    run.CaseFail(id, error + " 节=" + after.Sections + " 正文标记=" + (after.HasBody ? "在" : "不在"));
                    return;
                }

                if (after.Sections != expectedSections)
                {
                    run.CaseFail(id, "灌回后节数=" + after.Sections + "，灌回前=" + expectedSections);
                    return;
                }

                if (!after.HasBody)
                {
                    run.CaseFail(id, "灌回后找不到「" + BodyMarker + "」 节=" + after.Sections);
                    return;
                }

                if (splitBody && !after.BodyInSection2)
                {
                    run.CaseFail(id, "正文标记不在第二节");
                    return;
                }

                run.CaseOk(id + " 节=" + after.Sections);
            }
            catch (Exception ex)
            {
                run.CaseFail(id, Innermost(ex));
            }
        }

        private static bool SplitBeforeBody(Word.Application app, string path)
        {
            Word.Document doc = null;
            bool saved = false;
            try
            {
                doc = app.Documents.Open(path, ReadOnly: false, Visible: false);
                Word.Range found = doc.Content.Duplicate;
                bool hit = found.Find.Execute(
                    FindText: BodyMarker,
                    MatchCase: true,
                    Forward: true,
                    Wrap: Word.WdFindWrap.wdFindStop);
                if (!hit)
                {
                    return false;
                }

                found.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                found.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
                doc.Save();
                saved = doc.Sections.Count >= 2;
                return saved;
            }
            finally
            {
                Close(doc, saved);
            }
        }

        private static Shot RestoreOnce(Word.Application app, string checkpoint, string targetPath, out string error)
        {
            error = null;
            Word.Document target = null;
            try
            {
                target = app.Documents.Open(targetPath, ReadOnly: false, Visible: false);
                DocumentRestoreHelper.RestoreActiveDocumentFromCheckpoint(checkpoint, app, target);
                Shot shot = Read(target);
                target.Save();
                return shot;
            }
            catch (Exception ex)
            {
                error = Innermost(ex);
                try
                {
                    return target == null ? null : Read(target);
                }
                catch
                {
                    return null;
                }
            }
            finally
            {
                Close(target, false);
            }
        }

        private static int CountSections(Word.Application app, string path)
        {
            Word.Document doc = null;
            try
            {
                doc = app.Documents.Open(path, ReadOnly: true, Visible: false);
                return doc.Sections.Count;
            }
            finally
            {
                Close(doc, false);
            }
        }

        private static Shot Read(Word.Document doc)
        {
            var shot = new Shot();
            shot.Sections = doc.Sections.Count;
            string text = doc.Content.Text ?? "";
            shot.HasBody = text.IndexOf(BodyMarker, StringComparison.Ordinal) >= 0;
            if (shot.Sections >= 2)
            {
                string section2 = doc.Sections[2].Range.Text ?? "";
                shot.BodyInSection2 = section2.IndexOf(BodyMarker, StringComparison.Ordinal) >= 0;
            }

            return shot;
        }

        private static Word.Application Acquire(bool wps, out bool created)
        {
            created = false;
            string[] ids = wps
                ? new[] { "Kwps.Application", "kwps.Application", "wps.Application" }
                : new[] { "Word.Application" };
            foreach (string id in ids)
            {
                try
                {
                    object obj = Marshal.GetActiveObject(id);
                    if (obj != null)
                    {
                        return (Word.Application)obj;
                    }
                }
                catch
                {
                }
            }

            foreach (string id in ids)
            {
                try
                {
                    Type t = Type.GetTypeFromProgID(id);
                    if (t == null)
                    {
                        continue;
                    }

                    Word.Application app = (Word.Application)Activator.CreateInstance(t);
                    app.Visible = false;
                    created = true;
                    return app;
                }
                catch
                {
                }
            }

            return null;
        }

        private static void Close(Word.Document doc, bool save)
        {
            if (doc == null)
            {
                return;
            }

            try
            {
                doc.Close(save ? Word.WdSaveOptions.wdSaveChanges : Word.WdSaveOptions.wdDoNotSaveChanges);
            }
            catch
            {
            }
        }

        private static string Innermost(Exception ex)
        {
            Exception inner = ex;
            while (inner.InnerException != null)
            {
                inner = inner.InnerException;
            }

            return string.IsNullOrEmpty(inner.Message) ? ex.Message : inner.Message;
        }

        private sealed class Shot
        {
            public int Sections;
            public bool HasBody;
            public bool BodyInSection2;
        }
    }
}
