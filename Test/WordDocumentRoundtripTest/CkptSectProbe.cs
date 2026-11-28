using System;
using System.Diagnostics;
using System.IO;
using System.Runtime.InteropServices;
using WordAddIn1;
using Word = Microsoft.Office.Interop.Word;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 同一份两节副本，对照现在的整节范围灌回，和目标范围让出分节符。
    /// 不改产品代码，不 Quit 用户已经开着的 Word。
    /// </summary>
    internal static class CkptSectProbe
    {
        private const string DefaultCheckpoint =
            @"D:\project\EasyWrite\EasyWriteClient\Desktop\bin\tmp\garsing1\document_checkpoints\01a21737-a8d5-731-a22f-ee6e6479cd1e6\checkpoint_20261127_095205_317.docx";

        private const string BodyMarker = "该客户系我行新客户";

        public static int Run(string docPath)
        {
            string sourcePath = string.IsNullOrWhiteSpace(docPath) ? DefaultCheckpoint : docPath;
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine("FAIL 找不到副本 " + sourcePath);
                return 1;
            }

            string dir = Path.Combine(Path.GetTempPath(), "ckpt-sect-" + DateTime.Now.ToString("HHmmss"));
            Directory.CreateDirectory(dir);
            string oldPath = Path.Combine(dir, "old.docx");
            string twicePath = Path.Combine(dir, "old-twice.docx");
            string newPath = Path.Combine(dir, "new.docx");
            File.Copy(sourcePath, oldPath, true);
            File.Copy(sourcePath, twicePath, true);
            File.Copy(sourcePath, newPath, true);
            Console.WriteLine("副本 " + sourcePath);
            Console.WriteLine("临时稿 " + dir);

            int wordBefore = OfficeAlive.Count("WINWORD");
            bool created = false;
            Word.Application app = Acquire(out created);
            if (app == null)
            {
                Console.WriteLine("FAIL 没有 Word");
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

            try
            {
                Outcome oldOutcome = Restore(app, sourcePath, oldPath, shrinkDest: false, save: false);
                Restore(app, sourcePath, twicePath, shrinkDest: false, save: true);
                Outcome twiceOutcome = Restore(app, sourcePath, twicePath, shrinkDest: false, save: false);
                Outcome newOutcome = Restore(app, sourcePath, newPath, shrinkDest: false, save: false, product: true);
                Print("现在的方法", oldOutcome);
                Print("现在的方法再灌一次", twiceOutcome);
                Print("产品入口", newOutcome);

                bool oldBad = !oldOutcome.Ok;
                bool newGood = newOutcome.Ok;
                Console.WriteLine(oldBad && newGood
                    ? "PASS 现在的本地对照仍失败，产品入口保住两节"
                    : "FAIL 结果和预期不一致");
                return oldBad && newGood ? 0 : 1;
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

                if (created && OfficeAlive.Count("WINWORD") > wordBefore)
                {
                    try
                    {
                        app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                    }
                    catch
                    {
                    }
                }

                try
                {
                    Marshal.FinalReleaseComObject(app);
                }
                catch
                {
                }
            }
        }

        private static void Print(string name, Outcome outcome)
        {
            Console.WriteLine(
                name
                + " 节=" + outcome.Sections
                + " 源节=" + outcome.SourceSections
                + " 正文标记=" + (outcome.HasBody ? "在" : "不在")
                + " 异常=" + (string.IsNullOrEmpty(outcome.Error) ? "无" : outcome.Error));
        }

        private static Outcome Restore(
            Word.Application app,
            string sourcePath,
            string targetPath,
            bool shrinkDest,
            bool save,
            bool product = false)
        {
            var outcome = new Outcome();
            Word.Document source = null;
            Word.Document target = null;
            try
            {
                source = app.Documents.Open(sourcePath, ReadOnly: true, Visible: false);
                target = app.Documents.Open(targetPath, ReadOnly: false, Visible: false);
                outcome.SourceSections = source.Sections.Count;
                if (product)
                {
                    Close(source, false);
                    source = null;
                    DocumentRestoreHelper.RestoreActiveDocumentFromCheckpoint(sourcePath, app, target);
                }
                else
                {
                    CopyAll(source, target, shrinkDest);
                }
            }
            catch (Exception ex)
            {
                outcome.Error = Innermost(ex);
            }

            try
            {
                if (target != null)
                {
                    outcome.Sections = target.Sections.Count;
                    string text = target.Content.Text ?? "";
                    outcome.HasBody = text.IndexOf(BodyMarker, StringComparison.Ordinal) >= 0;
                }
            }
            catch (Exception ex)
            {
                if (string.IsNullOrEmpty(outcome.Error))
                {
                    outcome.Error = Innermost(ex);
                }
            }
            finally
            {
                Close(target, save);
                Close(source, false);
            }

            outcome.Ok = string.IsNullOrEmpty(outcome.Error)
                && outcome.Sections == outcome.SourceSections
                && outcome.Sections >= 2
                && outcome.HasBody;
            return outcome;
        }

        private static void CopyAll(Word.Document source, Word.Document target, bool shrinkDest)
        {
            int sourceCount = source.Sections.Count;
            while (target.Sections.Count < sourceCount)
            {
                Word.Range endRange = target.Content;
                endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                endRange.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
            }

            int sectionsToCopy = Math.Min(sourceCount, target.Sections.Count);
            for (int i = 1; i <= sectionsToCopy; i++)
            {
                Word.Section srcSection = source.Sections[i];
                Word.Section dstSection = target.Sections[i];
                SectionLayoutHelper.CopyPageSetup(srcSection.PageSetup, dstSection.PageSetup);
                CopyHeaderFooter(srcSection, dstSection, Word.WdHeaderFooterIndex.wdHeaderFooterPrimary);
                CopyHeaderFooter(srcSection, dstSection, Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage);
                CopyHeaderFooter(srcSection, dstSection, Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages);
                CopyBody(srcSection, dstSection, i == sourceCount, shrinkDest);
            }
        }

        private static void CopyHeaderFooter(
            Word.Section srcSection,
            Word.Section dstSection,
            Word.WdHeaderFooterIndex index)
        {
            try
            {
                SectionLayoutHelper.CopyStoryFormattedText(
                    srcSection.Headers[index].Range,
                    dstSection.Headers[index].Range);
                SectionLayoutHelper.CopyStoryFormattedText(
                    srcSection.Footers[index].Range,
                    dstSection.Footers[index].Range);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[ckpt-sect] header " + ex.Message);
            }
        }

        private static void CopyBody(Word.Section srcSection, Word.Section dstSection, bool isLastSection, bool shrinkDest)
        {
            Word.Range srcRange = srcSection.Range;
            Word.Range dstRange = dstSection.Range;
            if (!isLastSection)
            {
                srcRange = srcRange.Duplicate;
                if (srcRange.End > srcRange.Start)
                {
                    srcRange.MoveEnd(Word.WdUnits.wdCharacter, -1);
                }

                if (shrinkDest)
                {
                    dstRange = dstRange.Duplicate;
                    if (dstRange.End > dstRange.Start)
                    {
                        dstRange.MoveEnd(Word.WdUnits.wdCharacter, -1);
                    }
                }
            }

            try
            {
                dstRange.FormattedText = srcRange.FormattedText;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("[ckpt-sect] body " + ex.Message);
            }
        }

        private static Word.Application Acquire(out bool created)
        {
            created = false;
            try
            {
                return (Word.Application)Marshal.GetActiveObject("Word.Application");
            }
            catch
            {
                Word.Application app = new Word.Application();
                app.Visible = false;
                created = true;
                return app;
            }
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

        private sealed class Outcome
        {
            public int Sections;
            public int SourceSections;
            public bool HasBody;
            public string Error;
            public bool Ok;
        }
    }
}
