using System;
using System.Collections.Generic;
using System.Threading;
using WordAddIn1;

namespace WordDocumentRoundtripTest
{
    /// <summary>
    /// 多对话渠道占有。不连 Word，用浏览器渠道把占有、拒绝、警告和放开跑一遍。
    /// </summary>
    internal static class MxOccupyProbe
    {
        private static int _failed;

        public static int Run()
        {
            _failed = 0;
            var titled = new BrowserChannel("mx-b1", "tab-title", "agent");
            titled.UpdatePage("https://example.test/titled", "互斥甲", true);
            var addressed = new BrowserChannel("mx-b2", "tab-url", "agent");
            addressed.UpdatePage("https://example.test/page", "", true);
            var unnamed = new BrowserChannel("mx-b3", "tab-empty", "agent");
            unnamed.UpdatePage("", "", true);
            ChannelRegistry.Register(titled, true);
            ChannelRegistry.Register(addressed);
            ChannelRegistry.Register(unnamed);

            using (var ctsA = new CancellationTokenSource())
            using (var ctsB = new CancellationTokenSource())
            {
                AgentRunCancellation.BeginRun("mx-run-a", "101", ctsA);
                ConversationContext.CurrentId = "101";

                ExpectPass("mx-self-write", Exclusive("F_apply_paragraph_format", "mx-b1"));
                ExpectPass("mx-self-again", Exclusive("F_apply_paragraph_format", "mx-b1"));
                ExpectPass("mx-self-read", Warning("F_get_document_content", "mx-b1"));

                AgentRunCancellation.BeginRun("mx-run-b", "202", ctsB);
                ConversationContext.CurrentId = "202";
                ExpectBlocked("mx-other-write", Exclusive("F_process_document_actions", "mx-b1"), "互斥甲");
                ExpectBlocked("mx-other-toc", Exclusive("F_toc", "mx-b1"), "互斥甲");
                ExpectBlocked("mx-other-style", Exclusive("F_document_style", "mx-b1"), "互斥甲");
                ExpectBlocked("mx-other-close", Exclusive("F_close_document", "mx-b1"), "互斥甲");
                ExpectWarn("mx-other-read", Warning("F_get_document_content", "mx-b1"), "互斥甲");
                ExpectBlocked("mx-warn-keeps-owner", Exclusive("F_apply_paragraph_format", "mx-b1"), "互斥甲");
                ExpectPass("mx-terminal", None("F_run_terminal", "mx-b1"));
                ExpectPass("mx-greet", None("F_greet", "mx-b1"));
                ExpectPass("mx-open-blank", BlankArgs());

                ConversationContext.CurrentId = "101";
                ExpectPass("mx-acquire-second", ExclusiveBoth("F_format_transfer", "mx-b2", "mx-b1"));
                ConversationContext.CurrentId = "202";
                ExpectBlocked(
                    "mx-two-channels",
                    ExclusiveBoth("F_format_transfer", "mx-b2", "mx-b1"),
                    "https://example.test/page、互斥甲");
                ExpectBlocked("mx-browser-url", Exclusive("F_browser_interact", "mx-b2"), "https://example.test/page");

                ConversationContext.CurrentId = "101";
                ExpectPass("mx-acquire-unnamed", Exclusive("F_browser_navigate", "mx-b3"));
                ConversationContext.CurrentId = "202";
                ExpectBlocked("mx-unnamed", Exclusive("F_browser_interact", "mx-b3"), "未命名文件");

                AgentRunCancellation.EndRun("mx-run-a");
                ConversationContext.CurrentId = "202";
                ExpectPass("mx-release-finish", Exclusive("F_apply_paragraph_format", "mx-b1"));
                AgentRunCancellation.EndRun("mx-run-b");
            }

            using (var ctsA = new CancellationTokenSource())
            using (var ctsB = new CancellationTokenSource())
            {
                AgentRunCancellation.BeginRun("mx-run-a2", "101", ctsA);
                ConversationContext.CurrentId = "101";
                ExpectPass("mx-warn-no-lock", Warning("F_get_document_content", "mx-b1"));
                AgentRunCancellation.BeginRun("mx-run-b2", "202", ctsB);
                ConversationContext.CurrentId = "202";
                ExpectPass("mx-reader-does-not-block", Exclusive("F_apply_paragraph_format", "mx-b1"));
                AgentRunCancellation.EndRun("mx-run-a2");
                AgentRunCancellation.EndRun("mx-run-b2");
            }

            if (_failed == 0)
            {
                Console.WriteLine("[OK] mx-occupy 全部通过");
                return 0;
            }

            Console.WriteLine("[FAIL] mx-occupy 失败 " + _failed + " 条");
            return 1;
        }

        private static Dictionary<string, object> Exclusive(string tool, string channelId)
        {
            return Call(tool, ChannelOccupyGate.Exclusive, channelId);
        }

        private static Dictionary<string, object> Warning(string tool, string channelId)
        {
            return Call(tool, ChannelOccupyGate.Warning, channelId);
        }

        private static Dictionary<string, object> None(string tool, string channelId)
        {
            return Call(tool, null, channelId);
        }

        private static Dictionary<string, object> Call(string tool, string role, string channelId)
        {
            var args = new Dictionary<string, object> { { "channel_id", channelId } };
            args["__tool"] = tool;
            args["__role"] = role;
            return args;
        }

        private static Dictionary<string, object> ExclusiveBoth(string tool, string channelId, string sourceChannelId)
        {
            var args = Exclusive(tool, channelId);
            args["source_channel_id"] = sourceChannelId;
            return args;
        }

        private static Dictionary<string, object> BlankArgs()
        {
            return new Dictionary<string, object>
            {
                { "__tool", "F_open_document" },
                { "__role", ChannelOccupyGate.Warning },
                { "create_blank", true },
                { "path", "D:\\unused.docx" },
            };
        }

        private static ChannelOccupyDecision Decide(Dictionary<string, object> args)
        {
            string tool = Convert.ToString(args["__tool"]);
            object roleRaw;
            args.TryGetValue("__role", out roleRaw);
            string role = roleRaw as string;
            args.Remove("__tool");
            args.Remove("__role");
            return ChannelOccupyGate.BeforeExecute(tool, role, args);
        }

        private static void ExpectPass(string id, Dictionary<string, object> args)
        {
            ChannelOccupyDecision decision = Decide(args);
            if (decision != null && (decision.Blocked || decision.Notice != null))
            {
                Fail(id, "不该拦截或警告");
                return;
            }

            Console.WriteLine("[OK] " + id);
        }

        private static void ExpectBlocked(string id, Dictionary<string, object> args, string reply)
        {
            ChannelOccupyDecision decision = Decide(args);
            if (decision == null || !decision.Blocked || decision.Result == null || decision.Result.Success)
            {
                Fail(id, "应拒绝且 success=false");
                return;
            }

            string userReply = decision.Result.Contract == null ? "" : decision.Result.Contract.user_reply;
            string error = decision.Result.Error ?? "";
            if (userReply != reply + "被占用，无法操作。")
            {
                Fail(id, "user_reply=" + userReply);
                return;
            }

            if (userReply.IndexOf("channel", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                Fail(id, "user_reply 含 channel");
                return;
            }

            if (error.IndexOf("这次没有运行", StringComparison.Ordinal) < 0)
            {
                Fail(id, "失败说明没有这次没有运行");
                return;
            }

            Console.WriteLine("[OK] " + id);
        }

        private static void ExpectWarn(string id, Dictionary<string, object> args, string reply)
        {
            ChannelOccupyDecision decision = Decide(args);
            if (decision == null || decision.Blocked || decision.Notice == null)
            {
                Fail(id, "应警告但不拒绝");
                return;
            }

            if (decision.Notice.user_reply != reply + "被占用，无法操作。")
            {
                Fail(id, "user_reply=" + decision.Notice.user_reply);
                return;
            }

            Console.WriteLine("[OK] " + id);
        }

        private static void Fail(string id, string why)
        {
            _failed++;
            Console.WriteLine("[FAIL] " + id + " " + why);
        }
    }
}
