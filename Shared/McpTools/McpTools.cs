using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using Word = Microsoft.Office.Interop.Word;

namespace WordAddIn1
{
    /// <summary>
    /// MCP内置工具管理器
    /// 提供各种内置工具的注册和执行功能
    /// </summary>
    public static class McpTools
    {
        /// <summary>
        /// 注册所有内置工具到指定的工具注册表
        /// </summary>
        /// <param name="toolRegistry">工具注册表</param>
        /// <param name="wordApplication">Word应用程序实例</param>
        public static void RegisterBuiltInTools(
            Dictionary<string, Func<Dictionary<string, object>, Task<ToolResult>>> toolRegistry,
            object wordApplication = null)
        {
            // 注册各个工具（metadata 由 Backend Registry 维护，此处仅注册执行 handler）
            // F_GetDocumentStructureTool 已下线：与 F_get_document_content（P_/T_ 快照）功能重叠，易误用
            // F_GetDocumentStructureTool.Register(toolRegistry, wordApplication);
            F_WriteFileTool.Register(toolRegistry, wordApplication);
            F_ReadFileTool.Register(toolRegistry, wordApplication);
            F_WorkspaceInfoTool.Register(toolRegistry, wordApplication);
            F_CopyWorkspaceFileTool.Register(toolRegistry, wordApplication);
            F_CreateTableFromXmlTool.Register(toolRegistry, wordApplication);
            F_ExtractTableFormatTool.Register(toolRegistry, wordApplication);
            // F_ExtractTableDataTool / F_ApplyTableDataFromXmlTool / 行值 F_* 已下线：填空改走 display 空格码 + process_actions
            F_ApplyTableFormatFromXmlTool.Register(toolRegistry, wordApplication);
            // F_ReadTableRowValuesTool.Register(toolRegistry, wordApplication);
            // F_ApplyTableRowValuesTool.Register(toolRegistry, wordApplication);
            F_OptimizeTableDisplayTool.Register(toolRegistry, wordApplication);
            F_DeleteTableTool.Register(toolRegistry, wordApplication);
            F_TocTool.Register(toolRegistry, wordApplication);
            F_CreateChartFromXmlTool.Register(toolRegistry, wordApplication);
            F_ExtractChartXmlTool.Register(toolRegistry, wordApplication);
            F_ApplyChartFromXmlTool.Register(toolRegistry, wordApplication);
            F_DeleteChartTool.Register(toolRegistry, wordApplication);
            F_RenderSvgTool.Register(toolRegistry, wordApplication);
            F_InsertWorkspaceImageTool.Register(toolRegistry, wordApplication); // 注册键 F_insert_image
            F_DeleteImageTool.Register(toolRegistry, wordApplication);
            F_ModifyYamlFileTool.Register(toolRegistry, wordApplication);
            F_CsvToXmlTool.Register(toolRegistry, wordApplication);
            F_GetDocumentContentTool.Register(toolRegistry, wordApplication);
            F_ExtractDocumentImagesTool.Register(toolRegistry, wordApplication);
            F_ExtractPresentationImagesTool.Register(toolRegistry, wordApplication);
            F_GetWorkbookContentTool.Register(toolRegistry, wordApplication);
            F_GetPresentationContentTool.Register(toolRegistry, wordApplication);
            F_ReadPptHtmlTool.Register(toolRegistry, wordApplication);
            F_ApplyPptHtmlTool.Register(toolRegistry, wordApplication);
            F_ManagePptSlideTool.Register(toolRegistry, wordApplication);
            F_ManagePptShapeTool.Register(toolRegistry, wordApplication);
            F_ManagePptLibTool.Register(toolRegistry, wordApplication);
            F_PptAnimationTool.Register(toolRegistry, wordApplication);
            F_PptTransitionTool.Register(toolRegistry, wordApplication);
            F_PptBackgroundTool.Register(toolRegistry, wordApplication);
            F_ReadExcelRangeTool.Register(toolRegistry, wordApplication);
            F_WriteExcelRangeTool.Register(toolRegistry, wordApplication);
            F_ManageExcelSheetTool.Register(toolRegistry, wordApplication);
            F_ApplyExcelFormatTool.Register(toolRegistry, wordApplication);
            F_GetExcelFormatTool.Register(toolRegistry, wordApplication);
            F_ApplyExcelConditionalFormatTool.Register(toolRegistry, wordApplication);
            F_ApplyExcelStructureTool.Register(toolRegistry, wordApplication);
            F_ExcelPivotTool.Register(toolRegistry, wordApplication);
            F_ExcelChartTool.Register(toolRegistry, wordApplication);
            F_ExcelImageTool.Register(toolRegistry, wordApplication);
            F_ExcelSortFilterTool.Register(toolRegistry, wordApplication);
            F_OpenDocumentTool.Register(toolRegistry, wordApplication);
            F_RunTerminalTool.Register(toolRegistry, wordApplication);
            F_CloseTerminalTool.Register(toolRegistry, wordApplication);
            F_CloseDocumentTool.Register(toolRegistry, wordApplication);
            F_BrowserNavigateTool.Register(toolRegistry, wordApplication);
            F_BrowserSnapshotTool.Register(toolRegistry, wordApplication);
            F_BrowserInteractTool.Register(toolRegistry, wordApplication);
            F_BrowserDownloadTool.Register(toolRegistry, wordApplication);
            F_SwitchDefaultChannelTool.Register(toolRegistry, wordApplication);
            // F_get_curr_doc_chunk_* 已下线注册（2026-10）：大文档 API 路线先封住，实现保留，勿再 Register
            // F_GetCurrDocChunkDisplayContentTool.Register(toolRegistry, wordApplication);
            // F_GetCurrDocChunkParagraphDisplayContentTool.Register(toolRegistry, wordApplication);
            F_FormatTransferTool.Register(toolRegistry, wordApplication);
            F_ApplyPageSetupTool.Register(toolRegistry, wordApplication);
            F_SectionTool.Register(toolRegistry, wordApplication);
            F_ProcessDocumentActionsTool.Register(toolRegistry, wordApplication);
            // F_SetTrackRevisionsTool 已下线注册（2026-08）：实现保留，勿再 Register；WS 映射已移除
            // F_SetTrackRevisionsTool.Register(toolRegistry, wordApplication);
            F_ApplyDataProvenanceTool.Register(toolRegistry, wordApplication);
            F_ClearDataProvenanceTool.Register(toolRegistry, wordApplication);
            F_GetDataProvenanceTool.Register(toolRegistry, wordApplication);
            F_InsertDocumentFromFileTool.Register(toolRegistry, wordApplication);
            F_ReplaceDocumentFromFileTool.Register(toolRegistry, wordApplication);
            F_GreetTool.Register(toolRegistry, wordApplication);
            // F_TestWordDocumentExtractor.Register(toolRegistry, wordApplication);
            F_TestParagraphCodeLocator.Register(toolRegistry, wordApplication);
            // F_TestHeadingRecognizer 已下线（开发测试用）
            // F_FindPositionTool 暂不下线注册：只读定位，Agent 暂不可用（代码保留）
            // F_FindPositionTool.Register(toolRegistry, wordApplication);
            F_CaptureDocumentPageImageTool.Register(toolRegistry, wordApplication);
            F_CapturePptShapeTool.Register(toolRegistry, wordApplication);
            F_GetDocumentPageInfoTool.Register(toolRegistry, wordApplication);
            F_InsertBlankPageTool.Register(toolRegistry, wordApplication);
            F_InsertPageBreakTool.Register(toolRegistry, wordApplication);
            F_ProcessCommentsTool.Register(toolRegistry, wordApplication);
            F_ListCommentsTool.Register(toolRegistry, wordApplication);
            F_GetFormatContextTool.Register(toolRegistry, wordApplication);
            F_ApplyDocumentFormatTool.Register(toolRegistry, wordApplication);
            F_ApplyParagraphFormatTool.Register(toolRegistry, wordApplication);
            F_SearchDocumentFormatTool.Register(toolRegistry, wordApplication);
            F_ApplySourceParagraphFormatTool.Register(toolRegistry, wordApplication);
            F_DocumentStructureTool.Register(toolRegistry, wordApplication);
            F_ApplySourceTableFormatTool.Register(toolRegistry, wordApplication);
            F_GetFormatDisplayTool.Register(toolRegistry, wordApplication);
            F_GetTableFormatDisplayTool.Register(toolRegistry, wordApplication);
            F_ListDocumentOperationsTool.Register(toolRegistry, wordApplication);
            F_RestoreDocumentCheckpointTool.Register(toolRegistry, wordApplication);
        }
    }

    /// <summary>
    /// MCP工具定义（Word 端仅执行；LLM metadata 由 Backend Registry 维护）
    /// </summary>
    public class McpTool
    {
        public string name { get; set; }
        public Func<Dictionary<string, object>, Task<ToolResult>> Handler { get; set; }
    }

    /// <summary>
    /// 工具执行结果
    /// </summary>
    public class ToolResult
    {
        public bool Success { get; set; }
        public object Data { get; set; }
        public string Error { get; set; }
        public ToolContractNotice Contract { get; set; }
    }
}
