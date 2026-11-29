using System.Collections.Generic;

namespace WordAddIn1
{
    public sealed class TableMarkupCell
    {
        public Dictionary<string, string> Attrs { get; } = new Dictionary<string, string>();

        public string Text { get; set; } = "";

        /// <summary>有内表时：第 i 个桩前的字是 HostParts[i]，最后一个桩后的字是 HostParts[NestedIds.Count]。无内表时只用 Text。</summary>
        public List<string> HostParts { get; } = new List<string>();

        public int ColSpan { get; set; } = 1;

        public int RowSpan { get; set; } = 1;

        public List<TableMarkupTable> Nested { get; } = new List<TableMarkupTable>();

        /// <summary>抽出时格内嵌套表收成编号，不展开。套现表桩只表示保留内表。</summary>
        public List<string> NestedIds { get; } = new List<string>();
    }

    public sealed class TableMarkupRow
    {
        public Dictionary<string, string> Attrs { get; } = new Dictionary<string, string>();

        public List<TableMarkupCell> Cells { get; } = new List<TableMarkupCell>();
    }

    public sealed class TableMarkupTable
    {
        public Dictionary<string, string> Attrs { get; } = new Dictionary<string, string>();

        public List<float> ColWidths { get; } = new List<float>();

        public bool HasGrid { get; set; }

        public List<TableMarkupRow> Rows { get; } = new List<TableMarkupRow>();

        public int ColumnCount
        {
            get
            {
                int cols = ColWidths.Count;
                foreach (TableMarkupRow row in Rows)
                {
                    int used = 0;
                    foreach (TableMarkupCell cell in row.Cells)
                    {
                        used += cell.ColSpan < 1 ? 1 : cell.ColSpan;
                    }

                    if (used > cols)
                    {
                        cols = used;
                    }
                }

                return cols;
            }
        }
    }

    public sealed class TableMarkupParseResult
    {
        public bool Success { get; set; }

        public string Error { get; set; }

        public TableMarkupTable Table { get; set; }
    }
}
