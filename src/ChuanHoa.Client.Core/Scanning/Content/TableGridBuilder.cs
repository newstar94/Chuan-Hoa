using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Client.Core.Scanning
{
    /// <summary>A rectangular, unmerged table read from snapshot paragraphs (rows and columns are 0-based).</summary>
    public sealed class TableGrid
    {
        private readonly string[,] _text;
        private readonly LocalParagraphSnapshot?[,] _anchor;

        internal TableGrid(int tableIndex, int rows, int columns, string[,] text, LocalParagraphSnapshot?[,] anchor)
        {
            TableIndex = tableIndex; Rows = rows; Columns = columns; _text = text; _anchor = anchor;
        }

        public int TableIndex { get; }
        public int Rows { get; }
        public int Columns { get; }
        public string Text(int row, int column) => _text[row, column] ?? string.Empty;
        /// <summary>The first non-empty paragraph of a cell, used to anchor a finding.</summary>
        public LocalParagraphSnapshot? Anchor(int row, int column) => _anchor[row, column];
    }

    public static class TableGridBuilder
    {
        private const int MaximumCells = 5000;

        /// <summary>
        /// Builds grids only for tables whose shape is certain: a known, top-level,
        /// unmerged main-story table where every row has the same columns. Anything
        /// else is skipped so a sum is never computed over a misread layout.
        /// </summary>
        public static IReadOnlyList<TableGrid> Build(LocalScanSnapshot snapshot)
        {
            if (snapshot == null) return Array.Empty<TableGrid>();
            var result = new List<TableGrid>();
            var byTable = snapshot.Paragraphs
                .Where(p => p.TableIndex.HasValue && p.RowIndex.HasValue && p.CellIndex.HasValue &&
                    string.Equals(p.StoryType, "wdMainTextStory", StringComparison.Ordinal))
                .GroupBy(p => p.TableIndex!.Value);
            foreach (var group in byTable)
            {
                var table = snapshot.Tables.FirstOrDefault(t => t.Index == group.Key);
                if (table == null || table.HasMergedCells || table.HasMergedCellsState != false ||
                    table.IsNested || table.NestingDepth > 1) continue;
                if (group.Any(p => p.TableNestingDepth > 1)) continue;
                var rows = group.Max(p => p.RowIndex!.Value);
                var columns = group.Max(p => p.CellIndex!.Value);
                if (rows < 1 || columns < 1 || rows * columns > MaximumCells) continue;
                if (group.Any(p => p.RowIndex!.Value < 1 || p.CellIndex!.Value < 1)) continue;
                var cellsPerRow = group.GroupBy(p => p.RowIndex!.Value)
                    .Select(row => row.Select(p => p.CellIndex!.Value).Distinct().Count()).ToArray();
                if (cellsPerRow.Length != rows || cellsPerRow.Any(count => count != columns)) continue;

                var text = new string[rows, columns];
                var anchor = new LocalParagraphSnapshot?[rows, columns];
                foreach (var cell in group.GroupBy(p => Tuple.Create(p.RowIndex!.Value, p.CellIndex!.Value)))
                {
                    var paragraphs = cell.OrderBy(p => p.Index).ToArray();
                    var r = cell.Key.Item1 - 1;
                    var c = cell.Key.Item2 - 1;
                    text[r, c] = Regex.Replace(string.Join(" ", paragraphs.Select(p => Clean(p.Text))), @"\s+", " ").Trim();
                    anchor[r, c] = paragraphs.FirstOrDefault(p => Clean(p.Text).Length > 0);
                }
                result.Add(new TableGrid(group.Key, rows, columns, text, anchor));
            }
            return result;
        }

        private static string Clean(string value) => (value ?? string.Empty).Replace("\a", string.Empty).Replace("\r", string.Empty).Trim();
    }
}
