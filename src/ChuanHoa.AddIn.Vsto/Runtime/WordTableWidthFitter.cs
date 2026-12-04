using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    /// <summary>
    /// Makes a data table exactly as wide as the text area of the section it is in:
    /// a portrait page keeps its tables inside 165 mm, a landscape appendix spreads its
    /// table over the landscape width. Column proportions are kept (every cell is
    /// scaled by the same factor), so merged header cells stay aligned.
    /// </summary>
    internal static class WordTableWidthFitter
    {
        /// <summary>Widths closer than this (points) are already fitted.</summary>
        private const float TolerancePoints = 2f;

        /// <summary>Very large tables are fitted by Word itself instead of cell by cell.</summary>
        private const int MaximumScaledCells = 2000;

        public static bool Fit(Word.Table table)
        {
            if (table == null) throw new ArgumentNullException(nameof(table));
            Word.Rows? rows = null;
            Word.Range? range = null;
            Word.Sections? sections = null;
            Word.Section? section = null;
            Word.PageSetup? setup = null;
            try
            {
                rows = table.Rows;
                // A floating table is positioned by the author; leave it alone.
                if (rows.WrapAroundText != 0) return false;
                range = table.Range;
                sections = range.Sections;
                if (sections.Count < 1) return false;
                section = sections[1];
                setup = section.PageSetup;
                var textWidth = setup.PageWidth - setup.LeftMargin - setup.RightMargin - setup.Gutter;
                if (textWidth < 100f) return false;

                var measurement = MeasureRowWidths(range);
                if (measurement == null || measurement.HasUndefinedCell)
                {
                    // Cells without a width of their own (Word reports 9999999), or
                    // too many cells to scale one by one: Word's AutoFitWindow left
                    // such tables at 64 % or unchanged in tests, so the table itself
                    // is made 100 % wide in autofit layout and Word lays the columns out.
                    table.AllowAutoFit = true;
                }
                else
                {
                    var current = measurement.Widest;
                    if (current <= 0f) return false;
                    if (Math.Abs(current - textWidth) <= TolerancePoints &&
                        Math.Abs(rows.LeftIndent) <= TolerancePoints && IsPercentFull(table))
                        return false;
                    if (Math.Abs(current - textWidth) > TolerancePoints &&
                        !ScaleCells(range, textWidth / current))
                        table.AllowAutoFit = true;
                }

                rows.LeftIndent = 0f;
                rows.Alignment = Word.WdRowAlignment.wdAlignRowCenter;
                // 100 % of the text width: the table keeps fitting if the author later
                // changes the margins or the orientation of this section.
                table.PreferredWidthType = Word.WdPreferredWidthType.wdPreferredWidthPercent;
                table.PreferredWidth = 100f;
                return true;
            }
            catch (COMException)
            {
                return false;
            }
            finally
            {
                Release(setup);
                Release(section);
                Release(sections);
                Release(range);
                Release(rows);
            }
        }

        private static bool IsPercentFull(Word.Table table)
        {
            try
            {
                return table.PreferredWidthType == Word.WdPreferredWidthType.wdPreferredWidthPercent &&
                    Math.Abs(table.PreferredWidth - 100f) < .5f;
            }
            catch (COMException) { return false; }
        }

        private sealed class RowWidths
        {
            public RowWidths(float widest, bool hasUndefinedCell)
            {
                Widest = widest;
                HasUndefinedCell = hasUndefinedCell;
            }

            public float Widest { get; }
            public bool HasUndefinedCell { get; }
        }

        /// <summary>Word's wdUndefined (9999999) for a cell that has no width of its own.</summary>
        private const float UndefinedWidth = 9999000f;

        /// <summary>
        /// Widest row as the sum of its cell widths (a merged cell counts once, in the
        /// row where it starts). Null when the table is too large to scale cell by cell.
        /// </summary>
        private static RowWidths? MeasureRowWidths(Word.Range tableRange)
        {
            Word.Cells? cells = null;
            try
            {
                cells = tableRange.Cells;
                if (cells.Count > MaximumScaledCells) return null;
                var widths = new Dictionary<int, float>();
                var undefined = false;
                foreach (Word.Cell cell in cells)
                {
                    try
                    {
                        var width = cell.Width;
                        if (width >= UndefinedWidth || width <= 0f)
                        {
                            undefined = true;
                            continue;
                        }
                        float sum;
                        widths.TryGetValue(cell.RowIndex, out sum);
                        widths[cell.RowIndex] = sum + width;
                    }
                    finally { Release(cell); }
                }
                return new RowWidths(widths.Count == 0 ? 0f : widths.Values.Max(), undefined);
            }
            finally { Release(cells); }
        }

        /// <summary>Scales every cell by <paramref name="factor"/>; false if Word refused one.</summary>
        private static bool ScaleCells(Word.Range tableRange, float factor)
        {
            Word.Cells? cells = null;
            var complete = true;
            try
            {
                cells = tableRange.Cells;
                foreach (Word.Cell cell in cells)
                {
                    try
                    {
                        var width = (float)Math.Round(cell.Width * factor, 2);
                        if (width >= 1f && width < UndefinedWidth) cell.Width = width;
                    }
                    catch (COMException) { complete = false; }
                    finally { Release(cell); }
                }
            }
            finally { Release(cells); }
            return complete;
        }

        private static void Release(object? value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }
    }
}
