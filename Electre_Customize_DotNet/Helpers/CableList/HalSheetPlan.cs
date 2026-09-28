using System;
using System.Collections.Generic;
using System.Globalization;

namespace Electre_Customize_DotNet.Helpers.CableList
{
    /// <summary>
    /// Decides, per Cable List (HAL template) sheet, whether the sheet's rows can be written as ONE block with the
    /// strikethrough / merge / last-row pass applied afterwards, or must be processed row by row exactly as the
    /// original code did (write row, strikethrough, merge, next row).
    ///
    /// The two orders give the same file only when nothing un-merges cells between a merge and a later row's write:
    /// the original writes each later row into cells that a merge has already swallowed (those writes are ignored by
    /// Excel), but a strikethrough row ("D" in column 19) or an "UN" row sets MergeCells = false and makes the NEXT
    /// rows' values visible again. The block write puts all values in before any merge, so after such an un-merge
    /// those cells stay blank - a real difference, found by running both versions of the real code on the real
    /// template and diffing the files. Rows that would make the original throw part-way through a sheet (null or
    /// non-string values where it calls ToString() or casts) also force the row-by-row order, so an error leaves the
    /// same partially-written sheet as before.
    /// </summary>
    /// SEP28
    internal static class HalSheetPlan
    {
        private const int KindColumn = 11, FromColumn = 12, ToColumn = 13, Val1Column = 14, Val2Column = 15,
                          ShieldColumn = 16, ClassificationColumn = 18, LayerColumn = 19;

        /// <summary>True when writing <paramref name="sheetQs"/> as one block, then running the merge pass, is proven equal to the original row-by-row order.</summary>
        public static bool CanWriteAsOneBlock(object[,] iarr, List<int> sheetQs)
        {
            if (iarr.GetLength(1) <= LayerColumn)
            {
                return false;   // the original throws on the first row's column 19 - keep its exact failure point
            }

            var ranges = new List<(int From, int To)>();

            foreach (int q in sheetQs)
            {
                object layer = iarr[q, LayerColumn];
                if (layer == null || layer.ToString() == "D")
                {
                    return false;   // null -> original throws mid-sheet; "D" -> strikethrough un-merges cells
                }

                object from = iarr[q, FromColumn];
                if (from != null && !(from is string))
                {
                    return false;   // original casts (string)iarr[Q,12] and would throw
                }
                if (string.IsNullOrEmpty((string)from))
                {
                    continue;
                }

                object kind = iarr[q, KindColumn];
                if (kind == null)
                {
                    return false;   // original calls ToString() on it and would throw
                }

                string k = kind.ToString();
                if (k == "UN")
                {
                    return false;   // un-merges column B
                }
                if (k != "ME")
                {
                    continue;       // "LAST" (or anything else) only writes a single column-B value, in the same order either way
                }

                if (iarr[q, ShieldColumn] != null || iarr[q, ClassificationColumn] != null)
                {
                    return false;   // shield-extended / "Special" merges: not produced by the loom report, not covered here
                }
                if (!int.TryParse(Convert.ToString(from, CultureInfo.InvariantCulture), NumberStyles.None, CultureInfo.InvariantCulture, out int f) ||
                    !int.TryParse(Convert.ToString(iarr[q, ToColumn], CultureInfo.InvariantCulture), NumberStyles.None, CultureInfo.InvariantCulture, out int t) ||
                    f > t)
                {
                    return false;
                }
                ranges.Add((f, t));
            }

            // Distinct merge ranges on one sheet must not overlap (they never do for the loom report: each wire group is
            // its own run of rows). Overlapping ranges would make merge order matter in ways this plan does not model.
            ranges.Sort();
            for (int i = 1; i < ranges.Count; i++)
            {
                if (ranges[i] == ranges[i - 1])
                {
                    continue;
                }
                if (ranges[i].From <= ranges[i - 1].To)
                {
                    return false;
                }
            }
            return true;
        }

        /// <summary>
        /// True when the original does something after writing this row (strikethrough, merge / unmerge / last) or would
        /// throw there. Rows up to and including such a row are written in one bulk call on the row-by-row path.
        /// </summary>
        public static bool RowHasEvent(object[,] iarr, int q)
        {
            object layer = iarr[q, LayerColumn];
            if (layer == null || layer.ToString() == "D")
            {
                return true;
            }
            object from = iarr[q, FromColumn];
            if (from != null && !(from is string))
            {
                return true;
            }
            return !string.IsNullOrEmpty((string)from);
        }

        /// <summary>Rows of a plain merge call (no shield extension, no "Special" classification); false for anything else.</summary>
        public static bool TryGetPlainMergeRange(object[,] iarr, int q, out int from, out int to)
        {
            from = to = 0;
            if (iarr[q, ShieldColumn] != null || iarr[q, ClassificationColumn] != null)
            {
                return false;
            }
            return int.TryParse(Convert.ToString(iarr[q, FromColumn], CultureInfo.InvariantCulture), NumberStyles.None, CultureInfo.InvariantCulture, out from) &&
                   int.TryParse(Convert.ToString(iarr[q, ToColumn], CultureInfo.InvariantCulture), NumberStyles.None, CultureInfo.InvariantCulture, out to) &&
                   from <= to;
        }

        /// <summary>
        /// Identity of one SubLoomMergeCellsWithaValue call (all six arguments, type-aware). Every wire group is tagged
        /// "ME" on its first AND its last row, so the merge runs twice; on a one-block sheet nothing changes those cells
        /// in between, so a second call with identical arguments rewrites exactly what is already there and is skipped.
        /// (A call with different arguments - e.g. the last row carries a different column-15 text - still runs.)
        /// </summary>
        public static string MergeCallKey(object[,] iarr, int q)
        {
            return Part(iarr[q, FromColumn]) + "\u0001" + Part(iarr[q, ToColumn]) + "\u0001" + Part(iarr[q, Val1Column]) + "\u0001" +
                   Part(iarr[q, Val2Column]) + "\u0001" + Part(iarr[q, ShieldColumn]) + "\u0001" + Part(iarr[q, ClassificationColumn]);
        }

        private static string Part(object o)
        {
            return o == null ? "\u0002" : o.GetType().FullName + ":" + Convert.ToString(o, CultureInfo.InvariantCulture);
        }
    }
}
