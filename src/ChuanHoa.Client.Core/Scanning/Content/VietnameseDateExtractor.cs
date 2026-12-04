using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Client.Core.Scanning
{
    public enum DateMentionKind
    {
        /// <summary>"ngày 15 tháng 3 năm 2026".</summary>
        Words = 0,
        /// <summary>"15/3/2026", "15-03-2026", "15.03.2026".</summary>
        Numeric = 1
    }

    /// <summary>A day-month-year triple found in running text, with its exact span.</summary>
    public sealed class DateMention
    {
        public DateMention(int index, int length, int day, int month, int year, DateMentionKind kind)
        {
            Index = index; Length = length; Day = day; Month = month; Year = year; Kind = kind;
        }

        public int Index { get; }
        public int Length { get; }
        public int End => Index + Length;
        public int Day { get; }
        public int Month { get; }
        public int Year { get; }
        public DateMentionKind Kind { get; }

        public bool IsCalendarDate =>
            Month >= 1 && Month <= 12 && Day >= 1 && Day <= DateTime.DaysInMonth(Year, Month);

        /// <summary>
        /// True only for the unambiguous defect "day 29–31 in a month that is too short"
        /// (30/02, 31/4, 29/02 in a common year). Month 13 or day 32 is more likely a
        /// code than a date, so it is never reported.
        /// </summary>
        public bool IsImpossibleDay =>
            Month >= 1 && Month <= 12 && Day >= 29 && Day <= 31 && Day > DateTime.DaysInMonth(Year, Month);

        public DateTime? Date => IsCalendarDate ? new DateTime(Year, Month, Day) : (DateTime?)null;
    }

    public static class VietnameseDateExtractor
    {
        private const int MinimumYear = 1900;
        private const int MaximumYear = 2100;

        private static readonly Regex WordsDate = new Regex(
            @"(?<![\p{L}\d])ngày\s+(?<day>\d{1,2})\s+tháng\s+(?<month>\d{1,2})\s+năm\s+(?<year>\d{4})(?!\d)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(200));

        // The same separator twice; never part of a longer number, a decimal or a
        // document code ("12/2025/NĐ-CP", "15/3/2026/QĐ").
        private static readonly Regex NumericDate = new Regex(
            @"(?<![\p{L}\d/.\-])(?<day>\d{1,2})(?<sep>[/.\-])(?<month>\d{1,2})\k<sep>(?<year>\d{4})(?![\d\p{L}]|[/\-][\p{L}\d]|\.\d)",
            RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(200));

        public static IReadOnlyList<DateMention> Find(string text)
        {
            if (string.IsNullOrEmpty(text)) return Array.Empty<DateMention>();
            var result = new List<DateMention>();
            Collect(result, WordsDate.Matches(text), DateMentionKind.Words);
            Collect(result, NumericDate.Matches(text), DateMentionKind.Numeric);
            return result.OrderBy(item => item.Index).ToArray();
        }

        private static void Collect(ICollection<DateMention> result, MatchCollection matches, DateMentionKind kind)
        {
            foreach (Match match in matches)
            {
                int day, month, year;
                if (!int.TryParse(match.Groups["day"].Value, out day) ||
                    !int.TryParse(match.Groups["month"].Value, out month) ||
                    !int.TryParse(match.Groups["year"].Value, out year)) continue;
                if (year < MinimumYear || year > MaximumYear) continue;
                result.Add(new DateMention(match.Index, match.Length, day, month, year, kind));
            }
        }
    }
}
