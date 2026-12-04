using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Client.Core.Scanning
{
    public enum IssuedDateKind
    {
        /// <summary>No place-and-date line could be read: date-dependent rules do not run.</summary>
        Unknown = 0,
        /// <summary>"…, ngày     tháng     năm 2026": left blank until signing; only the year is known.</summary>
        YearOnly = 1,
        /// <summary>A complete calendar date.</summary>
        Known = 2
    }

    public sealed class IssuedDate
    {
        private IssuedDate(IssuedDateKind kind, DateTime? date, int? year, int? paragraphIndex)
        {
            Kind = kind; Date = date; Year = year; ParagraphIndex = paragraphIndex;
        }

        public IssuedDateKind Kind { get; }
        public DateTime? Date { get; }
        public int? Year { get; }
        public int? ParagraphIndex { get; }

        public static IssuedDate Unknown { get; } = new IssuedDate(IssuedDateKind.Unknown, null, null, null);
        internal static IssuedDate KnownOn(DateTime date, int paragraphIndex) =>
            new IssuedDate(IssuedDateKind.Known, date, date.Year, paragraphIndex);
        internal static IssuedDate YearOnlyIn(int year, int paragraphIndex) =>
            new IssuedDate(IssuedDateKind.YearOnly, null, year, paragraphIndex);
    }

    /// <summary>
    /// Reads the issuing date of one logical document from its place-and-date line.
    /// Never guesses: a line it cannot read yields <see cref="IssuedDate.Unknown"/>.
    /// </summary>
    public static class IssuedDateResolver
    {
        // "Hà Nội, ngày …", "ngày …" at the start of a header-zone line.
        private static readonly Regex PlaceDateLine = new Regex(
            @"^\s*(?:[\p{L}][\p{L}\s.'\-]{0,60}?,\s*)?ngày\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static readonly Regex BlankDate = new Regex(
            @"ngày[\s.…_]*tháng[\s.…_]*năm\s+(?<year>\d{4})\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        public static IssuedDate Resolve(LocalScanSnapshot snapshot, LogicalDocumentBlock block)
        {
            if (snapshot == null || block == null) return IssuedDate.Unknown;
            var paragraphs = snapshot.Paragraphs
                .Where(p => p.Index >= block.StartParagraphIndex && p.Index <= block.EndParagraphIndex)
                .OrderBy(p => p.Index)
                .ToArray();

            var tagged = paragraphs.Where(p => block.Roles.TryGetValue(p.Index, out var role) &&
                string.Equals(role, "placeAndIssuedDate", StringComparison.Ordinal));
            var headerZone = paragraphs.Where(p => p.Index <= block.HeaderZoneEndParagraphIndex &&
                PlaceDateLine.IsMatch(p.Text));

            foreach (var paragraph in tagged.Concat(headerZone))
            {
                var issued = Read(paragraph);
                if (issued.Kind != IssuedDateKind.Unknown) return issued;
            }
            return IssuedDate.Unknown;
        }

        internal static IssuedDate Read(LocalParagraphSnapshot paragraph)
        {
            var words = VietnameseDateExtractor.Find(paragraph.Text)
                .FirstOrDefault(item => item.Kind == DateMentionKind.Words);
            if (words != null)
                return words.Date.HasValue ? IssuedDate.KnownOn(words.Date.Value, paragraph.Index) : IssuedDate.Unknown;
            var blank = BlankDate.Match(paragraph.Text);
            int year;
            if (blank.Success && int.TryParse(blank.Groups["year"].Value, out year) && year >= 1900 && year <= 2100)
                return IssuedDate.YearOnlyIn(year, paragraph.Index);
            return IssuedDate.Unknown;
        }
    }
}
