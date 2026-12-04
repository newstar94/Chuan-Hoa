using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ChuanHoa.Client.Core.Scanning
{
    /// <summary>"Nghị định số 30/2020/NĐ-CP ngày 05/3/2020": type, code and the date bound to the code.</summary>
    public sealed class CitationMention
    {
        public CitationMention(int index, int length, string typeName, string code, DateMention? issuedOn)
        {
            Index = index; Length = length; TypeName = typeName; Code = code; IssuedOn = issuedOn;
        }

        public int Index { get; }
        public int Length { get; }
        /// <summary>End of the citation including its bound date, if any.</summary>
        public int End => IssuedOn != null ? Math.Max(Index + Length, IssuedOn.End) : Index + Length;
        public string TypeName { get; }
        public string Code { get; }
        /// <summary>
        /// The issuing date written directly after the code ("…/NĐ-CP ngày …",
        /// "…/QĐ-UBND, ban hành ngày …"). A date further away (an effective date, a
        /// deadline) is never bound, so it cannot be mistaken for the issuing date.
        /// </summary>
        public DateMention? IssuedOn { get; }
    }

    public static class LegalCitationExtractor
    {
        // Same vocabulary and code shape as the ND30-PL1-M2-K6B citation detector.
        private static readonly Regex Citation = new Regex(
            @"(?<type>" + VietnameseLegalDocumentVocabulary.RegexAlternation + @")(?<so>\s+số)?\s+(?<code>\d+[\wĐđ/-]+)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(200));

        private static readonly Regex BoundDatePrefix = new Regex(
            @"^\s*,?\s*(?:được\s+)?(?:ban\s+hành\s+)?(?=ngày\b)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        private static readonly Regex NgayWord = new Regex(@"^ngày\s+",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
            TimeSpan.FromMilliseconds(100));

        public static IReadOnlyList<CitationMention> Find(string text)
        {
            if (string.IsNullOrEmpty(text)) return Array.Empty<CitationMention>();
            var dates = VietnameseDateExtractor.Find(text);
            var result = new List<CitationMention>();
            foreach (Match match in Citation.Matches(text))
            {
                var code = match.Groups["code"].Value.TrimEnd('-', '/');
                if (code.IndexOf('/') < 0) continue; // a bare number is not a document code
                var codeEnd = match.Groups["code"].Index + code.Length;
                result.Add(new CitationMention(match.Index, codeEnd - match.Index,
                    CollapseSpaces(match.Groups["type"].Value), code, BoundDate(text, codeEnd, dates)));
            }
            return result;
        }

        private static DateMention? BoundDate(string text, int codeEnd, IReadOnlyList<DateMention> dates)
        {
            var prefix = BoundDatePrefix.Match(text.Substring(codeEnd));
            if (!prefix.Success) return null;
            var position = codeEnd + prefix.Length;
            var words = dates.FirstOrDefault(item => item.Kind == DateMentionKind.Words && item.Index == position);
            if (words != null) return words;
            var ngay = NgayWord.Match(text.Substring(position));
            if (!ngay.Success) return null;
            return dates.FirstOrDefault(item => item.Kind == DateMentionKind.Numeric && item.Index == position + ngay.Length);
        }

        private static string CollapseSpaces(string value) => Regex.Replace(value ?? string.Empty, @"\s+", " ").Trim();
    }
}
