using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace ChuanHoa.Client.Core.Scanning
{
    /// <summary>
    /// Small, deterministic Vietnamese word checker backed by the signed rule pack.
    /// It deliberately checks individual Vietnamese syllables; contextual real-word
    /// mistakes remain the responsibility of the correction phrase list.
    /// </summary>
    public sealed class VietnameseLexiconSpellChecker
    {
        private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        private readonly HashSet<string> _words;
        private readonly Dictionary<int, string[]> _wordsByLength;
        private HashSet<string>? _unaccentedWords;

        public VietnameseLexiconSpellChecker(IEnumerable<string> words)
        {
            if (words == null) throw new ArgumentNullException(nameof(words));
            _words = new HashSet<string>(words
                .Where(item => !string.IsNullOrWhiteSpace(item))
                .Select(Normalize), StringComparer.OrdinalIgnoreCase);
            _wordsByLength = _words
                .GroupBy(item => item.Length)
                .ToDictionary(group => group.Key, group => group.ToArray());
        }

        public int Count => _words.Count;

        public bool IsKnown(string word)
        {
            return !string.IsNullOrWhiteSpace(word) && _words.Contains(Normalize(word));
        }

        /// <summary>
        /// True when <paramref name="word"/> is a lexicon word typed without its
        /// diacritics ("khong" for "không"): Vietnamese, not a foreign term.
        /// </summary>
        public bool IsUnaccentedVietnamese(string word)
        {
            if (string.IsNullOrWhiteSpace(word)) return false;
            _unaccentedWords ??= new HashSet<string>(_words.Select(RemoveDiacritics), StringComparer.Ordinal);
            return _unaccentedWords.Contains(RemoveDiacritics(Normalize(word)));
        }

        /// <summary>
        /// Returns a correction only when one candidate is strictly better than every
        /// other candidate. This is safe enough for 1-Click; ambiguous words stay as
        /// comments for the user instead of being changed automatically.
        /// </summary>
        public string? FindDeterministicCorrection(string word)
        {
            if (string.IsNullOrWhiteSpace(word)) return null;
            var lookalike = FindLookalikeCorrection(word);
            if (lookalike != null) return lookalike;
            if (IsKnown(word)) return null;
            // A hyphenated or alphanumeric term ("x-quang", "COVID-19", "E-HSDT") is
            // a compound the syllable lexicon cannot judge: an edit distance of 2
            // turned "x-quang" into "quang" and silently deleted the "x-".
            if (word.Any(character => !char.IsLetter(character))) return null;
            var normalized = Normalize(word);
            var maximumDistance = normalized.Length >= 7 ? 2 : 1;
            string? best = null;
            var bestDistance = maximumDistance + 1;
            var bestCount = 0;
            for (var length = Math.Max(1, normalized.Length - maximumDistance);
                 length <= normalized.Length + maximumDistance;
                 length++)
            {
                string[] candidates;
                if (!_wordsByLength.TryGetValue(length, out candidates)) continue;
                foreach (var candidate in candidates)
                {
                    var distance = Distance(normalized, candidate, Math.Min(bestDistance, maximumDistance));
                    if (distance > maximumDistance) continue;
                    if (distance < bestDistance)
                    {
                        best = candidate;
                        bestDistance = distance;
                        bestCount = 1;
                    }
                    else if (distance == bestDistance)
                    {
                        bestCount++;
                    }
                }
            }
            return bestCount == 1 ? ApplyCase(word, best!) : null;
        }

        /// <summary>
        /// Returns the word with Latin Eth (Ð/ð) replaced by Đ/đ when that yields a
        /// lexicon word or an upper-case abbreviation (ÐHQG). The replacement keeps
        /// length and case, so it is safe for 1-Click.
        /// </summary>
        public string? FindLookalikeCorrection(string word)
        {
            if (!ChuanHoa.Client.Core.Text.VietnameseLookalikeLetters.ContainsEth(word)) return null;
            var folded = ChuanHoa.Client.Core.Text.VietnameseLookalikeLetters.FoldEth(word);
            if (IsKnown(folded)) return folded;
            var letters = folded.Where(char.IsLetter).ToArray();
            return letters.Length > 1 && letters.All(char.IsUpper) ? folded : null;
        }

        /// <summary>
        /// Vietnamese-aware ranking used only for suggestions. A suggestion is
        /// returned when the best candidate is below the conservative threshold and
        /// separated from the runner-up; it never performs an automatic replacement.
        /// </summary>
        public string? FindPhoneticSuggestion(string word)
        {
            if (string.IsNullOrWhiteSpace(word) || IsKnown(word)) return null;
            var normalized = Normalize(word);
            var candidates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var alternate in ChuanHoa.Client.Core.Lexicon.VietnameseConfusionSets.GeneratePhoneticAlternates(normalized))
                if (_words.Contains(alternate)) candidates.Add(alternate);
            if (candidates.Count != 1) return null;
            return ApplyCase(word, candidates.Single());
        }

        private static string Normalize(string value) =>
            value.Normalize(NormalizationForm.FormC).ToLower(Vietnamese);

        private static string RemoveDiacritics(string value)
        {
            var builder = new StringBuilder(value.Length);
            foreach (var character in value.Normalize(NormalizationForm.FormD))
            {
                if (CharUnicodeInfo.GetUnicodeCategory(character) == UnicodeCategory.NonSpacingMark) continue;
                builder.Append(character == 'đ' ? 'd' : character == 'Đ' ? 'D' : character);
            }
            return builder.ToString();
        }

        private static string ApplyCase(string source, string target)
        {
            if (source.All(character => !char.IsLetter(character) || char.IsUpper(character)))
                return target.ToUpper(Vietnamese);
            if (source.Length > 0 && char.IsUpper(source[0]))
                return char.ToUpper(target[0], Vietnamese) + target.Substring(1);
            return target;
        }

        private static int Distance(string left, string right, int cutoff)
        {
            if (Math.Abs(left.Length - right.Length) > cutoff) return cutoff + 1;
            var previous = new int[right.Length + 1];
            var current = new int[right.Length + 1];
            for (var column = 0; column <= right.Length; column++) previous[column] = column;
            for (var row = 1; row <= left.Length; row++)
            {
                current[0] = row;
                var minimum = current[0];
                for (var column = 1; column <= right.Length; column++)
                {
                    var substitution = previous[column - 1] +
                        (left[row - 1] == right[column - 1] ? 0 : 1);
                    current[column] = Math.Min(Math.Min(previous[column] + 1, current[column - 1] + 1),
                        substitution);
                    minimum = Math.Min(minimum, current[column]);
                }
                if (minimum > cutoff) return cutoff + 1;
                var swap = previous;
                previous = current;
                current = swap;
            }
            return previous[right.Length];
        }
    }
}
