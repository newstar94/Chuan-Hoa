using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace ChuanHoa.Client.Core.Scanning
{
    public enum ParsedNumberKind
    {
        NotNumber = 0,
        Empty = 1,
        /// <summary>"-", "–", "x": an explicit "nothing" that counts as zero in a sum.</summary>
        Dash = 2,
        /// <summary>"1,250" or "1.25": readable two ways, so the whole column is skipped.</summary>
        Ambiguous = 3,
        Number = 4
    }

    public struct ParsedNumber
    {
        public ParsedNumber(ParsedNumberKind kind, decimal value = 0m, int decimals = 0)
        {
            Kind = kind; Value = value; Decimals = decimals;
        }

        public ParsedNumberKind Kind { get; }
        public decimal Value { get; }
        public int Decimals { get; }
        public bool IsNumber => Kind == ParsedNumberKind.Number;
    }

    /// <summary>
    /// Vietnamese number notation: "." groups thousands, "," marks decimals
    /// ("1.250.000", "62,5"). Anything that could be read in another notation is
    /// <see cref="ParsedNumberKind.Ambiguous"/> rather than guessed.
    /// </summary>
    public static class VietnameseNumberParser
    {
        private static readonly Regex Grouped = Rx(@"^(?<int>\d{1,3}(?:\.\d{3})+)(?:,(?<dec>\d+))?$");
        private static readonly Regex Plain = Rx(@"^(?<int>\d+)(?:,(?<dec>\d+))?$");
        private static readonly Regex DotDecimal = Rx(@"^\d+\.\d+$");

        public static ParsedNumber Parse(string? text)
        {
            var value = Clean(text);
            if (value.Length == 0) return new ParsedNumber(ParsedNumberKind.Empty);
            if (value == "-" || value == "–" || value == "—" || value == "x" || value == "X")
                return new ParsedNumber(ParsedNumberKind.Dash);

            var negative = false;
            if (value.StartsWith("-", StringComparison.Ordinal) && value.Length > 1 && char.IsDigit(value[1]))
            {
                negative = true;
                value = value.Substring(1);
            }

            var grouped = Grouped.Match(value);
            if (grouped.Success)
                return Build(grouped.Groups["int"].Value.Replace(".", string.Empty), grouped.Groups["dec"].Value, negative);

            var plain = Plain.Match(value);
            if (plain.Success)
            {
                var integerPart = plain.Groups["int"].Value;
                var decimals = plain.Groups["dec"].Value;
                // "1,250" is 1,25 in Vietnamese but 1250 in English notation.
                if (decimals.Length == 3 && integerPart.Length <= 3)
                    return new ParsedNumber(ParsedNumberKind.Ambiguous);
                return Build(integerPart, decimals, negative);
            }

            // "1.25": a Vietnamese writer groups thousands in threes, so a dot
            // followed by other than three digits reads as an English decimal.
            if (DotDecimal.IsMatch(value)) return new ParsedNumber(ParsedNumberKind.Ambiguous);
            return new ParsedNumber(ParsedNumberKind.NotNumber);
        }

        /// <summary>"95%", "62,5 %": the number before a trailing percent sign.</summary>
        public static ParsedNumber ParsePercent(string? text)
        {
            var value = Clean(text);
            if (!value.EndsWith("%", StringComparison.Ordinal)) return Parse(value);
            return Parse(value.Substring(0, value.Length - 1));
        }

        private static ParsedNumber Build(string integerPart, string decimals, bool negative)
        {
            decimal result;
            var normalized = decimals.Length > 0 ? integerPart + "." + decimals : integerPart;
            if (!decimal.TryParse(normalized, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out result))
                return new ParsedNumber(ParsedNumberKind.NotNumber);
            return new ParsedNumber(ParsedNumberKind.Number, negative ? -result : result, decimals.Length);
        }

        private static string Clean(string? text)
        {
            var value = (text ?? string.Empty).Replace(' ', ' ').Trim().TrimEnd('\r', '\a', '\n').Trim();
            // "1 250 000": spaces between digit groups.
            return Regex.Replace(value, @"(?<=\d)\s+(?=\d{3}(?!\d))", ".");
        }

        private static Regex Rx(string pattern) =>
            new Regex(pattern, RegexOptions.CultureInvariant | RegexOptions.Compiled, TimeSpan.FromMilliseconds(100));
    }
}
