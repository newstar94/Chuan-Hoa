using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Rules;

namespace ChuanHoa.Client.Core.Scanning
{
    public sealed class ContentReviewScanOutcome
    {
        public ContentReviewScanOutcome(IReadOnlyList<AnnotationFinding> findings,
            IReadOnlyList<string> notEvaluatedRuleCodes, ContentReviewAdvisoryProfile profile)
        {
            Findings = findings ?? Array.Empty<AnnotationFinding>();
            NotEvaluatedRuleCodes = notEvaluatedRuleCodes ?? Array.Empty<string>();
            Profile = profile ?? throw new ArgumentNullException(nameof(profile));
        }

        public IReadOnlyList<AnnotationFinding> Findings { get; }
        public IReadOnlyList<string> NotEvaluatedRuleCodes { get; }
        public ContentReviewAdvisoryProfile Profile { get; }
    }

    /// <summary>
    /// Report-only content review (CONTENT-*) and 2025 currency checks (CURRENCY-*).
    /// Every detector prefers a missed issue to a false report: when a fact it needs
    /// (the issuing date, an unambiguous number, a flat table) is not certain, it
    /// stays silent. Nothing here changes the document.
    /// </summary>
    public sealed class ContentReviewScanner
    {
        private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        private static readonly DateTime ReorganizationDate = new DateTime(2025, 7, 1);

        private static readonly Regex Weekday = Rx(
            @"(?<![\p{L}])(?:thứ\s+(?<n>hai|ba|tư|năm|sáu|bảy|2|3|4|5|6|7)|(?<sun>chủ\s+nhật))(?![\p{L}\d])", true);
        private static readonly Regex WeekdayGap = Rx(@"^[\s,(:\-–—]*(?:ngày\s*)?$", true);
        private static readonly Regex PrecedingWord = Rx(@"(?<word>\p{L}+)\s*$");
        private static readonly HashSet<string> OrdinalContextWords = new HashSet<string>(new[]
        {
            "lần", "kỳ", "khóa", "khoá", "phiên", "đợt", "vòng", "hạng", "bậc", "tầng", "lớp",
            "người", "giải", "năm", "tuần", "điều", "khoản", "mục", "phần", "chương", "bước", "thế"
        }, StringComparer.OrdinalIgnoreCase);

        private static readonly Regex YearRangeDash = Rx(
            @"(?<![\p{L}])(?:giai\s+đoạn|thời\s+kỳ|nhiệm\s+kỳ|từ\s+năm|niên\s+độ|năm\s+học)\s+(?<range>(?<a>(?:19|20)\d{2})\s*[-–—]\s*(?<b>(?:19|20)\d{2}))(?!\d)", true);
        private static readonly Regex YearRangeWords = Rx(
            @"(?<![\p{L}])(?<range>từ\s+năm\s+(?<a>(?:19|20)\d{2})\s+đến\s+(?:hết\s+)?(?:năm\s+)?(?<b>(?:19|20)\d{2}))(?!\d)", true);

        private static readonly Regex BasisStart = Rx(
            @"^\s*[-–+•]?\s*căn\s+cứ\s+(?<type>" + VietnameseLegalDocumentVocabulary.RegexAlternation + @")", true);

        private static readonly Regex DeadlineCue = Rx(
            @"(?:trước|chậm\s+nhất(?:\s+là)?|hạn\s+chót(?:\s+là)?|hạn\s+cuối(?:\s+là)?)" +
            @"(?:\s+\d{1,2}\s*(?:giờ|h)(?:\s*\d{1,2})?(?:\s*phút)?)?\s*,?\s*(?:ngày\s*)?$", true);
        private static readonly Regex PastMarker = Rx(@"(?<![\p{L}])(?:đã|đã\s+được)(?![\p{L}])", true);

        private static readonly Regex SalutationPrefix = Rx(@"^\s*kính\s+(?:gửi|trình)\s*:?", true);
        private static readonly Regex ParentheticalText = Rx(@"\([^()]*\)");

        private static readonly Regex TextPercent = Rx(
            @"(?<![\d.,/])(?<a>\d{1,3}(?:\.\d{3})+|\d+)\s*/\s*(?<b>\d{1,3}(?:\.\d{3})+|\d+)(?![\d/])\s*" +
            @"(?:\(\s*(?:(?:đạt|bằng|chiếm|tỷ\s+lệ|tỉ\s+lệ)\s+)?|,?\s*(?:đạt|bằng|chiếm)\s+(?:tỷ\s+lệ\s+|tỉ\s+lệ\s+)?|=\s*)" +
            @"(?<p>\d{1,3}(?:,\d{1,2})?)\s*%", true);

        private static readonly Regex TotalLabel = Rx(
            @"^(?:tổng\s+cộng|tổng\s+số|tổng|cộng|toàn\s+(?:tỉnh|thành\s+phố|xã|phường|ngành|đơn\s+vị|quốc))(?![\p{L}])", true);
        private static readonly Regex HierarchicalLabel = Rx(
            @"^(?:[IVXLC]+\.?(?:\s|$)|[A-ZĐ]\.(?:\s|$)|\d+\.\d+|[a-zđ]\)|[-–+•]|trong\s+đó|chia\s+ra|gồm|bao\s+gồm|cộng(?![\p{L}])|tổng(?![\p{L}]))", true);
        private static readonly Regex ExcludedColumnHeader = Rx(
            @"(?<![\p{L}])(?:năm|mã|số\s+hiệu|stt|tt|thứ\s+tự|đơn\s+giá|giá|bình\s+quân|trung\s+bình|tỷ\s+lệ|tỉ\s+lệ|xếp\s+hạng|hạng|ghi\s+chú|điểm|ngày|tháng|điện\s+thoại|đơn\s+vị\s+tính|đvt)(?![\p{L}])|%", true);
        private static readonly Regex PercentColumnHeader = Rx(@"%|(?<![\p{L}])(?:tỷ\s+lệ|tỉ\s+lệ)(?![\p{L}])", true);

        private const string UpperWord = @"\p{Lu}[\p{L}]*";
        private const string ProperName = UpperWord + @"(?:\s+" + UpperWord + @"){0,3}";
        private static readonly Regex DistrictMention = Rx(
            @"(?<![\p{L}])(?<unit>[Hh]uyện|HUYỆN|[Qq]uận|QUẬN|[Tt]hị\s+xã|THỊ\s+XÃ|[Tt]hị\s+trấn|THỊ\s+TRẤN)\s+(?<name>" + ProperName + @"|\d{1,2}(?!\d))");
        private static readonly Regex CityMention = Rx(
            @"(?<![\p{L}])(?<unit>[Tt]hành\s+phố|THÀNH\s+PHỐ)\s+(?<name>" + ProperName + @")");
        private static readonly Regex ThreeLevelAddress = Rx(
            @"(?<![\p{L}])(?<cu>[Xx]ã|[Pp]hường|[Tt]hị\s+trấn)\s+(?<cn>" + ProperName + @"|\d{1,2})\s*,\s*" +
            @"(?<du>[Hh]uyện|[Qq]uận|[Tt]hị\s+xã|[Tt]hành\s+phố)\s+(?<dn>" + ProperName + @"|\d{1,2})\s*,\s*" +
            @"(?<pu>[Tt]ỉnh|[Tt]hành\s+phố)\s+(?<pn>" + ProperName + @")");
        private static readonly Regex HistoricalContext = Rx(
            @"\(\s*cũ\s*\)|(?<![\p{L}])cũ(?![\p{L}])|trước\s+(?:đây|khi|sắp\s+xếp|sáp\s+nhập|hợp\s+nhất)|nguyên\s+là|nay\s+là|" +
            @"sáp\s+nhập|hợp\s+nhất|sắp\s+xếp|kết\s+thúc\s+hoạt\s+động|trước\s+ngày\s+0?1[/.-]0?7[/.-]2025", true);
        private static readonly Regex QuotedSpan = Rx("[“\"][^”\"]{0,300}[”\"]");

        private static readonly object ProvincePatternLock = new object();
        private static IReadOnlyList<Tuple<HistoricalProvinceEntry, Regex>>? _provincePatterns;
        private static AdministrativeReferenceData? _provincePatternSource;

        private readonly Func<AdministrativeReferenceData> _reference;

        public ContentReviewScanner(AdministrativeReferenceData? reference = null)
        {
            _reference = reference != null ? (Func<AdministrativeReferenceData>)(() => reference)
                : () => AdministrativeReferenceData.Bundled;
        }

        public ContentReviewScanOutcome ScanDetailed(LocalScanSnapshot snapshot, LocalRulePack rules,
            IReadOnlyList<LogicalDocumentBlock> blocks, CancellationToken cancellationToken = default(CancellationToken))
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            if (rules == null) throw new ArgumentNullException(nameof(rules));
            var profile = rules.ContentReview;
            if (!profile.Enabled)
                return new ContentReviewScanOutcome(Array.Empty<AnnotationFinding>(), Array.Empty<string>(), profile);

            var context = new ScanContext(snapshot, rules, profile, blocks ?? Array.Empty<LogicalDocumentBlock>());
            var text = snapshot.Paragraphs
                .Where(p => string.Equals(p.StoryType, "wdMainTextStory", StringComparison.Ordinal) &&
                    !string.IsNullOrWhiteSpace(p.Text))
                .OrderBy(p => p.Index)
                .ToArray();

            foreach (var paragraph in text)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var dates = VietnameseDateExtractor.Find(paragraph.Text);
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.DateInvalid)) CheckImpossibleDates(context, paragraph, dates);
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.DateWeekday)) CheckWeekdays(context, paragraph, dates);
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.YearRange)) CheckYearRanges(context, paragraph);
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.TextPercent)) CheckTextPercent(context, paragraph, dates);
            }

            foreach (var block in context.Blocks)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var issued = IssuedDateResolver.Resolve(snapshot, block);
                if (issued.Kind != IssuedDateKind.Unknown) context.AnyIssuedDate = true;
                var paragraphs = text.Where(p => p.Index >= block.StartParagraphIndex && p.Index <= block.EndParagraphIndex).ToArray();
                if (issued.Kind == IssuedDateKind.Known)
                {
                    if (profile.IsRuleEnabled(ContentReviewRuleCodes.ReferenceAfterIssue))
                        CheckReferencesAfterIssue(context, block, paragraphs, issued.Date!.Value);
                    if (profile.IsRuleEnabled(ContentReviewRuleCodes.DeadlinePast))
                        CheckPastDeadlines(context, block, paragraphs, issued.Date!.Value);
                }
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.BasisOrder)) CheckBasisOrder(context, block, paragraphs);
                if (profile.IsRuleEnabled(ContentReviewRuleCodes.RecipientMismatch)) CheckRecipients(context, block, paragraphs);
                if (IsAfterReorganization(issued)) CheckCurrency(context, block, paragraphs, issued);
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (profile.IsRuleEnabled(ContentReviewRuleCodes.TableTotal) ||
                profile.IsRuleEnabled(ContentReviewRuleCodes.TablePercent))
                CheckTables(context);

            if (!context.AnyIssuedDate && context.Blocks.Any(b => b.IsAdministrative))
                foreach (var code in new[]
                    {
                        ContentReviewRuleCodes.ReferenceAfterIssue, ContentReviewRuleCodes.DeadlinePast,
                        ContentReviewRuleCodes.DistrictLevel, ContentReviewRuleCodes.FormerProvince,
                        ContentReviewRuleCodes.ThreeLevelAddress
                    })
                    if (profile.IsRuleEnabled(code)) context.NotEvaluated.Add(code);

            return new ContentReviewScanOutcome(context.Findings,
                context.NotEvaluated.OrderBy(code => code, StringComparer.Ordinal).ToArray(), profile);
        }

        // ---------------------------------------------------------------- dates

        private static void CheckImpossibleDates(ScanContext context, LocalParagraphSnapshot paragraph,
            IReadOnlyList<DateMention> dates)
        {
            foreach (var date in dates.Where(d => d.IsImpossibleDay))
            {
                var days = DateTime.DaysInMonth(date.Year, date.Month);
                context.Span(ContentReviewRuleCodes.DateInvalid, "Error", paragraph, date.Index, date.Length,
                    "Ngày " + date.Day + "/" + date.Month + "/" + date.Year + " không tồn tại.",
                    "Kiểm tra lại ngày; tháng " + date.Month.ToString("00", CultureInfo.InvariantCulture) + "/" +
                    date.Year + " chỉ có " + days + " ngày.");
            }
        }

        private static void CheckWeekdays(ScanContext context, LocalParagraphSnapshot paragraph,
            IReadOnlyList<DateMention> dates)
        {
            var text = paragraph.Text;
            foreach (Match match in Weekday.Matches(text))
            {
                var before = PrecedingWord.Match(text.Substring(0, match.Index));
                if (before.Success && OrdinalContextWords.Contains(before.Groups["word"].Value)) continue;
                var maxGap = context.Profile.Thresholds.WeekdayMaxGapCharacters;
                var date = dates.FirstOrDefault(d => d.Index >= match.Index + match.Length &&
                    d.Index - (match.Index + match.Length) <= maxGap &&
                    WeekdayGap.IsMatch(text.Substring(match.Index + match.Length, d.Index - (match.Index + match.Length))));
                if (date == null || !date.IsCalendarDate) continue;
                var written = match.Groups["sun"].Success ? DayOfWeek.Sunday : WrittenWeekday(match.Groups["n"].Value);
                var actual = date.Date!.Value.DayOfWeek;
                if (written == actual) continue;
                context.Span(ContentReviewRuleCodes.DateWeekday, "Error", paragraph, match.Index,
                    date.End - match.Index,
                    "Ngày " + Display(date.Date.Value) + " là " + WeekdayName(actual) + ", không phải " +
                    WeekdayName(written) + ".",
                    "Sửa thành “" + WeekdayName(actual) + "” hoặc kiểm tra lại ngày.");
            }
        }

        private static DayOfWeek WrittenWeekday(string value)
        {
            switch (value.ToLower(Vietnamese))
            {
                case "hai": case "2": return DayOfWeek.Monday;
                case "ba": case "3": return DayOfWeek.Tuesday;
                case "tư": case "4": return DayOfWeek.Wednesday;
                case "năm": case "5": return DayOfWeek.Thursday;
                case "sáu": case "6": return DayOfWeek.Friday;
                default: return DayOfWeek.Saturday;
            }
        }

        private static string WeekdayName(DayOfWeek day)
        {
            switch (day)
            {
                case DayOfWeek.Monday: return "thứ Hai";
                case DayOfWeek.Tuesday: return "thứ Ba";
                case DayOfWeek.Wednesday: return "thứ Tư";
                case DayOfWeek.Thursday: return "thứ Năm";
                case DayOfWeek.Friday: return "thứ Sáu";
                case DayOfWeek.Saturday: return "thứ Bảy";
                default: return "Chủ nhật";
            }
        }

        private static void CheckYearRanges(ScanContext context, LocalParagraphSnapshot paragraph)
        {
            foreach (var regex in new[] { YearRangeDash, YearRangeWords })
            foreach (Match match in regex.Matches(paragraph.Text))
            {
                var a = int.Parse(match.Groups["a"].Value, CultureInfo.InvariantCulture);
                var b = int.Parse(match.Groups["b"].Value, CultureInfo.InvariantCulture);
                if (a <= b) continue;
                var range = match.Groups["range"];
                context.Span(ContentReviewRuleCodes.YearRange, "Warning", paragraph, range.Index, range.Length,
                    "Khoảng năm ngược: năm đầu " + a + " lớn hơn năm sau " + b + ".",
                    "Ghi năm đầu nhỏ hơn năm sau, ví dụ “" + b + " - " + a + "”.");
            }
        }

        // ---------------------------------------------------------------- references and deadlines

        private static void CheckReferencesAfterIssue(ScanContext context, LogicalDocumentBlock block,
            IEnumerable<LocalParagraphSnapshot> paragraphs, DateTime issued)
        {
            foreach (var paragraph in paragraphs)
            {
                var role = context.Role(block, paragraph);
                if (role == "codeNumber" || role == "placeAndIssuedDate") continue;
                foreach (var citation in LegalCitationExtractor.Find(paragraph.Text))
                {
                    var cited = citation.IssuedOn?.Date;
                    if (!cited.HasValue || cited.Value <= issued) continue;
                    context.Span(ContentReviewRuleCodes.ReferenceAfterIssue, "Warning", paragraph, citation.Index,
                        citation.End - citation.Index,
                        "Văn bản được viện dẫn ghi ngày " + Display(cited.Value) + ", sau ngày ban hành " +
                        Display(issued) + " của văn bản này.",
                        "Kiểm tra lại ngày của văn bản được viện dẫn hoặc ngày ban hành.");
                }
            }
        }

        private static void CheckPastDeadlines(ScanContext context, LogicalDocumentBlock block,
            IEnumerable<LocalParagraphSnapshot> paragraphs, DateTime issued)
        {
            // Reports and minutes narrate what already happened; their dates are not deadlines.
            if (block.DocumentTypeCode == LocalDocumentTypeCodes.Report ||
                block.DocumentTypeCode == LocalDocumentTypeCodes.Minutes) return;
            foreach (var paragraph in paragraphs)
            {
                var role = context.Role(block, paragraph);
                if (role == "legalBasis" || role == "codeNumber" || role == "placeAndIssuedDate" ||
                    role.StartsWith("recipient", StringComparison.Ordinal)) continue;
                var text = paragraph.Text;
                var citations = LegalCitationExtractor.Find(text);
                foreach (var date in VietnameseDateExtractor.Find(text))
                {
                    if (!date.IsCalendarDate || date.Date!.Value >= issued) continue;
                    if (citations.Any(c => c.IssuedOn != null && c.IssuedOn.Index == date.Index)) continue;
                    var start = Math.Max(0, date.Index - 40);
                    var before = text.Substring(start, date.Index - start);
                    var cue = DeadlineCue.Match(before);
                    if (!cue.Success) continue;
                    var clauseStart = Math.Max(0, start + cue.Index - 60);
                    var clause = text.Substring(clauseStart, start + cue.Index - clauseStart);
                    var sentenceBreak = Math.Max(clause.LastIndexOf('.'), clause.LastIndexOf(';'));
                    if (sentenceBreak >= 0) clause = clause.Substring(sentenceBreak + 1);
                    if (PastMarker.IsMatch(clause)) continue;
                    context.Span(ContentReviewRuleCodes.DeadlinePast, "Warning", paragraph, date.Index, date.Length,
                        "Thời hạn " + Display(date.Date.Value) + " sớm hơn ngày ban hành " + Display(issued) + ".",
                        "Kiểm tra lại thời hạn; thời hạn phải sau ngày ban hành văn bản.");
                }
            }
        }

        private static void CheckBasisOrder(ScanContext context, LogicalDocumentBlock block,
            IEnumerable<LocalParagraphSnapshot> paragraphs)
        {
            if (IsParty(context.Snapshot, block)) return;
            var strongestLaterThan = (Rank: -1, Type: string.Empty);
            foreach (var paragraph in paragraphs.Where(p => context.Role(block, p) == "legalBasis"))
            {
                var match = BasisStart.Match(paragraph.Text);
                if (!match.Success) continue;
                var type = Regex.Replace(match.Groups["type"].Value, @"\s+", " ");
                var rank = LegalForceRank(type, paragraph.Text);
                if (!rank.HasValue) continue;
                if (strongestLaterThan.Rank > rank.Value)
                {
                    context.Paragraph(ContentReviewRuleCodes.BasisOrder, "Warning", paragraph,
                        "Căn cứ " + type.ToLower(Vietnamese) + " đứng sau căn cứ " +
                        strongestLaterThan.Type.ToLower(Vietnamese) + " có hiệu lực pháp lý thấp hơn.",
                        "Xếp căn cứ theo thứ bậc hiệu lực: Hiến pháp, luật, pháp lệnh, nghị định, " +
                        "quyết định của Thủ tướng Chính phủ, thông tư.");
                    continue;
                }
                if (rank.Value > strongestLaterThan.Rank) strongestLaterThan = (rank.Value, type);
            }
        }

        private static int? LegalForceRank(string type, string text)
        {
            var value = type.ToLower(Vietnamese);
            if (value == "hiến pháp") return 0;
            if (value == "luật" || value == "bộ luật") return 1;
            if (value == "nghị quyết")
            {
                if (Contains(text, "Ủy ban Thường vụ Quốc hội") || Contains(text, "Uỷ ban Thường vụ Quốc hội")) return 2;
                return Contains(text, "Quốc hội") ? 1 : (int?)null;
            }
            if (value == "pháp lệnh") return 2;
            if (value == "nghị định") return 3;
            if (value == "quyết định") return Contains(text, "Thủ tướng Chính phủ") ? 4 : (int?)null;
            if (value == "thông tư" || value == "thông tư liên tịch") return 5;
            return null;
        }

        private static void CheckRecipients(ScanContext context, LogicalDocumentBlock block,
            IReadOnlyList<LocalParagraphSnapshot> paragraphs)
        {
            var salutation = new List<string>();
            LocalParagraphSnapshot? label = null;
            var listed = new List<string>();
            foreach (var paragraph in paragraphs)
            {
                var role = context.Role(block, paragraph);
                if (role == "recipientSalutation" || role == "recipientSalutationInline")
                    salutation.AddRange(SplitRecipients(SalutationPrefix.Replace(paragraph.Text, string.Empty)));
                else if (role == "recipientSalutationList")
                    salutation.AddRange(SplitRecipients(paragraph.Text));
                else if (role == "recipientLabel" && label == null)
                {
                    label = paragraph;
                    var inline = Regex.Replace(paragraph.Text, @"^\s*nơi\s+nhận\s*:?", string.Empty, RegexOptions.IgnoreCase);
                    listed.AddRange(SplitRecipients(inline));
                }
                else if (role == "recipientList")
                    listed.AddRange(SplitRecipients(paragraph.Text));
            }
            if (label == null || salutation.Count == 0 || listed.Count == 0) return;
            if (listed.Any(item => item.StartsWith("như trên", StringComparison.Ordinal))) return;
            var missing = salutation.Where(name => name.Length >= 4 &&
                !listed.Any(item => item.Contains(name) || (item.Length >= 4 && name.Contains(item)))).ToArray();
            if (missing.Length == 0) return;
            context.Paragraph(ContentReviewRuleCodes.RecipientMismatch, "Warning", label,
                "Nơi nhận chưa có “- Như trên;” và chưa có: " + string.Join("; ", missing.Take(3)) +
                (missing.Length > 3 ? "…" : string.Empty) + ".",
                "Thêm “- Như trên;” vào đầu danh sách Nơi nhận.");
        }

        private static IEnumerable<string> SplitRecipients(string text)
        {
            foreach (var part in (text ?? string.Empty).Split(new[] { ';', '\r', '\n', '\v' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var value = ParentheticalText.Replace(part, " ");
                value = Regex.Replace(value, @"^\s*[-–+•]\s*", string.Empty);
                value = Regex.Replace(value, @"\s+", " ").Trim().TrimEnd('.', ',', ':', ';').Trim();
                if (value.Length > 0) yield return value.ToLower(Vietnamese).Normalize(NormalizationForm.FormC);
            }
        }

        // ---------------------------------------------------------------- numbers

        private static void CheckTextPercent(ScanContext context, LocalParagraphSnapshot paragraph,
            IReadOnlyList<DateMention> dates)
        {
            var text = paragraph.Text;
            var citations = LegalCitationExtractor.Find(text);
            foreach (Match match in TextPercent.Matches(text))
            {
                if (dates.Any(d => Overlaps(d.Index, d.End, match.Index, match.Index + match.Length)) ||
                    citations.Any(c => Overlaps(c.Index, c.End, match.Index, match.Index + match.Length))) continue;
                var a = VietnameseNumberParser.Parse(match.Groups["a"].Value);
                var b = VietnameseNumberParser.Parse(match.Groups["b"].Value);
                var p = VietnameseNumberParser.Parse(match.Groups["p"].Value);
                if (!a.IsNumber || !b.IsNumber || !p.IsNumber || b.Value <= 0 || a.Value > b.Value) continue;
                // "30/2020" style: a year or code, not a ratio.
                if (b.Value >= 1900 && b.Value <= 2100 && match.Groups["b"].Value.Length == 4) continue;
                var expected = a.Value * 100m / b.Value;
                if (PercentAgrees(expected, p)) continue;
                var shown = Math.Round(expected, Math.Max(p.Decimals, 1), MidpointRounding.AwayFromZero);
                context.Span(ContentReviewRuleCodes.TextPercent, "Error", paragraph, match.Index, match.Length,
                    match.Groups["a"].Value + "/" + match.Groups["b"].Value + " bằng " + FormatNumber(shown) +
                    "%, không phải " + match.Groups["p"].Value + "%.",
                    "Ghi đúng tỷ lệ " + FormatNumber(shown) + "% hoặc kiểm tra lại số liệu.");
            }
        }

        private static void CheckTables(ScanContext context)
        {
            var grids = TableGridBuilder.Build(context.Snapshot);
            if (grids.Count == 0) return;
            foreach (var grid in grids)
            {
                var model = TableModel.Create(grid, context.Profile.Thresholds.TableMinimumDataRows);
                if (model == null) continue;
                if (context.Profile.IsRuleEnabled(ContentReviewRuleCodes.TableTotal)) CheckTableTotals(context, model);
                if (context.Profile.IsRuleEnabled(ContentReviewRuleCodes.TablePercent)) CheckTablePercents(context, model);
            }
        }

        private static void CheckTableTotals(ScanContext context, TableModel model)
        {
            if (!model.TotalRow.HasValue) return;
            var total = model.TotalRow.Value;
            for (var column = 0; column < model.Grid.Columns; column++)
            {
                if (column == model.LabelColumn || model.IsExcludedColumn(column)) continue;
                var values = new List<ParsedNumber>();
                var usable = true;
                foreach (var row in model.DataRows)
                {
                    var cell = VietnameseNumberParser.Parse(model.Grid.Text(row, column));
                    if (cell.Kind == ParsedNumberKind.NotNumber || cell.Kind == ParsedNumberKind.Ambiguous) { usable = false; break; }
                    values.Add(cell);
                }
                if (!usable || values.Count(v => v.IsNumber) < 2) continue;
                if (IsIndexColumn(values)) continue;
                var totalCell = VietnameseNumberParser.Parse(model.Grid.Text(total, column));
                if (!totalCell.IsNumber) continue;
                var sum = values.Where(v => v.IsNumber).Sum(v => v.Value);
                var decimals = Math.Max(totalCell.Decimals, values.Max(v => v.Decimals));
                var tolerance = decimals == 0 ? 0m : 0.5m * Pow10(-decimals) * values.Count;
                if (Math.Abs(sum - totalCell.Value) <= tolerance) continue;
                var anchor = model.Grid.Anchor(total, column);
                if (anchor == null) continue;
                context.CellSpan(ContentReviewRuleCodes.TableTotal, "Error", anchor, model.Grid.Text(total, column),
                    "Dòng tổng ở cột “" + model.ColumnTitle(column) + "” ghi " + model.Grid.Text(total, column) +
                    " nhưng cộng các dòng được " + FormatNumber(Math.Round(sum, decimals)) + ".",
                    "Cộng lại các dòng hoặc sửa số liệu dòng tổng thành " + FormatNumber(Math.Round(sum, decimals)) + ".");
            }
        }

        private static void CheckTablePercents(ScanContext context, TableModel model)
        {
            var rows = model.DataRows.Concat(model.TotalRow.HasValue ? new[] { model.TotalRow.Value } : new int[0]).ToArray();
            var numericColumns = Enumerable.Range(0, model.Grid.Columns)
                .Where(c => c != model.LabelColumn && !model.IsExcludedColumn(c)).ToArray();
            for (var percentColumn = 0; percentColumn < model.Grid.Columns; percentColumn++)
            {
                if (percentColumn == model.LabelColumn || !PercentColumnHeader.IsMatch(model.ColumnTitle(percentColumn))) continue;
                Tuple<int, int>? bestPair = null;
                var bestMatches = 0;
                var bestTotal = 0;
                foreach (var numerator in numericColumns)
                foreach (var denominator in numericColumns)
                {
                    if (numerator == denominator) continue;
                    int matches = 0, total = 0, identical = 0;
                    foreach (var row in rows)
                    {
                        var p = VietnameseNumberParser.ParsePercent(model.Grid.Text(row, percentColumn));
                        var a = VietnameseNumberParser.Parse(model.Grid.Text(row, numerator));
                        var b = VietnameseNumberParser.Parse(model.Grid.Text(row, denominator));
                        if (!p.IsNumber || !a.IsNumber || !b.IsNumber || b.Value <= 0) continue;
                        total++;
                        if (a.Value == b.Value) identical++;
                        if (PercentAgrees(a.Value * 100m / b.Value, p)) matches++;
                    }
                    if (total == 0 || identical == total) continue;
                    if (matches > bestMatches) { bestMatches = matches; bestTotal = total; bestPair = Tuple.Create(numerator, denominator); }
                }
                if (bestPair == null || bestMatches < context.Profile.Thresholds.PercentMinimumMatchedRows ||
                    bestMatches < context.Profile.Thresholds.PercentMajorityMinimum * bestTotal || bestMatches == bestTotal) continue;
                foreach (var row in rows)
                {
                    var p = VietnameseNumberParser.ParsePercent(model.Grid.Text(row, percentColumn));
                    var a = VietnameseNumberParser.Parse(model.Grid.Text(row, bestPair.Item1));
                    var b = VietnameseNumberParser.Parse(model.Grid.Text(row, bestPair.Item2));
                    if (!p.IsNumber || !a.IsNumber || !b.IsNumber || b.Value <= 0) continue;
                    var expected = a.Value * 100m / b.Value;
                    if (PercentAgrees(expected, p)) continue;
                    var anchor = model.Grid.Anchor(row, percentColumn);
                    if (anchor == null) continue;
                    var shown = Math.Round(expected, Math.Max(p.Decimals, 1), MidpointRounding.AwayFromZero);
                    context.CellSpan(ContentReviewRuleCodes.TablePercent, "Warning", anchor,
                        model.Grid.Text(row, percentColumn),
                        "Tỷ lệ ghi " + model.Grid.Text(row, percentColumn) + " nhưng “" + model.ColumnTitle(bestPair.Item1) +
                        "” / “" + model.ColumnTitle(bestPair.Item2) + "” = " + FormatNumber(shown) + "%.",
                        "Ghi đúng tỷ lệ " + FormatNumber(shown) + "% hoặc kiểm tra lại số liệu dòng này.");
                }
            }
        }

        private static bool PercentAgrees(decimal expected, ParsedNumber written)
        {
            var step = Pow10(-written.Decimals);
            var rounded = Math.Round(expected, written.Decimals, MidpointRounding.AwayFromZero);
            var truncated = Math.Truncate(expected / step) * step;
            return Math.Abs(rounded - written.Value) < 0.0000001m || Math.Abs(truncated - written.Value) < 0.0000001m;
        }

        private static bool IsIndexColumn(IReadOnlyList<ParsedNumber> values)
        {
            var numbers = values.Where(v => v.IsNumber).Select(v => v.Value).ToArray();
            for (var i = 0; i < numbers.Length; i++) if (numbers[i] != i + 1) return false;
            return numbers.Length > 0;
        }

        // ---------------------------------------------------------------- 2025 currency

        private static bool IsAfterReorganization(IssuedDate issued) =>
            (issued.Kind == IssuedDateKind.Known && issued.Date!.Value >= ReorganizationDate) ||
            (issued.Kind == IssuedDateKind.YearOnly && issued.Year!.Value >= 2026);

        private void CheckCurrency(ScanContext context, LogicalDocumentBlock block,
            IEnumerable<LocalParagraphSnapshot> paragraphs, IssuedDate issued)
        {
            var profile = context.Profile;
            var district = profile.IsRuleEnabled(ContentReviewRuleCodes.DistrictLevel);
            var province = profile.IsRuleEnabled(ContentReviewRuleCodes.FormerProvince);
            var address = profile.IsRuleEnabled(ContentReviewRuleCodes.ThreeLevelAddress);
            if (!district && !province && !address) return;
            var reference = _reference();
            foreach (var paragraph in paragraphs)
            {
                if (context.Role(block, paragraph) == "legalBasis") continue;
                var text = paragraph.Text;
                var shielded = ShieldedSpans(text);
                var addressSpans = new List<Tuple<int, int>>();

                foreach (Match match in ThreeLevelAddress.Matches(text))
                {
                    addressSpans.Add(Tuple.Create(match.Index, match.Index + match.Length));
                    if (!address || IsShielded(text, match.Index, match.Length, shielded)) continue;
                    var commune = match.Groups["cu"].Value + " " + match.Groups["cn"].Value;
                    var provinceText = match.Groups["pu"].Value + " " + match.Groups["pn"].Value;
                    var exists = reference.CommuneExists(match.Groups["cn"].Value, match.Groups["pn"].Value);
                    context.Span(ContentReviewRuleCodes.ThreeLevelAddress, "Suggestion", paragraph, match.Index, match.Length,
                        "Địa chỉ còn ghi cấp huyện “" + match.Groups["du"].Value + " " + match.Groups["dn"].Value + "”.",
                        exists
                            ? "Ghi “" + commune + ", " + provinceText + "” (bỏ cấp huyện)."
                            : "Bỏ cấp huyện và kiểm tra tên xã, phường hiện hành của địa bàn này sau sắp xếp.");
                }

                if (district)
                {
                    foreach (var regex in new[] { DistrictMention, CityMention })
                    foreach (Match match in regex.Matches(text))
                    {
                        if (addressSpans.Any(s => match.Index >= s.Item1 && match.Index < s.Item2)) continue;
                        if (regex == CityMention && reference.CentrallyGovernedCityNames.Any(city =>
                                match.Groups["name"].Value.StartsWith(city, StringComparison.OrdinalIgnoreCase))) continue;
                        if (IsShielded(text, match.Index, match.Length, shielded)) continue;
                        context.Span(ContentReviewRuleCodes.DistrictLevel, "Warning", paragraph, match.Index, match.Length,
                            "“" + match.Value + "”: không còn đơn vị hành chính cấp huyện từ 01/7/2025.",
                            "Ghi theo đơn vị hành chính hiện hành (xã, phường; tỉnh, thành phố); nếu nhắc địa danh cũ, ghi rõ “(cũ)”.");
                    }
                }

                if (province)
                {
                    foreach (var pattern in ProvincePatterns(reference))
                    {
                        var entry = pattern.Item1;
                        var after = issued.Kind == IssuedDateKind.Known
                            ? issued.Date!.Value > entry.EffectiveTo
                            : issued.Year!.Value > entry.EffectiveTo.Year;
                        if (!after) continue;
                        foreach (Match match in pattern.Item2.Matches(text))
                        {
                            if (IsShielded(text, match.Index, match.Length, shielded)) continue;
                            context.Span(ContentReviewRuleCodes.FormerProvince, "Warning", paragraph, match.Index, match.Length,
                                "“" + match.Value + "” đã sáp nhập vào " + entry.SuccessorName + " từ " +
                                Display(entry.EffectiveTo.AddDays(1)) + ".",
                                "Ghi “" + entry.SuccessorName + "”; nếu nhắc địa danh cũ, ghi rõ “(cũ)”.");
                        }
                    }
                }
            }
        }

        private static IReadOnlyList<Tuple<HistoricalProvinceEntry, Regex>> ProvincePatterns(AdministrativeReferenceData reference)
        {
            lock (ProvincePatternLock)
            {
                if (_provincePatterns != null && ReferenceEquals(_provincePatternSource, reference)) return _provincePatterns;
                var active = new HashSet<string>(reference.Provinces.Select(p => p.ProperName), StringComparer.OrdinalIgnoreCase);
                _provincePatterns = reference.HistoricalProvinces
                    .Where(entry => entry.ProperName.Length > 0 && !active.Contains(entry.ProperName))
                    .Select(entry => Tuple.Create(entry, new Regex(
                        @"(?<![\p{L}])(?:tỉnh|TỈNH|Tỉnh)\s+" +
                        Regex.Escape(entry.ProperName).Replace(@"\ -\ ", @"\s*[-–]\s*").Replace(@"\ ", @"\s+") +
                        @"(?![\p{L}])",
                        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(200))))
                    .ToArray();
                _provincePatternSource = reference;
                return _provincePatterns;
            }
        }

        /// <summary>
        /// Spans where an old place name is legitimate: quotations and the tail of a
        /// citation of a document issued before the 2025 reorganization
        /// ("Quyết định số 12/QĐ-UBND ngày 05/3/2024 của UBND huyện X").
        /// </summary>
        private static IReadOnlyList<Tuple<int, int>> ShieldedSpans(string text)
        {
            var spans = new List<Tuple<int, int>>();
            foreach (Match quote in QuotedSpan.Matches(text)) spans.Add(Tuple.Create(quote.Index, quote.Index + quote.Length));
            foreach (var citation in LegalCitationExtractor.Find(text))
            {
                var date = citation.IssuedOn?.Date;
                if (date.HasValue && date.Value >= ReorganizationDate) continue;
                var end = citation.End;
                var stop = text.IndexOfAny(new[] { ';', '\r', '\n' }, end);
                var limit = Math.Min(text.Length, end + 120);
                spans.Add(Tuple.Create(citation.Index, stop >= 0 ? Math.Min(stop, limit) : limit));
            }
            return spans;
        }

        private static bool IsShielded(string text, int index, int length, IReadOnlyList<Tuple<int, int>> shielded)
        {
            if (shielded.Any(s => index >= s.Item1 && index < s.Item2)) return true;
            var start = Math.Max(0, index - 60);
            var end = Math.Min(text.Length, index + length + 60);
            return HistoricalContext.IsMatch(text.Substring(start, end - start));
        }

        // ---------------------------------------------------------------- helpers

        private static bool IsParty(LocalScanSnapshot snapshot, LogicalDocumentBlock block) =>
            (snapshot.RegimeCode ?? string.Empty).IndexOf("HD05", StringComparison.OrdinalIgnoreCase) >= 0 ||
            (snapshot.RegimeCode ?? string.Empty).IndexOf("PARTY", StringComparison.OrdinalIgnoreCase) >= 0 ||
            (snapshot.RegimeCode ?? string.Empty).IndexOf("DANG", StringComparison.OrdinalIgnoreCase) >= 0 ||
            block.Roles.Values.Any(role => string.Equals(role, "partyTitle", StringComparison.Ordinal));

        private static bool Contains(string text, string value) =>
            Vietnamese.CompareInfo.IndexOf(text ?? string.Empty, value, CompareOptions.IgnoreCase) >= 0;

        private static bool Overlaps(int aStart, int aEnd, int bStart, int bEnd) => aStart < bEnd && bStart < aEnd;

        private static string Display(DateTime date) => date.ToString("dd/MM/yyyy", CultureInfo.InvariantCulture);

        private static string FormatNumber(decimal value) =>
            value.ToString(value == Math.Truncate(value) ? "#,##0" : "#,##0.##", Vietnamese);

        private static decimal Pow10(int exponent)
        {
            var result = 1m;
            for (var i = 0; i < Math.Abs(exponent); i++) result = exponent < 0 ? result / 10m : result * 10m;
            return result;
        }

        private static Regex Rx(string pattern, bool ignoreCase = false) => new Regex(pattern,
            RegexOptions.CultureInvariant | RegexOptions.Compiled | (ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None),
            TimeSpan.FromMilliseconds(200));

        private sealed class ScanContext
        {
            private readonly HashSet<string> _ids = new HashSet<string>(StringComparer.Ordinal);

            public ScanContext(LocalScanSnapshot snapshot, LocalRulePack rules, ContentReviewAdvisoryProfile profile,
                IReadOnlyList<LogicalDocumentBlock> blocks)
            {
                Snapshot = snapshot; Rules = rules; Profile = profile; Blocks = blocks;
            }

            public LocalScanSnapshot Snapshot { get; }
            public LocalRulePack Rules { get; }
            public ContentReviewAdvisoryProfile Profile { get; }
            public IReadOnlyList<LogicalDocumentBlock> Blocks { get; }
            public List<AnnotationFinding> Findings { get; } = new List<AnnotationFinding>();
            public HashSet<string> NotEvaluated { get; } = new HashSet<string>(StringComparer.Ordinal);
            public bool AnyIssuedDate { get; set; }

            public string Role(LogicalDocumentBlock block, LocalParagraphSnapshot paragraph) =>
                block.Roles.TryGetValue(paragraph.Index, out var role) ? role ?? string.Empty : string.Empty;

            public void Span(string code, string severity, LocalParagraphSnapshot paragraph, int offset, int length,
                string issue, string expected)
            {
                var safeOffset = Math.Max(0, Math.Min(offset, paragraph.Text.Length));
                var safeLength = Math.Max(0, Math.Min(length, paragraph.Text.Length - safeOffset));
                if (safeLength == 0) return;
                Add(new AnnotationFinding(code + "-P" + paragraph.Index + "-C" + safeOffset, code, severity, issue, expected,
                    Citation(), Anchor(AnnotationAnchorKind.TextSpan, paragraph, safeOffset, safeLength,
                        paragraph.Text.Substring(safeOffset, safeLength))));
            }

            public void Paragraph(string code, string severity, LocalParagraphSnapshot paragraph, string issue, string expected) =>
                Add(new AnnotationFinding(code + "-P" + paragraph.Index, code, severity, issue, expected, Citation(),
                    Anchor(AnnotationAnchorKind.Paragraph, paragraph, null, null, string.Empty)));

            /// <summary>Anchors on the cell value inside its paragraph, or on the paragraph when the value is split.</summary>
            public void CellSpan(string code, string severity, LocalParagraphSnapshot paragraph, string value,
                string issue, string expected)
            {
                var index = string.IsNullOrEmpty(value) ? -1 : paragraph.Text.IndexOf(value, StringComparison.Ordinal);
                if (index >= 0) Span(code, severity, paragraph, index, value.Length, issue, expected);
                else Paragraph(code, severity, paragraph, issue, expected);
            }

            private void Add(AnnotationFinding finding)
            {
                if (_ids.Add(finding.FindingId)) Findings.Add(finding);
            }

            private string Citation() => "Gói quy tắc ký " + Rules.PackId + ", phiên bản " + Rules.Version;

            private static AnnotationAnchor Anchor(AnnotationAnchorKind kind, LocalParagraphSnapshot paragraph,
                int? offset, int? length, string expectedText) =>
                new AnnotationAnchor(kind, paragraph.StoryType, paragraph.Index, offset, length, expectedText,
                    paragraph.SectionIndex, paragraph.TableIndex, paragraph.RowIndex, paragraph.CellIndex);
        }

        /// <summary>The certain reading of a numeric table: header, data rows, at most one total row.</summary>
        private sealed class TableModel
        {
            private readonly string[] _titles;

            private TableModel(TableGrid grid, int labelColumn, IReadOnlyList<int> dataRows, int? totalRow, string[] titles)
            {
                Grid = grid; LabelColumn = labelColumn; DataRows = dataRows; TotalRow = totalRow; _titles = titles;
            }

            public TableGrid Grid { get; }
            public int LabelColumn { get; }
            public IReadOnlyList<int> DataRows { get; }
            public int? TotalRow { get; }
            public string ColumnTitle(int column) => _titles[column].Length > 0 ? _titles[column] : "cột " + (column + 1);
            public bool IsExcludedColumn(int column) => ExcludedColumnHeader.IsMatch(_titles[column]);

            public static TableModel? Create(TableGrid grid, int minimumDataRows)
            {
                if (grid.Rows < 3 || grid.Columns < 2) return null;
                var headerEnd = 0;
                while (headerEnd < grid.Rows && IsHeaderRow(grid, headerEnd)) headerEnd++;
                if (headerEnd == 0 || headerEnd >= grid.Rows) return null;

                var labelColumn = -1;
                for (var column = 0; column < Math.Min(3, grid.Columns) && labelColumn < 0; column++)
                {
                    var textCells = 0;
                    for (var row = headerEnd; row < grid.Rows; row++)
                        if (VietnameseNumberParser.Parse(grid.Text(row, column)).Kind == ParsedNumberKind.NotNumber) textCells++;
                    if (textCells * 2 > grid.Rows - headerEnd) labelColumn = column;
                }
                if (labelColumn < 0) return null;

                var totalRows = new List<int>();
                var dataRows = new List<int>();
                for (var row = headerEnd; row < grid.Rows; row++)
                {
                    var label = LabelOf(grid, row, labelColumn);
                    if (label.Length == 0 && Enumerable.Range(0, grid.Columns).All(c => grid.Text(row, c).Length == 0)) continue;
                    if (TotalLabel.IsMatch(label)) { totalRows.Add(row); continue; }
                    if (HierarchicalLabel.IsMatch(label)) return null;
                    if (totalRows.Count > 0) return null; // data after a total row: subtotals or notes
                    dataRows.Add(row);
                }
                if (totalRows.Count > 1 || dataRows.Count < minimumDataRows) return null;

                var titles = new string[grid.Columns];
                for (var column = 0; column < grid.Columns; column++)
                    titles[column] = string.Join(" ", Enumerable.Range(0, headerEnd).Select(r => grid.Text(r, column))
                        .Where(t => t.Length > 0)).Trim();
                return new TableModel(grid, labelColumn, dataRows, totalRows.Count == 1 ? totalRows[0] : (int?)null, titles);
            }

            private static string LabelOf(TableGrid grid, int row, int labelColumn)
            {
                // The label is the first textual cell up to the label column ("1 | Xã A" -> "Xã A").
                for (var column = 0; column <= labelColumn; column++)
                {
                    var value = grid.Text(row, column);
                    if (VietnameseNumberParser.Parse(value).Kind == ParsedNumberKind.NotNumber) return value;
                }
                return grid.Text(row, labelColumn);
            }

            private static bool IsHeaderRow(TableGrid grid, int row)
            {
                var numbers = 0;
                var sequential = true;
                var position = 0;
                for (var column = 0; column < grid.Columns; column++)
                {
                    var value = grid.Text(row, column);
                    if (value.Length == 0) continue;
                    var cleaned = value.Trim('(', ')', ' ');
                    var parsed = VietnameseNumberParser.Parse(cleaned);
                    if (parsed.IsNumber)
                    {
                        numbers++;
                        position++;
                        if (parsed.Value != position && parsed.Value != column + 1) sequential = false;
                    }
                    else if (!Regex.IsMatch(cleaned, @"^[A-ZĐ]$|^\d+\s*=\s*[\d+\-x*/ ]+$")) sequential = false;
                }
                // A header row has no numbers, or is the column index row "(1) (2) (3)".
                return numbers == 0 || sequential;
            }
        }
    }
}
