using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Lexicon;
using ChuanHoa.Client.Core.Rules;
using ChuanHoa.Client.Core.Text;

namespace ChuanHoa.Client.Core.Scanning
{
    public sealed class CanonicalFormatScanOutcome
    {
        public CanonicalFormatScanOutcome(IReadOnlyList<AnnotationFinding> findings,
            AcademicTypographyScanOutcome academicTypography,
            ContentReviewScanOutcome? contentReview = null)
        {
            Findings = findings ?? Array.Empty<AnnotationFinding>();
            AcademicTypography = academicTypography ?? throw new ArgumentNullException(nameof(academicTypography));
            ContentReview = contentReview ?? new ContentReviewScanOutcome(Array.Empty<AnnotationFinding>(),
                Array.Empty<string>(), ContentReviewAdvisoryProfile.NotConfigured());
        }

        public IReadOnlyList<AnnotationFinding> Findings { get; }
        public AcademicTypographyScanOutcome AcademicTypography { get; }
        public ContentReviewScanOutcome ContentReview { get; }
    }

    public sealed class CanonicalRuleScanner
    {
        private const double PointsPerMillimeter = 72d / 25.4d;
        private const double TolerancePoints = 1.1d;
        private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        private static readonly Regex CodeNumber = Rx(@"(?:^|[\r\n\v])\s*Số\s*(?<colon>:?)\s*(?<number>\d+(?:\.\d+)*)(?<separator>[^\p{L}\d]?)(?<notation>[^\r\n\v]*)$", true);
        private static readonly Regex PlaceDate = Rx(@"^\s*(?<place>[\p{L}][\p{L}\s.]{0,70}?)(?<comma>,?)\s+ngày\s+(?<day>\d{1,2})\s+tháng\s+(?<month>\d{1,2})\s+năm\s+(?<year>\d{4})\s*$", true);
        private static readonly Regex Article = Rx(@"^\s*Điều\s+(?<number>\d+)\s*\.?(?<title>.*)$", true);
        private static readonly Regex Clause = Rx(@"^\s*(?<number>\d+)\.\s+", false);
        private static readonly Regex Point = Rx(@"^\s*(?<letter>[a-zđ])\)\s+", true);
        private static readonly Regex Citation = Rx(@"(?<type>" + VietnameseLegalDocumentVocabulary.RegexAlternation + @")(?<so>\s+số)?\s+(?<code>\d+[\wĐđ/-]+)", true);
        private static readonly Regex AbbreviatedDate = Rx(@"ngày\s+(?<day>\d{1,2})[/.-](?<month>\d{1,2})[/.-](?<year>\d{4})", true);
        private static readonly Regex LegalBasisShortDate = Rx(@"\b(?<day>\d{1,2})[/.-](?<month>\d{1,2})[/.-](?<year>\d{4})\b", true);
        private static readonly Regex LeadingListMarkers = Rx(
            @"^\s*(?:(?:[-–—+•·▪◦‣⁃]\s+)|(?:\(\s*(?:\d+(?:\.\d+)*|[a-zđ])\s*\)\s*)|(?:(?:\d+(?:\.\d+)*|[a-zđ])[.)]\s+))+(?<letter>\p{L})",
            true);
        private const int RepeatedForeignTermMinimum = 3;
        private static readonly Regex UnitColumnHeaderRegex =Rx(@"^\s*(?:đơn\s+vị(?:\s+tính)?|đvt|đ\.v\.t\.?)\s*:?\s*$", true);
        private static readonly Regex MultipleWhitespaceRegex = Rx(@"[ \t]{2,}");
        private static readonly Regex WhitespaceBeforePunctuationRegex = Rx(@"[ \t]+(?=[,.;:!?])");
        private static readonly Regex RecipientOrAuthorityEndBoundaryRegex = Rx(@"^(?:Nơi\s+nhận\s*:|(?:TM\.|KT\.|TL\.|TUQ\.)\s*)", true);
        private static readonly Regex CodeNotationPartyRegex = Rx(@"^[\p{L}\d]+/[\p{L}\d-]+$");
        private static readonly Regex CodeNotationStateRegex = Rx(@"^[\p{L}\d-]+$");
        private static readonly Regex DashBulletPrefixRegex = Rx(@"^\s*[-–—]\s*");
        private static readonly Regex LawOrOrdinanceRegex = Rx(@"^(bộ\s+luật|luật|pháp\s+lệnh)$", true);
        private static readonly Regex FullDateInTextRegex = Rx(@"ngày\s+\d{1,2}\s+tháng\s+\d{1,2}\s+năm\s+\d{4}", true);
        private static readonly Regex SignerAuthorityPartyAbbrRegex = Rx(@"^\s*(?<abbr>t/m|k/t|t/l|q)\.?", true);
        private static readonly Regex SignerAuthorityStateAbbrRegex = Rx(@"^\s*(?<abbr>tm|kt|tl|tuq|q)\.", true);
        private static readonly Regex SalutationStartRegex = Rx(@"^\s*Kính\s+(gửi|trình)", true);
        private static readonly Regex AppendixNumberedRegex = Rx(@"^\s*Phụ\s+lục\s+(?:[IVXLCDM]+|\d+)\b", true);
        private static readonly Regex DateTrailingWordRegex = Rx(@"\bngày\s*$", true);
        private static readonly Regex SentenceStartLowerLetterRegex = Rx(@"[.!?]\s+(?<letter>\p{Ll})");
        private static readonly Regex AbbrPrefixExemptRegex = Rx(@"^(tm|kt|tl|tuq|q|ts|ths|pgs|gs|tp|p)\.", true);
        private static readonly Regex PersonNamePatternRegex = Rx(@"\b(?:ông|bà|anh|chị)\s+(?<name>\p{L}+(?:\s+\p{L}+){1,5})", true);
        private static readonly Regex AdministrativeUnitRomanRegex = Rx(@"\b(?<unit>quận|phường|xã|huyện)\s+(?<roman>[ivxlcdm]+)\b", true);
        private static readonly Regex StructureLevelHeadingRegex = Rx(@"\b(?<keyword>chương|phần|mục|tiểu\s+mục|phụ\s+lục)\s+(?:[IVXLCDM]+|\d+)", false);
        private static readonly Regex ArticleHeadingCheckRegex = Rx(@"Điều\s+\d+", true);
        private static readonly Regex ClauseOrPointRefRegex = Rx(@"\b(?<keyword>Khoản|Điểm)\s+(?:\d+|[a-zđ]\))", false);
        private static readonly Regex ParenthesizedShortDateRegex = Rx(@"\([^()]*\b\d{1,2}[/.-]\d{1,2}[/.-]\d{4}\b[^()]*\)");
        private static readonly Regex OfficialLetterSubjectPartyRegex = Rx(@"^\s*(?:về việc|V/v)\s+", false);
        private static readonly Regex OfficialLetterSubjectStateRegex = Rx(@"^\s*(?:V/v|Về việc)\s+", true);
        // Drafting placeholders left in the text: bracketed "[CẦN BỔ SUNG: ...]" or
        // "[Tên cơ quan]" notes, "???", mail-merge «Field»/<<Field>> and "<tên ...>"
        // slots. Dotted fill-in areas ("Số: .../QĐ-UBND") are authored form fields and
        // are deliberately not matched; neither are "[...]" elisions or "[1]" notes.
        private static readonly Regex DraftPlaceholderRegex = Rx(
            @"\[\s*(?:cần\s+bổ\s+sung|cần\s+điền|placeholder|todo|tbd)\b[^\[\]\r\n]{0,160}\]" +
            @"|\[\s*(?:tên|họ\s+(?:và\s+)?tên|ngày|số|địa\s+danh|địa\s+chỉ|chức\s+vụ|chức\s+danh|nội\s+dung|trích\s+yếu|nơi\s+nhận|cơ\s+quan|đơn\s+vị)\b[^\[\]\r\n]{0,60}\]" +
            @"|\?{3,}" +
            @"|<<[^<>\r\n]{1,60}>>" +
            @"|«[\p{L}\p{N}_]{1,40}»" +
            @"|<\p{L}[\p{L}\p{M} _]{0,58}\p{L}>", true);
        private static readonly object DynamicRegexCacheLock = new object();
        private static readonly Dictionary<string, Regex> DynamicRegexCache =
            new Dictionary<string, Regex>(StringComparer.Ordinal);
        private const int DynamicRegexCacheLimit = 512;
        private static readonly HashSet<string> AllowedForeignWords = new HashSet<string>(
            new[] { "email", "e-mail", "website", "online", "internet", "software", "hardware", "file", "link", "wifi" },
            StringComparer.OrdinalIgnoreCase);

        public static readonly IReadOnlyList<string> RegisteredRuleCodes = new[]
        {
            "LOCAL-TYPO-DICT", "LOCAL-TYPO-LEXICON", "LOCAL-TYPO-HIDDEN", "LOCAL-TYPO-PUNCT", "LOCAL-TYPO-SPACE", "LOCAL-TYPO-TELEX",
            "LOCAL-TYPO-PLACEHOLDER",
            "ND30-PL1-M1-K1", "ND30-PL1-M1-K3", "ND30-PL1-M1-K4-COLOR", "ND30-PL1-M1-K4-FONT", "ND30-PL1-M1-K7",
            "ND30-PL1-M2-K1-C", "ND30-PL1-M2-K1-QH", "ND30-PL1-M2-K1-TN", "ND30-PL1-M2-K1-TN-SEP",
            "ND30-PL1-M2-K2-ORG", "ND30-PL1-M2-K2-SUP", "ND30-PL1-M2-K3-ABBR", "ND30-PL1-M2-K3-CASE", "ND30-PL1-M2-K3-PAD",
            "ND30-PL1-M2-K1-TN-LINE", "ND30-PL1-M2-K2-ORG-LINE", "ND30-PL1-M2-K5A-SUBJ-LINE", "HD05-M1-TITLE-LINE",
            "ND30-PL1-M2-K3-PREFIX", "ND30-PL1-M2-K3-SEP", "ND30-PL1-M2-K3-SPACE", "ND30-PL1-M2-K4-CASE", "ND30-PL1-M2-K4-COMMA",
            "ND30-PL1-M2-K4-PAD", "ND30-PL1-M2-K4-STYLE", "ND30-PL1-M2-K5A-SUBJ", "ND30-PL1-M2-K5A-TYPE",
            "ND30-PL1-M2-K5B-SPACE", "ND30-PL1-M2-K5B-STYLE", "ND30-PL1-M2-K6A-PUNCT", "ND30-PL1-M2-K6A-STYLE",
            "ND30-PL1-M2-K6B-CITE", "ND30-PL1-M2-K6B-DATE", "ND30-PL1-M2-K6B-SO", "ND30-PL1-M2-K6D-ALPHABET",
            "ND30-PL1-M2-K6D-ARTICLE", "ND30-PL1-M2-K6D-CLAUSE", "ND30-PL1-M2-K6D-POINT", "ND30-PL1-M2-K6D-TITLE",
            "ND30-PL1-M2-K6E-ALIGN", "ND30-PL1-M2-K6E-DOTSLASH", "ND30-PL1-M2-K6E-INDENT", "ND30-PL1-M2-K6E-LINESPACING",
            "ND30-PL1-M2-K6E-SPACEAFTER", "ND30-PL1-M2-K7B-AUTH", "ND30-PL1-M2-K7D-STYLE", "ND30-PL1-M2-K9A-COLON",
            "ND30-PL1-M2-K9A-INLINE-END", "ND30-PL1-M2-K9A-LAYOUT", "ND30-PL1-M2-K9A-PUNCT", "ND30-PL1-M2-K9B-LABEL",
            "ND30-PL1-M2-K9B-LIST", "ND30-PL1-M3-K1A-NUM", "ND30-PL1-M3-K1A-REF",
            "ND30-PL1-M3-K1B", "ND30-PL1-M3-K1C", "ND30-PL1-M3-K1D", "ND30-PL1-MV-CT1", "ND30-PL2-M1",
            "ND30-PL2-M2-K1", "ND30-PL2-M3-K1A", "ND30-PL2-M3-K1B", "ND30-PL2-M3-K1C", "ND30-PL2-M3-K1D",
            "ND30-PL2-M3-K1E", "ND30-PL2-M4-K1A", "ND30-PL2-M4-K1B", "ND30-PL2-M5-K5", "ND30-PL2-M5-K7", "ND30-PL2-M5-K8A",
            // VBQPPL regime: Phụ lục I NĐ 187/2025/NĐ-CP (replaces Phụ lục I NĐ 78/2025/NĐ-CP).
            VbqpplMarginCode, VbqpplCodeNumberCode, VbqpplTypeNameCode, VbqpplPassageCode,
            VbqpplSignerCode, VbqpplLegalBasisCode
        };

        public const string VbqpplMarginCode = "ND187-PL1-I3-MARGIN";
        public const string VbqpplCodeNumberCode = "ND187-PL1-II3-CODE";
        public const string VbqpplTypeNameCode = "ND187-PL1-II4-TYPE";
        public const string VbqpplPassageCode = "ND187-PL1-II6C-PASSAGE";
        public const string VbqpplSignerCode = "ND187-PL1-II7-SIGNER";
        public const string VbqpplLegalBasisCode = "ND187-PL1-III1-BASIS";

        public static readonly IReadOnlyList<string> LatexRuleCodes = AcademicTypographyRuleCodes.All;

        public static readonly IReadOnlyList<string> ContentReviewCodes = ContentReviewRuleCodes.All;

        public static readonly IReadOnlyList<string> AllRegisteredRuleCodes =
            RegisteredRuleCodes.Concat(LatexRuleCodes).Concat(ContentReviewCodes).ToArray();

        private readonly DocumentRoleDetector _roleDetector = new DocumentRoleDetector();
        private readonly LatexTypographicScanner _latexScanner = new LatexTypographicScanner();
        private readonly ContentReviewScanner _contentScanner = new ContentReviewScanner();
        private readonly PersonalDictionaryManager _personalDictionary;

        public CanonicalRuleScanner(PersonalDictionaryManager? personalDictionary = null)
        {
            _personalDictionary = personalDictionary ?? PersonalDictionaryManager.Instance;
        }

        public IReadOnlyList<AnnotationFinding> ScanFormat(LocalScanSnapshot snapshot, LocalRulePack rules,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            return ScanFormatDetailed(snapshot, rules, cancellationToken).Findings;
        }

        public CanonicalFormatScanOutcome ScanFormatDetailed(LocalScanSnapshot snapshot, LocalRulePack rules,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            var findings = new List<AnnotationFinding>();
            cancellationToken.ThrowIfCancellationRequested();
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            // A manual regime wins; otherwise a year-bearing NQ-HĐND/QĐ-UBND notation
            // (Mẫu 17-20, Phụ lục III NĐ 187/2025/NĐ-CP) selects the VBQPPL regime.
            snapshot = snapshot.WithRegime(_roleDetector.ResolveRegime(snapshot));
            var blocks = _roleDetector.DetectBlocks(snapshot);
            var roles = MergeRoles(blocks);
            CheckPageSetup(findings, snapshot, rules);
            cancellationToken.ThrowIfCancellationRequested();
            CheckBodyTypography(findings, snapshot, rules, roles);
            cancellationToken.ThrowIfCancellationRequested();
            CheckComponents(findings, snapshot, rules, roles);
            CheckHeaderFontSizeTier(findings, snapshot, rules, blocks);
            CheckRequiredLineShapes(findings, snapshot, rules, roles);
            CheckTabSeparatedNationalHeader(findings, snapshot, rules, blocks);
            cancellationToken.ThrowIfCancellationRequested();
            CheckCodeNumber(findings, snapshot, rules, blocks);
            CheckPlaceDate(findings, snapshot, rules, roles, blocks);
            CheckTypeAndSubject(findings, snapshot, rules, roles);
            cancellationToken.ThrowIfCancellationRequested();
            CheckLegalBasisAndCitations(findings, snapshot, rules, roles);
            CheckStructure(findings, snapshot, rules, roles);
            cancellationToken.ThrowIfCancellationRequested();
            CheckSignerAndRecipients(findings, snapshot, rules, roles);
            if (VbqpplRegimePolicy.IsVbqppl(snapshot))
                CheckVbqpplDocument(findings, snapshot, rules, roles, blocks);
            CheckAppendices(findings, snapshot, rules, roles);
            CheckFontSizeConsistency(findings, snapshot, rules, roles);
            cancellationToken.ThrowIfCancellationRequested();
            var analysis = DerivedAnalysisContext.Create(snapshot, blocks, roles, new HeadingDetector());
            var academic = _latexScanner.ScanDetailed(snapshot, rules, analysis, cancellationToken);
            findings.AddRange(academic.Findings);
            cancellationToken.ThrowIfCancellationRequested();
            var content = _contentScanner.ScanDetailed(snapshot, rules, blocks, cancellationToken);
            findings.AddRange(content.Findings);
            return new CanonicalFormatScanOutcome(findings, academic, content);
        }

        public IReadOnlyList<AnnotationFinding> ScanSpelling(LocalScanSnapshot snapshot, LocalRulePack rules,
            CancellationToken cancellationToken = default(CancellationToken), Action? checkpoint = null)
        {
            var findings = new List<AnnotationFinding>();
            var paragraphs = Scannable(snapshot).ToArray();
            var roles = _roleDetector.Detect(snapshot);
            var lexicon = new VietnameseLexiconSpellChecker(rules.Lexicon);
            // The lexicon check reads each token in its context, including what the
            // document itself establishes: a column headed "Đơn vị tính", units the
            // text uses where only a unit can stand, and foreign terms it repeats.
            var tokens = paragraphs.Select(paragraph =>
                VietnameseWordTokenizer.TokenizeParagraph(paragraph.Text, paragraph.Index)).ToArray();
            var unitColumn = FindUnitColumnParagraphs(paragraphs);
            var documentVocabulary = CollectDocumentUnits(paragraphs, tokens, unitColumn);
            CollectRepeatedForeignTerms(documentVocabulary, tokens, lexicon);
            for (var paragraphIndex = 0; paragraphIndex < paragraphs.Length; paragraphIndex++)
            {
                checkpoint?.Invoke();
                var paragraph = paragraphs[paragraphIndex];
                cancellationToken.ThrowIfCancellationRequested();
                AddMatches(findings, paragraph, MultipleWhitespaceRegex, "LOCAL-TYPO-SPACE", "Có khoảng trắng thừa.", "Chỉ để một khoảng trắng.", rules);
                AddMatches(findings, paragraph, WhitespaceBeforePunctuationRegex, "LOCAL-TYPO-PUNCT", "Có khoảng trắng trước dấu câu.", "Xóa khoảng trắng trước dấu câu.", rules);
                CheckHiddenCharacters(findings, paragraph, rules);
                CheckLookalikeLetters(findings, paragraph, rules, lexicon, tokens[paragraphIndex]);
                CheckDraftPlaceholders(findings, paragraph, rules);
                CheckDictionary(findings, paragraph, rules, snapshot.DictionaryScopeId, _personalDictionary);
                CheckLexicon(findings, paragraph, rules, lexicon, snapshot.DictionaryScopeId, _personalDictionary,
                    tokens[paragraphIndex], unitColumn.Contains(paragraph.Index), documentVocabulary);
                CheckTelex(findings, paragraph, rules);
                CheckBareShortDates(findings, paragraph, rules, roles);
                CheckSentenceCapitalization(findings, paragraph, rules, roles);
                CheckPersonNames(findings, paragraph, rules);
                CheckArticleClauseCapitalization(findings, paragraph, rules);
            }
            cancellationToken.ThrowIfCancellationRequested();
            CheckConfiguredCapitalizations(findings, paragraphs, rules, roles, cancellationToken, checkpoint);
            CheckAdministrativeNumerals(findings, paragraphs, rules);
            cancellationToken.ThrowIfCancellationRequested();
            return findings;
        }

        private static void CheckPageSetup(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot, LocalRulePack rules)
        {
            var party = IsParty(snapshot);
            foreach (var section in snapshot.Sections)
            {
                var shortSide = Math.Min(section.PageWidthPoints, section.PageHeightPoints);
                var longSide = Math.Max(section.PageWidthPoints, section.PageHeightPoints);
                var isA4 = Near(shortSide, Math.Min(rules.A4WidthMm, rules.A4HeightMm) * PointsPerMillimeter, 2d) &&
                    Near(longSide, Math.Max(rules.A4WidthMm, rules.A4HeightMm) * PointsPerMillimeter, 2d);
                var isA5 = party && Near(shortSide, 148d * PointsPerMillimeter, 2d) &&
                    Near(longSide, 210d * PointsPerMillimeter, 2d);
                if (!isA4 && !isA5)
                    findings.Add(Section("ND30-PL1-M1-K1", section.Index, "Khổ giấy không phải A4.", "Dùng khổ A4 210 × 297 mm.", rules));
                if (VbqpplRegimePolicy.IsVbqppl(snapshot))
                {
                    // PL I NĐ 187/2025/NĐ-CP, Mục 1, Phần I, khoản 3: left 30-35 mm and right
                    // 15-20 mm. Top/bottom are not checked: khoản 3 (15-20 mm) and the sơ đồ
                    // of Phần IV (20-25 mm) disagree. A rotated landscape page keeps the
                    // binding edge on top, as in the ND30 branch below.
                    var bindingMargin = section.IsLandscape ? section.TopMarginPoints : section.LeftMarginPoints;
                    var outerMargin = section.IsLandscape ? section.BottomMarginPoints : section.RightMarginPoints;
                    if (!Between(bindingMargin, VbqpplRegimePolicy.LeftMarginMinMm, VbqpplRegimePolicy.LeftMarginMaxMm) ||
                        !Between(outerMargin, VbqpplRegimePolicy.RightMarginMinMm, VbqpplRegimePolicy.RightMarginMaxMm))
                        findings.Add(Section(VbqpplMarginCode, section.Index,
                            "Lề trái hoặc lề phải nằm ngoài khoảng quy định cho văn bản quy phạm pháp luật.",
                            "Lề trái 30–35 mm, lề phải 15–20 mm (Phụ lục I NĐ 187/2025/NĐ-CP). Lề trên/dưới không được kiểm tra vì khoản 3 Phần I và sơ đồ Phần IV ghi khác nhau.",
                            rules));
                    if (!section.HasPageNumbers)
                        findings.Add(Section("ND30-PL1-M1-K7", section.Index, "Section chưa có số trang.", "Đánh số trang bằng chữ số Ả Rập theo thể thức.", rules));
                    continue;
                }
                var marginsValid = party
                    ? Near(section.TopMarginPoints, 20d * PointsPerMillimeter, 1.5d) &&
                        Near(section.BottomMarginPoints, 20d * PointsPerMillimeter, 1.5d) &&
                        Near(section.LeftMarginPoints, 30d * PointsPerMillimeter, 1.5d) &&
                        Near(section.RightMarginPoints, 15d * PointsPerMillimeter, 1.5d)
                    : (Between(section.TopMarginPoints, rules.TopMinMm, rules.TopMaxMm) &&
                        Between(section.BottomMarginPoints, rules.BottomMinMm, rules.BottomMaxMm) &&
                        Between(section.LeftMarginPoints, rules.LeftMinMm, rules.LeftMaxMm) &&
                        Between(section.RightMarginPoints, rules.RightMinMm, rules.RightMaxMm)) ||
                      // A landscape page rotated for reading keeps its binding edge on
                      // top: its margins are the portrait margins turned by 90°.
                      (section.IsLandscape &&
                        Between(section.TopMarginPoints, rules.LeftMinMm, rules.LeftMaxMm) &&
                        Between(section.BottomMarginPoints, rules.RightMinMm, rules.RightMaxMm) &&
                        Between(section.LeftMarginPoints, rules.TopMinMm, rules.TopMaxMm) &&
                        Between(section.RightMarginPoints, rules.BottomMinMm, rules.BottomMaxMm));
                if (!marginsValid)
                    findings.Add(Section("ND30-PL1-M1-K3", section.Index, "Lề trang nằm ngoài khoảng quy định.",
                        party ? "Lề trên/dưới 20 mm, trái 30 mm, phải 15 mm." : "Lề trên/dưới 20–25 mm, trái 30–35 mm, phải 15–20 mm.", rules));
                if (!section.HasPageNumbers)
                    findings.Add(Section("ND30-PL1-M1-K7", section.Index, "Section chưa có số trang.", "Đánh số trang bằng chữ số Ả Rập theo thể thức.", rules));
            }
        }

        private static void CheckBodyTypography(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            foreach (var paragraph in Scannable(snapshot))
            {
                if (!IsBody(paragraph, roles)) continue;
                if (!string.IsNullOrWhiteSpace(paragraph.FontName) && !Eq(paragraph.FontName, rules.BodyFontName))
                    findings.Add(Paragraph("ND30-PL1-M1-K4-FONT", paragraph, "Phông chữ không đúng quy định.", "Dùng " + rules.BodyFontName + ".", rules));
                if (paragraph.FontColor.HasValue && paragraph.FontColor.Value != 0 && paragraph.FontColor.Value != -16777216)
                    findings.Add(Paragraph("ND30-PL1-M1-K4-COLOR", paragraph, "Nội dung không dùng màu đen.", "Dùng màu đen tự động.", rules));
                if (paragraph.Alignment.HasValue && paragraph.Alignment.Value != rules.BodyAlignment)
                    findings.Add(Paragraph("ND30-PL1-M2-K6E-ALIGN", paragraph, "Đoạn nội dung chưa căn đều hai lề.", "Căn đều hai lề.", rules));
                var minimumSize = party ? 14d : rules.BodyFontMinPoints;
                var maximumSize = party ? 15d : rules.BodyFontMaxPoints;
                if (paragraph.FontSizePoints.HasValue &&
                    (paragraph.FontSizePoints.Value < minimumSize - .1d || paragraph.FontSizePoints.Value > maximumSize + .1d))
                    findings.Add(Paragraph("ND30-PL1-MV-CT1", paragraph, "Cỡ chữ nội dung không đúng chế độ đã chọn.",
                        "Dùng cỡ " + minimumSize.ToString("0.#", CultureInfo.InvariantCulture) + "–" + maximumSize.ToString("0.#", CultureInfo.InvariantCulture) + ".", rules));
                if (paragraph.FirstLineIndentPoints.HasValue && !ParagraphIndentPolicy.IsValidIndent(
                    paragraph.Text, paragraph.FirstLineIndentPoints.Value / PointsPerMillimeter,
                    paragraph.LeftIndentPoints / PointsPerMillimeter,
                    rules.BodyFirstLineIndentMinMm, rules.BodyFirstLineIndentMaxMm))
                    findings.Add(Paragraph("ND30-PL1-M2-K6E-INDENT", paragraph, "Thụt đầu dòng không đúng.", "Thụt đầu dòng 1–1,27 cm.", rules));
                if (paragraph.SpaceAfterPoints.HasValue && paragraph.SpaceAfterPoints.Value < rules.BodySpaceAfterMinPoints - TolerancePoints)
                    findings.Add(Paragraph("ND30-PL1-M2-K6E-SPACEAFTER", paragraph, "Khoảng cách sau đoạn quá nhỏ.", "Đặt tối thiểu 6 pt.", rules));
                if (paragraph.LineSpacingPoints.HasValue && paragraph.LineSpacingRule.HasValue)
                {
                    var invalid = party
                        ? paragraph.LineSpacingRule.Value != 4 || paragraph.LineSpacingPoints.Value < 18d - .1d || paragraph.LineSpacingPoints.Value > 22d + .1d
                        : !IsNd30LineSpacingValid(paragraph);
                    if (invalid)
                        findings.Add(Paragraph("ND30-PL1-M2-K6E-LINESPACING", paragraph, "Giãn dòng ngoài khoảng cho phép.",
                            party ? "Dùng Exactly từ 18–22 pt." : "Dùng dòng đơn đến 1,5 dòng.", rules));
                }
            }
            var endBoundary = FirstRole(roles,
                "recipientLabel", "recipientList", "recipientSalutation", "recipientSalutationList",
                "signerAuthority", "signerRole", "signerName", "appendixLabel", "appendixTitle");

            if (!endBoundary.HasValue)
            {
                var recipientPara = Scannable(snapshot)
                    .Where(p => RecipientOrAuthorityEndBoundaryRegex.IsMatch(p.Text))
                    .OrderBy(p => p.Index)
                    .FirstOrDefault();
                if (recipientPara != null)
                    endBoundary = recipientPara.Index;
            }

            var headerRoles = new HashSet<string>(StringComparer.Ordinal)
            {
                "nationalTitle", "nationalMotto", "superiorOrganName", "organName",
                "partyTitle", "codeNumber", "placeAndIssuedDate", "typeName",
                "subject", "subjectContinuation", "legalBasis"
            };

            var contentParagraphs = Scannable(snapshot)
                .Where(p => !p.IsInTable &&
                            string.Equals(p.StoryType, "wdMainTextStory", StringComparison.Ordinal) &&
                            !string.IsNullOrWhiteSpace(p.Text) &&
                            (!endBoundary.HasValue || p.Index < endBoundary.Value) &&
                            (!roles.TryGetValue(p.Index, out var role) || !headerRoles.Contains(role)))
                .OrderBy(p => p.Index)
                .ToArray();

            var last = contentParagraphs.LastOrDefault();
            // The closing-punctuation rule is an administrative (ND30) rule; Phụ lục I
            // NĐ 187/2025/NĐ-CP has no equivalent, so a VBQPPL document is not checked.
            if (last != null && !VbqpplRegimePolicy.IsVbqppl(snapshot))
            {
                var text = last.Text.Trim();
                if (text.Length > 0 &&
                    !text.EndsWith(":", StringComparison.Ordinal) &&
                    (!text.EndsWith(".", StringComparison.Ordinal) ||
                     text.EndsWith("./.", StringComparison.Ordinal) ||
                     text.EndsWith(". / .", StringComparison.Ordinal)))
                {
                    var printable = TrimParagraphTerminator(last.Text).TrimEnd();
                    var offset = Math.Max(0, printable.Length - Math.Min(3, printable.Length));
                    var length = Math.Max(1, printable.Length - offset);
                    findings.Add(Span("ND30-PL1-M2-K6E-DOTSLASH", last, offset, length,
                        "Kết thúc nội dung không đúng.", "Văn bản hành chính kết thúc bằng dấu chấm.", rules));
                }
            }
        }

        private static void CheckComponents(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            foreach (var paragraph in Scannable(snapshot))
            {
                string role;
                if (!roles.TryGetValue(paragraph.Index, out role)) continue;
                if (party && role == "partyTitle")
                    CheckStyle(findings, "ND30-PL1-M2-K1-QH", paragraph, rules, 15, 15, true, false, 1, "Tiêu đề Đảng");
                else if (!party && role == "nationalTitle")
                {
                    CheckStyle(findings, "ND30-PL1-M2-K1-QH", paragraph, rules, 12, 13, true, false, 1, "Quốc hiệu");
                    // Lower-case "Cộng hòa xã hội..." is only accepted as Quốc hiệu in
                    // the header zone, and is then reported for capitalization.
                    if (!ComponentTextNormalizer.IsCombinedNationalHeader(paragraph.Text) &&
                        !ComponentTextNormalizer.IsUppercaseNationalTitle(paragraph.Text))
                        findings.Add(ParagraphQualified("ND30-PL1-M2-K1-QH", paragraph, "case",
                            "Quốc hiệu chưa viết hoa toàn bộ.",
                            "Trình bày: CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM (chữ in hoa).", rules));
                }
                else if (!party && role == "nationalMotto")
                {
                    CheckStyle(findings, "ND30-PL1-M2-K1-TN", paragraph, rules, 13, 14, true, false, 1, "Tiêu ngữ");
                    var expected = "Độc lập - Tự do - Hạnh phúc";
                    // Compare the composed (NFC) text: a motto typed with combining
                    // marks is visually identical and is not a separator defect.
                    if (!string.Equals(Collapse(paragraph.Text.Normalize(System.Text.NormalizationForm.FormC)),
                            expected, StringComparison.Ordinal))
                        findings.Add(Paragraph("ND30-PL1-M2-K1-TN-SEP", paragraph, "Tiêu ngữ sai chữ hoa hoặc dấu nối.", "Trình bày: " + expected + ".", rules));
                    if (paragraph.SpaceBeforePoints.HasValue && paragraph.SpaceBeforePoints.Value > TolerancePoints)
                        findings.Add(Paragraph("ND30-PL1-M2-K1-C", paragraph, "Quốc hiệu và Tiêu ngữ cách nhau quá một dòng đơn.", "Không thêm khoảng cách trước Tiêu ngữ.", rules));
                }
                else if (role == "superiorOrganName")
                    CheckStyle(findings, "ND30-PL1-M2-K2-SUP", paragraph, rules, party ? 14 : 12, party ? 14 : 13, false, false, 1, "Tên cơ quan chủ quản");
                else if (role == "organName")
                    CheckStyle(findings, "ND30-PL1-M2-K2-ORG", paragraph, rules, party ? 14 : 12, party ? 14 : 13, true, false, 1, "Tên cơ quan ban hành");
                if (!party && (role == "nationalTitle" || role == "nationalMotto" ||
                    role == "organName" || role == "superiorOrganName") &&
                    paragraph.LineSpacingRule.HasValue &&
                    !(paragraph.LineSpacingRule.Value == 0 ||
                      (paragraph.LineSpacingRule.Value == 5 && paragraph.LineSpacingPoints.HasValue &&
                       Math.Abs(paragraph.LineSpacingPoints.Value - 12d) < .1d)))
                {
                    var code = role == "nationalTitle" || role == "nationalMotto"
                        ? "ND30-PL1-M2-K1-C" : role == "organName"
                        ? "ND30-PL1-M2-K2-ORG" : "ND30-PL1-M2-K2-SUP";
                    findings.Add(ParagraphQualified(code, paragraph, "line-spacing",
                        "Thành phần đầu văn bản chưa giãn dòng đơn.",
                        "Dùng Single (dòng đơn), không áp dụng giãn dòng nội dung cho thành phần này.", rules));
                }
            }
        }

        private static void CheckRequiredLineShapes(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            if (!party)
            {
                foreach (var combined in Scannable(snapshot).Where(p =>
                    CombinedNationalHeader.GetBreakOffsets(p.Text).Length > 0))
                    findings.Add(Paragraph("ND30-PL1-M2-K1-TN-LINE", combined,
                        "Quốc hiệu và Tiêu ngữ đang chung đoạn; chưa có đường kẻ Tiêu ngữ độc lập.",
                        "Tách Quốc hiệu và Tiêu ngữ thành hai đoạn, dùng đường kẻ nét liền dưới Tiêu ngữ.", rules));
                foreach (var motto in WithRole(snapshot, roles, "nationalMotto"))
                    AddRequiredLineFinding(findings, snapshot, motto, rules.MottoLineMinRatio,
                        rules.MottoLineMaxRatio, "ND30-PL1-M2-K1-TN-LINE", "Tiêu ngữ",
                        "dài bằng dòng Tiêu ngữ", rules);
            }

            foreach (var organ in WithRole(snapshot, roles, "organName"))
                if (!party)
                    AddRequiredLineFinding(findings, snapshot, organ, rules.OrganLineMinRatio,
                        rules.OrganLineMaxRatio, "ND30-PL1-M2-K2-ORG-LINE", "tên cơ quan ban hành",
                        "dài từ 1/3 đến 1/2 dòng tên cơ quan", rules);

            foreach (var subject in WithRole(snapshot, roles, "subject"))
                if (!party)
                {
                    var lineAnchor = LastSubjectParagraph(snapshot, roles, subject);
                    AddRequiredLineFinding(findings, snapshot, lineAnchor, rules.SubjectLineMinRatio,
                        rules.SubjectLineMaxRatio, "ND30-PL1-M2-K5A-SUBJ-LINE", "trích yếu",
                        "dài từ 1/3 đến 1/2 dòng trích yếu", rules);
                }

            foreach (var partyTitle in WithRole(snapshot, roles, "partyTitle"))
                AddRequiredLineFinding(findings, snapshot, partyTitle, rules.PartyTitleLineMinRatio,
                    rules.PartyTitleLineMaxRatio, "HD05-M1-TITLE-LINE", "tiêu đề Đảng",
                    "dài bằng tiêu đề ĐẢNG CỘNG SẢN VIỆT NAM", rules);
        }

        /// <summary>
        /// "UBND XÃ A⇥CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" typed on one line inside
        /// a header zone. Report only: splitting it automatically could move text
        /// the user positioned with tabs.
        /// </summary>
        private static void CheckTabSeparatedNationalHeader(ICollection<AnnotationFinding> findings,
            LocalScanSnapshot snapshot, LocalRulePack rules, IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            if (IsParty(snapshot)) return;
            foreach (var paragraph in Scannable(snapshot))
            {
                if (!ComponentTextNormalizer.IsTabSeparatedOrganAndNationalTitle(paragraph.Text)) continue;
                if (!blocks.Any(block => block.IsInHeaderZone(paragraph.Index))) continue;
                findings.Add(ParagraphQualified("ND30-PL1-M2-K1-QH", paragraph, "tab-layout",
                    "Tên cơ quan và Quốc hiệu đang chung một dòng (ngăn bằng Tab).",
                    "Trình bày tên cơ quan và Quốc hiệu ở hai cột của bảng đầu văn bản (không viền) " +
                    "hoặc hai đoạn riêng; Chuẩn hóa không tự tách dòng này.", rules));
            }
        }

        private static void CheckHeaderFontSizeTier(ICollection<AnnotationFinding> findings,
            LocalScanSnapshot snapshot, LocalRulePack rules,
            IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            if (IsParty(snapshot)) return;
            foreach (var block in blocks)
            {
                var tier = Nd30HeaderFontSizeTierResolver.Resolve(snapshot, block.Roles,
                    block.StartParagraphIndex, block.EndParagraphIndex);
                var roles = block.Roles.ToDictionary(item => item.Key, item => item.Value);
                CheckTierRole(findings, snapshot, rules, roles, "nationalTitle", tier.NationalTitle,
                    "Quốc hiệu", tier);
                CheckTierRole(findings, snapshot, rules, roles, "nationalMotto", tier.NationalMotto,
                    "Tiêu ngữ", tier);
                CheckTierRole(findings, snapshot, rules, roles, "placeAndIssuedDate", tier.PlaceAndIssuedDate,
                    "Địa danh và ngày tháng", tier);
            }
        }

        private static void CheckTierRole(ICollection<AnnotationFinding> findings,
            LocalScanSnapshot snapshot, LocalRulePack rules, IDictionary<int, string> roles,
            string role, double expectedSize, string label, Nd30HeaderFontSizeTier tier)
        {
            foreach (var paragraph in WithRole(snapshot, roles, role))
            {
                if (!paragraph.FontSizePoints.HasValue ||
                    Math.Abs(paragraph.FontSizePoints.Value - expectedSize) <= .1d)
                    continue;
                findings.Add(Paragraph("ND30-PL1-MV-CT1", paragraph,
                    label + " chưa thống nhất bậc cỡ chữ: đang dùng cỡ " +
                    paragraph.FontSizePoints.Value.ToString("0.#", CultureInfo.InvariantCulture) + ".",
                    "Đặt Quốc hiệu cỡ " + tier.NationalTitle.ToString("0", CultureInfo.InvariantCulture) +
                    ", Tiêu ngữ cỡ " + tier.NationalMotto.ToString("0", CultureInfo.InvariantCulture) +
                    ", địa danh và ngày tháng cỡ " +
                    tier.PlaceAndIssuedDate.ToString("0", CultureInfo.InvariantCulture) + ".", rules));
            }
        }

        private static void AddRequiredLineFinding(ICollection<AnnotationFinding> findings,
            LocalScanSnapshot snapshot, LocalParagraphSnapshot paragraph, double minimumWidthRatio,
            double maximumWidthRatio, string ruleCode, string componentName, string expectedLength,
            LocalRulePack rules)
        {
            var expected = "Dùng đường kẻ ngang nét liền (Line Shape), không mũi tên, " + expectedLength +
                " và đặt cân đối bên dưới (viền dưới đoạn chỉ hợp lệ khi cũng dài đúng như vậy" +
                (string.Equals(ruleCode, "ND30-PL1-M2-K1-TN-LINE", StringComparison.Ordinal)
                    ? "; với Tiêu ngữ có thể gạch chân đơn cả dòng" : string.Empty) + ").";
            // D6: a solid bottom paragraph border is accepted for every component, but
            // only at the required length. Word draws it between the paragraph indents
            // across the whole column or cell, so under a centred motto it normally runs
            // far past the text. Without a measurement it is accepted, as Line Shapes are.
            if (paragraph.HasBottomBorder)
            {
                if (!paragraph.BottomBorderLengthPoints.HasValue || !paragraph.TextWidthPoints.HasValue ||
                    paragraph.TextWidthPoints.Value <= 0d)
                    return;
                var borderRatio = paragraph.BottomBorderLengthPoints.Value / paragraph.TextWidthPoints.Value;
                if (borderRatio >= minimumWidthRatio - .04d && borderRatio <= maximumWidthRatio + .04d) return;
                findings.Add(Paragraph(ruleCode, paragraph,
                    "Đường dưới " + componentName + " đang là viền dưới đoạn dài khoảng " +
                    FormatMillimeters(paragraph.BottomBorderLengthPoints.Value) +
                    " mm (chạy theo bề rộng cột), không khớp dòng chữ khoảng " +
                    FormatMillimeters(paragraph.TextWidthPoints.Value) + " mm.",
                    expected, rules, "Error"));
                return;
            }
            // A single underline of the whole line is accepted for the motto only,
            // because that separator must be exactly as long as the text.
            if (string.Equals(ruleCode, "ND30-PL1-M2-K1-TN-LINE", StringComparison.Ordinal) &&
                paragraph.Underline.HasValue && paragraph.Underline.Value == 1)
                return;
            var status = EvaluateRequiredLine(snapshot, paragraph, minimumWidthRatio, maximumWidthRatio);
            if (status == RequiredLineStatus.Valid) return;

            string issue;
            switch (status)
            {
                case RequiredLineStatus.InvalidStyle:
                    issue = "Đã có Line Shape dưới " + componentName +
                        " nhưng đường kẻ không phải nét liền, đang có mũi tên hoặc đang bị ẩn.";
                    break;
                case RequiredLineStatus.TextualSubstitute:
                    issue = "Đường dưới " + componentName +
                        " đang dùng chuỗi dấu gạch/chấm thay cho Line Shape nét liền.";
                    break;
                case RequiredLineStatus.InvalidPosition:
                    issue = "Đã có Line Shape gần " + componentName +
                        " nhưng chưa đặt đúng vị trí bên dưới.";
                    break;
                case RequiredLineStatus.InvalidGeometry:
                    issue = "Đã có Line Shape dưới " + componentName +
                        " nhưng độ dài, độ ngang hoặc vị trí cân giữa chưa đúng.";
                    break;
                default:
                    issue = "Thiếu đường kẻ Line Shape nét liền dưới " + componentName + ".";
                    break;
            }

            findings.Add(Paragraph(ruleCode, paragraph, issue, expected, rules, "Error"));
        }

        private static string FormatMillimeters(double points) =>
            (points / PointsPerMillimeter).ToString("0", CultureInfo.InvariantCulture);

        private static RequiredLineStatus EvaluateRequiredLine(LocalScanSnapshot snapshot,
            LocalParagraphSnapshot paragraph,
            double minimumWidthRatio, double maximumWidthRatio)
        {
            if (HasTextualLineSubstitute(snapshot, paragraph))
                return RequiredLineStatus.TextualSubstitute;

            var associated = new List<LocalLineShapeSnapshot>();
            foreach (var line in snapshot.LineShapes)
            {
                if (line.ShapeType != 9) continue;
                if (!string.Equals(line.AnchorStoryType, paragraph.StoryType, StringComparison.Ordinal)) continue;
                if (line.AnchorSectionIndex != paragraph.SectionIndex) continue;
                if (paragraph.PageNumber > 0 && line.AnchorPageNumber > 0 && line.AnchorPageNumber != paragraph.PageNumber) continue;
                if (!IsPotentiallyAssociated(line, paragraph)) continue;
                associated.Add(line);
            }

            if (associated.Count == 0) return RequiredLineStatus.Missing;

            var styled = associated.Where(HasRequiredLineStyle).ToArray();
            if (styled.Length == 0) return RequiredLineStatus.InvalidStyle;
            // A valid new line must not conceal an old, explicitly component-owned
            // invalid separator. Nearby unrelated artwork remains outside this rule.
            if (associated.Any(line => !HasRequiredLineStyle(line) &&
                (IsOwnedLineForParagraph(line.Name, paragraph.Index) ||
                 line.AnchorParagraphIndex == paragraph.Index)))
                return RequiredLineStatus.InvalidStyle;

            var positioned = styled.Where(line => IsBelow(line, paragraph)).ToArray();
            if (positioned.Length == 0) return RequiredLineStatus.InvalidPosition;

            if (positioned.Count(line => IsHorizontal(line) &&
                HasExpectedWidthAndCenter(line, paragraph, minimumWidthRatio, maximumWidthRatio)) > 1)
                return RequiredLineStatus.InvalidGeometry;

            return positioned.Any(line => IsHorizontal(line) &&
                HasExpectedWidthAndCenter(line, paragraph, minimumWidthRatio, maximumWidthRatio))
                ? RequiredLineStatus.Valid
                : RequiredLineStatus.InvalidGeometry;
        }

        /// <summary>
        /// True when the scanner would count this Line Shape as a separator drawn
        /// under <paramref name="paragraph"/>. 1-Click uses the same predicate to
        /// retire an old separator before it adds the canonical one; otherwise the
        /// scanner reports "đã có Line Shape" for a pair that the fixer ignored and
        /// the user sees two stacked rules.
        /// </summary>
        public static bool IsSeparatorCandidate(LocalLineShapeSnapshot line, LocalParagraphSnapshot paragraph)
        {
            if (line.ShapeType != 9) return false;
            if (!string.Equals(line.AnchorStoryType, paragraph.StoryType, StringComparison.Ordinal)) return false;
            if (line.AnchorSectionIndex != paragraph.SectionIndex) return false;
            if (paragraph.PageNumber > 0 && line.AnchorPageNumber > 0 &&
                line.AnchorPageNumber != paragraph.PageNumber) return false;
            return IsPotentiallyAssociated(line, paragraph) && IsBelow(line, paragraph) && IsHorizontal(line);
        }

        private static bool IsOwnedLineForParagraph(string? name, int paragraphIndex)
        {
            return LineShapeOwnership.IsOwnedForParagraph(name, paragraphIndex);
        }

        private static bool HasRequiredLineStyle(LocalLineShapeSnapshot line)
        {
            if (!line.LineVisible) return false;
            // Office.MsoLineDashStyle.msoLineSolid == 1.  An unknown value must
            // fail closed: treating a COM read failure as solid previously let a
            // dashed separator pass the NĐ30 check without a finding.
            if (!line.DashStyle.HasValue || line.DashStyle.Value != 1) return false;
            if (!line.BeginArrowheadStyle.HasValue || line.BeginArrowheadStyle.Value != 1) return false;
            return line.EndArrowheadStyle.HasValue && line.EndArrowheadStyle.Value == 1;
        }

        private static bool HasTextualLineSubstitute(LocalScanSnapshot snapshot,
            LocalParagraphSnapshot paragraph)
        {
            var embeddedLines = paragraph.Text.Split(new[] { '\v', '\n' },
                StringSplitOptions.RemoveEmptyEntries);
            if (embeddedLines.Skip(1).Any(IsTextualLineSeparator)) return true;

            return snapshot.Paragraphs.Any(candidate =>
                candidate.Index > paragraph.Index && candidate.Index <= paragraph.Index + 2 &&
                string.Equals(candidate.StoryType, paragraph.StoryType, StringComparison.Ordinal) &&
                candidate.SectionIndex == paragraph.SectionIndex &&
                SameTextContainer(candidate, paragraph) &&
                IsTextualLineSeparator(candidate.Text));
        }

        private static bool SameTextContainer(LocalParagraphSnapshot left,
            LocalParagraphSnapshot right)
        {
            if (!left.IsInTable && !right.IsInTable) return true;
            return left.IsInTable && right.IsInTable &&
                left.TableIndex == right.TableIndex &&
                left.RowIndex == right.RowIndex &&
                left.CellIndex == right.CellIndex;
        }

        private static bool IsTextualLineSeparator(string text)
        {
            var value = (text ?? string.Empty).Trim(' ', '\t', '\r', '\n', '\v', '\a');
            if (value.Length < 3 || value.Length > 120) return false;
            var marks = 0;
            foreach (var character in value)
            {
                if (character == ' ' || character == '\t') continue;
                if (character == '-' || character == '_' || character == '.' ||
                    character == '\u2010' || character == '\u2011' || character == '\u2012' ||
                    character == '\u2013' || character == '\u2014' || character == '\u2015')
                {
                    marks++;
                    continue;
                }
                return false;
            }
            return marks >= 3;
        }

        private static bool IsPotentiallyAssociated(LocalLineShapeSnapshot line,
            LocalParagraphSnapshot paragraph)
        {
            if (IsOwnedLineForParagraph(line.Name, paragraph.Index))
                return true;
            if (line.AnchorParagraphIndex.HasValue && line.AnchorParagraphIndex.Value == paragraph.Index)
                return true;
            if (line.AnchorParagraphIndex.HasValue &&
                line.AnchorParagraphIndex.Value > paragraph.Index &&
                line.AnchorParagraphIndex.Value <= paragraph.Index + 2 &&
                (line.RelativeVerticalPosition == 2 || line.RelativeVerticalPosition == 3) &&
                line.TopPoints >= -6d && line.TopPoints <= 100d &&
                line.PageTopPoints.HasValue && paragraph.PageTopPoints.HasValue &&
                line.PageTopPoints.Value < paragraph.PageTopPoints.Value - 6d)
            {
                // Some Word builds report a near-zero page position for a line
                // anchored to the blank paragraph immediately after its caption.
                return true;
            }
            if (!line.PageTopPoints.HasValue || !paragraph.PageTopPoints.HasValue) return false;
            if (!line.PageLeftPoints.HasValue || !paragraph.PageLeftPoints.HasValue ||
                !paragraph.TextWidthPoints.HasValue || paragraph.TextWidthPoints.Value <= 0d)
                return IsAnchoredNear(line, paragraph);

            // A floating Word shape may stay visually underneath a component while Word
            // anchors it to an unrelated paragraph on the same page. Match the rendered
            // position first; use the anchor only when page coordinates are unavailable.
            var verticalDistance = LineVerticalCenter(line) - paragraph.PageTopPoints.Value;
            if (verticalDistance < -6d || verticalDistance > 110d) return false;

            var lineCenter = line.PageLeftPoints.Value + Math.Abs(line.WidthPoints) / 2d;
            var textCenter = paragraph.PageLeftPoints.Value + paragraph.TextWidthPoints.Value / 2d;
            return Math.Abs(lineCenter - textCenter) <= Math.Max(24d, paragraph.TextWidthPoints.Value * .35d);
        }

        private static bool IsAnchoredNear(LocalLineShapeSnapshot line, LocalParagraphSnapshot paragraph)
        {
            if (line.AnchorParagraphIndex.HasValue)
                return line.AnchorParagraphIndex.Value >= paragraph.Index - 1 &&
                    line.AnchorParagraphIndex.Value <= paragraph.Index + 2;
            return Math.Abs(line.AnchorAbsoluteStart - paragraph.AbsoluteStart) <= 500;
        }

        private static bool IsBelow(LocalLineShapeSnapshot line, LocalParagraphSnapshot paragraph)
        {
            if (line.AnchorParagraphIndex.HasValue &&
                line.AnchorParagraphIndex.Value > paragraph.Index &&
                line.AnchorParagraphIndex.Value <= paragraph.Index + 2 &&
                (line.RelativeVerticalPosition == 2 || line.RelativeVerticalPosition == 3) &&
                line.TopPoints >= -6d && line.TopPoints <= 100d)
            {
                // NĐ30 legacy templates anchor the separator to the blank paragraph
                // immediately following the caption. Some Word builds return zero for
                // that blank anchor's page position, but the paragraph-relative Top is
                // still stable and represents the rendered line correctly.
                return true;
            }

            if (line.PageTopPoints.HasValue && paragraph.PageTopPoints.HasValue)
            {
                var distance = LineVerticalCenter(line) - paragraph.PageTopPoints.Value;
                var fontSize = paragraph.FontSizePoints.GetValueOrDefault(13d);
                return distance >= 2d && distance <= Math.Max(48d, fontSize * 5.5d);
            }
            return IsAnchoredNear(line, paragraph) && line.TopPoints >= -6d && line.TopPoints <= 100d;
        }

        private static bool IsHorizontal(LocalLineShapeSnapshot line)
        {
            var length = LineLength(line);
            if (length <= 0d) return false;
            return Math.Abs(line.HeightPoints) <= Math.Max(3d, length * .04d);
        }

        private static double LineLength(LocalLineShapeSnapshot line)
        {
            var width = Math.Abs(line.WidthPoints);
            var height = Math.Abs(line.HeightPoints);
            return Math.Sqrt(width * width + height * height);
        }

        private static double LineVerticalCenter(LocalLineShapeSnapshot line)
        {
            return line.PageTopPoints.GetValueOrDefault() + Math.Abs(line.HeightPoints) / 2d;
        }

        private static bool HasExpectedWidthAndCenter(LocalLineShapeSnapshot line, LocalParagraphSnapshot paragraph,
            double minimumWidthRatio, double maximumWidthRatio)
        {
            if (paragraph.TextWidthPoints.HasValue && paragraph.TextWidthPoints.Value > 0)
            {
                var lineLength = LineLength(line);
                var ratio = lineLength / paragraph.TextWidthPoints.Value;
                if (ratio < minimumWidthRatio - .04d || ratio > maximumWidthRatio + .04d) return false;
                // Legacy DOC templates commonly store a visually centered line
                // relative to its table column (Word value 2). Word exposes that
                // coordinate in a different local origin after repagination, so the
                // absolute-center comparison is reliable only for page-relative lines.
                if (line.RelativeHorizontalPosition == 1 &&
                    line.PageLeftPoints.HasValue && paragraph.PageLeftPoints.HasValue)
                {
                    var lineCenter = line.PageLeftPoints.Value + Math.Abs(line.WidthPoints) / 2d;
                    var textCenter = paragraph.PageLeftPoints.Value + paragraph.TextWidthPoints.Value / 2d;
                    // A small offset is visually balanced in Word and is common after
                    // DOC compatibility-mode pagination. Reject only a material shift;
                    // 1-Click still re-centres every canonical line when explicitly run.
                    if (Math.Abs(lineCenter - textCenter) >
                        Math.Max(8d, paragraph.TextWidthPoints.Value * .04d))
                        return false;
                }
            }
            return true;
        }

        private enum RequiredLineStatus
        {
            Missing,
            InvalidStyle,
            TextualSubstitute,
            InvalidPosition,
            InvalidGeometry,
            Valid
        }

        private static void CheckCodeNumber(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            var party = IsParty(snapshot);
            var vbqppl = VbqpplRegimePolicy.IsVbqppl(snapshot);
            foreach (var block in blocks)
            foreach (var paragraph in snapshot.Paragraphs.Where(item =>
                block.Roles.TryGetValue(item.Index, out var role) && role == "codeNumber"))
            {
                if (vbqppl)
                {
                    CheckVbqpplCodeNumber(findings, snapshot, rules, block, paragraph);
                    continue;
                }
                var match = CodeNumber.Match(paragraph.Text);
                if (!match.Success) continue;
                if (!party && match.Groups["colon"].Length == 0)
                    findings.Add(Paragraph("ND30-PL1-M2-K3-PREFIX", paragraph, "Thiếu dấu hai chấm sau từ Số.", "Viết Số: ...", rules));
                if (party && match.Groups["colon"].Length > 0)
                    findings.Add(Paragraph("ND30-PL1-M2-K3-PREFIX", paragraph, "Văn bản Đảng không dùng dấu hai chấm sau từ Số.", "Viết Số 01-QĐ/TW.", rules));
                int value;
                var number = match.Groups["number"];
                if (int.TryParse(number.Value, out value) && value < 10 && number.Length < 2)
                    findings.Add(Span("ND30-PL1-M2-K3-PAD", paragraph, number.Index, number.Length, "Số nhỏ hơn 10 chưa đệm 0.", "Viết đủ hai chữ số.", rules));
                var separator = match.Groups["separator"];
                var notation = match.Groups["notation"];
                var separatorValid = party
                    ? separator.Value == "-" && CodeNotationPartyRegex.IsMatch(notation.Value)
                    : separator.Value == "/" && CodeNotationStateRegex.IsMatch(notation.Value);
                if (!separatorValid)
                    findings.Add(Paragraph("ND30-PL1-M2-K3-SEP", paragraph, "Dấu phân cách số, ký hiệu không đúng.",
                        party ? "Dùng Số 01-QĐ/TW." : "Dùng dấu / và dấu - giữa các nhóm ký hiệu.", rules));
                if (notation.Value.Any(char.IsWhiteSpace))
                    findings.Add(Span("ND30-PL1-M2-K3-SPACE", paragraph, notation.Index, notation.Length, "Ký hiệu có khoảng trắng.", "Không để khoảng trắng trong ký hiệu.", rules));
                var type = snapshot.Paragraphs.FirstOrDefault(item =>
                    block.Roles.TryGetValue(item.Index, out var role) && role == "typeName");
                var entry = type == null ? null : DocumentTypeAbbreviationPolicy.Resolve(rules, type.Text, party);
                var actual = party ? notation.Value.Split('/')[0] : notation.Value.Split('-')[0];
                // Phụ lục III writes TTr, QyĐ, CTr and TrS with lower-case letters. Such
                // a type group is left out of the upper-case check: written correctly it
                // is valid, and written in the wrong case it is reported once, as ABBR,
                // with the official form (upper-casing it would make TTR, not TTr).
                var typeGroupCaseHandled = entry != null
                    ? Eq(actual, entry.Abbreviation) &&
                        (string.Equals(actual, entry.Abbreviation, StringComparison.Ordinal) ||
                         DocumentTypeAbbreviationPolicy.HasLowercase(entry.Abbreviation))
                    : DocumentTypeAbbreviationPolicy.IsOfficialMixedCase(actual, rules);
                var caseStart = typeGroupCaseHandled ? Math.Min(notation.Length, actual.Length + 1) : 0;
                if (notation.Value.Substring(caseStart).Any(char.IsLower))
                    findings.Add(Span("ND30-PL1-M2-K3-CASE", paragraph, notation.Index + caseStart, notation.Length - caseStart, "Ký hiệu có chữ thường.", "Viết hoa ký hiệu, trừ viết tắt được quy định riêng.", rules));
                if (entry != null && !string.Equals(actual, entry.Abbreviation, StringComparison.Ordinal) &&
                    (!Eq(actual, entry.Abbreviation) || DocumentTypeAbbreviationPolicy.HasLowercase(entry.Abbreviation)))
                    findings.Add(Span("ND30-PL1-M2-K3-ABBR", paragraph, notation.Index, Math.Min(actual.Length, notation.Length),
                        "Ký hiệu tên loại không khớp tên văn bản.", "Dùng " + entry.Abbreviation + " cho " + entry.TypeName + ".", rules));
            }
        }

        private const string Nd187Pl1 = "Phụ lục I NĐ 187/2025/NĐ-CP, Mục 1";

        /// <summary>
        /// "Số, ký hiệu" of a VBQPPL: PL I NĐ 187/2025/NĐ-CP, Mục 1, Phần II, khoản 3 điểm d, đ —
        /// số thứ tự / năm ban hành (đầy đủ các số) / ký hiệu in hoa; "Số:" có dấu hai chấm;
        /// số nhỏ hơn 10 thêm số 0; gạch chéo giữa số và ký hiệu, gạch nối giữa các nhóm,
        /// không cách chữ. Mẫu số 17-20: "Số:.../20...(2)/NQ-HĐND", ".../QĐ-UBND".
        /// </summary>
        private static void CheckVbqpplCodeNumber(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, LogicalDocumentBlock block, LocalParagraphSnapshot paragraph)
        {
            var line = (paragraph.Text ?? string.Empty).Split('\r', '\n', '\v', '\a')
                .FirstOrDefault(item => Regex.IsMatch(item, @"^\s*Số\b", RegexOptions.IgnoreCase));
            if (line == null) return;
            Match match;
            if (!VbqpplRegimePolicy.TryParseYearNotation(line, out match))
            {
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "year",
                    "Số, ký hiệu văn bản quy phạm pháp luật thiếu năm ban hành hoặc sai cấu trúc số/năm/ký hiệu.",
                    "Trình bày Số: số thứ tự/năm ban hành/ký hiệu, ví dụ Số: 05/2025/QĐ-UBND (" + Nd187Pl1 + ", Phần II, khoản 3).",
                    rules));
                return;
            }
            if (match.Groups["colon"].Length == 0)
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "colon",
                    "Thiếu dấu hai chấm sau từ Số.", "Viết Số: ... (" + Nd187Pl1 + ", Phần II, khoản 3 điểm đ).", rules));
            int value;
            var number = match.Groups["number"].Value;
            if (int.TryParse(number, out value) && value < 10 && number.Length < 2)
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "pad",
                    "Số nhỏ hơn 10 chưa ghi thêm số 0 phía trước.", "Viết 0" + number + " (" + Nd187Pl1 + ", Phần II, khoản 3 điểm đ).", rules));
            var notation = match.Groups["notation"].Value;
            if (notation.Any(char.IsWhiteSpace) || Regex.IsMatch(line, @"\d\s+/|/\s+"))
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "space",
                    "Số, ký hiệu có khoảng trắng.", "Các ký tự trong số, ký hiệu trình bày liền nhau, không cách chữ.", rules));
            var compact = Regex.Replace(notation, @"\s+", string.Empty);
            if (!Regex.IsMatch(compact, @"^[\p{L}\d]+(?:-[\p{L}\d]+)+$"))
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "separator",
                    "Ký hiệu văn bản sai dấu phân cách.",
                    "Giữa các nhóm chữ viết tắt trong ký hiệu dùng dấu gạch nối (-), ví dụ NQ-HĐND, QĐ-UBND.", rules));
            if (compact.Any(char.IsLower))
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "case",
                    "Ký hiệu có chữ thường.", "Ký hiệu của văn bản trình bày bằng chữ in hoa.", rules));
            var type = snapshot.Paragraphs.FirstOrDefault(item =>
                block.Roles.TryGetValue(item.Index, out var role) && role == "typeName");
            var entry = type == null ? null : DocumentTypeAbbreviationPolicy.Resolve(rules, type.Text, false);
            var actual = compact.Split('-')[0];
            if (entry != null && !Eq(actual, entry.Abbreviation))
                findings.Add(ParagraphQualified(VbqpplCodeNumberCode, paragraph, "abbreviation",
                    "Ký hiệu tên loại không khớp tên văn bản.", "Dùng " + entry.Abbreviation + " cho " + entry.TypeName + ".", rules));
        }

        /// <summary>
        /// Rules of Phụ lục I NĐ 187/2025/NĐ-CP that have no ND30 counterpart, for the forms
        /// Mẫu số 17-20 of Phụ lục III (NQ HĐND, QĐ UBND).
        /// </summary>
        private static void CheckVbqpplDocument(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles, IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            var kind = VbqpplKind(snapshot, blocks);
            var main = Scannable(snapshot).Where(p => p.StoryType == "wdMainTextStory")
                .OrderBy(p => p.Index).ToArray();

            // Căn cứ: Phần III, khoản 1 — in thường, cỡ 14, nghiêng; sau mỗi căn cứ xuống dòng,
            // cuối dòng chấm phẩy. Điểm đ — then "tên cơ quan ... ban hành ... tên văn bản",
            // cỡ 14, nghiêng, kết thúc là dấu chấm.
            var bases = ConsecutiveRoleBlocks(main, roles, "legalBasis").FirstOrDefault();
            if (bases != null && bases.Count > 0)
            {
                foreach (var paragraph in bases)
                {
                    CheckStyle(findings, VbqpplLegalBasisCode, paragraph, rules,
                        VbqpplRegimePolicy.LegalBasisFontPoints, VbqpplRegimePolicy.LegalBasisFontPoints,
                        false, true, 3, "Căn cứ ban hành");
                    var printable = TrimParagraphTerminator(paragraph.Text).TrimEnd();
                    if (printable.Length > 0 && !printable.EndsWith(";", StringComparison.Ordinal))
                        findings.Add(ParagraphQualified(VbqpplLegalBasisCode, paragraph, "punct",
                            "Căn cứ ban hành chưa kết thúc bằng dấu chấm phẩy.",
                            "Cuối mỗi căn cứ có dấu chấm phẩy (;) (" + Nd187Pl1 + ", Phần III, khoản 1).", rules));
                }
                var lastBasis = bases[bases.Count - 1];
                var next = main.FirstOrDefault(p => p.Index > lastBasis.Index);
                if (next != null && VbqpplRegimePolicy.IsEnactingFormula(next.Text))
                {
                    CheckStyle(findings, VbqpplLegalBasisCode, next, rules,
                        VbqpplRegimePolicy.LegalBasisFontPoints, VbqpplRegimePolicy.LegalBasisFontPoints,
                        false, true, next.Alignment.GetValueOrDefault(3), "Câu ban hành văn bản");
                    if (!TrimParagraphTerminator(next.Text).TrimEnd().EndsWith(".", StringComparison.Ordinal))
                        findings.Add(ParagraphQualified(VbqpplLegalBasisCode, next, "formula-punct",
                            "Câu ban hành văn bản chưa kết thúc bằng dấu chấm.",
                            "Kết thúc bằng dấu chấm (.) (" + Nd187Pl1 + ", Phần III, khoản 1 điểm đ).", rules));
                }
                else if (kind != VbqpplDocumentKind.Other)
                {
                    var formula = kind == VbqpplDocumentKind.HdndResolution
                        ? "Hội đồng nhân dân ban hành Nghị quyết ..."
                        : "Ủy ban nhân dân ban hành Quyết định ...";
                    var operative = next != null && VbqpplRegimePolicy.IsOperativeHeading(next.Text);
                    findings.Add(ParagraphQualified(VbqpplLegalBasisCode, operative ? next! : lastBasis, "formula",
                        operative
                            ? "Văn bản quy phạm pháp luật dùng dòng \"" + Collapse(next!.Text) + "\" thay cho câu ban hành văn bản."
                            : "Thiếu câu ban hành văn bản sau phần căn cứ.",
                        "Sau phần căn cứ trình bày: " + formula + " (cỡ 14, nghiêng, kết thúc dấu chấm), theo " +
                        Nd187Pl1 + ", Phần III, khoản 1 điểm đ và Mẫu số " +
                        (kind == VbqpplDocumentKind.HdndResolution ? "17, 18" : "19, 20") + " Phụ lục III.", rules));
                }
            }

            // Thông tin HĐND thông qua nghị quyết: Phần II, khoản 6 điểm c — in thường, cỡ 13-14,
            // nghiêng, phía dưới điều cuối cùng; khóa số La Mã, kỳ họp số Ả Rập trừ kỳ họp thứ nhất.
            if (kind == VbqpplDocumentKind.HdndResolution)
            {
                var passages = main.Where(p => VbqpplRegimePolicy.IsPassageLine(p.Text)).ToArray();
                foreach (var passage in passages)
                {
                    CheckStyle(findings, VbqpplPassageCode, passage, rules, 13, 14, false, true,
                        passage.Alignment.GetValueOrDefault(3), "Thông tin thông qua nghị quyết");
                    var problems = VbqpplRegimePolicy.PassageNumberingProblems(passage.Text);
                    if (problems.Length > 0)
                        findings.Add(ParagraphQualified(VbqpplPassageCode, passage, "numbering",
                            "Thông tin thông qua nghị quyết: " + string.Join(", ", problems) + ".",
                            "Số chỉ khóa dùng số La Mã; số chỉ kỳ họp dùng số Ả Rập, trừ kỳ họp thứ nhất (" +
                            Nd187Pl1 + ", Phần II, khoản 6 điểm c).", rules));
                }
                var hasArticle = main.Any(p => Article.IsMatch(p.Text));
                var signer = WithRole(snapshot, roles, "signerAuthority").OrderBy(p => p.Index).FirstOrDefault();
                if (passages.Length == 0 && hasArticle && signer != null)
                    findings.Add(ParagraphQualified(VbqpplPassageCode, signer, "missing",
                        "Thiếu thông tin về thời điểm Hội đồng nhân dân thông qua nghị quyết.",
                        "Phía dưới điều cuối cùng ghi: Nghị quyết này đã được Hội đồng nhân dân ... khóa ..., Kỳ họp thứ ... thông qua ngày ... tháng ... năm ... (chữ in thường, cỡ 13–14, nghiêng; " +
                        Nd187Pl1 + ", Phần II, khoản 6 điểm c; Mẫu số 17, 18).", rules));
            }

            // Ký: Phần II, khoản 7 điểm a — quyết định của UBND: Chủ tịch thay mặt UBND ký và
            // ghi "TM." trước "Ủy ban nhân dân"; nghị quyết của HĐND: Chủ tịch HĐND ký
            // (Mẫu số 17, 18 chỉ ghi "CHỦ TỊCH").
            var authorities = WithRole(snapshot, roles, "signerAuthority").OrderBy(p => p.Index).ToArray();
            if (authorities.Length == 0) return;
            var normalized = authorities.Select(p => VbqpplRegimePolicy.Normalize(p.Text).ToUpper(Vietnamese)).ToArray();
            if (kind == VbqpplDocumentKind.UbndDecision &&
                !normalized.Any(text => Regex.IsMatch(text, @"^TM\.\s*(?:ỦY|UỶ)\s+BAN\s+NHÂN\s+DÂN\b")))
                findings.Add(ParagraphQualified(VbqpplSignerCode, authorities[0], "tm",
                    "Quyết định quy phạm pháp luật của Ủy ban nhân dân thiếu dòng \"TM. ỦY BAN NHÂN DÂN\".",
                    "Ghi TM. ỦY BAN NHÂN DÂN phía trên chức vụ CHỦ TỊCH (" + Nd187Pl1 +
                    ", Phần II, khoản 7 điểm a; Mẫu số 19, 20).", rules));
            if (kind == VbqpplDocumentKind.HdndResolution)
                for (var i = 0; i < authorities.Length; i++)
                    if (normalized[i].StartsWith("TM.", StringComparison.Ordinal))
                        findings.Add(ParagraphQualified(VbqpplSignerCode, authorities[i], "tm",
                            "Nghị quyết quy phạm pháp luật của Hội đồng nhân dân không ghi \"TM.\" trước chức vụ người ký.",
                            "Chủ tịch Hội đồng nhân dân ký; ghi chức vụ CHỦ TỊCH (" + Nd187Pl1 +
                            ", Phần II, khoản 7 điểm a; Mẫu số 17, 18).", rules));
        }

        private static VbqpplDocumentKind VbqpplKind(LocalScanSnapshot snapshot, IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            var byIndex = snapshot.Paragraphs.GroupBy(p => p.Index).ToDictionary(g => g.Key, g => g.First());
            foreach (var block in blocks)
            {
                string? code = null, type = null, organ = null;
                foreach (var role in block.Roles.OrderBy(item => item.Key))
                {
                    LocalParagraphSnapshot paragraph;
                    if (!byIndex.TryGetValue(role.Key, out paragraph)) continue;
                    if (role.Value == "codeNumber" && code == null) code = paragraph.Text;
                    else if (role.Value == "typeName" && type == null) type = paragraph.Text;
                    else if (role.Value == "organName" && organ == null) organ = paragraph.Text;
                }
                if (code == null && type == null) continue;
                var line = (code ?? string.Empty).Split('\r', '\n', '\v', '\a')
                    .FirstOrDefault(item => Regex.IsMatch(item, @"^\s*Số\b", RegexOptions.IgnoreCase));
                var kind = VbqpplRegimePolicy.KindFromCodeNumber(line);
                return kind != VbqpplDocumentKind.Other ? kind : VbqpplRegimePolicy.KindFromHeader(type, organ);
            }
            return VbqpplDocumentKind.Other;
        }

        private static void CheckPlaceDate(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles, IReadOnlyList<LogicalDocumentBlock> blocks)
        {
            var party = IsParty(snapshot);
            foreach (var paragraph in WithRole(snapshot, roles, "placeAndIssuedDate"))
            {
                CheckStyle(findings, "ND30-PL1-M2-K4-STYLE", paragraph, rules, party ? 14 : 13, 14, false, true,
                    party ? 1 : HeaderLayoutPolicy.DateAlignment(blocks, paragraph.Index), "Địa danh và ngày tháng");
                var match = PlaceDate.Match(paragraph.Text);
                if (!match.Success) continue;
                if (match.Groups["comma"].Length == 0)
                    findings.Add(Span("ND30-PL1-M2-K4-COMMA", paragraph, match.Groups["place"].Index, match.Groups["place"].Length,
                        "Thiếu dấu phẩy sau địa danh.", "Thêm dấu phẩy sau địa danh.", rules));
                var place = match.Groups["place"];
                if (!IsTitleCase(place.Value.Trim()))
                    findings.Add(Span("ND30-PL1-M2-K4-CASE", paragraph, place.Index, place.Length, "Địa danh sai chữ hoa.", "Viết hoa tên riêng địa danh.", rules));
                foreach (var groupName in new[] { "day", "month" })
                {
                    var group = match.Groups[groupName];
                    int value;
                    if (group.Length == 1 && int.TryParse(group.Value, out value) && value < 10 && (groupName == "day" || value <= 2))
                        findings.Add(Span("ND30-PL1-M2-K4-PAD", paragraph, group.Index, group.Length, "Ngày hoặc tháng thiếu số 0 phía trước.", "Đệm 0 cho ngày dưới 10 và tháng 1, 2.", rules));
                }
            }
        }

        private static void CheckTypeAndSubject(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            foreach (var paragraph in WithRole(snapshot, roles, "typeName"))
            {
                // PL I NĐ 187/2025/NĐ-CP, Mục 1, Phần II, khoản 4 điểm b: tên loại cỡ chữ 14.
                if (VbqpplRegimePolicy.IsVbqppl(snapshot))
                    CheckStyle(findings, VbqpplTypeNameCode, paragraph, rules,
                        VbqpplRegimePolicy.TypeNameFontPoints, VbqpplRegimePolicy.TypeNameFontPoints, true, false, 1, "Tên loại văn bản");
                else
                    CheckStyle(findings, "ND30-PL1-M2-K5A-TYPE", paragraph, rules, party ? 15 : 13, party ? 16 : 14, true, false, 1, "Tên loại văn bản");
            }
            foreach (var paragraph in WithRole(snapshot, roles, "subject"))
                CheckStyle(findings, "ND30-PL1-M2-K5A-SUBJ", paragraph, rules, party ? 14 : 13, party ? 15 : 14, true, false, 1, "Trích yếu");
            foreach (var paragraph in WithRole(snapshot, roles, "subjectContinuation"))
                CheckStyle(findings, "ND30-PL1-M2-K5A-SUBJ", paragraph, rules, party ? 14 : 13, party ? 15 : 14, true, false, 1, "Trích yếu");
            foreach (var paragraph in WithRole(snapshot, roles, "officialLetterSubject"))
            {
                CheckStyle(findings, "ND30-PL1-M2-K5B-STYLE", paragraph, rules, 12, party ? 12 : 13, false, party, party ? 1 : 1, "Trích yếu công văn");
                var prefix = party ? OfficialLetterSubjectPartyRegex : OfficialLetterSubjectStateRegex;
                if (!prefix.IsMatch(paragraph.Text))
                    findings.Add(Paragraph("ND30-PL1-M2-K5B-SPACE", paragraph, "Trích yếu công văn sai tiền tố hoặc khoảng cách.",
                        party ? "Trình bày trích yếu công văn bằng chữ thường, cỡ 12, nghiêng." : "Bắt đầu bằng V/v hoặc Về việc và một khoảng trắng.", rules));
            }
        }

        private static void CheckLegalBasisAndCitations(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            // A document can contain more than one independent "Căn cứ..." block
            // (for example, a formal preamble and a later explanatory subsection).
            // Punctuation is determined inside each consecutive non-empty block, not
            // across every legal-basis paragraph in the whole document.
            var mainParagraphs = Scannable(snapshot)
                .Where(p => p.StoryType == "wdMainTextStory")
                .OrderBy(p => p.Index)
                .ToArray();
            var legalBasisBlocks = ConsecutiveRoleBlocks(mainParagraphs, roles, "legalBasis");
            // A VBQPPL preamble ends with the "... ban hành ..." formula, not with the last
            // căn cứ; its own check runs in CheckVbqpplDocument.
            if (VbqpplRegimePolicy.IsVbqppl(snapshot)) legalBasisBlocks = Array.Empty<IReadOnlyList<LocalParagraphSnapshot>>();
            foreach (var bases in legalBasisBlocks)
            {
                for (var index = 0; index < bases.Count; index++)
                {
                    var paragraph = bases[index];
                    CheckStyle(findings, "ND30-PL1-M2-K6A-STYLE", paragraph, rules, party ? 14 : 13, party ? 15 : 14, false, true, 3, "Căn cứ pháp lý");
                    var printable = TrimParagraphTerminator(paragraph.Text).TrimEnd();
                    var isLast = index == bases.Count - 1;
                    var expected = isLast ? "." : ";";
                    if (printable.Length > 0 && !printable.EndsWith(expected, StringComparison.Ordinal))
                    {
                        var offset = Math.Max(0, printable.Length - 1);
                        findings.Add(Span("ND30-PL1-M2-K6A-PUNCT", paragraph, offset, 1,
                            "Căn cứ pháp lý sai dấu kết thúc.",
                            isLast
                                ? "Thay dấu kết thúc hiện tại hoặc thêm dấu chấm (.) sau căn cứ cuối."
                                : "Thay dấu kết thúc hiện tại hoặc thêm dấu chấm phẩy (;) sau căn cứ này.",
                            rules));
                    }
                    if (party && !DashBulletPrefixRegex.IsMatch(paragraph.Text))
                        findings.Add(ParagraphQualified("ND30-PL1-M2-K6A-STYLE", paragraph,
                            "dash", "Căn cứ của văn bản Đảng thiếu gạch ngang đầu dòng.",
                            "Thêm một dấu gạch ngang trước mỗi căn cứ.", rules));
                }
            }
            var scan = mainParagraphs;
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var paragraph in scan)
            {
                string paragraphRole;
                var isLegalBasis = roles.TryGetValue(paragraph.Index, out paragraphRole) &&
                    string.Equals(paragraphRole, "legalBasis", StringComparison.Ordinal);
                var citations = Citation.Matches(paragraph.Text).Cast<Match>().ToArray();
                for (var citationIndex = 0; citationIndex < citations.Length; citationIndex++)
                {
                    var match = citations[citationIndex];
                    var citedType = match.Groups["type"].Value;
                    var isLawOrOrdinance = LawOrOrdinanceRegex.IsMatch(citedType);
                    var so = match.Groups["so"];
                    if (!isLawOrOrdinance && so.Length == 0)
                        findings.Add(Span("ND30-PL1-M2-K6B-SO", paragraph, match.Index, match.Length, "Viện dẫn thiếu từ số.", "Thêm từ số sau tên loại văn bản.", rules));
                    var code = match.Groups["code"].Value.TrimEnd('.', ',', ';', ':');
                    if (!isLawOrOrdinance && seen.Add(code))
                    {
                        var segmentEnd = citationIndex + 1 < citations.Length
                            ? citations[citationIndex + 1].Index
                            : paragraph.Text.Length;
                        var segment = paragraph.Text.Substring(match.Index, segmentEnd - match.Index);
                        var hasFullDate = FullDateInTextRegex.IsMatch(segment);
                        var hasAbbreviatedDate = AbbreviatedDate.IsMatch(segment);
                        var hasShortDate = LegalBasisShortDate.IsMatch(segment);
                        var hasIssuingAgency = segment.IndexOf("của ", StringComparison.OrdinalIgnoreCase) >= 0;
                        if ((!hasFullDate && !hasAbbreviatedDate && !hasShortDate) || !hasIssuingAgency)
                            findings.Add(Span("ND30-PL1-M2-K6B-CITE", paragraph, match.Index, match.Length, "Lần viện dẫn đầu thiếu ngày ban hành hoặc cơ quan ban hành.", "Ghi đủ tên loại, số, ký hiệu, ngày và cơ quan ban hành.", rules));
                    }
                }
            }
        }

        private static void CheckStructure(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var paragraphs = Scannable(snapshot).Where(p => p.StoryType == "wdMainTextStory").OrderBy(p => p.Index).ToArray();
            var articles = paragraphs.Select(p => new { Paragraph = p, Match = Article.Match(p.Text) }).Where(x => x.Match.Success).ToArray();
            int? previousArticle = null;
            foreach (var item in articles)
            {
                int number;
                int.TryParse(item.Match.Groups["number"].Value, out number);
                var problems = new List<string>();
                if (previousArticle.HasValue && number != previousArticle.Value + 1) problems.Add("số điều không liên tục");
                if (item.Paragraph.FirstLineIndentPoints.HasValue &&
                    !Between(item.Paragraph.FirstLineIndentPoints.Value, 10, 12.7))
                    problems.Add("thụt đầu dòng sai");
                if (item.Paragraph.Bold.HasValue && !item.Paragraph.Bold.Value) problems.Add("chưa in đậm");
                if (problems.Count > 0)
                    findings.Add(Paragraph("ND30-PL1-M2-K6D-ARTICLE", item.Paragraph, "Điều " + number + " sai thể thức: " + string.Join(", ", problems) + ".", "Sửa số thứ tự, thụt dòng và kiểu chữ của điều.", rules));
                if (string.IsNullOrWhiteSpace(item.Match.Groups["title"].Value))
                    findings.Add(Paragraph("ND30-PL1-M2-K6D-TITLE", item.Paragraph, "Điều " + number + " thiếu tiêu đề.", "Bổ sung tiêu đề sau số điều.", rules));
                previousArticle = number;
            }
            if (articles.Length > 0)
            {
                foreach (var paragraph in paragraphs.Where(p => Clause.IsMatch(p.Text)))
                    if (paragraph.Italic.HasValue && paragraph.Italic.Value)
                        findings.Add(Paragraph("ND30-PL1-M2-K6D-CLAUSE", paragraph, "Khoản đang in nghiêng.", "Khoản dùng kiểu chữ đứng.", rules));
            }
            var pointAlphabet = new[] { "a", "b", "c", "d", "đ", "e", "g", "h", "i", "k", "l", "m", "n", "o", "p", "q", "r", "s", "t", "u", "v", "x", "y" };
            int previousPoint = -1;
            foreach (var paragraph in paragraphs)
            {
                var match = Point.Match(paragraph.Text);
                if (!match.Success)
                {
                    if (Article.IsMatch(paragraph.Text) || Clause.IsMatch(paragraph.Text)) previousPoint = -1;
                    continue;
                }
                var pointStyleProblems = new List<string>();
                if (!paragraph.Bold.HasValue) pointStyleProblems.Add("đậm/không đậm chưa đồng nhất");
                else if (paragraph.Bold.Value) pointStyleProblems.Add("đang in đậm");
                if (!paragraph.Italic.HasValue) pointStyleProblems.Add("nghiêng/đứng chưa đồng nhất");
                else if (paragraph.Italic.Value) pointStyleProblems.Add("đang in nghiêng");
                if (pointStyleProblems.Count > 0)
                    findings.Add(Paragraph("ND30-PL1-M2-K6D-POINT", paragraph,
                        "Điểm sai kiểu chữ: " + string.Join(", ", pointStyleProblems) + ".",
                        "Bỏ in đậm và in nghiêng cho toàn bộ điểm; trình bày bằng chữ đứng, không đậm.", rules));
                var current = Array.IndexOf(pointAlphabet, match.Groups["letter"].Value.ToLower(Vietnamese));
                if (previousPoint >= 0 && current != previousPoint + 1)
                    findings.Add(Span("ND30-PL1-M2-K6D-ALPHABET", paragraph, match.Groups["letter"].Index, match.Groups["letter"].Length,
                        "Thứ tự điểm không liên tục theo bảng chữ cái tiếng Việt.", "Sắp xếp a, b, c, d, đ, e, g...", rules));
                previousPoint = current;
            }
        }

        private static void CheckSignerAndRecipients(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var party = IsParty(snapshot);
            foreach (var paragraph in WithRole(snapshot, roles, "signerAuthority"))
            {
                // PL I NĐ 187/2025/NĐ-CP, Mục 1, Phần II, khoản 7 điểm b: chức vụ cỡ chữ 13.
                if (VbqpplRegimePolicy.IsVbqppl(snapshot))
                    CheckStyle(findings, VbqpplSignerCode, paragraph, rules,
                        VbqpplRegimePolicy.SignerAuthorityFontPoints, VbqpplRegimePolicy.SignerAuthorityFontPoints,
                        true, false, 1, "Quyền hạn, chức vụ người ký");
                else
                    CheckStyle(findings, "ND30-PL1-M2-K7D-STYLE", paragraph, rules, party ? 14 : 13, 14, true, false, 1, "Quyền hạn, chức vụ người ký");
                var match = (party ? SignerAuthorityPartyAbbrRegex : SignerAuthorityStateAbbrRegex).Match(paragraph.Text);
                if (match.Success && match.Groups["abbr"].Value.Any(char.IsLower))
                    findings.Add(Span("ND30-PL1-M2-K7B-AUTH", paragraph, match.Groups["abbr"].Index, match.Groups["abbr"].Length,
                        "Chữ viết tắt thẩm quyền ký viết thường.", party ? "Viết hoa T/M, K/T, T/L hoặc Q." : "Viết hoa TM., KT., TL., TUQ. hoặc Q.", rules));
            }
            foreach (var paragraph in Scannable(snapshot).Where(p => SalutationStartRegex.IsMatch(p.Text)))
            {
                CheckStyle(findings, "ND30-PL1-M2-K9A-LAYOUT", paragraph, rules, party ? 14 : 13, party ? 15 : 14,
                    false, party, paragraph.Alignment.GetValueOrDefault(3), "Kính gửi/Kính trình");
                var role = roles.ContainsKey(paragraph.Index) ? roles[paragraph.Index] : string.Empty;
                if (paragraph.Text.IndexOf(':') < 0)
                    findings.Add(Paragraph("ND30-PL1-M2-K9A-COLON", paragraph, "Thiếu dấu hai chấm sau Kính gửi.", "Viết Kính gửi: ...", rules));
                if (role == "recipientSalutation" && !WithRole(snapshot, roles, "recipientSalutationList").Any())
                    findings.Add(ParagraphQualified("ND30-PL1-M2-K9A-LAYOUT", paragraph,
                        "structure", "Kính gửi tách dòng nhưng không có danh sách bên dưới.",
                        "Một nơi thì viết cùng dòng; nhiều nơi thì xuống dòng có gạch đầu dòng.", rules));
                if (role == "recipientSalutationInline" && !Regex.IsMatch(paragraph.Text, @"[._…]{3,}") &&
                    !(roles.TryGetValue(paragraph.Index + 1, out var followingRole) && followingRole == "recipientSalutationList") &&
                    !paragraph.Text.Trim().EndsWith(".", StringComparison.Ordinal))
                    findings.Add(Paragraph("ND30-PL1-M2-K9A-INLINE-END", paragraph, "Kính gửi viết cùng dòng chưa kết thúc bằng dấu chấm.", "Thêm dấu chấm cuối dòng.", rules));
            }
            foreach (var salutationBlock in ConsecutiveRoleBlocks(Scannable(snapshot).OrderBy(p => p.Index), roles, "recipientSalutationList"))
            {
            var salutationItems = salutationBlock.ToArray();
            for (var i = 0; i < salutationItems.Length; i++)
            {
                var text = (string.IsNullOrWhiteSpace(salutationItems[i].ListMarker) ? "" : salutationItems[i].ListMarker + " ") + salutationItems[i].Text.Trim();
                // Dotted/underscore fill-in areas are authored form fields, not
                // punctuation to append or replace automatically.
                if (Regex.IsMatch(text, @"[._…]{3,}")) continue;
                var expectedEnd = i == salutationItems.Length - 1 ? "." : ";";
                if (!text.StartsWith("-", StringComparison.Ordinal) || !text.EndsWith(expectedEnd, StringComparison.Ordinal))
                    findings.Add(Paragraph("ND30-PL1-M2-K9A-PUNCT", salutationItems[i], "Danh sách Kính gửi sai gạch đầu dòng hoặc dấu kết thúc.", "Dùng gạch đầu dòng; chấm phẩy giữa các mục và chấm ở mục cuối.", rules));
            }
            }
            foreach (var paragraph in WithRole(snapshot, roles, "recipientLabel"))
            {
                CheckStyle(findings, "ND30-PL1-M2-K9B-LABEL", paragraph, rules, party ? 14 : 12, party ? 14 : 12,
                    !party, !party, 0, "Nơi nhận");
                if (party && (!paragraph.Underline.HasValue || paragraph.Underline.Value == 0))
                    findings.Add(ParagraphQualified("ND30-PL1-M2-K9B-LABEL", paragraph,
                        "underline", "Nơi nhận của văn bản Đảng chưa gạch chân.",
                        "Gạch chân cụm từ Nơi nhận.", rules));
            }
            foreach (var recipientBlock in ConsecutiveRoleBlocks(Scannable(snapshot).OrderBy(p => p.Index), roles, "recipientList"))
            {
            var recipientItems = recipientBlock.ToArray();
            for (var i = 0; i < recipientItems.Length; i++)
            {
                CheckStyle(findings, "ND30-PL1-M2-K9B-LIST", recipientItems[i], rules, party ? 12 : 11,
                    party ? 12 : 11, false, false, 0, "Danh sách Nơi nhận");
                if (Math.Abs(recipientItems[i].LeftIndentPoints.GetValueOrDefault()) > 1.5d ||
                    Math.Abs(recipientItems[i].FirstLineIndentPoints.GetValueOrDefault()) > 1.5d)
                    findings.Add(ParagraphQualified("ND30-PL1-M2-K9B-LIST", recipientItems[i], "indent",
                        "Danh sách Nơi nhận bị thụt lề.", "Đặt gạch đầu dòng sát lề trái.", rules));
            }
            }
        }

        private static void CheckAppendices(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var labels = WithRole(snapshot, roles, "appendixLabel").OrderBy(p => p.Index).ToArray();
            if (labels.Length == 0) return;
            var first = labels[0].Index;
            if (!Scannable(snapshot).Any(p => p.Index < first && p.Text.IndexOf("phụ lục", StringComparison.OrdinalIgnoreCase) >= 0))
                findings.Add(Paragraph("ND30-PL1-M3-K1A-REF", labels[0], "Văn bản có phụ lục nhưng phần nội dung chưa nhắc tới.", "Bổ sung chỉ dẫn về phụ lục kèm theo.", rules));
            if (labels.Length > 1)
            {
                foreach (var label in labels)
                    if (!AppendixNumberedRegex.IsMatch(label.Text))
                        findings.Add(Paragraph("ND30-PL1-M3-K1A-NUM", label, "Phụ lục chưa có số thứ tự.",
                            "Dùng số Ả Rập (Phụ lục 1, 2, 3...) hoặc số La Mã (Phụ lục I, II, III...).", rules));
            }
            var pageNumberSections = new HashSet<int>();
            foreach (var label in labels)
            {
                CheckStyle(findings, "ND30-PL1-M3-K1B", label, rules, 14, 14, true, false, 1, "Nhãn phụ lục");
                var nextLabelIndex = labels.Where(item => item.Index > label.Index)
                    .Select(item => item.Index).DefaultIfEmpty(int.MaxValue).First();
                var titleLines = WithRole(snapshot, roles, "appendixTitle")
                    .Where(item => item.SectionIndex == label.SectionIndex && item.Index > label.Index &&
                        item.Index < nextLabelIndex)
                    .OrderBy(item => item.Index)
                    .ToArray();
                foreach (var title in titleLines)
                {
                    CheckStyle(findings, "ND30-PL1-M3-K1B", title, rules, 13, 14, true, false, 1, "Tên phụ lục");
                    if (!IsUppercaseText(title.Text))
                        findings.Add(ParagraphQualified("ND30-PL1-M3-K1B", title,
                            "uppercase", "Tên phụ lục chưa viết hoa.",
                            "Viết hoa toàn bộ tên Phụ lục, cỡ chữ 13–14, in đậm và căn giữa.", rules));
                }
                var reference = WithRole(snapshot, roles, "appendixReference")
                    .FirstOrDefault(item => item.SectionIndex == label.SectionIndex &&
                        item.Index > label.Index && item.Index < nextLabelIndex);
                if (reference != null)
                    CheckStyle(findings, "ND30-PL1-M3-K1C", reference, rules, 13, 14, false, true, 1,
                        "Thông tin kèm theo phụ lục");
                else
                    findings.Add(Paragraph("ND30-PL1-M3-K1C", label,
                        "Phụ lục thiếu dòng thông tin kèm theo văn bản.",
                        "Thêm dòng căn giữa, cỡ chữ 13–14, in nghiêng theo dạng: (Kèm theo Văn bản số ... ngày ... tháng ... năm ... của ...).",
                        rules));

                var digitalInfo = Scannable(snapshot)
                    .Where(p => p.SectionIndex == label.SectionIndex && p.Index < label.Index &&
                        roles.TryGetValue(p.Index, out var role) && role == "appendixDigitalSignatureInfo")
                    .OrderByDescending(p => p.Index)
                    .Take(3)
                    .FirstOrDefault();
                if (digitalInfo != null)
                    CheckStyle(findings, "ND30-PL1-M3-K1C", digitalInfo, rules, 10, 10, false, false, 2,
                        "Thông tin ký số của Phụ lục điện tử");
                var section = snapshot.Sections.FirstOrDefault(s => s.Index == label.SectionIndex);
                if (section != null && !section.RestartPageNumbering &&
                    pageNumberSections.Add(section.Index))
                    findings.Add(Section("ND30-PL1-M3-K1D", section.Index,
                        "Phụ lục chưa đánh số trang riêng.",
                        "Tạo section riêng và đánh số trang lại từ đầu cho từng Phụ lục.", rules));
            }
        }

        private static bool IsUppercaseText(string value)
        {
            var letters = (value ?? string.Empty).Where(char.IsLetter).ToArray();
            return letters.Length == 0 || new string(letters) == new string(letters).ToUpper(Vietnamese);
        }

        private static void CheckFontSizeConsistency(ICollection<AnnotationFinding> findings, LocalScanSnapshot snapshot,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            var recognized = Scannable(snapshot).Where(p => roles.ContainsKey(p.Index) && p.FontSizePoints.HasValue).ToArray();
            foreach (var paragraph in recognized)
            {
                double min;
                double max;
                ExpectedSize(roles[paragraph.Index], rules, out min, out max);
                var size = paragraph.FontSizePoints.GetValueOrDefault();
                if (min > 0 && (size < min - .1 || size > max + .1))
                {
                    findings.Add(ParagraphQualified("ND30-PL1-MV-CT1", paragraph,
                        "role", "Cỡ chữ không nhất quán với vai trò được nhận diện.",
                        "Dùng cỡ chữ theo thành phần thể thức.", rules));
                }
            }
        }

        private static void CheckHiddenCharacters(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph, LocalRulePack rules)
        {
            foreach (var hidden in rules.HiddenCharacters)
            {
                var offset = 0;
                while ((offset = paragraph.Text.IndexOf(hidden, offset)) >= 0)
                {
                    findings.Add(Span("LOCAL-TYPO-HIDDEN", paragraph, offset, 1, "Có ký tự ẩn U+" + ((int)hidden).ToString("X4", CultureInfo.InvariantCulture) + ".", "Loại bỏ ký tự ẩn.", rules));
                    offset++;
                }
            }
        }

        /// <summary>
        /// A word typed with Latin Eth (Ð/ð) instead of Đ/đ looks correct, so the
        /// lexicon check would skip it as a capitalized name or heading. Report it
        /// regardless of case with the exact replacement 1-Click applies.
        /// </summary>
        private static void CheckLookalikeLetters(ICollection<AnnotationFinding> findings,
            LocalParagraphSnapshot paragraph, LocalRulePack rules,
            VietnameseLexiconSpellChecker lexicon, IReadOnlyList<VietnameseTokenSpan> tokens)
        {
            foreach (var token in tokens)
            {
                if (token.Kind != VietnameseTokenKind.Word &&
                    token.Kind != VietnameseTokenKind.AcronymOrUpper) continue;
                var correction = lexicon.FindLookalikeCorrection(token.Text);
                if (correction == null) continue;
                findings.Add(Span("LOCAL-TYPO-LEXICON", paragraph, token.StartOffset, token.Length,
                    "Từ “" + token.Text + "” dùng chữ Ð (Latin Eth) trông giống Đ nhưng khác mã ký tự.",
                    "Sửa thành “" + correction + "”.", rules));
            }
        }

        /// <summary>
        /// Report-only: a placeholder needs the author's real data (number, signer,
        /// date, figures), so it is never filled or removed automatically.
        /// </summary>
        private static void CheckDraftPlaceholders(ICollection<AnnotationFinding> findings,
            LocalParagraphSnapshot paragraph, LocalRulePack rules)
        {
            foreach (Match match in DraftPlaceholderRegex.Matches(paragraph.Text))
            {
                if (!match.Success || match.Length == 0) continue;
                var value = match.Value;
                // "<tên cơ quan>" or "<số>" is a slot; "<br>" or "<div>" is markup.
                if (value[0] == '<' && value[1] != '<' &&
                    value.IndexOf(' ') < 0 && value.All(character => character < 128))
                    continue;
                findings.Add(Span("LOCAL-TYPO-PLACEHOLDER", paragraph, match.Index, match.Length,
                    "Còn chỗ giữ chỗ “" + value + "” chưa điền.",
                    "Điền nội dung thật trước khi ban hành; không để ký hiệu giữ chỗ trong văn bản.", rules));
            }
        }

        private static void CheckDictionary(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph,
            LocalRulePack rules, string documentId, PersonalDictionaryManager personalDictionary)
        {
            if (string.IsNullOrWhiteSpace(paragraph.Text)) return;
            var mapped = NormalizedTextOffsetMap.Create(paragraph.Text);

            foreach (var correction in rules.Corrections)
            foreach (var occurrence in WholePhraseMatches(mapped, correction.Wrong))
            {
                var actual = paragraph.Text.Substring(occurrence.Item1, occurrence.Item2);
                if (personalDictionary.IsKnownOrIgnored(actual, documentId)) continue;
                findings.Add(Span("LOCAL-TYPO-DICT", paragraph, occurrence.Item1, occurrence.Item2, "Cụm từ có thể sai chính tả.", "Nên dùng “" + ApplyCase(actual, correction.Replacement) + "”.", rules));
            }

            foreach (var pair in ChuanHoa.Client.Core.Lexicon.VietnameseConfusionSets.AdministrativeConfusionPairs)
            foreach (var occurrence in WholePhraseMatches(mapped, pair.Key))
            {
                if (OverlapsExistingTextFinding(findings, paragraph, occurrence.Item1, occurrence.Item2)) continue;
                var actual = paragraph.Text.Substring(occurrence.Item1, occurrence.Item2);
                if (personalDictionary.IsKnownOrIgnored(actual, documentId)) continue;
                findings.Add(Span("LOCAL-TYPO-DICT", paragraph, occurrence.Item1, occurrence.Item2,
                    "Cụm từ “" + actual + "” có thể sai ngữ cảnh.",
                    "Nên dùng “" + ApplyCase(actual, pair.Value) + "”.", rules));
            }
        }

        private static void CheckLexicon(ICollection<AnnotationFinding> findings,
            LocalParagraphSnapshot paragraph, LocalRulePack rules,
            VietnameseLexiconSpellChecker lexicon, string documentId,
            PersonalDictionaryManager personalDictionary, IReadOnlyList<VietnameseTokenSpan> tokens,
            bool inUnitColumn, ISet<string> documentVocabulary)
        {
            if (lexicon.Count == 0) return;
            var mapped = NormalizedTextOffsetMap.Create(paragraph.Text);
            var protectedDictionaryPhrases = FindPersonalDictionaryPhraseSpans(
                mapped, personalDictionary.GetUserWords());
            var leadingMarker = LeadingListMarkers.Match(paragraph.Text);
            var contentStart = leadingMarker.Success ? leadingMarker.Groups["letter"].Index : -1;
            for (var tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++)
            {
                var token = tokens[tokenIndex];
                var normalizedToken = token.Text.Normalize(NormalizationForm.FormC);
                if (token.Kind != VietnameseTokenKind.Word || token.Length == 0 ||
                    (contentStart >= 0 && token.StartOffset + token.Length <= contentStart) ||
                    IsCoveredBySpan(token.StartOffset, token.Length, protectedDictionaryPhrases) ||
                    ShouldIgnoreLexiconToken(token, tokens) || lexicon.IsKnown(normalizedToken) ||
                    documentVocabulary.Contains(normalizedToken) ||
                    ContextualTokenClassifier.Classify(tokens, tokenIndex, inUnitColumn) !=
                        ContextualTokenKind.None ||
                    personalDictionary.IsKnownOrIgnored(normalizedToken, documentId) ||
                    OverlapsExistingTextFinding(findings, paragraph, token.StartOffset, token.Length))
                    continue;
                var suggestion = lexicon.FindDeterministicCorrection(normalizedToken) ??
                    lexicon.FindPhoneticSuggestion(normalizedToken);
                findings.Add(Span("LOCAL-TYPO-LEXICON", paragraph, token.StartOffset, token.Length,
                    "Từ “" + token.Text + "” không có trong từ điển tiếng Việt.",
                    suggestion == null
                        ? "Kiểm tra và thay “" + token.Text + "” bằng từ tiếng Việt đúng theo ngữ cảnh."
                        : "Sửa thành “" + suggestion + "”.",
                    rules));
            }
        }

        private static IReadOnlyList<Tuple<int, int>> FindPersonalDictionaryPhraseSpans(
            NormalizedTextOffsetMap mapped, IEnumerable<string> entries)
        {
            var spans = new List<Tuple<int, int>>();
            foreach (var entry in entries.Where(item => item.Any(char.IsWhiteSpace)))
            foreach (var occurrence in WholePhraseMatches(mapped, entry))
                spans.Add(occurrence);
            return spans;
        }

        /// <summary>
        /// Paragraphs below a table header "Đơn vị tính"/"ĐVT" in the same column:
        /// every short token there is a unit ("Kg", "md", "m2"), whatever the lexicon says.
        /// </summary>
        private static HashSet<int> FindUnitColumnParagraphs(IReadOnlyList<LocalParagraphSnapshot> paragraphs)
        {
            var headers = paragraphs.Where(paragraph => paragraph.IsInTable && paragraph.TableIndex.HasValue &&
                    paragraph.RowIndex.HasValue && paragraph.CellIndex.HasValue &&
                    UnitColumnHeaderRegex.IsMatch(paragraph.Text.Normalize(NormalizationForm.FormC)))
                .ToArray();
            var result = new HashSet<int>();
            if (headers.Length == 0) return result;
            foreach (var paragraph in paragraphs)
                if (paragraph.IsInTable && headers.Any(header => header.StoryType == paragraph.StoryType &&
                        header.TableIndex == paragraph.TableIndex && header.CellIndex == paragraph.CellIndex &&
                        header.RowIndex < paragraph.RowIndex))
                    result.Add(paragraph.Index);
            return result;
        }

        /// <summary>
        /// Short tokens the document itself uses as units or codes (in a unit column,
        /// behind "ĐVT:" or glued to a number, e.g. "120md"); they are accepted in the
        /// document's other paragraphs too ("đơn giá tính theo md").
        /// </summary>
        private static HashSet<string> CollectDocumentUnits(IReadOnlyList<LocalParagraphSnapshot> paragraphs,
            IReadOnlyList<IReadOnlyList<VietnameseTokenSpan>> tokens, ISet<int> unitColumn)
        {
            var units = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (var paragraphIndex = 0; paragraphIndex < paragraphs.Count; paragraphIndex++)
            {
                var paragraphTokens = tokens[paragraphIndex];
                var inUnitColumn = unitColumn.Contains(paragraphs[paragraphIndex].Index);
                for (var tokenIndex = 0; tokenIndex < paragraphTokens.Count; tokenIndex++)
                    if (ContextualTokenClassifier.IsDocumentUnitEvidence(paragraphTokens, tokenIndex, inUnitColumn))
                        units.Add(paragraphTokens[tokenIndex].Text.Normalize(NormalizationForm.FormC));
            }
            return units;
        }

        /// <summary>
        /// Foreign technical terms the document repeats ("inox", "granite", "aptomat"):
        /// a Latin word without diacritics that occurs at least three times and is not
        /// unaccented Vietnamese ("khong") is part of the document's own vocabulary.
        /// A one-off misspelling is not repeated identically, so it is still reported.
        /// </summary>
        private static void CollectRepeatedForeignTerms(ISet<string> vocabulary,
            IReadOnlyList<IReadOnlyList<VietnameseTokenSpan>> tokens, VietnameseLexiconSpellChecker lexicon)
        {
            var counts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (var paragraphTokens in tokens)
            foreach (var token in paragraphTokens)
                if (token.Kind == VietnameseTokenKind.Word && token.Text.Length >= 4 &&
                    token.Text.All(character => character < 128 && char.IsLetter(character)))
                    counts[token.Text] = counts.TryGetValue(token.Text, out var count) ? count + 1 : 1;
            foreach (var entry in counts)
                if (entry.Value >= RepeatedForeignTermMinimum && !lexicon.IsKnown(entry.Key) &&
                    !lexicon.IsUnaccentedVietnamese(entry.Key))
                    vocabulary.Add(entry.Key);
        }

        private static bool IsCoveredBySpan(int start, int length,
            IEnumerable<Tuple<int, int>> spans)
        {
            var end = start + length;
            return spans.Any(span => start >= span.Item1 && end <= span.Item1 + span.Item2);
        }

        private static bool ShouldIgnoreLexiconToken(VietnameseTokenSpan token,
            IReadOnlyList<VietnameseTokenSpan> tokens)
        {
            var value = token.Text;
            var letters = value.Where(char.IsLetter).ToArray();
            if (letters.Length == 0) return true;
            if (letters.Length > 1 && letters.All(char.IsUpper)) return true;
            if (char.IsUpper(letters[0]) && !IsSentenceStart(token, tokens)) return true;
            if (AllowedForeignWords.Contains(value)) return true;
            if (letters.Length == 1)
                return "aàạảãáeèẹẻẽéêềệểễếiìịỉĩíoòọỏõóôồộổỗốơờợởỡớuùụủũúưừừữứyỳỵỷỹý".IndexOf(char.ToLower(letters[0], Vietnamese)) >= 0;
            return false;
        }

        private static bool IsSentenceStart(VietnameseTokenSpan token,
            IReadOnlyList<VietnameseTokenSpan> tokens)
        {
            var position = -1;
            for (var tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++)
            {
                if (ReferenceEquals(tokens[tokenIndex], token))
                {
                    position = tokenIndex;
                    break;
                }
            }
            for (var index = position - 1; index >= 0; index--)
            {
                var previous = tokens[index];
                if (previous.Kind == VietnameseTokenKind.Whitespace) continue;
                return previous.Kind == VietnameseTokenKind.Punctuation &&
                    (previous.Text == "." || previous.Text == "!" || previous.Text == "?");
            }
            return true;
        }

        private static bool OverlapsExistingTextFinding(IEnumerable<AnnotationFinding> findings,
            LocalParagraphSnapshot paragraph, int start, int length)
        {
            var end = start + length;
            return findings.Any(item => item.Anchor.Kind == AnnotationAnchorKind.TextSpan &&
                item.Anchor.ParagraphIndex == paragraph.Index &&
                item.Anchor.StartOffset.HasValue && item.Anchor.Length.HasValue &&
                start < item.Anchor.StartOffset.Value + item.Anchor.Length.Value &&
                item.Anchor.StartOffset.Value < end);
        }

        private static void CheckTelex(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph, LocalRulePack rules)
        {
            foreach (var rule in rules.TelexRules)
            {
                Regex regex;
                try { regex = GetDynamicRegex(rule.Pattern); }
                catch (ArgumentException) { continue; }
                AddMatches(findings, paragraph, regex, "LOCAL-TYPO-TELEX", "Có dấu hiệu Telex chưa chuyển xong.", "Kiểm tra và đổi thành “" + rule.Replacement + "”.", rules);
            }
        }

        private static void CheckBareShortDates(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            if (paragraph.IsInTable || paragraph.StoryType != "wdMainTextStory") return;
            string role;
            if (!roles.TryGetValue(paragraph.Index, out role) || role != "legalBasis") return;
            foreach (Match match in LegalBasisShortDate.Matches(paragraph.Text))
            {
                var prefix = paragraph.Text.Substring(0, match.Index);
                if (DateTrailingWordRegex.IsMatch(prefix)) continue;
                if (ParenthesizedShortDateRegex.Matches(paragraph.Text).Cast<Match>()
                    .Any(group => match.Index >= group.Index &&
                        match.Index + match.Length <= group.Index + group.Length)) continue;
                findings.Add(Span("ND30-PL1-M2-K6B-DATE", paragraph, match.Index, match.Length,
                    "Ngày viết dạng số nhưng thiếu từ “ngày” phía trước.",
                    "Thêm từ “ngày” trước ngày tháng, ví dụ: ngày " + match.Value + ".", rules));
            }
        }

        private static void CheckSentenceCapitalization(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph,
            LocalRulePack rules, IDictionary<int, string> roles)
        {
            string role;
            if (roles.TryGetValue(paragraph.Index, out role) &&
                (role == "subject" || role == "officialLetterSubject" || role == "nationalMotto" ||
                 role == "recipientLabel" || role == "recipientList" || role == "recipientSalutation" ||
                 role == "recipientSalutationInline" || role == "recipientSalutationList"))
                return;
            bool followsListMarker;
            var first = FirstContentLetterIndex(paragraph.Text, out followsListMarker);
            var reportedOffsets = new HashSet<int>();
            if (first < paragraph.Text.Length && char.IsLower(paragraph.Text[first]))
            {
                findings.Add(Span("ND30-PL2-M1", paragraph, first, 1,
                    followsListMarker ? "Chữ cái đầu nội dung sau ký hiệu chỉ mục chưa viết hoa." : "Chữ cái đầu đoạn chưa viết hoa.",
                    followsListMarker ? "Viết hoa chữ cái đầu nội dung sau ký hiệu chỉ mục." : "Viết hoa chữ cái đầu câu.", rules));
                reportedOffsets.Add(first);
            }
            foreach (Match match in SentenceStartLowerLetterRegex.Matches(paragraph.Text))
            {
                var group = match.Groups["letter"];
                if (followsListMarker && group.Index < first) continue;
                var remaining = paragraph.Text.Substring(group.Index);
                if (AbbrPrefixExemptRegex.IsMatch(remaining)) continue;
                if (!reportedOffsets.Add(group.Index)) continue;
                findings.Add(Span("ND30-PL2-M1", paragraph, group.Index, group.Length, "Chữ cái đầu câu chưa viết hoa.", "Viết hoa chữ cái đầu câu.", rules));
            }
        }

        private static int FirstContentLetterIndex(string text, out bool followsListMarker)
        {
            var markerMatch = LeadingListMarkers.Match(text);
            if (markerMatch.Success)
            {
                followsListMarker = true;
                return markerMatch.Groups["letter"].Index;
            }

            followsListMarker = false;
            return text.TakeWhile(c => !char.IsLetter(c)).Count();
        }

        private static void CheckPersonNames(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph, LocalRulePack rules)
        {
            foreach (Match match in PersonNamePatternRegex.Matches(paragraph.Text))
            {
                var name = match.Groups["name"];
                if (!IsTitleCase(name.Value))
                    findings.Add(Span("ND30-PL2-M2-K1", paragraph, name.Index, name.Length, "Tên người có chữ cái đầu viết thường.", "Viết hoa các thành tố của tên người.", rules, "Warning"));
            }
        }

        private static void CheckConfiguredCapitalizations(ICollection<AnnotationFinding> findings,
            IEnumerable<LocalParagraphSnapshot> paragraphs, LocalRulePack rules, IDictionary<int, string> roles,
            CancellationToken cancellationToken = default(CancellationToken), Action? checkpoint = null)
        {
            var codes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "administrative", "ND30-PL2-M3-K1A" }, { "geographic", "ND30-PL2-M3-K1C" },
                { "terrain", "ND30-PL2-M3-K1D" }, { "region", "ND30-PL2-M3-K1E" },
                { "organ", "ND30-PL2-M4-K1A" }, { "specialOrgan", "ND30-PL2-M4-K1B" },
                { "holiday", "ND30-PL2-M5-K5" }, { "lunarYear", "ND30-PL2-M5-K8A" }
            };
            var paragraphList = paragraphs.ToArray();
            var maps = new Dictionary<int, NormalizedTextOffsetMap>();
            var candidates = new Dictionary<string, HashSet<int>>(StringComparer.Create(Vietnamese, true));
            var fallback = new HashSet<int>();
            foreach (var p in paragraphList)
            {
                checkpoint?.Invoke();
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsMostlyUppercase(p.Text) && !string.IsNullOrWhiteSpace(p.Text))
                {
                    maps[p.Index] = NormalizedTextOffsetMap.Create(p.Text);
                    var normalized = maps[p.Index].Normalized;
                    // Unusual collation-ignorable characters retain the exhaustive
                    // path. The index is only a candidate filter, never a matcher.
                    if (normalized.Any(c => char.GetUnicodeCategory(c) == UnicodeCategory.Format ||
                        char.GetUnicodeCategory(c) == UnicodeCategory.Control ||
                        char.GetUnicodeCategory(c) == UnicodeCategory.NonSpacingMark)) fallback.Add(p.Index);
                    foreach (Match token in Regex.Matches(normalized, @"[\p{L}\p{Nd}]+"))
                    {
                        if (!candidates.TryGetValue(token.Value, out var indexes))
                            candidates[token.Value] = indexes = new HashSet<int>();
                        indexes.Add(p.Index);
                    }
                }
            }
            var byIndex = paragraphList.ToDictionary(p => p.Index);
            foreach (var rule in rules.Capitalizations)
            {
                checkpoint?.Invoke();
                cancellationToken.ThrowIfCancellationRequested();
                string code;
                if (!codes.TryGetValue(rule.Category, out code) || string.IsNullOrWhiteSpace(rule.Expected)) continue;
                var firstToken = Regex.Match(rule.Expected.Normalize(NormalizationForm.FormC), @"^[\p{L}\p{Nd}]+");
                IEnumerable<int> selected = maps.Keys;
                if (firstToken.Success)
                    selected = candidates.TryGetValue(firstToken.Value, out var indexes)
                        ? indexes.Concat(fallback).Distinct() : fallback;
                foreach (var paragraphIndex in selected.OrderBy(i => i))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var paragraph = byIndex[paragraphIndex];
                    string role;
                    if (roles.TryGetValue(paragraph.Index, out role) && IsCapitalizationExemptRole(role)) continue;
                    if (!maps.TryGetValue(paragraph.Index, out var mapped)) continue;
                    foreach (var occurrence in WholePhraseMatches(mapped, rule.Expected))
                    {
                        var actual = paragraph.Text.Substring(occurrence.Item1, occurrence.Item2);
                        if (!string.Equals(actual, rule.Expected, StringComparison.Ordinal))
                            findings.Add(Span(code, paragraph, occurrence.Item1, occurrence.Item2, "Tên riêng sai chữ hoa.", "Viết “" + rule.Expected + "”.", rules,
                                rule.Category == "organ" || rule.Category == "administrative" ? "Warning" : "Error"));
                    }
                }
            }
        }

        private static void CheckAdministrativeNumerals(ICollection<AnnotationFinding> findings,
            IEnumerable<LocalParagraphSnapshot> paragraphs, LocalRulePack rules)
        {
            foreach (var paragraph in paragraphs)
            foreach (Match match in AdministrativeUnitRomanRegex.Matches(paragraph.Text))
            {
                var roman = match.Groups["roman"];
                if (roman.Value.Any(char.IsLower))
                    findings.Add(Span("ND30-PL2-M3-K1B", paragraph, roman.Index, roman.Length, "Số La Mã trong tên đơn vị hành chính viết thường.", "Viết hoa số La Mã.", rules));
            }
        }

        private static void CheckArticleClauseCapitalization(ICollection<AnnotationFinding> findings,
            LocalParagraphSnapshot paragraph, LocalRulePack rules)
        {
            foreach (Match match in StructureLevelHeadingRegex.Matches(paragraph.Text))
            {
                var keyword = match.Groups["keyword"];
                if (keyword.Value.Length > 0 && char.IsLower(keyword.Value[0]))
                    findings.Add(Span("ND30-PL2-M5-K7", paragraph, match.Index, match.Length, "Tên cấp cấu trúc chưa viết hoa.", "Viết hoa chữ cái đầu của Chương, Phần, Mục, Phụ lục.", rules));
            }
            if (ArticleHeadingCheckRegex.IsMatch(paragraph.Text))
            foreach (Match match in ClauseOrPointRefRegex.Matches(paragraph.Text))
            {
                var keyword = match.Groups["keyword"];
                if (keyword.Value.Length > 0 && char.IsUpper(keyword.Value[0]))
                    findings.Add(Span("ND30-PL2-M5-K7", paragraph, keyword.Index, keyword.Length, "Khoản hoặc điểm trong ngữ cảnh viện dẫn Điều đang viết hoa.", "Viết thường khoản, điểm trong cùng cụm viện dẫn.", rules));
            }
        }

        private static bool IsBody(LocalParagraphSnapshot paragraph, IDictionary<int, string> roles)
        {
            if (paragraph.IsInTable || paragraph.StoryType != "wdMainTextStory" || string.IsNullOrWhiteSpace(paragraph.Text)) return false;
            if (roles.ContainsKey(paragraph.Index)) return false;
            var text = paragraph.Text.Trim();
            if (text.Length < 20 || Article.IsMatch(text) || Clause.IsMatch(text) || Point.IsMatch(text)) return false;
            if (IsMostlyUppercase(text)) return false;
            return true;
        }

        private static IEnumerable<LocalParagraphSnapshot> Scannable(LocalScanSnapshot snapshot) =>
            snapshot.Paragraphs.Where(p => !string.IsNullOrWhiteSpace(p.Text));

        private static Dictionary<int, string> MergeRoles(
            IEnumerable<LogicalDocumentBlock> blocks)
        {
            var roles = new Dictionary<int, string>();
            foreach (var block in blocks)
                foreach (var role in block.Roles)
                    roles[role.Key] = role.Value;
            return roles;
        }

        private static IEnumerable<LocalParagraphSnapshot> WithRole(LocalScanSnapshot snapshot, IDictionary<int, string> roles, string role) =>
            snapshot.Paragraphs.Where(p => roles.ContainsKey(p.Index) && roles[p.Index] == role);

        private static IReadOnlyList<IReadOnlyList<LocalParagraphSnapshot>> ConsecutiveRoleBlocks(
            IEnumerable<LocalParagraphSnapshot> paragraphs,
            IDictionary<int, string> roles,
            string role)
        {
            var blocks = new List<IReadOnlyList<LocalParagraphSnapshot>>();
            List<LocalParagraphSnapshot>? current = null;
            int? previousParagraphIndex = null;
            foreach (var paragraph in paragraphs)
            {
                string paragraphRole;
                if (roles.TryGetValue(paragraph.Index, out paragraphRole) &&
                    string.Equals(paragraphRole, role, StringComparison.Ordinal))
                {
                    // Scannable() omits empty Word paragraphs. An index gap therefore
                    // also terminates the current component block.
                    if (current == null || !previousParagraphIndex.HasValue ||
                        paragraph.Index != previousParagraphIndex.Value + 1)
                    {
                        current = new List<LocalParagraphSnapshot>();
                        blocks.Add(current);
                    }
                    current.Add(paragraph);
                }
                else
                {
                    current = null;
                }
                previousParagraphIndex = paragraph.Index;
            }
            return blocks;
        }

        private static LocalParagraphSnapshot LastSubjectParagraph(LocalScanSnapshot snapshot,
            IDictionary<int, string> roles, LocalParagraphSnapshot first)
        {
            var current = first;
            while (true)
            {
                var nextIndex = current.Index + 1;
                string nextRole;
                if (!roles.TryGetValue(nextIndex, out nextRole) || nextRole != "subjectContinuation")
                    return current;
                var next = snapshot.Paragraphs.FirstOrDefault(paragraph => paragraph.Index == nextIndex &&
                    string.Equals(paragraph.StoryType, first.StoryType, StringComparison.Ordinal));
                if (next == null) return current;
                current = next;
            }
        }

        private static int? FirstRole(IDictionary<int, string> roles, params string[] names)
        {
            var match = roles.Where(x => names.Contains(x.Value)).OrderBy(x => x.Key).FirstOrDefault();
            return match.Equals(default(KeyValuePair<int, string>)) ? (int?)null : match.Key;
        }

        private static void CheckStyle(ICollection<AnnotationFinding> findings, string code, LocalParagraphSnapshot paragraph,
            LocalRulePack rules, double minSize, double maxSize, bool bold, bool italic, int alignment, string label)
        {
            var issues = new List<string>();
            if (!string.IsNullOrWhiteSpace(paragraph.FontName) && !Eq(paragraph.FontName, rules.BodyFontName))
                issues.Add("đang dùng phông " + paragraph.FontName);
            if (paragraph.FontSizePoints.HasValue && (paragraph.FontSizePoints.Value < minSize - .1 || paragraph.FontSizePoints.Value > maxSize + .1))
                issues.Add("đang dùng cỡ chữ " + paragraph.FontSizePoints.Value.ToString("0.#", CultureInfo.InvariantCulture));
            if (paragraph.Bold.HasValue && paragraph.Bold.Value != bold)
                issues.Add(paragraph.Bold.Value ? "đang in đậm" : "không in đậm");
            if (paragraph.Italic.HasValue && paragraph.Italic.Value != italic)
                issues.Add(paragraph.Italic.Value ? "đang in nghiêng" : "không in nghiêng");
            if (paragraph.Alignment.HasValue && paragraph.Alignment.Value != alignment)
                issues.Add("đang " + AlignmentDescription(paragraph.Alignment.Value));
            if (issues.Count > 0)
            {
                var expected = "Định dạng " + label + ": phông " + rules.BodyFontName +
                    ", " + SizeDescription(minSize, maxSize) +
                    ", " + (bold ? "in đậm" : "không in đậm") +
                    ", " + (italic ? "in nghiêng" : "không in nghiêng") +
                    ", " + AlignmentDescription(alignment) + ".";
                findings.Add(Paragraph(code, paragraph,
                    label + " sai thể thức: " + string.Join(", ", issues) + ".", expected, rules));
            }
        }

        private static string SizeDescription(double minSize, double maxSize)
        {
            var min = minSize.ToString("0.#", CultureInfo.InvariantCulture);
            var max = maxSize.ToString("0.#", CultureInfo.InvariantCulture);
            return Math.Abs(minSize - maxSize) < .1 ? "cỡ chữ " + min : "cỡ chữ " + min + "–" + max;
        }

        private static string AlignmentDescription(int alignment)
        {
            switch (alignment)
            {
                case 0: return "căn trái";
                case 1: return "căn giữa";
                case 2: return "căn phải";
                case 3: return "căn đều hai lề";
                case 4: return "căn phân tán";
                default: return "căn lề theo quy định";
            }
        }

        private static void ExpectedSize(string role, LocalRulePack rules, out double min, out double max)
        {
            min = rules.BodyFontMinPoints; max = rules.BodyFontMaxPoints;
            if (role == "nationalTitle" || role == "superiorOrganName" || role == "organName") { min = 12; max = 13; }
            else if (role == "appendixLabel") { min = 14; max = 14; }
            else if (role == "appendixDigitalSignatureInfo") { min = 10; max = 10; }
            else if (role == "recipientLabel" || role == "recipientList") { min = 11; max = 12; }
        }

        private static bool IsParty(LocalScanSnapshot snapshot) =>
            string.Equals(snapshot.RegimeCode, "PARTY_HD05", StringComparison.OrdinalIgnoreCase);

        private static bool IsNd30LineSpacingValid(LocalParagraphSnapshot paragraph)
        {
            // Word uses wdLineSpaceSingle=0 and wdLineSpace1pt5=1. For exact/at-least
            // values, validate the effective point range against the current font size.
            var rule = paragraph.LineSpacingRule.GetValueOrDefault();
            var size = paragraph.FontSizePoints.GetValueOrDefault(13d);
            if (rule == 0 || rule == 1) return true;
            if (rule == 2) return false; // Double is outside the ND30 range.
            // Multiple is stored as 12 points per line, independent of font size.
            if (rule == 5)
                return paragraph.LineSpacingPoints.GetValueOrDefault() >= 12d - .1d &&
                    paragraph.LineSpacingPoints.GetValueOrDefault() <= 18d + .1d;
            return paragraph.LineSpacingPoints.GetValueOrDefault() >= size - .1d &&
                paragraph.LineSpacingPoints.GetValueOrDefault() <= size * 1.5d + .5d;
        }

        private static bool IsCapitalizationExemptRole(string role)
        {
            switch (role)
            {
                case "nationalTitle":
                case "nationalMotto":
                case "partyTitle":
                case "superiorOrganName":
                case "organName":
                case "typeName":
                case "standaloneTitle":
                case "subject":
                case "signerAuthority":
                case "appendixLabel":
                case "structuralTitle":
                    return true;
                default:
                    return false;
            }
        }

        private static void AddMatches(ICollection<AnnotationFinding> findings, LocalParagraphSnapshot paragraph, Regex regex,
            string code, string issue, string expected, LocalRulePack rules)
        {
            foreach (Match match in regex.Matches(paragraph.Text))
                if (match.Success && match.Length > 0) findings.Add(Span(code, paragraph, match.Index, match.Length, issue, expected, rules));
        }

        private static AnnotationFinding Section(string code, int section, string issue, string expected, LocalRulePack rules, string severity = "Error") =>
            new AnnotationFinding(code + "-S" + section, code, severity, issue, expected, CitationText(rules),
                new AnnotationAnchor(AnnotationAnchorKind.Section, "wdMainTextStory", null, null, null, string.Empty, section));

        private static AnnotationFinding Paragraph(string code, LocalParagraphSnapshot paragraph, string issue, string expected,
            LocalRulePack rules, string severity = "Warning") =>
            new AnnotationFinding(code + "-P" + paragraph.Index, code, severity, issue, expected, CitationText(rules),
                Anchor(AnnotationAnchorKind.Paragraph, paragraph, null, null, string.Empty));

        private static AnnotationFinding ParagraphQualified(string code,
            LocalParagraphSnapshot paragraph, string qualifier, string issue, string expected,
            LocalRulePack rules, string severity = "Warning") =>
            new AnnotationFinding(code + "-P" + paragraph.Index + "-Q" + qualifier,
                code, severity, issue, expected, CitationText(rules),
                Anchor(AnnotationAnchorKind.Paragraph, paragraph, null, null, string.Empty));

        private static AnnotationFinding Span(string code, LocalParagraphSnapshot paragraph, int offset, int length,
            string issue, string expected, LocalRulePack rules, string severity = "Warning")
        {
            var safeOffset = Math.Max(0, Math.Min(offset, paragraph.Text.Length));
            var safeLength = Math.Max(0, Math.Min(length, paragraph.Text.Length - safeOffset));
            return new AnnotationFinding(code + "-P" + paragraph.Index + "-C" + safeOffset, code, severity, issue, expected,
                CitationText(rules), Anchor(AnnotationAnchorKind.TextSpan, paragraph, safeOffset, safeLength,
                    paragraph.Text.Substring(safeOffset, safeLength)));
        }

        private static AnnotationAnchor Anchor(AnnotationAnchorKind kind, LocalParagraphSnapshot paragraph,
            int? offset, int? length, string expectedText) =>
            new AnnotationAnchor(kind, paragraph.StoryType, paragraph.Index, offset, length, expectedText,
                paragraph.SectionIndex, paragraph.TableIndex, paragraph.RowIndex, paragraph.CellIndex);

        private static string CitationText(LocalRulePack rules) => "Gói quy tắc ký " + rules.PackId + ", phiên bản " + rules.Version;
        private static Regex Rx(string pattern, bool ignoreCase = false) => new Regex(pattern,
            RegexOptions.CultureInvariant | RegexOptions.Compiled | (ignoreCase ? RegexOptions.IgnoreCase : RegexOptions.None), TimeSpan.FromMilliseconds(200));
        private static Regex GetDynamicRegex(string pattern)
        {
            lock (DynamicRegexCacheLock)
            {
                Regex cached;
                if (DynamicRegexCache.TryGetValue(pattern, out cached)) return cached;
                var regex = new Regex(pattern,
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled,
                    TimeSpan.FromMilliseconds(100));
                if (DynamicRegexCache.Count < DynamicRegexCacheLimit)
                    DynamicRegexCache[pattern] = regex;
                return regex;
            }
        }
        private static bool Eq(string left, string right) => string.Equals(Collapse(left), Collapse(right), StringComparison.OrdinalIgnoreCase);
        private static string Collapse(string value) => Regex.Replace(value ?? string.Empty, @"\s+", " ").Trim();
        private static bool Near(double left, double right, double tolerance) => Math.Abs(left - right) <= tolerance;
        private static bool Between(double points, double minMm, double maxMm)
        {
            var mm = points / PointsPerMillimeter;
            return mm >= minMm - .5d && mm <= maxMm + .5d;
        }
        private static bool IsTitleCase(string value)
        {
            return value.Split(new[] { ' ', '-', '\t' }, StringSplitOptions.RemoveEmptyEntries)
                .Where(word => word.Any(char.IsLetter)).All(word => char.IsUpper(word.First(char.IsLetter)));
        }
        private static bool IsMostlyUppercase(string value)
        {
            var letters = value.Where(char.IsLetter).ToArray();
            return letters.Length >= 4 && letters.Count(char.IsUpper) >= Math.Ceiling(letters.Length * .8d);
        }
        private static IEnumerable<Tuple<int, int>> WholePhraseMatches(NormalizedTextOffsetMap mapped, string phrase)
        {
            if (mapped == null || string.IsNullOrWhiteSpace(phrase)) yield break;
            var normalizedText = mapped.Normalized;
            var normalizedPhrase = phrase.Normalize(NormalizationForm.FormC);
            var offset = 0;
            while (offset <= normalizedText.Length - normalizedPhrase.Length)
            {
                var index = Vietnamese.CompareInfo.IndexOf(
                    normalizedText, normalizedPhrase, offset, CompareOptions.IgnoreCase);
                if (index < 0) yield break;
                var end = index + normalizedPhrase.Length;
                if ((index == 0 || !char.IsLetterOrDigit(normalizedText[index - 1])) &&
                    (end == normalizedText.Length || !char.IsLetterOrDigit(normalizedText[end])))
                    yield return mapped.MapSpan(index, normalizedPhrase.Length);
                offset = index + Math.Max(1, normalizedPhrase.Length);
            }
        }
        private static string ApplyCase(string source, string target)
        {
            if (source.All(c => !char.IsLetter(c) || char.IsUpper(c))) return target.ToUpper(Vietnamese);
            if (source.Length > 0 && char.IsUpper(source[0])) return char.ToUpper(target[0], Vietnamese) + target.Substring(1);
            return target;
        }

        private static string TrimParagraphTerminator(string text) => (text ?? string.Empty).TrimEnd('\r', '\a');
    }
}
