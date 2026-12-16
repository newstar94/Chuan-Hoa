using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ChuanHoa.Client.Core.Scanning;

namespace ChuanHoa.Client.Core.Academic
{
    public enum AcademicZone
    {
        Cover = 0,
        Front = 1,
        Main = 2,
        Back = 3,
        References = 4,
        Appendix = 5
    }

    public enum AcademicParagraphKind
    {
        Body = 0,
        Empty = 1,
        Cover = 2,
        TableCell = 3,
        TocEntry = 4,
        Heading = 5,
        /// <summary>A bare "CHƯƠNG 1" line whose title is the next paragraph.</summary>
        ChapterLabel = 6,
        /// <summary>The title line that follows a bare chapter label.</summary>
        ChapterTitle = 7,
        FigureCaption = 8,
        TableCaption = 9,
        Reference = 10,
        ReferenceGroupLabel = 11,
        Equation = 12,
        Image = 13,
        ListItem = 14,
        PageBreak = 15
    }

    public sealed class AcademicParagraphInfo
    {
        public AcademicParagraphInfo(LocalParagraphSnapshot paragraph, AcademicZone zone,
            AcademicParagraphKind kind, int headingLevel)
        {
            Paragraph = paragraph ?? throw new ArgumentNullException(nameof(paragraph));
            Zone = zone;
            Kind = kind;
            HeadingLevel = headingLevel;
        }

        public LocalParagraphSnapshot Paragraph { get; }
        public int Index => Paragraph.Index;
        public AcademicZone Zone { get; }
        public AcademicParagraphKind Kind { get; }
        /// <summary>1..9 for headings, chapter labels and chapter titles; 0 otherwise.</summary>
        public int HeadingLevel { get; }
        public bool IsHeadingLike => Kind == AcademicParagraphKind.Heading ||
            Kind == AcademicParagraphKind.ChapterLabel || Kind == AcademicParagraphKind.ChapterTitle;
    }

    public sealed class AcademicDocumentStructure
    {
        public AcademicDocumentStructure(IReadOnlyList<AcademicParagraphInfo> paragraphs,
            int? frontStartIndex, int? mainStartIndex, int? backStartIndex,
            IReadOnlyList<IReadOnlyList<int>> emptyClusters, string documentKind)
        {
            Paragraphs = paragraphs ?? Array.Empty<AcademicParagraphInfo>();
            FrontStartIndex = frontStartIndex;
            MainStartIndex = mainStartIndex;
            BackStartIndex = backStartIndex;
            EmptyClusters = emptyClusters ?? Array.Empty<IReadOnlyList<int>>();
            DocumentKind = documentKind ?? AcademicDocumentKinds.Unknown;
            ByIndex = Paragraphs.GroupBy(item => item.Index).ToDictionary(group => group.Key, group => group.First());
        }

        /// <summary>Main-story paragraphs in document order (table cells included as <see cref="AcademicParagraphKind.TableCell"/>).</summary>
        public IReadOnlyList<AcademicParagraphInfo> Paragraphs { get; }
        public IReadOnlyDictionary<int, AcademicParagraphInfo> ByIndex { get; }
        public int? FrontStartIndex { get; }
        public int? MainStartIndex { get; }
        public int? BackStartIndex { get; }
        /// <summary>Runs of two or more consecutive removable empty paragraphs ("Enter đẩy trang").</summary>
        public IReadOnlyList<IReadOnlyList<int>> EmptyClusters { get; }
        public string DocumentKind { get; }

        public bool HasCover => Paragraphs.Any(item => item.Zone == AcademicZone.Cover);
        public bool HasFront => FrontStartIndex.HasValue;
        public bool HasMain => MainStartIndex.HasValue;

        public IEnumerable<AcademicParagraphInfo> Headings =>
            Paragraphs.Where(item => item.IsHeadingLike && item.Kind != AcademicParagraphKind.ChapterTitle);

        public int CountHeadings(int level) => Headings.Count(item => item.HeadingLevel == level);
    }

    public static class AcademicDocumentKinds
    {
        public const string Unknown = "UNKNOWN";
        /// <summary>Luận văn, đồ án, khóa luận, báo cáo có Chương.</summary>
        public const string Thesis = "THESIS";
        /// <summary>Thuyết minh kỹ thuật/BPTC organised by PHẦN.</summary>
        public const string TechnicalReport = "TECHNICAL_REPORT";
    }

    /// <summary>
    /// Splits a long document into cover → front matter → main body → back matter
    /// (kết luận, tài liệu tham khảo, phụ lục) and classifies each main-story
    /// paragraph. It reuses <see cref="HeadingDetector"/> for decimal/Roman headings
    /// and adds the thesis-specific pieces it does not cover: front/back matter
    /// titles, "CHƯƠNG n" on its own line, captions and reference lists.
    /// Text is only read, never changed.
    /// </summary>
    public sealed class AcademicStructureAnalyzer
    {
        private const RegexOptions Options = RegexOptions.CultureInvariant;
        private static readonly TimeSpan Timeout = TimeSpan.FromMilliseconds(200);

        private static readonly string[] FrontExact =
        {
            "LỜI CAM ĐOAN", "LỜI CAM KẾT", "LỜI CẢM ƠN", "LỜI NÓI ĐẦU", "MỤC LỤC", "ABSTRACT", "TÓM TẮT",
            "NHIỆM VỤ ĐỒ ÁN", "NHIỆM VỤ LUẬN VĂN", "LỜI GIỚI THIỆU"
        };

        private static readonly string[] FrontPrefixes =
        {
            "NHẬN XÉT CỦA", "TÓM TẮT LUẬN", "TÓM TẮT ĐỒ ÁN", "TÓM TẮT KHÓA LUẬN", "TÓM TẮT ĐỀ ÁN",
            "PHIẾU GIAO NHIỆM VỤ", "QUYẾT ĐỊNH GIAO", "DANH MỤC"
        };

        private static readonly string[] IntroExact =
        {
            "MỞ ĐẦU", "PHẦN MỞ ĐẦU", "LỜI MỞ ĐẦU", "ĐẶT VẤN ĐỀ", "GIỚI THIỆU CHUNG"
        };

        private static readonly Regex ReferencesTitle = new Regex(
            @"^(?:DANH\s+MỤC\s+)?TÀI\s+LIỆU\s+THAM\s+KHẢO$", Options, Timeout);

        private static readonly Regex ConclusionTitle = new Regex(
            @"^(?:PHẦN\s+)?KẾT\s+LUẬN(?:\s+(?:VÀ|&)\s+[\p{Lu}\s,]+)?$", Options, Timeout);

        private static readonly Regex AppendixTitle = new Regex(
            @"^(?:CÁC\s+)?PHỤ\s+LỤC(?:\s+(?:\d+|[IVXLCDM]+|[A-Z]))?(?:\s*[:.\-–—]\s*.*)?$", Options, Timeout);

        private static readonly Regex PublicationsTitle = new Regex(
            @"^DANH\s+MỤC\s+(?:CÁC\s+)?(?:CÔNG\s+TRÌNH|BÀI\s+BÁO)", Options, Timeout);

        private static readonly Regex ChapterWithTitle = new Regex(
            @"^\s*CHƯƠNG\s+(?<num>\d{1,2}|[IVXLC]{1,6})\s*(?:[:.\-–—]\s*|\s+)(?<title>\S.*)$",
            Options | RegexOptions.IgnoreCase, Timeout);

        private static readonly Regex ChapterBare = new Regex(
            @"^\s*CHƯƠNG\s+(?<num>\d{1,2}|[IVXLC]{1,6})\s*[:.]?\s*$", Options | RegexOptions.IgnoreCase, Timeout);

        private static readonly Regex PartWithTitle = new Regex(
            @"^\s*PHẦN\s+(?:THỨ\s+\p{Lu}+|\d{1,2}|[IVXLC]{1,6})\s*(?:[:.\-–—]\s*|\s+)\S.*$", Options, Timeout);

        private static readonly Regex PartBare = new Regex(
            @"^\s*PHẦN\s+(?:THỨ\s+\p{Lu}+|\d{1,2}|[IVXLC]{1,6})\s*[:.]?\s*$", Options, Timeout);

        public static readonly Regex FigureCaptionPattern = new Regex(
            @"^\s*(?:Hình|Hinh|Sơ\s+đồ|Biểu\s+đồ|Đồ\s+thị|Ảnh)\s+(?:số\s+)?(?<num>\d+(?:[.\-]\d+)*)\s*(?:[:.\-–—]|\s|$)",
            Options | RegexOptions.IgnoreCase, Timeout);

        public static readonly Regex TableCaptionPattern = new Regex(
            @"^\s*(?:Bảng|Bang|Biểu)\s+(?:số\s+)?(?<num>\d+(?:[.\-]\d+)*)\s*(?:[:.\-–—]|\s|$)",
            Options | RegexOptions.IgnoreCase, Timeout);

        private static readonly Regex ManualTocLine = new Regex(
            @"(?:\.{4,}|…{2,})\s*(?:[ivxlcdm]+|[IVXLCDM]+|\d{1,4})\s*$", Options, Timeout);

        private static readonly Regex ListMarker = new Regex(
            @"^\s*(?:[-–—•+*·▪►✓]\s|[a-zđ][).]\s|\(\d{1,2}\)\s|\d{1,2}\)\s)", Options, Timeout);

        public AcademicDocumentStructure Analyze(
            LocalScanSnapshot snapshot,
            IReadOnlyDictionary<int, string>? rolesByParagraphIndex = null,
            IReadOnlyCollection<int>? imageParagraphIndexes = null)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            var main = snapshot.Paragraphs
                .Where(p => string.IsNullOrEmpty(p.StoryType) ||
                    string.Equals(p.StoryType, "wdMainTextStory", StringComparison.OrdinalIgnoreCase))
                .OrderBy(p => p.Index)
                .ToList();
            var images = new HashSet<int>(imageParagraphIndexes ?? snapshot.GraphicObjects
                .Where(item => item.IsInline && item.AnchorParagraphIndex.HasValue &&
                    (string.IsNullOrEmpty(item.StoryType) ||
                     string.Equals(item.StoryType, "wdMainTextStory", StringComparison.OrdinalIgnoreCase)))
                .Select(item => item.AnchorParagraphIndex!.Value));
            var anchored = new HashSet<int>(snapshot.GraphicObjects
                .Where(item => item.AnchorParagraphIndex.HasValue)
                .Select(item => item.AnchorParagraphIndex!.Value));
            anchored.UnionWith(snapshot.LineShapes
                .Where(item => item.AnchorParagraphIndex.HasValue)
                .Select(item => item.AnchorParagraphIndex!.Value));

            // 1. Anchor titles (outside tables).
            var outside = main.Where(p => !p.IsInTable).ToList();
            var frontTitles = new List<int>();
            var introTitles = new List<int>();
            var chapterTitles = new List<int>();
            var partTitles = new List<int>();
            int? referencesTitle = null;
            int? firstBackTitle = null;
            int? appendixTitle = null;
            for (var position = 0; position < outside.Count; position++)
            {
                var paragraph = outside[position];
                var key = Key(paragraph.Text);
                if (key.Length == 0 || key.Length > 160 || IsTocLike(paragraph)) continue;
                if (IsFrontTitle(key)) frontTitles.Add(paragraph.Index);
                else if (IsIntroTitle(key)) introTitles.Add(paragraph.Index);
                else if (IsChapterTitle(paragraph, key)) chapterTitles.Add(paragraph.Index);
                else if (PartWithTitle.IsMatch(key) || PartBare.IsMatch(key)) partTitles.Add(paragraph.Index);
                else if (IsBackTitle(key))
                {
                    if (!firstBackTitle.HasValue) firstBackTitle = paragraph.Index;
                    if (ReferencesTitle.IsMatch(key) && !referencesTitle.HasValue) referencesTitle = paragraph.Index;
                    if (AppendixTitle.IsMatch(key) && !appendixTitle.HasValue) appendixTitle = paragraph.Index;
                }
            }

            // 2. Zone boundaries. The body starts with the first intro/chapter/part
            // title after the last front-matter title ("LỜI MỞ ĐẦU" written before
            // "MỤC LỤC" therefore stays in the front matter).
            var lastFront = frontTitles.Count == 0 ? (int?)null : frontTitles.Max();
            int? mainStart = introTitles.Concat(chapterTitles).Concat(partTitles)
                .Where(index => !lastFront.HasValue || index > lastFront.Value)
                .Select(index => (int?)index)
                .DefaultIfEmpty(null)
                .Min();
            var frontCandidates = frontTitles.Concat(introTitles.Where(index => !mainStart.HasValue || index < mainStart.Value));
            int? frontStart = frontCandidates.Select(index => (int?)index).DefaultIfEmpty(null).Min();
            if (frontStart.HasValue && mainStart.HasValue && frontStart.Value > mainStart.Value) frontStart = null;
            int? backStart = firstBackTitle.HasValue && (!mainStart.HasValue || firstBackTitle.Value > mainStart.Value)
                ? firstBackTitle : null;

            var firstAnchor = new[] { frontStart, mainStart, backStart }
                .Where(value => value.HasValue).Select(value => value!.Value).DefaultIfEmpty(-1).Min();
            var coverEnd = -1; // exclusive paragraph index
            if (firstAnchor > 0)
            {
                var beforeAnchor = main.Count(p => p.Index < firstAnchor && !string.IsNullOrWhiteSpace(p.Text));
                // A long run of text before the first title is content, not a cover.
                if (beforeAnchor > 0 && beforeAnchor <= 80) coverEnd = firstAnchor;
            }

            var documentKind = chapterTitles.Count > 0 ? AcademicDocumentKinds.Thesis :
                partTitles.Count > 0 ? AcademicDocumentKinds.TechnicalReport : AcademicDocumentKinds.Unknown;

            // 3. Decimal/Roman headings from the shared detector (body zone only).
            var bodyParagraphs = main.Where(p => p.Index >= (mainStart ?? (coverEnd > 0 ? coverEnd : 0)) &&
                (!backStart.HasValue || p.Index < backStart.Value)).ToList();
            var detectorRoles = rolesByParagraphIndex ?? new Dictionary<int, string>();
            var detected = new HeadingDetector()
                .Detect(bodyParagraphs, new HeadingDetectionContext(detectorRoles))
                .Where(item => item.Kind == HeadingNumberingKind.Decimal || item.Kind == HeadingNumberingKind.Roman)
                .ToDictionary(item => item.ParagraphIndex, item => item);

            var chapterSet = new HashSet<int>(chapterTitles);
            var partSet = new HashSet<int>(partTitles);
            var hasPart = partSet.Count > 0;
            var hasChapter = chapterSet.Count > 0;
            var hasRoman = detected.Values.Any(item => item.Kind == HeadingNumberingKind.Roman);
            var decimalDepths = detected.Values.Where(item => item.Kind == HeadingNumberingKind.Decimal)
                .Select(item => item.NumberParts.Count).ToList();
            // Theses number sections "1.1", "1.1.1" under "CHƯƠNG 1": the chapter
            // number is the first part, so depth 2 is the first level below the
            // chapter. A stray bold "1. ..." must not shift every level down.
            var minimumDecimalDepth = decimalDepths.Count == 0 ? 1 :
                hasChapter && decimalDepths.Count(depth => depth >= 2) >= decimalDepths.Count(depth => depth == 1)
                    ? Math.Max(1, Math.Min(2, decimalDepths.Min() < 2 ? 2 : decimalDepths.Min()))
                    : decimalDepths.Min();
            var partLevel = 1;
            var chapterLevel = hasPart ? 2 : 1;
            var romanLevel = (hasPart ? 1 : 0) + (hasChapter ? 1 : 0) + 1;
            var decimalBase = romanLevel + (hasRoman ? 1 : 0);

            // 4. Classify every main-story paragraph.
            var result = new List<AcademicParagraphInfo>(main.Count);
            var frontSet = new HashSet<int>(frontTitles.Concat(introTitles));
            var pendingChapterTitle = false;
            var inReferences = false;
            for (var position = 0; position < main.Count; position++)
            {
                var paragraph = main[position];
                var index = paragraph.Index;
                var zone = ZoneOf(index, coverEnd, frontStart, mainStart, backStart, referencesTitle, appendixTitle);
                if (zone == AcademicZone.Cover)
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Cover, 0));
                    continue;
                }
                if (paragraph.IsInTable)
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.TableCell, 0));
                    continue;
                }

                var raw = paragraph.Text ?? string.Empty;
                var key = Key(raw);
                if (raw.IndexOf('\f') >= 0 && key.Length == 0)
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.PageBreak, 0));
                    pendingChapterTitle = false;
                    continue;
                }
                if (key.Length == 0)
                {
                    var kindForEmpty = images.Contains(index) ? AcademicParagraphKind.Image : AcademicParagraphKind.Empty;
                    result.Add(new AcademicParagraphInfo(paragraph, zone, kindForEmpty, 0));
                    continue;
                }

                if (pendingChapterTitle)
                {
                    pendingChapterTitle = false;
                    if (key.Length <= 160 && !EndsLikeSentence(key))
                    {
                        result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.ChapterTitle, chapterLevel));
                        continue;
                    }
                }

                if (IsTocLike(paragraph))
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.TocEntry, 0));
                    continue;
                }

                if (frontSet.Contains(index) || (index == firstBackTitle) || (zone >= AcademicZone.Back && IsBackTitle(key)))
                {
                    inReferences = ReferencesTitle.IsMatch(key);
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Heading, 1));
                    continue;
                }
                if (chapterSet.Contains(index))
                {
                    var bare = ChapterBare.IsMatch(key);
                    pendingChapterTitle = bare;
                    result.Add(new AcademicParagraphInfo(paragraph, zone,
                        bare ? AcademicParagraphKind.ChapterLabel : AcademicParagraphKind.Heading, chapterLevel));
                    continue;
                }
                if (partSet.Contains(index))
                {
                    var bare = PartBare.IsMatch(key);
                    pendingChapterTitle = bare;
                    result.Add(new AcademicParagraphInfo(paragraph, zone,
                        bare ? AcademicParagraphKind.ChapterLabel : AcademicParagraphKind.Heading, partLevel));
                    continue;
                }

                if (paragraph.HasMathObject == true && key.Length <= 60)
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Equation, 0));
                    continue;
                }
                if (images.Contains(index) && key.Length <= 3)
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Image, 0));
                    continue;
                }

                var trimmed = raw.Trim();
                if (trimmed.Length <= 250 && (FigureCaptionPattern.IsMatch(trimmed) ||
                    string.Equals(paragraph.CaptionKind, "figure", StringComparison.OrdinalIgnoreCase)))
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.FigureCaption, 0));
                    continue;
                }
                if (trimmed.Length <= 250 && (TableCaptionPattern.IsMatch(trimmed) ||
                    string.Equals(paragraph.CaptionKind, "table", StringComparison.OrdinalIgnoreCase)))
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.TableCaption, 0));
                    continue;
                }

                if (zone == AcademicZone.References && inReferences)
                {
                    // "Tiếng Việt", "Tài liệu tiếng Anh": short group labels, not entries.
                    var groupLabel = trimmed.Length <= 40 && !EndsLikeSentence(trimmed) &&
                        trimmed.IndexOf(',') < 0 && trimmed.IndexOf('.') < 0 &&
                        !char.IsDigit(trimmed[0]) && trimmed[0] != '[';
                    if (groupLabel)
                    {
                        result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.ReferenceGroupLabel, 0));
                        continue;
                    }
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Reference, 0));
                    continue;
                }

                DetectedHeading? heading;
                if (detected.TryGetValue(index, out heading))
                {
                    int level;
                    if (heading.Kind == HeadingNumberingKind.Roman) level = romanLevel;
                    else level = decimalBase + Math.Max(0, heading.NumberParts.Count - minimumDecimalDepth);
                    level = Math.Max(1, Math.Min(9, level));
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Heading, level));
                    continue;
                }

                if (ListMarker.IsMatch(raw) || !string.IsNullOrEmpty(paragraph.ListMarker))
                {
                    result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.ListItem, 0));
                    continue;
                }

                result.Add(new AcademicParagraphInfo(paragraph, zone, AcademicParagraphKind.Body, 0));
            }

            // 5. Clusters of removable empty paragraphs. The last paragraph of a
            // section carries the section break and paragraphs anchoring shapes
            // must stay.
            var sectionEnds = new HashSet<int>();
            for (var position = 0; position + 1 < main.Count; position++)
                if (main[position + 1].SectionIndex != main[position].SectionIndex)
                    sectionEnds.Add(main[position].Index);
            if (main.Count > 0) sectionEnds.Add(main[main.Count - 1].Index);
            var clusters = new List<IReadOnlyList<int>>();
            var current = new List<int>();
            foreach (var item in result)
            {
                var removable = item.Kind == AcademicParagraphKind.Empty && item.Zone != AcademicZone.Cover &&
                    !sectionEnds.Contains(item.Index) && !anchored.Contains(item.Index) &&
                    item.Paragraph.HasField != true;
                if (removable)
                {
                    if (current.Count > 0 && current[current.Count - 1] + 1 != item.Index)
                    {
                        if (current.Count >= 2) clusters.Add(current.ToArray());
                        current.Clear();
                    }
                    current.Add(item.Index);
                    continue;
                }
                if (current.Count >= 2) clusters.Add(current.ToArray());
                current.Clear();
            }
            if (current.Count >= 2) clusters.Add(current.ToArray());

            return new AcademicDocumentStructure(result,
                frontStart, mainStart, backStart, clusters, documentKind);
        }

        /// <summary>Removable single or clustered empty paragraphs in non-cover zones.</summary>
        public static IReadOnlyList<int> RemovableEmptyParagraphs(AcademicDocumentStructure structure, LocalScanSnapshot snapshot)
        {
            if (structure == null) throw new ArgumentNullException(nameof(structure));
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            var anchored = new HashSet<int>(snapshot.GraphicObjects.Where(item => item.AnchorParagraphIndex.HasValue)
                .Select(item => item.AnchorParagraphIndex!.Value));
            anchored.UnionWith(snapshot.LineShapes.Where(item => item.AnchorParagraphIndex.HasValue)
                .Select(item => item.AnchorParagraphIndex!.Value));
            var list = structure.Paragraphs;
            var result = new List<int>();
            for (var position = 0; position < list.Count; position++)
            {
                var item = list[position];
                if (item.Kind != AcademicParagraphKind.Empty || item.Zone == AcademicZone.Cover) continue;
                if (anchored.Contains(item.Index) || item.Paragraph.HasField == true) continue;
                // Keep the paragraph that ends a section (it holds the section break)
                // and the very last paragraph mark of the document.
                if (position + 1 >= list.Count) continue;
                if (list[position + 1].Paragraph.SectionIndex != item.Paragraph.SectionIndex) continue;
                // An empty paragraph right after a table separates it from the next
                // table; Word would merge adjacent tables without it.
                if (position > 0 && list[position - 1].Kind == AcademicParagraphKind.TableCell &&
                    list[position + 1].Kind == AcademicParagraphKind.TableCell) continue;
                result.Add(item.Index);
            }
            return result;
        }

        private static AcademicZone ZoneOf(int index, int coverEnd, int? frontStart, int? mainStart,
            int? backStart, int? referencesTitle, int? appendixTitle)
        {
            if (coverEnd > 0 && index < coverEnd) return AcademicZone.Cover;
            if (backStart.HasValue && index >= backStart.Value)
            {
                if (appendixTitle.HasValue && index >= appendixTitle.Value &&
                    (!referencesTitle.HasValue || appendixTitle.Value > referencesTitle.Value))
                    return AcademicZone.Appendix;
                if (referencesTitle.HasValue && index >= referencesTitle.Value) return AcademicZone.References;
                return AcademicZone.Back;
            }
            if (mainStart.HasValue && index >= mainStart.Value) return AcademicZone.Main;
            if (frontStart.HasValue && index >= frontStart.Value) return AcademicZone.Front;
            return mainStart.HasValue || frontStart.HasValue ? AcademicZone.Front : AcademicZone.Main;
        }

        internal static string Key(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var builder = new StringBuilder(text!.Length);
            var space = false;
            foreach (var character in text)
            {
                if (character == '\r' || character == '\a' || character == '\f' || character == '\v' ||
                    char.IsWhiteSpace(character) || character == ' ')
                {
                    space = builder.Length > 0;
                    continue;
                }
                if (char.IsControl(character)) continue;
                if (space) builder.Append(' ');
                space = false;
                builder.Append(character);
            }
            var value = builder.ToString().Normalize(NormalizationForm.FormC);
            return value.TrimEnd(':', '.', ' ');
        }

        private static string Upper(string key) => key.ToUpper(CultureInfo.InvariantCulture);

        private static bool IsFrontTitle(string key)
        {
            var upper = Upper(key);
            if (!string.Equals(upper, key, StringComparison.Ordinal) && key.Length > 40) return false;
            if (FrontExact.Contains(upper)) return true;
            if (ReferencesTitle.IsMatch(upper) || PublicationsTitle.IsMatch(upper)) return false;
            if (upper.StartsWith("DANH MỤC", StringComparison.Ordinal))
                return string.Equals(upper, key, StringComparison.Ordinal) && key.Length <= 90;
            return FrontPrefixes.Any(prefix => upper.StartsWith(prefix, StringComparison.Ordinal)) &&
                string.Equals(upper, key, StringComparison.Ordinal) && key.Length <= 90;
        }

        private static bool IsIntroTitle(string key) =>
            string.Equals(Upper(key), key, StringComparison.Ordinal) && IntroExact.Contains(key);

        private static bool IsBackTitle(string key)
        {
            if (!string.Equals(Upper(key), key, StringComparison.Ordinal)) return false;
            return ReferencesTitle.IsMatch(key) || ConclusionTitle.IsMatch(key) ||
                (AppendixTitle.IsMatch(key) && key.Length <= 120) || PublicationsTitle.IsMatch(key);
        }

        private static bool IsChapterTitle(LocalParagraphSnapshot paragraph, string key)
        {
            if (key.Length > 150 || EndsLikeSentence(key)) return false;
            if (!ChapterWithTitle.IsMatch(key) && !ChapterBare.IsMatch(key)) return false;
            // "Chương 2 trình bày ..." inside a sentence is not a title: require the
            // keyword in capitals or a heading-like presentation.
            if (key.StartsWith("CHƯƠNG", StringComparison.Ordinal)) return true;
            return paragraph.Bold == true || paragraph.Alignment == 1 ||
                (paragraph.OutlineLevel.HasValue && paragraph.OutlineLevel.Value >= 1 && paragraph.OutlineLevel.Value <= 9) ||
                (paragraph.StyleName ?? string.Empty).StartsWith("Heading", StringComparison.OrdinalIgnoreCase);
        }

        private static bool EndsLikeSentence(string key)
        {
            if (key.Length == 0) return false;
            var last = key[key.Length - 1];
            return last == ';' || last == ',' || last == '?' || last == '!';
        }

        internal static bool IsTocLike(LocalParagraphSnapshot paragraph)
        {
            var style = paragraph.StyleName ?? string.Empty;
            if (style.StartsWith("TOC", StringComparison.OrdinalIgnoreCase) ||
                style.StartsWith("Mục lục", StringComparison.OrdinalIgnoreCase) ||
                style.StartsWith("Table of Figures", StringComparison.OrdinalIgnoreCase))
                return true;
            // Word built-in ids: wdStyleTOC1..9 = -20..-28, wdStyleTableOfFigures = -36.
            if (paragraph.BuiltInStyleId.HasValue &&
                ((paragraph.BuiltInStyleId.Value <= -20 && paragraph.BuiltInStyleId.Value >= -28) ||
                 paragraph.BuiltInStyleId.Value == -36))
                return true;
            var text = paragraph.Text ?? string.Empty;
            return text.Length <= 220 && ManualTocLine.IsMatch(text.TrimEnd('\r', '\a'));
        }
    }
}
