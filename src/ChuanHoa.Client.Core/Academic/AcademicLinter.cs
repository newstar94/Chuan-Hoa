using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ChuanHoa.Client.Core.Scanning;

namespace ChuanHoa.Client.Core.Academic
{
    public enum AcademicLintSeverity
    {
        Info = 0,
        Warning = 1,
        Error = 2
    }

    public sealed class AcademicLintIssue
    {
        public AcademicLintIssue(string code, AcademicLintSeverity severity, string category, string message,
            int count, IReadOnlyList<int>? paragraphIndexes = null, bool autoFixable = true)
        {
            Code = code ?? string.Empty;
            Severity = severity;
            Category = category ?? string.Empty;
            Message = message ?? string.Empty;
            Count = count;
            ParagraphIndexes = paragraphIndexes ?? Array.Empty<int>();
            AutoFixable = autoFixable;
        }

        public string Code { get; }
        public AcademicLintSeverity Severity { get; }
        public string Category { get; }
        public string Message { get; }
        public int Count { get; }
        /// <summary>First affected paragraphs (at most 20) for navigation.</summary>
        public IReadOnlyList<int> ParagraphIndexes { get; }
        /// <summary>True when "Định dạng thuyết minh" corrects it.</summary>
        public bool AutoFixable { get; }
    }

    /// <summary>
    /// Page-numbering facts of one section read directly from Word, because a PAGE
    /// field typed into a footer is not listed in Word's PageNumbers collection.
    /// </summary>
    public sealed class AcademicSectionNumbering
    {
        public AcademicSectionNumbering(int sectionIndex, bool hasPageNumber, bool restartNumbering,
            int startingNumber, string numberFormat)
        {
            SectionIndex = sectionIndex;
            HasPageNumber = hasPageNumber;
            RestartNumbering = restartNumbering;
            StartingNumber = startingNumber;
            NumberFormat = numberFormat ?? "arabic";
        }

        public int SectionIndex { get; }
        public bool HasPageNumber { get; }
        public bool RestartNumbering { get; }
        public int StartingNumber { get; }
        /// <summary>"arabic", "lowerRoman", "upperRoman" or "other".</summary>
        public string NumberFormat { get; }
    }

    /// <summary>Optional facts the Word layer adds to the snapshot for linting.</summary>
    public sealed class AcademicLintContext
    {
        public IReadOnlyDictionary<int, double>? InlineImageWidthsByParagraph { get; set; }
        public bool HasTableOfContentsField { get; set; }
        /// <summary>Localized name of Word's built-in Caption style ("Caption", "Chú thích"…).</summary>
        public string? CaptionStyleName { get; set; }
        public IReadOnlyDictionary<int, AcademicSectionNumbering>? SectionNumbering { get; set; }
    }

    public sealed class AcademicLintReport
    {
        public AcademicLintReport(AcademicFormattingProfile profile, AcademicDocumentStructure structure,
            IReadOnlyList<AcademicLintIssue> issues)
        {
            Profile = profile ?? throw new ArgumentNullException(nameof(profile));
            Structure = structure ?? throw new ArgumentNullException(nameof(structure));
            Issues = issues ?? Array.Empty<AcademicLintIssue>();
        }

        public AcademicFormattingProfile Profile { get; }
        public AcademicDocumentStructure Structure { get; }
        public IReadOnlyList<AcademicLintIssue> Issues { get; }
        public int ErrorCount => Issues.Count(item => item.Severity == AcademicLintSeverity.Error);
        public int WarningCount => Issues.Count(item => item.Severity == AcademicLintSeverity.Warning);

        /// <summary>Plain-text summary for a dialog or a report file.</summary>
        public string ToText()
        {
            var builder = new StringBuilder();
            builder.Append("Bộ thông số: ").AppendLine(Profile.Name);
            builder.Append("Cấu trúc: ").AppendLine(DescribeStructure(Structure));
            builder.AppendLine();
            if (Issues.Count == 0)
            {
                builder.AppendLine("Không phát hiện lỗi định dạng đáng kể so với bộ thông số.");
                return builder.ToString();
            }
            foreach (var group in Issues.OrderByDescending(item => item.Severity).ThenBy(item => item.Category, StringComparer.Ordinal))
            {
                builder.Append(group.Severity == AcademicLintSeverity.Error ? "✖ " :
                    group.Severity == AcademicLintSeverity.Warning ? "▲ " : "• ");
                builder.Append('[').Append(group.Category).Append("] ").Append(group.Message);
                if (!group.AutoFixable) builder.Append(" (cần sửa tay)");
                builder.AppendLine();
            }
            return builder.ToString();
        }

        public static string DescribeStructure(AcademicDocumentStructure structure)
        {
            var parts = new List<string>();
            if (structure.HasCover) parts.Add("Bìa");
            if (structure.HasFront) parts.Add("Phần đầu");
            var chapters = structure.Paragraphs.Count(item =>
                (item.Kind == AcademicParagraphKind.Heading || item.Kind == AcademicParagraphKind.ChapterLabel) &&
                item.Zone == AcademicZone.Main && item.HeadingLevel == 1);
            parts.Add(chapters > 0 ? "Nội dung (" + chapters.ToString(CultureInfo.InvariantCulture) + " mục cấp 1)" : "Nội dung");
            if (structure.Paragraphs.Any(item => item.Zone == AcademicZone.Back)) parts.Add("Kết luận");
            if (structure.Paragraphs.Any(item => item.Zone == AcademicZone.References)) parts.Add("Tài liệu tham khảo");
            if (structure.Paragraphs.Any(item => item.Zone == AcademicZone.Appendix)) parts.Add("Phụ lục");
            var kind = structure.DocumentKind == AcademicDocumentKinds.Thesis ? "dạng luận văn/đồ án" :
                structure.DocumentKind == AcademicDocumentKinds.TechnicalReport ? "dạng thuyết minh theo PHẦN" : "chưa rõ dạng";
            return string.Join(" → ", parts) + " (" + kind + ")";
        }
    }

    /// <summary>
    /// Aggregated "Word linter" for long documents: instead of one comment per
    /// paragraph (which overloads Word on 100+ page files), it counts problems
    /// per category against an <see cref="AcademicFormattingProfile"/>.
    /// </summary>
    public sealed class AcademicLinter
    {
        private const double PointsPerCm = 72.0 / 2.54;
        private const int MaxSamples = 20;
        private static readonly Regex NumberOfCaption = new Regex(@"(?<num>\d+(?:[.\-]\d+)*)",
            RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(200));

        public AcademicLintReport Lint(
            LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure,
            AcademicFormattingProfile profile,
            AcademicLintContext? context = null)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            if (structure == null) throw new ArgumentNullException(nameof(structure));
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            context = context ?? new AcademicLintContext();
            var issues = new List<AcademicLintIssue>();

            LintPage(snapshot, structure, profile, issues);
            LintText(structure, profile, issues);
            LintHeadings(structure, issues, context.HasTableOfContentsField);
            LintCaptions(snapshot, structure, profile, context.CaptionStyleName, issues);
            LintImages(structure, profile, context.InlineImageWidthsByParagraph, issues);
            LintTables(snapshot, structure, profile, issues);
            LintEmpty(structure, issues);
            LintSections(snapshot, structure, profile, context.SectionNumbering, issues);
            return new AcademicLintReport(profile, structure, issues);
        }

        private static void LintPage(LocalScanSnapshot snapshot, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile, List<AcademicLintIssue> issues)
        {
            var wrongSize = new List<int>();
            var wrongMargins = new List<string>();
            foreach (var section in snapshot.Sections)
            {
                var width = section.IsLandscape ? section.PageHeightPoints : section.PageWidthPoints;
                var height = section.IsLandscape ? section.PageWidthPoints : section.PageHeightPoints;
                if (Math.Abs(width / PointsPerCm - profile.PageWidthCm) > 0.3 ||
                    Math.Abs(height / PointsPerCm - profile.PageHeightCm) > 0.3)
                    wrongSize.Add(section.Index);
                if (section.IsLandscape) continue; // a landscape page rotates the margins
                var bad = new List<string>();
                Margin(bad, "trên", section.TopMarginPoints, profile.MarginTopCm);
                Margin(bad, "dưới", section.BottomMarginPoints, profile.MarginBottomCm);
                Margin(bad, "trái", section.LeftMarginPoints, profile.MarginLeftCm);
                Margin(bad, "phải", section.RightMarginPoints, profile.MarginRightCm);
                if (bad.Count > 0)
                    wrongMargins.Add("Section " + section.Index.ToString(CultureInfo.InvariantCulture) + ": " + string.Join(", ", bad));
            }
            if (wrongSize.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-PAGE-SIZE", AcademicLintSeverity.Error, "Khổ giấy",
                    string.Format(CultureInfo.InvariantCulture, "{0} section không đúng khổ {1:0.#} × {2:0.#} cm.",
                        wrongSize.Count, profile.PageWidthCm, profile.PageHeightCm), wrongSize.Count));
            if (wrongMargins.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-PAGE-MARGIN", AcademicLintSeverity.Error, "Lề trang",
                    "Sai lề so với chuẩn (trên " + Cm(profile.MarginTopCm) + ", dưới " + Cm(profile.MarginBottomCm) +
                    ", trái " + Cm(profile.MarginLeftCm) + ", phải " + Cm(profile.MarginRightCm) + "): " +
                    string.Join("; ", wrongMargins.Take(4)) + (wrongMargins.Count > 4 ? "; …" : "."), wrongMargins.Count));
        }

        private static void Margin(List<string> bad, string label, double actualPoints, double expectedCm)
        {
            var actual = actualPoints / PointsPerCm;
            if (Math.Abs(actual - expectedCm) > 0.15)
                bad.Add(label + " " + actual.ToString("0.0#", CultureInfo.InvariantCulture) + " cm");
        }

        private static string Cm(double value) => value.ToString("0.0#", CultureInfo.InvariantCulture) + " cm";

        private static void LintText(AcademicDocumentStructure structure, AcademicFormattingProfile profile,
            List<AcademicLintIssue> issues)
        {
            var foreignFonts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var fontSamples = new List<int>();
            var size = new List<int>();
            var spacing = new List<int>();
            var justify = new List<int>();
            var indent = new List<int>();
            var bodyCount = 0;
            foreach (var item in structure.Paragraphs)
            {
                if (item.Zone == AcademicZone.Cover || item.Kind == AcademicParagraphKind.Empty ||
                    item.Kind == AcademicParagraphKind.TocEntry || item.Kind == AcademicParagraphKind.Equation ||
                    item.Kind == AcademicParagraphKind.Image || item.Kind == AcademicParagraphKind.PageBreak) continue;
                var paragraph = item.Paragraph;
                var font = (paragraph.FontName ?? string.Empty).Trim();
                // An empty font name means mixed fonts inside the paragraph.
                if (font.Length == 0 && (paragraph.Text ?? string.Empty).Trim().Length > 0) font = "(nhiều font)";
                if (font.Length > 0 && !string.Equals(font, profile.FontName, StringComparison.OrdinalIgnoreCase) &&
                    !IsSymbolFont(font))
                {
                    int count;
                    foreignFonts.TryGetValue(font, out count);
                    foreignFonts[font] = count + 1;
                    if (fontSamples.Count < MaxSamples) fontSamples.Add(item.Index);
                }

                if (item.Kind != AcademicParagraphKind.Body) continue;
                if ((paragraph.Text ?? string.Empty).Trim().Length < 40) continue;
                bodyCount++;
                if (!paragraph.FontSizePoints.HasValue || Math.Abs(paragraph.FontSizePoints.Value - profile.BodySizePt) > 0.25)
                    Add(size, item.Index);
                var multiple = LineSpacingMultiple(paragraph);
                if (multiple.HasValue && Math.Abs(multiple.Value - profile.BodyLineSpacing) > 0.08)
                    Add(spacing, item.Index);
                if (profile.BodyJustify && paragraph.Alignment.HasValue && paragraph.Alignment.Value != 3)
                    Add(justify, item.Index);
                var expectedIndent = profile.BodyFirstLineIndentCm * PointsPerCm;
                if (paragraph.FirstLineIndentPoints.HasValue &&
                    Math.Abs(paragraph.FirstLineIndentPoints.Value - expectedIndent) > 3)
                    Add(indent, item.Index);
            }

            if (foreignFonts.Count > 0)
            {
                var top = string.Join(", ", foreignFonts.OrderByDescending(pair => pair.Value).Take(5)
                    .Select(pair => pair.Key + " (" + pair.Value.ToString(CultureInfo.InvariantCulture) + ")"));
                issues.Add(new AcademicLintIssue("ACAD-FONT", AcademicLintSeverity.Error, "Font chữ",
                    "Có đoạn không dùng " + profile.FontName + ": " + top + ".", foreignFonts.Values.Sum(), fontSamples));
            }
            AddCount(issues, size, "ACAD-BODY-SIZE", AcademicLintSeverity.Error, "Cỡ chữ nội dung",
                "đoạn nội dung sai cỡ chữ (chuẩn " + Pt(profile.BodySizePt) + ").");
            AddCount(issues, spacing, "ACAD-BODY-SPACING", AcademicLintSeverity.Warning, "Giãn dòng",
                "đoạn nội dung chưa giãn dòng " + profile.BodyLineSpacing.ToString("0.##", CultureInfo.InvariantCulture) + " lines.");
            AddCount(issues, justify, "ACAD-BODY-JUSTIFY", AcademicLintSeverity.Warning, "Căn đều hai bên",
                "đoạn nội dung chưa căn đều hai bên (Justify).");
            AddCount(issues, indent, "ACAD-BODY-INDENT", AcademicLintSeverity.Warning, "Thụt đầu dòng",
                "đoạn nội dung thụt đầu dòng khác " + Cm(profile.BodyFirstLineIndentCm) + ".");
            if (bodyCount == 0 && structure.Paragraphs.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-NO-BODY", AcademicLintSeverity.Info, "Cấu trúc",
                    "Không nhận ra đoạn nội dung dài nào để kiểm tra cỡ chữ và giãn dòng.", 0, null, false));
        }

        private static void LintHeadings(AcademicDocumentStructure structure, List<AcademicLintIssue> issues,
            bool hasTableOfContentsField)
        {
            var untagged = new List<int>();
            var wrongLevel = new List<int>();
            var headings = structure.Paragraphs.Where(item => item.Kind == AcademicParagraphKind.Heading ||
                item.Kind == AcademicParagraphKind.ChapterLabel).ToList();
            foreach (var item in headings)
            {
                var outline = item.Paragraph.OutlineLevel;
                var builtIn = item.Paragraph.BuiltInStyleId;
                // wdStyleHeading1..9 = -2..-10.
                var styleLevel = builtIn.HasValue && builtIn.Value <= -2 && builtIn.Value >= -10 ? -builtIn.Value - 1 : (int?)null;
                var actual = styleLevel ?? (outline.HasValue && outline.Value >= 1 && outline.Value <= 9 ? outline : null);
                if (!actual.HasValue) Add(untagged, item.Index);
                else if (actual.Value != item.HeadingLevel) Add(wrongLevel, item.Index);
            }
            AddCount(issues, untagged, "ACAD-HEADING-UNTAGGED", AcademicLintSeverity.Error, "Tiêu đề & Mục lục",
                "tiêu đề gõ tay chưa gắn Heading Style nên không tự vào Mục lục.");
            AddCount(issues, wrongLevel, "ACAD-HEADING-LEVEL", AcademicLintSeverity.Warning, "Tiêu đề & Mục lục",
                "tiêu đề gắn sai cấp Heading so với số thứ tự (ví dụ 1.1 phải là Heading 2).");

            var hasTocTitle = structure.Paragraphs.Any(item => item.Kind == AcademicParagraphKind.Heading &&
                string.Equals(AcademicStructureAnalyzer.Key(item.Paragraph.Text).ToUpper(CultureInfo.InvariantCulture), "MỤC LỤC", StringComparison.Ordinal));
            var manualToc = structure.Paragraphs.Count(item => item.Kind == AcademicParagraphKind.TocEntry &&
                (item.Paragraph.HasField != true) && !(item.Paragraph.StyleName ?? string.Empty).StartsWith("TOC", StringComparison.OrdinalIgnoreCase) &&
                !(item.Paragraph.BuiltInStyleId.HasValue && item.Paragraph.BuiltInStyleId.Value <= -20 && item.Paragraph.BuiltInStyleId.Value >= -28));
            if (headings.Count >= 3 && !hasTableOfContentsField)
            {
                issues.Add(new AcademicLintIssue("ACAD-TOC-MISSING", hasTocTitle ? AcademicLintSeverity.Error : AcademicLintSeverity.Warning,
                    "Mục lục", manualToc > 0
                        ? "Mục lục đang gõ tay (" + manualToc.ToString(CultureInfo.InvariantCulture) + " dòng) — số trang sẽ lệch khi sửa bài; nên dùng Mục lục tự động."
                        : hasTocTitle ? "Có tiêu đề MỤC LỤC nhưng chưa có Mục lục tự động." : "Tài liệu chưa có Mục lục tự động.",
                    Math.Max(1, manualToc), null, hasTocTitle && manualToc == 0));
            }
        }

        private static void LintCaptions(LocalScanSnapshot snapshot, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile, string? captionStyleName, List<AcademicLintIssue> issues)
        {
            var list = structure.Paragraphs;
            var tableCaptionLoose = new List<int>();
            var numbering = new List<string>();
            foreach (var kind in new[] { AcademicParagraphKind.FigureCaption, AcademicParagraphKind.TableCaption })
            {
                var seen = new Dictionary<string, int>(StringComparer.Ordinal);
                var duplicates = new List<string>();
                var gaps = new List<string>();
                string? previous = null;
                foreach (var item in list.Where(entry => entry.Kind == kind))
                {
                    var match = (kind == AcademicParagraphKind.FigureCaption
                        ? AcademicStructureAnalyzer.FigureCaptionPattern
                        : AcademicStructureAnalyzer.TableCaptionPattern).Match((item.Paragraph.Text ?? string.Empty).Trim());
                    if (!match.Success) continue;
                    var number = match.Groups["num"].Value.Replace('-', '.');
                    if (seen.ContainsKey(number)) duplicates.Add(number);
                    seen[number] = item.Index;
                    if (previous != null && !IsNextNumber(previous, number)) gaps.Add(previous + " → " + number);
                    previous = number;
                }
                var label = kind == AcademicParagraphKind.FigureCaption ? "Hình" : "Bảng";
                if (duplicates.Count > 0)
                    numbering.Add(label + " trùng số: " + string.Join(", ", duplicates.Distinct().Take(5)));
                if (gaps.Count > 0)
                    numbering.Add(label + " nhảy số: " + string.Join(", ", gaps.Take(5)));
            }
            if (numbering.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-CAPTION-NUMBER", AcademicLintSeverity.Warning, "Đánh số Hình/Bảng",
                    string.Join("; ", numbering) + ".", numbering.Count, null, false));

            for (var position = 0; position < list.Count; position++)
            {
                var item = list[position];
                if (item.Kind != AcademicParagraphKind.TableCaption) continue;
                var next = position + 1 < list.Count ? list[position + 1] : null;
                if (next != null && next.Kind == AcademicParagraphKind.TableCell && item.Paragraph.KeepWithNext != true)
                    Add(tableCaptionLoose, item.Index);
            }
            AddCount(issues, tableCaptionLoose, "ACAD-CAPTION-KEEP", AcademicLintSeverity.Warning, "Chú thích Bảng",
                "tên bảng chưa \"dính\" với bảng bên dưới (Keep with next) nên có thể bị tách trang.");

            var unstyled = list.Where(item => (item.Kind == AcademicParagraphKind.FigureCaption ||
                    item.Kind == AcademicParagraphKind.TableCaption) && !IsCaptionStyle(item.Paragraph.StyleName, captionStyleName))
                .Select(item => item.Index).ToList();
            if (unstyled.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-CAPTION-STYLE", AcademicLintSeverity.Info, "Chú thích Hình/Bảng",
                    unstyled.Count.ToString(CultureInfo.InvariantCulture) +
                    " tên hình/bảng chưa dùng style Caption nên chưa lập được Danh mục hình/bảng tự động.",
                    unstyled.Count, unstyled.Take(MaxSamples).ToArray()));
        }

        internal static bool IsCaptionStyle(string? styleName, string? localizedCaptionName)
        {
            var name = (styleName ?? string.Empty).Trim();
            return name.Length > 0 && (string.Equals(name, "Caption", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(name, "Chú thích", StringComparison.OrdinalIgnoreCase) ||
                (!string.IsNullOrWhiteSpace(localizedCaptionName) &&
                 string.Equals(name, localizedCaptionName!.Trim(), StringComparison.OrdinalIgnoreCase)));
        }

        private static bool IsNextNumber(string previous, string current)
        {
            var a = previous.Split('.');
            var b = current.Split('.');
            int last;
            int prevLast;
            if (a.Length != b.Length) return true; // mixed schemes are not judged
            if (!int.TryParse(b[b.Length - 1], NumberStyles.None, CultureInfo.InvariantCulture, out last) ||
                !int.TryParse(a[a.Length - 1], NumberStyles.None, CultureInfo.InvariantCulture, out prevLast))
                return true;
            var samePrefix = a.Take(a.Length - 1).SequenceEqual(b.Take(b.Length - 1));
            if (samePrefix) return last == prevLast + 1;
            // New chapter: the counter restarts at 1.
            return last == 1;
        }

        private static void LintImages(AcademicDocumentStructure structure, AcademicFormattingProfile profile,
            IReadOnlyDictionary<int, double>? widths, List<AcademicLintIssue> issues)
        {
            var uncentered = new List<int>();
            var oversized = new List<int>();
            var printable = profile.PrintableWidthCm * PointsPerCm;
            foreach (var item in structure.Paragraphs.Where(entry => entry.Kind == AcademicParagraphKind.Image &&
                entry.Zone != AcademicZone.Cover))
            {
                if (item.Paragraph.Alignment.HasValue && item.Paragraph.Alignment.Value != 1) Add(uncentered, item.Index);
                double width;
                if (widths != null && widths.TryGetValue(item.Index, out width) && width > printable + 1)
                    Add(oversized, item.Index);
            }
            AddCount(issues, uncentered, "ACAD-IMAGE-CENTER", AcademicLintSeverity.Warning, "Hình ảnh", "hình chưa căn giữa.");
            AddCount(issues, oversized, "ACAD-IMAGE-WIDTH", AcademicLintSeverity.Warning, "Hình ảnh",
                "hình rộng vượt vùng in " + Cm(profile.PrintableWidthCm) + ".");
        }

        private static void LintTables(LocalScanSnapshot snapshot, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile, List<AcademicLintIssue> issues)
        {
            var coverEnd = structure.Paragraphs.Where(item => item.Zone == AcademicZone.Cover)
                .Select(item => item.Paragraph.AbsoluteEnd).DefaultIfEmpty(-1).Max();
            var missingRepeat = 0;
            var denseBig = 0;
            foreach (var table in snapshot.Tables.Where(item => item.NestingDepth <= 1 && !item.IsNested &&
                (string.IsNullOrEmpty(item.StoryType) || string.Equals(item.StoryType, "wdMainTextStory", StringComparison.OrdinalIgnoreCase)) &&
                item.AbsoluteStart > coverEnd))
            {
                if (profile.TableRepeatHeader && table.RowCount >= profile.TableRepeatHeaderMinRows &&
                    (table.HeaderRowIndexes == null || table.HeaderRowIndexes.Count == 0))
                    missingRepeat++;
                if (table.ColumnCount >= profile.DenseTableColumns)
                {
                    var sizes = snapshot.Paragraphs.Where(p => p.TableIndex == table.Index && p.FontSizePoints.HasValue &&
                        !string.IsNullOrWhiteSpace(p.Text)).Take(30).Select(p => p.FontSizePoints!.Value).ToList();
                    if (sizes.Count > 0 && sizes.Max() > profile.DenseTableFontSizePt + 0.5) denseBig++;
                }
            }
            if (missingRepeat > 0)
                issues.Add(new AcademicLintIssue("ACAD-TABLE-REPEAT", AcademicLintSeverity.Warning, "Bảng biểu",
                    missingRepeat.ToString(CultureInfo.InvariantCulture) + " bảng dài (≥ " +
                    profile.TableRepeatHeaderMinRows.ToString(CultureInfo.InvariantCulture) +
                    " dòng) chưa lặp dòng tiêu đề khi sang trang.", missingRepeat));
            if (denseBig > 0)
                issues.Add(new AcademicLintIssue("ACAD-TABLE-DENSE", AcademicLintSeverity.Warning, "Bảng nhiều cột",
                    denseBig.ToString(CultureInfo.InvariantCulture) + " bảng ≥ " +
                    profile.DenseTableColumns.ToString(CultureInfo.InvariantCulture) + " cột đang để chữ lớn dễ gãy chữ (gợi ý " +
                    Pt(profile.DenseTableFontSizePt) + ").", denseBig));
        }

        private static void LintEmpty(AcademicDocumentStructure structure, List<AcademicLintIssue> issues)
        {
            var clusters = structure.EmptyClusters;
            var emptyTotal = structure.Paragraphs.Count(item => item.Kind == AcademicParagraphKind.Empty && item.Zone != AcademicZone.Cover);
            if (clusters.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-EMPTY-CLUSTER", AcademicLintSeverity.Warning, "Dòng trống thừa",
                    clusters.Count.ToString(CultureInfo.InvariantCulture) + " cụm bấm Enter liên tiếp để đẩy trang (" +
                    emptyTotal.ToString(CultureInfo.InvariantCulture) + " dòng trống) — nên dùng ngắt trang/“sang trang trước” của tiêu đề.",
                    clusters.Count, clusters.Take(MaxSamples).Select(cluster => cluster[0]).ToArray()));
            else if (emptyTotal >= 5)
                issues.Add(new AcademicLintIssue("ACAD-EMPTY", AcademicLintSeverity.Info, "Dòng trống thừa",
                    emptyTotal.ToString(CultureInfo.InvariantCulture) + " dòng trống dùng để tạo khoảng cách — nên dùng Spacing Before/After.",
                    emptyTotal));
        }

        private static void LintSections(LocalScanSnapshot snapshot, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile, IReadOnlyDictionary<int, AcademicSectionNumbering>? numbering,
            List<AcademicLintIssue> issues)
        {
            if (!profile.SplitSections || !structure.HasMain) return;
            var needCover = structure.HasCover;
            var needFront = structure.HasFront;
            if (!needCover && !needFront) return;
            var mainParagraph = structure.MainStartIndex.HasValue && structure.ByIndex.ContainsKey(structure.MainStartIndex.Value)
                ? structure.ByIndex[structure.MainStartIndex.Value].Paragraph : null;
            var frontParagraph = structure.FrontStartIndex.HasValue && structure.ByIndex.ContainsKey(structure.FrontStartIndex.Value)
                ? structure.ByIndex[structure.FrontStartIndex.Value].Paragraph : null;
            var firstSectionIndex = snapshot.Paragraphs.Where(p => string.Equals(p.StoryType, "wdMainTextStory", StringComparison.OrdinalIgnoreCase))
                .Select(p => p.SectionIndex).DefaultIfEmpty(1).Min();
            var problems = new List<string>();
            if (mainParagraph != null)
            {
                var section = snapshot.Sections.FirstOrDefault(item => item.Index == mainParagraph.SectionIndex);
                var startsSection = snapshot.Paragraphs.Where(p => p.SectionIndex == mainParagraph.SectionIndex &&
                    string.Equals(p.StoryType, "wdMainTextStory", StringComparison.OrdinalIgnoreCase))
                    .Select(p => p.Index).DefaultIfEmpty(int.MaxValue).Min() >= FirstNonEmptyAtOrBefore(structure, mainParagraph.Index);
                if (mainParagraph.SectionIndex == firstSectionIndex || !startsSection)
                    problems.Add("phần nội dung chính chưa bắt đầu ở section riêng");
                else
                {
                    AcademicSectionNumbering? facts = null;
                    var restart = numbering != null && numbering.TryGetValue(mainParagraph.SectionIndex, out facts)
                        ? facts!.RestartNumbering && facts.StartingNumber == 1
                        : section != null && section.RestartPageNumbering && (section.StartingPageNumber ?? 1) == 1;
                    if (!restart) problems.Add("số trang phần nội dung chưa bắt đầu lại từ 1");
                    if (facts != null && facts.HasPageNumber && facts.NumberFormat != profile.MainPageNumberFormat)
                        problems.Add("kiểu số trang phần nội dung chưa đúng");
                }
            }
            if (needFront && needCover && frontParagraph != null && frontParagraph.SectionIndex == firstSectionIndex)
                problems.Add("bìa và phần đầu (lời cam đoan, mục lục…) chưa tách section");
            AcademicSectionNumbering? frontFacts = null;
            if (needFront && frontParagraph != null && frontParagraph.SectionIndex != firstSectionIndex &&
                numbering != null && numbering.TryGetValue(frontParagraph.SectionIndex, out frontFacts) &&
                frontFacts!.HasPageNumber && frontFacts.NumberFormat != profile.FrontPageNumberFormat)
                problems.Add("phần đầu chưa đánh số kiểu " + FormatName(profile.FrontPageNumberFormat));
            var coverSection = snapshot.Sections.FirstOrDefault(item => item.Index == firstSectionIndex);
            AcademicSectionNumbering? coverFacts = null;
            var coverNumbered = numbering != null && numbering.TryGetValue(firstSectionIndex, out coverFacts)
                ? coverFacts!.HasPageNumber
                : coverSection != null && coverSection.HasPageNumbers;
            if (needCover && coverNumbered &&
                (frontParagraph == null || frontParagraph.SectionIndex != firstSectionIndex))
                problems.Add("trang bìa đang có số trang");
            if (problems.Count > 0)
                issues.Add(new AcademicLintIssue("ACAD-SECTIONS", AcademicLintSeverity.Warning, "Section & số trang",
                    "Chưa chia số trang Bìa (không số) → Phần đầu (" + FormatName(profile.FrontPageNumberFormat) +
                    ") → Nội dung (" + FormatName(profile.MainPageNumberFormat) + ", từ 1): " + string.Join("; ", problems) + ".",
                    problems.Count));
        }

        private static int FirstNonEmptyAtOrBefore(AcademicDocumentStructure structure, int index)
        {
            // Empty paragraphs directly before the title belong to the title's page.
            var first = index;
            foreach (var item in structure.Paragraphs.Where(entry => entry.Index < index).Reverse())
            {
                if (item.Kind != AcademicParagraphKind.Empty && item.Kind != AcademicParagraphKind.PageBreak) break;
                first = item.Index;
            }
            return first;
        }

        private static string FormatName(string format) =>
            format == "lowerRoman" ? "i, ii, iii" : format == "upperRoman" ? "I, II, III" : "1, 2, 3";

        internal static double? LineSpacingMultiple(LocalParagraphSnapshot paragraph)
        {
            if (!paragraph.LineSpacingRule.HasValue) return null;
            switch (paragraph.LineSpacingRule.Value)
            {
                case 0: return 1.0;  // wdLineSpaceSingle
                case 1: return 1.5;  // wdLineSpace1pt5
                case 2: return 2.0;  // wdLineSpaceDouble
                case 5:              // wdLineSpaceMultiple: points / 12
                    return paragraph.LineSpacingPoints.HasValue ? paragraph.LineSpacingPoints.Value / 12.0 : (double?)null;
                default: return null; // exactly / at least: not a multiple
            }
        }

        private static bool IsSymbolFont(string font) =>
            font.IndexOf("Symbol", StringComparison.OrdinalIgnoreCase) >= 0 ||
            font.IndexOf("Wingdings", StringComparison.OrdinalIgnoreCase) >= 0 ||
            font.IndexOf("Math", StringComparison.OrdinalIgnoreCase) >= 0 ||
            string.Equals(font, "Courier New", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(font, "Consolas", StringComparison.OrdinalIgnoreCase);

        private static void Add(List<int> list, int index)
        {
            list.Add(index);
        }

        private static void AddCount(List<AcademicLintIssue> issues, List<int> indexes, string code,
            AcademicLintSeverity severity, string category, string tail)
        {
            if (indexes.Count == 0) return;
            issues.Add(new AcademicLintIssue(code, severity, category,
                "Có " + indexes.Count.ToString(CultureInfo.InvariantCulture) + " " + tail,
                indexes.Count, indexes.Take(MaxSamples).ToArray()));
        }

        private static string Pt(double value) => value.ToString("0.#", CultureInfo.InvariantCulture) + " pt";
    }
}
