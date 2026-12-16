using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using ChuanHoa.Client.Core.Scanning;

namespace ChuanHoa.Client.Core.Academic
{
    public sealed class AcademicTemplateExtraction
    {
        public AcademicTemplateExtraction(AcademicFormattingProfile profile, IReadOnlyList<string> notes)
        {
            Profile = profile ?? throw new ArgumentNullException(nameof(profile));
            Notes = notes ?? Array.Empty<string>();
        }

        public AcademicFormattingProfile Profile { get; }
        /// <summary>What was read from the sample, and what fell back to defaults.</summary>
        public IReadOnlyList<string> Notes { get; }
    }

    /// <summary>
    /// "Học từ file mẫu": derives a profile from a correctly formatted sample
    /// (the school's template, or an earlier thuyết minh that passed review) by
    /// taking the most common value of each property over the paragraphs that play
    /// that role. Values not found keep the base profile's defaults and are listed
    /// in the notes so the user knows what was not learned.
    /// </summary>
    public sealed class AcademicTemplateExtractor
    {
        private const double PointsPerCm = 72.0 / 2.54;

        public AcademicTemplateExtraction Extract(
            LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure,
            string sampleName,
            AcademicFormattingProfile? baseProfile = null,
            IReadOnlyDictionary<int, AcademicSectionNumbering>? sectionNumbering = null)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            if (structure == null) throw new ArgumentNullException(nameof(structure));
            var profile = (baseProfile ?? (structure.DocumentKind == AcademicDocumentKinds.TechnicalReport
                ? AcademicFormattingProfile.BuiltIns()[1]
                : AcademicFormattingProfile.BuiltIns()[0])).Clone();
            var name = string.IsNullOrWhiteSpace(sampleName) ? "Mẫu" : sampleName.Trim();
            if (name.Length > 60) name = name.Substring(0, 60);
            profile.Id = "mau_" + Slug(name);
            profile.Name = "Học từ mẫu: " + name;
            profile.BuiltIn = false;
            profile.Source = "Học từ file " + name;
            var notes = new List<string>();
            var missing = new List<string>();

            // 1. Page: the section holding most body text.
            var bodyItems = structure.Paragraphs.Where(item => item.Kind == AcademicParagraphKind.Body &&
                (item.Paragraph.Text ?? string.Empty).Trim().Length >= 60).ToList();
            var sectionIndex = bodyItems.GroupBy(item => item.Paragraph.SectionIndex)
                .OrderByDescending(group => group.Count()).Select(group => (int?)group.Key).FirstOrDefault();
            var section = snapshot.Sections.FirstOrDefault(item => item.Index == sectionIndex) ??
                snapshot.Sections.FirstOrDefault(item => !item.IsLandscape);
            if (section != null)
            {
                var landscape = section.IsLandscape;
                profile.PageWidthCm = Round(Cm(landscape ? section.PageHeightPoints : section.PageWidthPoints), 1);
                profile.PageHeightCm = Round(Cm(landscape ? section.PageWidthPoints : section.PageHeightPoints), 1);
                if (!landscape)
                {
                    profile.MarginTopCm = Round(Cm(section.TopMarginPoints), 2);
                    profile.MarginBottomCm = Round(Cm(section.BottomMarginPoints), 2);
                    profile.MarginLeftCm = Round(Cm(section.LeftMarginPoints), 2);
                    profile.MarginRightCm = Round(Cm(section.RightMarginPoints), 2);
                }
                notes.Add(string.Format(CultureInfo.InvariantCulture,
                    "Khổ {0:0.#}×{1:0.#} cm; lề trên {2:0.##} – dưới {3:0.##} – trái {4:0.##} – phải {5:0.##} cm.",
                    profile.PageWidthCm, profile.PageHeightCm, profile.MarginTopCm, profile.MarginBottomCm,
                    profile.MarginLeftCm, profile.MarginRightCm));
            }
            else missing.Add("khổ giấy và lề");

            // 2. Body text.
            if (bodyItems.Count > 0)
            {
                var paragraphs = bodyItems.Select(item => item.Paragraph).ToList();
                var font = Mode(paragraphs.Select(p => p.FontName).Where(value => !string.IsNullOrWhiteSpace(value)));
                if (font != null) profile.FontName = font.Trim();
                var size = Mode(paragraphs.Where(p => p.FontSizePoints.HasValue).Select(p => Round(p.FontSizePoints!.Value, 1)));
                if (size.HasValue && size.Value >= 8 && size.Value <= 20) profile.BodySizePt = size.Value;
                var spacing = Mode(paragraphs.Select(AcademicLinter.LineSpacingMultiple)
                    .Where(value => value.HasValue && value.Value >= 0.8 && value.Value <= 3).Select(value => Round(value!.Value, 2)));
                if (spacing.HasValue) profile.BodyLineSpacing = spacing.Value;
                else missing.Add("giãn dòng (mẫu dùng Exactly/At least)");
                var indent = Mode(paragraphs.Where(p => p.FirstLineIndentPoints.HasValue && p.FirstLineIndentPoints.Value >= 0)
                    .Select(p => Round(Cm(p.FirstLineIndentPoints!.Value), 2)));
                if (indent.HasValue && indent.Value <= 3) profile.BodyFirstLineIndentCm = indent.Value;
                var after = Mode(paragraphs.Where(p => p.SpaceAfterPoints.HasValue).Select(p => Round(p.SpaceAfterPoints!.Value, 1)));
                if (after.HasValue && after.Value <= 48) profile.BodySpaceAfterPt = after.Value;
                var before = Mode(paragraphs.Where(p => p.SpaceBeforePoints.HasValue).Select(p => Round(p.SpaceBeforePoints!.Value, 1)));
                if (before.HasValue && before.Value <= 48) profile.BodySpaceBeforePt = before.Value;
                var aligned = paragraphs.Where(p => p.Alignment.HasValue).ToList();
                if (aligned.Count > 0) profile.BodyJustify = aligned.Count(p => p.Alignment == 3) * 10 >= aligned.Count * 4;
                notes.Add(string.Format(CultureInfo.InvariantCulture,
                    "Nội dung: {0} {1:0.#} pt; giãn dòng {2:0.##}; thụt đầu dòng {3:0.##} cm; cách sau {4:0.#} pt; {5} ({6} đoạn mẫu).",
                    profile.FontName, profile.BodySizePt, profile.BodyLineSpacing, profile.BodyFirstLineIndentCm,
                    profile.BodySpaceAfterPt, profile.BodyJustify ? "căn đều" : "căn trái", bodyItems.Count));
            }
            else missing.Add("đoạn nội dung (không có đoạn dài ≥ 60 ký tự)");

            // 3. Headings per level.
            for (var level = 1; level <= 4; level++)
            {
                var items = structure.Paragraphs.Where(item =>
                    (item.Kind == AcademicParagraphKind.Heading || item.Kind == AcademicParagraphKind.ChapterLabel) &&
                    (level < 4 ? item.HeadingLevel == level : item.HeadingLevel >= 4)).Select(item => item.Paragraph).ToList();
                if (items.Count == 0)
                {
                    if (level <= 2) missing.Add("tiêu đề cấp " + level.ToString(CultureInfo.InvariantCulture));
                    continue;
                }
                var target = profile.HeadingForLevel(level);
                var size = Mode(items.Where(p => p.FontSizePoints.HasValue).Select(p => Round(p.FontSizePoints!.Value, 1)));
                if (size.HasValue && size.Value >= 8 && size.Value <= 28) target.SizePt = size.Value;
                var withBold = items.Where(p => p.Bold.HasValue).ToList();
                if (withBold.Count > 0) target.Bold = withBold.Count(p => p.Bold == true) * 2 >= withBold.Count;
                var withItalic = items.Where(p => p.Italic.HasValue).ToList();
                if (withItalic.Count > 0) target.Italic = withItalic.Count(p => p.Italic == true) * 2 > withItalic.Count;
                var align = Mode(items.Where(p => p.Alignment == 0 || p.Alignment == 1 || p.Alignment == 3)
                    .Select(p => p.Alignment == 1 ? "center" : "left"));
                if (align != null) target.Align = align;
                var before = Mode(items.Where(p => p.SpaceBeforePoints.HasValue).Select(p => Round(p.SpaceBeforePoints!.Value, 1)));
                if (before.HasValue && before.Value <= 72) target.SpaceBeforePt = before.Value;
                var after = Mode(items.Where(p => p.SpaceAfterPoints.HasValue).Select(p => Round(p.SpaceAfterPoints!.Value, 1)));
                if (after.HasValue && after.Value <= 72) target.SpaceAfterPt = after.Value;
                notes.Add(string.Format(CultureInfo.InvariantCulture,
                    "Tiêu đề cấp {0}: {1:0.#} pt{2}{3}, căn {4} ({5} mẫu).", level, target.SizePt,
                    target.Bold ? ", đậm" : string.Empty, target.Italic ? ", nghiêng" : string.Empty,
                    target.Align == "center" ? "giữa" : "trái", items.Count));
            }

            // 4. Captions.
            var captions = structure.Paragraphs.Where(item => item.Kind == AcademicParagraphKind.FigureCaption ||
                item.Kind == AcademicParagraphKind.TableCaption).ToList();
            if (captions.Count > 0)
            {
                var size = Mode(captions.Where(item => item.Paragraph.FontSizePoints.HasValue)
                    .Select(item => Round(item.Paragraph.FontSizePoints!.Value, 1)));
                if (size.HasValue && size.Value >= 8 && size.Value <= 20) profile.CaptionSizePt = size.Value;
                var bold = captions.Where(item => item.Paragraph.Bold.HasValue).ToList();
                if (bold.Count > 0) profile.CaptionBold = bold.Count(item => item.Paragraph.Bold == true) * 2 >= bold.Count;
                var italic = captions.Where(item => item.Paragraph.Italic.HasValue).ToList();
                if (italic.Count > 0) profile.CaptionItalic = italic.Count(item => item.Paragraph.Italic == true) * 2 > italic.Count;
                var figureAlign = Mode(captions.Where(item => item.Kind == AcademicParagraphKind.FigureCaption &&
                    (item.Paragraph.Alignment == 0 || item.Paragraph.Alignment == 1))
                    .Select(item => item.Paragraph.Alignment == 1 ? "center" : "left"));
                if (figureAlign != null) profile.FigureCaptionAlign = figureAlign;
                var tableAlign = Mode(captions.Where(item => item.Kind == AcademicParagraphKind.TableCaption &&
                    (item.Paragraph.Alignment == 0 || item.Paragraph.Alignment == 1))
                    .Select(item => item.Paragraph.Alignment == 1 ? "center" : "left"));
                if (tableAlign != null) profile.TableCaptionAlign = tableAlign;
                notes.Add(string.Format(CultureInfo.InvariantCulture, "Chú thích: {0:0.#} pt{1}{2}; hình căn {3}, bảng căn {4}.",
                    profile.CaptionSizePt, profile.CaptionBold ? ", đậm" : string.Empty,
                    profile.CaptionItalic ? ", nghiêng" : string.Empty,
                    profile.FigureCaptionAlign == "center" ? "giữa" : "trái",
                    profile.TableCaptionAlign == "center" ? "giữa" : "trái"));
            }
            else missing.Add("chú thích Hình/Bảng");

            // 5. Tables: font size inside cells.
            var cellSizes = snapshot.Paragraphs.Where(p => p.IsInTable && p.FontSizePoints.HasValue &&
                !string.IsNullOrWhiteSpace(p.Text) && structure.ByIndex.ContainsKey(p.Index) &&
                structure.ByIndex[p.Index].Zone != AcademicZone.Cover).Select(p => Round(p.FontSizePoints!.Value, 1)).ToList();
            var tableSize = Mode(cellSizes);
            if (tableSize.HasValue && tableSize.Value >= 7 && tableSize.Value <= 16) profile.TableFontSizePt = tableSize.Value;

            // 6. References: hanging indent.
            var references = structure.Paragraphs.Where(item => item.Kind == AcademicParagraphKind.Reference &&
                item.Paragraph.FirstLineIndentPoints.HasValue && item.Paragraph.FirstLineIndentPoints.Value < 0).ToList();
            var hanging = Mode(references.Select(item => Round(Cm(-item.Paragraph.FirstLineIndentPoints!.Value), 2)));
            if (hanging.HasValue && hanging.Value <= 3) profile.ReferenceHangingIndentCm = hanging.Value;

            // 7. Page numbers.
            if (sectionNumbering != null && sectionNumbering.Count > 0)
            {
                var frontSection = structure.FrontStartIndex.HasValue && structure.ByIndex.ContainsKey(structure.FrontStartIndex.Value)
                    ? structure.ByIndex[structure.FrontStartIndex.Value].Paragraph.SectionIndex : (int?)null;
                var mainSection = structure.MainStartIndex.HasValue && structure.ByIndex.ContainsKey(structure.MainStartIndex.Value)
                    ? structure.ByIndex[structure.MainStartIndex.Value].Paragraph.SectionIndex : (int?)null;
                AcademicSectionNumbering? facts;
                if (frontSection.HasValue && frontSection != mainSection &&
                    sectionNumbering.TryGetValue(frontSection.Value, out facts) && facts.HasPageNumber && facts.NumberFormat != "other")
                    profile.FrontPageNumberFormat = facts.NumberFormat;
                if (mainSection.HasValue && sectionNumbering.TryGetValue(mainSection.Value, out facts) &&
                    facts.HasPageNumber && facts.NumberFormat != "other")
                    profile.MainPageNumberFormat = facts.NumberFormat;
                profile.SplitSections = frontSection.HasValue && mainSection.HasValue && frontSection != mainSection;
                notes.Add("Số trang: phần đầu " + profile.FrontPageNumberFormat + ", nội dung " + profile.MainPageNumberFormat +
                    (profile.SplitSections ? " (tách section)." : " (liên tục)."));
            }

            if (missing.Count > 0)
                notes.Add("Không tìm thấy trong mẫu, giữ mặc định: " + string.Join("; ", missing) + ".");

            var errors = profile.Validate();
            if (errors.Count > 0)
                throw new InvalidOperationException("Thông số đọc từ file mẫu không hợp lệ: " + string.Join(" ", errors));
            profile.Description = "Học từ file mẫu " + name + ". " + string.Join(" ", notes.Take(3));
            if (profile.Description.Length > 600) profile.Description = profile.Description.Substring(0, 600);
            return new AcademicTemplateExtraction(profile, notes);
        }

        private static double Cm(double points) => points / PointsPerCm;

        private static double Round(double value, int digits) => Math.Round(value, digits, MidpointRounding.AwayFromZero);

        private static T? Mode<T>(IEnumerable<T> values) where T : struct
        {
            var best = values.GroupBy(value => value).OrderByDescending(group => group.Count()).FirstOrDefault();
            return best == null ? (T?)null : best.Key;
        }

        private static string? Mode(IEnumerable<string?> values)
        {
            var best = values.Where(value => value != null).GroupBy(value => value!, StringComparer.Ordinal)
                .OrderByDescending(group => group.Count()).FirstOrDefault();
            return best?.Key;
        }

        private static string Slug(string value)
        {
            var decomposed = value.Normalize(NormalizationForm.FormD);
            var builder = new StringBuilder();
            foreach (var character in decomposed)
            {
                if (CharUnicodeInfo.GetUnicodeCategory(character) == UnicodeCategory.NonSpacingMark) continue;
                var c = character == 'đ' ? 'd' : character == 'Đ' ? 'D' : character;
                if (c < 128 && char.IsLetterOrDigit(c)) builder.Append(char.ToLowerInvariant(c));
                else if (builder.Length > 0 && builder[builder.Length - 1] != '_') builder.Append('_');
            }
            var slug = builder.ToString().Trim('_');
            return slug.Length == 0 ? "mau" : slug.Length > 40 ? slug.Substring(0, 40) : slug;
        }
    }
}
