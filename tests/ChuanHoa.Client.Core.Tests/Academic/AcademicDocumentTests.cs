using System.Globalization;
using System.IO;
using ChuanHoa.Client.Core.Academic;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Scanning;

namespace ChuanHoa.Client.Core.Tests.Academic;

public sealed class AcademicDocumentTests
{
    private const double Cm = 72.0 / 2.54;

    private sealed class Builder
    {
        private readonly List<LocalParagraphSnapshot> _paragraphs = new();
        private readonly List<LocalGraphicObjectSnapshot> _graphics = new();
        private readonly List<LocalTableSnapshot> _tables = new();
        private int _position;
        public int Section { get; set; } = 1;

        public int Add(string text, bool? bold = null, int? alignment = 3, double size = 13,
            int? lineRule = 1, double? lineSpacing = 18, double? indent = 1.0 * Cm, string font = "Times New Roman",
            int? builtInStyle = null, int? outline = null, string? style = null, bool inTable = false,
            int? tableIndex = null, bool? keepWithNext = null, bool? italic = null, double? spaceAfter = 6)
        {
            var index = _paragraphs.Count + 1;
            _paragraphs.Add(new LocalParagraphSnapshot(index, text, "wdMainTextStory", Section, _position, font,
                tableIndex: tableIndex, fontSizePoints: size, bold: bold, italic: italic, alignment: alignment,
                firstLineIndentPoints: indent, spaceAfterPoints: spaceAfter, isInTable: inTable,
                lineSpacingPoints: lineSpacing, lineSpacingRule: lineRule, outlineLevel: outline,
                keepWithNext: keepWithNext, styleName: style, absoluteEnd: _position + text.Length + 1,
                builtInStyleId: builtInStyle));
            _position += text.Length + 1;
            return index;
        }

        public int Image()
        {
            var index = Add(string.Empty, alignment: 0);
            _graphics.Add(new LocalGraphicObjectSnapshot(_graphics.Count + 1, "Picture", true, "wdMainTextStory",
                Section, _position - 1, _position - 1, index));
            return index;
        }

        public void Table(int rows, int columns, double cellSize = 13, int[]? headerRows = null)
        {
            var tableIndex = _tables.Count + 1;
            var start = _position;
            for (var row = 0; row < rows; row++)
                Add("Ô " + row.ToString(CultureInfo.InvariantCulture), inTable: true, tableIndex: tableIndex, size: cellSize);
            _tables.Add(new LocalTableSnapshot(tableIndex, rows, columns, headerRowIndexes: headerRows,
                absoluteStart: start, absoluteEnd: _position));
        }

        public LocalScanSnapshot Build(params LocalSectionSnapshot[] sections) => new(
            "fp", 1,
            sections.Length > 0 ? sections : new[] { A4(1) },
            _paragraphs, Array.Empty<AnnotationProtectedSpan>(),
            tables: _tables, graphicObjects: _graphics);
    }

    private static LocalSectionSnapshot A4(int index, double top = 3.5, double bottom = 3, double left = 3.5,
        double right = 2) => new(index, 21 * Cm, 29.7 * Cm, top * Cm, bottom * Cm, left * Cm, right * Cm, false);

    private static readonly string LongBody =
        "Quản lý dự án đầu tư xây dựng là quá trình lập kế hoạch, tổ chức và kiểm soát các nguồn lực của dự án.";

    private static Builder Thesis()
    {
        var b = new Builder();
        b.Add("TRƯỜNG ĐẠI HỌC GIAO THÔNG VẬN TẢI", bold: true, alignment: 1);
        b.Add("ĐỒ ÁN ỨNG DỤNG", bold: true, alignment: 1);
        b.Add("Hà Nội, 2026", alignment: 1);
        b.Add("LỜI CAM ĐOAN", bold: true, alignment: 1);
        b.Add(LongBody);
        b.Add("MỤC LỤC", bold: true, alignment: 1);
        b.Add("CHƯƠNG 1. TỔNG QUAN ......................... 1", alignment: 0);
        b.Add("MỞ ĐẦU", bold: true, alignment: 1);
        b.Add(LongBody);
        b.Add("CHƯƠNG 1", bold: true, alignment: 1);
        b.Add("TỔNG QUAN VỀ BIM", bold: true, alignment: 1);
        b.Add("1.1. Khái niệm BIM", bold: true, alignment: 0);
        b.Add(LongBody);
        b.Add("1.1.1. Định nghĩa", bold: true, italic: true, alignment: 0);
        b.Add(LongBody);
        b.Add("Bảng 1.1. Các cấp độ BIM", bold: true, alignment: 1);
        b.Table(6, 7, cellSize: 13);
        b.Image();
        b.Add("Hình 1.1. Mô hình BIM", bold: true, alignment: 1);
        b.Add("Hình 1.3. Quy trình", bold: true, alignment: 1);
        b.Add("CHƯƠNG 2. GIẢI PHÁP", bold: true, alignment: 1);
        b.Add("2.1. Đề xuất", bold: true, alignment: 0);
        b.Add(LongBody);
        b.Add(string.Empty);
        b.Add(string.Empty);
        b.Add(string.Empty);
        b.Add("KẾT LUẬN", bold: true, alignment: 1);
        b.Add(LongBody);
        b.Add("TÀI LIỆU THAM KHẢO", bold: true, alignment: 1);
        b.Add("Tiếng Việt", bold: true, alignment: 0);
        b.Add("[1] Bộ Xây dựng (2021), Hướng dẫn áp dụng BIM, Hà Nội.", alignment: 3);
        b.Add("PHỤ LỤC 1", bold: true, alignment: 1);
        b.Add(LongBody);
        return b;
    }

    [Fact]
    public void Thesis_is_split_into_cover_front_main_back_references_and_appendix()
    {
        var snapshot = Thesis().Build();
        var structure = new AcademicStructureAnalyzer().Analyze(snapshot);

        Assert.Equal(AcademicDocumentKinds.Thesis, structure.DocumentKind);
        Assert.Equal(4, structure.FrontStartIndex);
        Assert.Equal(8, structure.MainStartIndex);
        Assert.Equal(32, structure.BackStartIndex);
        Assert.All(structure.Paragraphs.Where(p => p.Index <= 3), p => Assert.Equal(AcademicZone.Cover, p.Zone));
        Assert.Equal(AcademicZone.Front, structure.ByIndex[6].Zone);
        Assert.Equal(AcademicParagraphKind.TocEntry, structure.ByIndex[7].Kind);
        Assert.Equal(AcademicZone.Main, structure.ByIndex[13].Zone);
        Assert.Equal(AcademicZone.Back, structure.ByIndex[33].Zone);
        Assert.Equal(AcademicZone.References, structure.ByIndex[36].Zone);
        Assert.Equal(AcademicParagraphKind.ReferenceGroupLabel, structure.ByIndex[35].Kind);
        Assert.Equal(AcademicParagraphKind.Reference, structure.ByIndex[36].Kind);
        Assert.Equal(AcademicZone.Appendix, structure.ByIndex[38].Zone);
        Assert.Equal(AcademicParagraphKind.Heading, structure.ByIndex[37].Kind);
        Assert.Equal(AcademicParagraphKind.TableCell, structure.ByIndex[17].Kind);
    }

    [Fact]
    public void Thesis_headings_get_chapter_relative_levels()
    {
        var structure = new AcademicStructureAnalyzer().Analyze(Thesis().Build());

        Assert.Equal(AcademicParagraphKind.Heading, structure.ByIndex[4].Kind);   // LỜI CAM ĐOAN
        Assert.Equal(1, structure.ByIndex[4].HeadingLevel);
        Assert.Equal(1, structure.ByIndex[8].HeadingLevel);                       // MỞ ĐẦU
        Assert.Equal(AcademicParagraphKind.ChapterLabel, structure.ByIndex[10].Kind);
        Assert.Equal(AcademicParagraphKind.ChapterTitle, structure.ByIndex[11].Kind);
        Assert.Equal(1, structure.ByIndex[10].HeadingLevel);
        Assert.Equal(2, structure.ByIndex[12].HeadingLevel);  // 1.1.
        Assert.Equal(3, structure.ByIndex[14].HeadingLevel);  // 1.1.1.
        Assert.Equal(1, structure.ByIndex[26].HeadingLevel);  // CHƯƠNG 2. GIẢI PHÁP
        Assert.Equal(2, structure.ByIndex[27].HeadingLevel);  // 2.1.
        Assert.Equal(AcademicParagraphKind.Heading, structure.ByIndex[32].Kind); // KẾT LUẬN
        Assert.Equal(AcademicParagraphKind.TableCaption, structure.ByIndex[16].Kind);
        Assert.Equal(AcademicParagraphKind.Image, structure.ByIndex[23].Kind);
        Assert.Equal(AcademicParagraphKind.FigureCaption, structure.ByIndex[24].Kind);
        Assert.Equal(AcademicParagraphKind.Body, structure.ByIndex[13].Kind);
    }

    [Fact]
    public void Technical_report_uses_part_roman_decimal_hierarchy()
    {
        var b = new Builder();
        b.Add("THUYẾT MINH BIỆN PHÁP TỔ CHỨC THI CÔNG", bold: true, alignment: 1);
        b.Add("MỤC LỤC", bold: true, alignment: 1);
        b.Add("PHẦN I: GIỚI THIỆU CHUNG", bold: true, alignment: 1);
        b.Add("I. CĂN CỨ LẬP THUYẾT MINH", bold: true, alignment: 0);
        b.Add("1. Hồ sơ mời thầu", bold: true, alignment: 0);
        b.Add(LongBody);
        b.Add("1.1. Phạm vi công việc", bold: true, alignment: 0);
        b.Add(LongBody);
        b.Add("PHẦN II: BIỆN PHÁP THI CÔNG", bold: true, alignment: 1);
        var structure = new AcademicStructureAnalyzer().Analyze(b.Build());

        Assert.Equal(AcademicDocumentKinds.TechnicalReport, structure.DocumentKind);
        Assert.Equal(1, structure.ByIndex[3].HeadingLevel);
        Assert.Equal(2, structure.ByIndex[4].HeadingLevel);
        Assert.Equal(3, structure.ByIndex[5].HeadingLevel);
        Assert.Equal(4, structure.ByIndex[7].HeadingLevel);
        Assert.Equal(AcademicZone.Cover, structure.ByIndex[1].Zone);
    }

    [Fact]
    public void Intro_written_before_the_table_of_contents_stays_in_front_matter()
    {
        var b = new Builder();
        b.Add("BÁO CÁO THỰC TẬP", bold: true, alignment: 1);
        b.Add("LỜI MỞ ĐẦU", bold: true, alignment: 1);
        b.Add(LongBody);
        b.Add("MỤC LỤC", bold: true, alignment: 1);
        b.Add("CHƯƠNG 1. GIỚI THIỆU ĐƠN VỊ", bold: true, alignment: 1);
        b.Add(LongBody);
        var structure = new AcademicStructureAnalyzer().Analyze(b.Build());

        Assert.Equal(2, structure.FrontStartIndex);
        Assert.Equal(5, structure.MainStartIndex);
        Assert.Equal(AcademicZone.Front, structure.ByIndex[3].Zone);
        Assert.Equal(AcademicZone.Cover, structure.ByIndex[1].Zone);
    }

    [Fact]
    public void Long_text_before_the_first_title_is_not_a_cover()
    {
        var b = new Builder();
        for (var i = 0; i < 85; i++) b.Add(LongBody);
        b.Add("CHƯƠNG 1. TỔNG QUAN", bold: true, alignment: 1);
        var structure = new AcademicStructureAnalyzer().Analyze(b.Build());

        Assert.False(structure.HasCover);
    }

    [Fact]
    public void Sentence_mentioning_a_chapter_is_not_a_heading()
    {
        var b = new Builder();
        b.Add("MỞ ĐẦU", bold: true, alignment: 1);
        b.Add("Chương 2 trình bày các giải pháp áp dụng BIM cho dự án", bold: false, alignment: 3);
        b.Add(LongBody);
        var structure = new AcademicStructureAnalyzer().Analyze(b.Build());

        Assert.Equal(AcademicParagraphKind.Body, structure.ByIndex[2].Kind);
    }

    [Fact]
    public void Empty_clusters_skip_section_ends()
    {
        var b = new Builder();
        b.Add("MỞ ĐẦU", bold: true, alignment: 1);
        b.Add(LongBody);
        b.Add(string.Empty);
        b.Add(string.Empty);
        b.Section = 2;
        b.Add("CHƯƠNG 1. TỔNG QUAN", bold: true, alignment: 1);
        b.Add(string.Empty);
        b.Add(string.Empty);
        b.Add(string.Empty);
        b.Add(LongBody);
        var snapshot = b.Build(A4(1), A4(2));
        var structure = new AcademicStructureAnalyzer().Analyze(snapshot);

        // Paragraph 4 ends section 1, so the first run is a single removable paragraph.
        Assert.Single(structure.EmptyClusters);
        Assert.Equal(new[] { 6, 7, 8 }, structure.EmptyClusters[0]);
        var removable = AcademicStructureAnalyzer.RemovableEmptyParagraphs(structure, snapshot);
        Assert.Equal(new[] { 3, 6, 7, 8 }, removable);
    }

    [Fact]
    public void Linter_reports_aggregated_problems_against_the_profile()
    {
        var b = Thesis();
        b.Add("Đoạn văn dùng font lạ và cỡ chữ nhỏ hơn quy định để kiểm tra bộ lọc lỗi tổng hợp.", font: "Arial",
            size: 11, lineRule: 0, alignment: 0, indent: 0);
        var snapshot = b.Build(A4(1, top: 2, left: 3));
        var structure = new AcademicStructureAnalyzer().Analyze(snapshot);
        var profile = AcademicFormattingProfile.BuiltIns()[0];
        var report = new AcademicLinter().Lint(snapshot, structure, profile, new AcademicLintContext
        {
            InlineImageWidthsByParagraph = new Dictionary<int, double> { { 23, 20 * Cm } }
        });
        var codes = report.Issues.Select(item => item.Code).ToList();

        Assert.Contains("ACAD-PAGE-MARGIN", codes);
        Assert.Contains("ACAD-FONT", codes);
        Assert.Contains("ACAD-BODY-SIZE", codes);
        Assert.Contains("ACAD-BODY-SPACING", codes);
        Assert.Contains("ACAD-HEADING-UNTAGGED", codes);
        Assert.Contains("ACAD-TOC-MISSING", codes);
        Assert.Contains("ACAD-CAPTION-NUMBER", codes);
        Assert.Contains("ACAD-CAPTION-KEEP", codes);
        Assert.Contains("ACAD-IMAGE-CENTER", codes);
        Assert.Contains("ACAD-IMAGE-WIDTH", codes);
        Assert.Contains("ACAD-TABLE-REPEAT", codes);
        Assert.Contains("ACAD-TABLE-DENSE", codes);
        Assert.Contains("ACAD-EMPTY-CLUSTER", codes);
        Assert.Contains("ACAD-SECTIONS", codes);
        var numbering = report.Issues.Single(item => item.Code == "ACAD-CAPTION-NUMBER");
        Assert.Contains("1.1 → 1.3", numbering.Message);
        Assert.Contains("Arial", report.ToText());
    }

    [Fact]
    public void Linter_accepts_a_correctly_formatted_heading_and_page()
    {
        var b = new Builder();
        b.Add("CHƯƠNG 1. TỔNG QUAN", bold: true, alignment: 1, builtInStyle: -2);
        b.Add("1.1. Khái niệm", bold: true, alignment: 0, builtInStyle: -3);
        b.Add(LongBody);
        var snapshot = b.Build();
        var structure = new AcademicStructureAnalyzer().Analyze(snapshot);
        var report = new AcademicLinter().Lint(snapshot, structure, AcademicFormattingProfile.BuiltIns()[0],
            new AcademicLintContext { HasTableOfContentsField = true });

        Assert.DoesNotContain(report.Issues, item => item.Code.StartsWith("ACAD-HEADING", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Issues, item => item.Code.StartsWith("ACAD-PAGE", StringComparison.Ordinal));
        Assert.DoesNotContain(report.Issues, item => item.Code.StartsWith("ACAD-BODY", StringComparison.Ordinal));
    }

    [Fact]
    public void Extractor_learns_margins_body_and_headings_from_a_sample()
    {
        var b = new Builder();
        b.Add("CHƯƠNG 1. TỔNG QUAN", bold: true, alignment: 0, size: 15);
        b.Add("1.1. Khái niệm", bold: true, alignment: 0, size: 14);
        for (var i = 0; i < 5; i++)
            b.Add(LongBody, size: 14, lineRule: 5, lineSpacing: 15.6, indent: 1.27 * Cm, spaceAfter: 3);
        b.Add("Hình 1.1. Sơ đồ", alignment: 0, size: 12, italic: true, bold: false);
        var snapshot = b.Build(A4(1, top: 2, bottom: 2, left: 3, right: 1.5));
        var structure = new AcademicStructureAnalyzer().Analyze(snapshot);
        var result = new AcademicTemplateExtractor().Extract(snapshot, structure, "Mẫu Minh Cường");
        var profile = result.Profile;

        Assert.Equal("mau_mau_minh_cuong", profile.Id);
        Assert.DoesNotContain("-", profile.Id);
        Assert.Equal(2.0, profile.MarginTopCm, 2);
        Assert.Equal(1.5, profile.MarginRightCm, 2);
        Assert.Equal(14.0, profile.BodySizePt, 1);
        Assert.Equal(1.3, profile.BodyLineSpacing, 2);
        Assert.Equal(1.27, profile.BodyFirstLineIndentCm, 2);
        Assert.Equal(3.0, profile.BodySpaceAfterPt, 1);
        Assert.Equal(15.0, profile.Heading1.SizePt, 1);
        Assert.Equal("left", profile.Heading1.Align);
        Assert.Equal(14.0, profile.Heading2.SizePt, 1);
        Assert.Equal("left", profile.FigureCaptionAlign);
        Assert.True(profile.CaptionItalic);
        Assert.Empty(profile.Validate());
    }

    [Fact]
    public void Profile_round_trips_through_json_and_rejects_bad_values()
    {
        foreach (var builtIn in AcademicFormattingProfile.BuiltIns())
        {
            Assert.Empty(builtIn.Validate());
            var copy = AcademicFormattingProfile.Deserialize(AcademicFormattingProfile.Serialize(builtIn));
            Assert.Equal(builtIn.Name, copy.Name);
            Assert.Equal(builtIn.MarginLeftCm, copy.MarginLeftCm);
            Assert.Equal(builtIn.Heading2.SizePt, copy.Heading2.SizePt);
            Assert.DoesNotContain("-", builtIn.Id);
        }

        var bad = AcademicFormattingProfile.BuiltIns()[0];
        bad.MarginLeftCm = 40;
        var json = AcademicFormattingProfile.Serialize(bad);
        Assert.Throws<InvalidDataException>(() => AcademicFormattingProfile.Deserialize(json));
        Assert.Throws<InvalidDataException>(() => AcademicFormattingProfile.Deserialize("{not json"));
    }
}

public sealed class AcademicProfileCompatibilityTests
{
    [Fact]
    public void Partial_profile_file_falls_back_to_defaults()
    {
        var profile = AcademicFormattingProfile.Deserialize(
            "{\"id\":\"truong_x\",\"name\":\"Trường X\",\"marginLeftCm\":3.0,\"h1\":{\"sizePt\":15}}");

        Assert.Equal(3.0, profile.MarginLeftCm);
        Assert.Equal(2.0, profile.MarginRightCm);
        Assert.Equal(15.0, profile.Heading1.SizePt);
        Assert.Equal("left", profile.Heading1.Align);
        Assert.Equal(3, profile.TableOfContentsLevels);
        Assert.True(profile.MergeChapterLabelAndTitle);
        Assert.Equal("Times New Roman", profile.FontName);
    }
}
