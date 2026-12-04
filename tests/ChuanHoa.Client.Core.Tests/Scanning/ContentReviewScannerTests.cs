using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Rules;
using ChuanHoa.Client.Core.Scanning;
using Xunit;

namespace ChuanHoa.Client.Core.Tests.Scanning
{
    public sealed class ContentReviewScannerTests
    {
        private static readonly DateTimeOffset Now = DateTimeOffset.Parse("2026-09-20T00:00:00Z");
        private static readonly LocalRulePack Bundled = BundledRulePack.Load("1.0.0.200");

        // ------------------------------------------------------------ rule pack profile

        [Fact]
        public void Bundled_pack_enables_every_report_only_content_rule()
        {
            var profile = Bundled.ContentReview;
            Assert.True(profile.Enabled);
            Assert.Equal(ContentReviewRuleCodes.All.OrderBy(c => c), profile.EnabledRuleCodes.OrderBy(c => c));
            Assert.Equal(13, ContentReviewRuleCodes.All.Count);
            Assert.False(Bundled.AcademicTypography.Enabled);
        }

        [Fact]
        public void Content_profile_rejects_any_auto_fix_rule_without_disabling_academic_typography()
        {
            var pack = Pack(Profiles(Academic(), Content(autoFix: new[] { ContentReviewRuleCodes.DateInvalid })));
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed, pack.ContentReview.Status);
            Assert.Equal(AdvisoryProfileStatus.DisabledByPolicy, pack.AcademicTypography.Status);
        }

        [Fact]
        public void Unknown_or_duplicate_profile_disables_every_advisory_profile()
        {
            var unknown = Pack(Profiles(Academic(), Content(), new XElement("profile", new XAttribute("code", "Other"))));
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed, unknown.ContentReview.Status);
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed, unknown.AcademicTypography.Status);

            var duplicate = Pack(Profiles(Content(), Content()));
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed, duplicate.ContentReview.Status);
        }

        [Fact]
        public void Pack_with_only_the_academic_profile_leaves_content_review_not_configured()
        {
            var pack = Pack(Profiles(Academic()));
            Assert.Equal(AdvisoryProfileStatus.DisabledNotConfigured, pack.ContentReview.Status);
            Assert.Equal(AdvisoryProfileStatus.DisabledByPolicy, pack.AcademicTypography.Status);
        }

        [Fact]
        public void Unknown_content_rule_code_or_out_of_range_threshold_is_malformed()
        {
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed,
                Pack(Profiles(Content(rules: new[] { "CONTENT-NOPE" }))).ContentReview.Status);
            Assert.Equal(AdvisoryProfileStatus.DisabledMalformed,
                Pack(Profiles(Content(weekdayGap: "99"))).ContentReview.Status);
        }

        [Fact]
        public void Disabled_profile_emits_nothing()
        {
            var rules = Pack(Profiles(Content(enabled: false)));
            var findings = Content(Doc(Body("Hạn nộp báo cáo ngày 30/02/2026.")), rules);
            Assert.Empty(findings);
        }

        [Fact]
        public void Content_findings_resolve_to_their_own_source_families()
        {
            Assert.Equal(AnnotationSourceFamily.ContentReview,
                AnnotationSourceFamilyResolver.FromRuleCode(ContentReviewRuleCodes.TableTotal));
            Assert.Equal(AnnotationSourceFamily.Currency2025,
                AnnotationSourceFamilyResolver.FromRuleCode(ContentReviewRuleCodes.DistrictLevel));
        }

        // ------------------------------------------------------------ dates

        [Theory]
        [InlineData("Hạn nộp báo cáo ngày 30/02/2026.", 1)]
        [InlineData("Hội nghị diễn ra ngày 31 tháng 4 năm 2026.", 1)]
        [InlineData("Hạn nộp ngày 29/02/2026.", 1)]
        [InlineData("Hạn nộp ngày 29/02/2028 (năm nhuận).", 0)]
        [InlineData("Thực hiện Nghị định số 30/2020/NĐ-CP về công tác văn thư.", 0)]
        [InlineData("Mã hồ sơ 15/13/2026 không phải ngày.", 0)]
        [InlineData("Đơn giá 1.250.000 đồng.", 0)]
        public void Impossible_day_is_an_error(string text, int expected)
        {
            var findings = Content(Doc(Body(text))).OfCode(ContentReviewRuleCodes.DateInvalid).ToArray();
            Assert.Equal(expected, findings.Length);
            Assert.All(findings, f => Assert.Equal(AnnotationSeverityLevel.Error, f.SeverityLevel));
        }

        [Theory]
        [InlineData("Hội nghị tổ chức vào thứ Hai, ngày 17/3/2026 tại hội trường.", 1)]
        [InlineData("Hội nghị tổ chức vào thứ Ba, ngày 17/3/2026 tại hội trường.", 0)]
        [InlineData("Hội nghị tổ chức vào Thứ Ba (17/3/2026) tại hội trường.", 0)]
        [InlineData("Hội nghị lần thứ năm ngày 17/3/2026 đã thông qua nghị quyết.", 0)]
        [InlineData("Giao ban vào chủ nhật, ngày 15 tháng 3 năm 2026.", 0)]
        [InlineData("Giao ban vào chủ nhật, ngày 16 tháng 3 năm 2026.", 1)]
        public void Weekday_must_match_the_date(string text, int expected)
        {
            Assert.Equal(expected, Content(Doc(Body(text))).Count(f => f.RuleCode == ContentReviewRuleCodes.DateWeekday));
        }

        [Theory]
        [InlineData("Kế hoạch phát triển giai đoạn 2030 - 2026.", 1)]
        [InlineData("Kế hoạch phát triển giai đoạn 2026 - 2030.", 0)]
        [InlineData("Thực hiện từ năm 2030 đến năm 2026.", 1)]
        [InlineData("Văn bản số 2030-2026 của đơn vị.", 0)]
        public void Reversed_year_range_is_reported(string text, int expected)
        {
            Assert.Equal(expected, Content(Doc(Body(text))).Count(f => f.RuleCode == ContentReviewRuleCodes.YearRange));
        }

        // ------------------------------------------------------------ percentages and tables

        [Theory]
        [InlineData("Số hộ đã thoát nghèo đạt 45/50 (95%) kế hoạch.", 1)]
        [InlineData("Số hộ đã thoát nghèo đạt 45/50 (90%) kế hoạch.", 0)]
        [InlineData("Đã giải quyết 2/3, đạt 66,6% số hồ sơ.", 0)]
        [InlineData("Đã giải quyết 2/3, đạt 66,7% số hồ sơ.", 0)]
        [InlineData("Đã giải quyết 2/3, đạt 60% số hồ sơ.", 1)]
        [InlineData("Theo Nghị định 30/2020 (100%) các đơn vị đã áp dụng.", 0)]
        public void Text_percentage_must_match_its_ratio(string text, int expected)
        {
            Assert.Equal(expected, Content(Doc(Body(text))).Count(f => f.RuleCode == ContentReviewRuleCodes.TextPercent));
        }

        [Fact]
        public void Wrong_total_row_is_an_error_on_the_total_cell()
        {
            var findings = Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Số hộ", "Số khẩu" },
                new[] { "1", "Xã A", "10", "40" },
                new[] { "2", "Xã B", "20", "80" },
                new[] { "", "Tổng cộng", "35", "120" }
            })).OfCode(ContentReviewRuleCodes.TableTotal).ToArray();

            var finding = Assert.Single(findings);
            Assert.Equal(AnnotationSeverityLevel.Error, finding.SeverityLevel);
            Assert.Equal("35", finding.Anchor.ExpectedText);
            Assert.Contains("30", finding.Expected);
        }

        [Fact]
        public void Correct_hierarchical_or_ambiguous_tables_are_not_reported()
        {
            Assert.Empty(Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Số hộ" },
                new[] { "1", "Xã A", "1.250" },
                new[] { "2", "Xã B", "750" },
                new[] { "", "Tổng cộng", "2.000" }
            })).OfCode(ContentReviewRuleCodes.TableTotal));

            Assert.Empty(Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Số hộ" },
                new[] { "I", "Khối xã", "30" },
                new[] { "1", "Xã A", "10" },
                new[] { "", "Tổng cộng", "99" }
            })).OfCode(ContentReviewRuleCodes.TableTotal));

            Assert.Empty(Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Số hộ" },
                new[] { "1", "Xã A", "1,250" },
                new[] { "2", "Xã B", "2" },
                new[] { "", "Tổng cộng", "99" }
            })).OfCode(ContentReviewRuleCodes.TableTotal));

            Assert.Empty(Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Năm" },
                new[] { "1", "Xã A", "2025" },
                new[] { "2", "Xã B", "2026" },
                new[] { "", "Tổng cộng", "2026" }
            }, merged: false)).OfCode(ContentReviewRuleCodes.TableTotal));
        }

        [Fact]
        public void Merged_table_is_never_summed()
        {
            Assert.Empty(Content(TableDoc(new[]
            {
                new[] { "STT", "Đơn vị", "Số hộ" },
                new[] { "1", "Xã A", "10" },
                new[] { "2", "Xã B", "20" },
                new[] { "", "Tổng cộng", "99" }
            }, merged: true)));
        }

        [Fact]
        public void Percent_column_row_that_breaks_the_majority_formula_is_reported()
        {
            var findings = Content(TableDoc(new[]
            {
                new[] { "Đơn vị", "Kế hoạch", "Thực hiện", "Tỷ lệ (%)" },
                new[] { "Xã A", "100", "90", "90" },
                new[] { "Xã B", "50", "40", "80" },
                new[] { "Xã C", "200", "150", "75" },
                new[] { "Xã D", "80", "60", "70" },
                new[] { "Xã E", "10", "5", "50" }
            })).OfCode(ContentReviewRuleCodes.TablePercent).ToArray();

            var finding = Assert.Single(findings);
            Assert.Equal("70", finding.Anchor.ExpectedText);
            Assert.Contains("75", finding.CurrentIssue);
        }

        // ------------------------------------------------------------ issued-date rules

        [Fact]
        public void Citation_dated_after_the_issuing_date_is_reported()
        {
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Thực hiện Công văn số 20/UBND-VP ngày 20/9/2026 của Ủy ban nhân dân tỉnh, Sở Nội vụ đề nghị như sau."),
                Body("Thực hiện Công văn số 10/UBND-VP ngày 10/9/2026 của Ủy ban nhân dân tỉnh, Sở Nội vụ đề nghị như sau.")));
            var finding = Assert.Single(findings.OfCode(ContentReviewRuleCodes.ReferenceAfterIssue));
            Assert.Contains("20/09/2026", finding.CurrentIssue);
        }

        [Fact]
        public void Deadline_before_the_issuing_date_is_reported_unless_it_is_narrated()
        {
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Đề nghị các đơn vị gửi báo cáo về Sở Nội vụ trước ngày 10/9/2026 để tổng hợp."),
                Body("Các đơn vị đã hoàn thành nhiệm vụ trước ngày 10/9/2026 theo kế hoạch."),
                Body("Đề nghị các đơn vị gửi báo cáo về Sở Nội vụ trước ngày 25/9/2026 để tổng hợp.")));
            Assert.Single(findings.OfCode(ContentReviewRuleCodes.DeadlinePast));
        }

        [Fact]
        public void Salutation_missing_from_recipient_list_is_reported_unless_nhu_tren_is_listed()
        {
            var missing = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Sở Nội vụ đề nghị các cơ quan, đơn vị triển khai thực hiện nghiêm túc nội dung trên."),
                "Nơi nhận:", "- Lưu: VT, TCCB."));
            Assert.Single(missing.OfCode(ContentReviewRuleCodes.RecipientMismatch));

            var listed = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Sở Nội vụ đề nghị các cơ quan, đơn vị triển khai thực hiện nghiêm túc nội dung trên."),
                "Nơi nhận:", "- Như trên;", "- Lưu: VT, TCCB."));
            Assert.Empty(listed.OfCode(ContentReviewRuleCodes.RecipientMismatch));
        }

        [Fact]
        public void Basis_of_higher_legal_force_after_a_lower_one_is_reported()
        {
            var findings = Content(Decision("Quảng Trị, ngày 15 tháng 9 năm 2026",
                "Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;",
                "Căn cứ Luật Tổ chức chính quyền địa phương ngày 16 tháng 6 năm 2025;"));
            Assert.Single(findings.OfCode(ContentReviewRuleCodes.BasisOrder));

            var ordered = Content(Decision("Quảng Trị, ngày 15 tháng 9 năm 2026",
                "Căn cứ Luật Tổ chức chính quyền địa phương ngày 16 tháng 6 năm 2025;",
                "Căn cứ Nghị định số 30/2020/NĐ-CP ngày 05 tháng 3 năm 2020 của Chính phủ về công tác văn thư;"));
            Assert.Empty(ordered.OfCode(ContentReviewRuleCodes.BasisOrder));
        }

        // ------------------------------------------------------------ 2025 currency

        [Fact]
        public void District_level_mention_after_july_2025_is_reported_unless_marked_as_former()
        {
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Đề nghị Ủy ban nhân dân huyện Gio Linh báo cáo kết quả thực hiện."),
                Body("Địa bàn huyện Gio Linh (cũ) nay thuộc các xã mới của tỉnh Quảng Trị.")));
            var finding = Assert.Single(findings.OfCode(ContentReviewRuleCodes.DistrictLevel));
            Assert.Equal(AnnotationSeverityLevel.Warning, finding.SeverityLevel);
        }

        [Fact]
        public void Currency_rules_stay_silent_for_documents_issued_before_july_2025()
        {
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 3 năm 2025",
                Body("Đề nghị Ủy ban nhân dân huyện Gio Linh báo cáo kết quả thực hiện tại tỉnh Quảng Bình.")));
            Assert.Empty(findings.OfPrefix("CURRENCY-", StringComparison.Ordinal));
        }

        [Fact]
        public void Former_province_name_points_to_its_successor()
        {
            var entry = AdministrativeReferenceData.Bundled.HistoricalProvinces
                .First(p => !AdministrativeReferenceData.Bundled.Provinces.Any(a =>
                    string.Equals(a.ProperName, p.ProperName, StringComparison.OrdinalIgnoreCase)));
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Phối hợp với tỉnh " + entry.ProperName + " trong công tác quản lý biên giới.")));
            var finding = Assert.Single(findings.OfCode(ContentReviewRuleCodes.FormerProvince));
            Assert.Contains(entry.SuccessorName, finding.CurrentIssue);
        }

        [Fact]
        public void Three_level_address_is_one_suggestion_without_a_duplicate_district_finding()
        {
            var findings = Content(Letter("Quảng Trị, ngày 15 tháng 9 năm 2026",
                Body("Trụ sở đặt tại xã Gio Mỹ, huyện Gio Linh, tỉnh Quảng Trị theo quy định.")));
            var finding = Assert.Single(findings.OfCode(ContentReviewRuleCodes.ThreeLevelAddress));
            Assert.Equal(AnnotationSeverityLevel.Suggestion, finding.SeverityLevel);
            Assert.Empty(findings.OfCode(ContentReviewRuleCodes.DistrictLevel));
        }

        // ------------------------------------------------------------ false-positive corpus

        [Fact]
        public void Official_legal_texts_in_the_repository_produce_no_content_errors()
        {
            var root = RepositoryRoot();
            var files = Directory.GetFiles(Path.Combine(root, "shared", "docs", "extracted_text"), "*.txt");
            Assert.NotEmpty(files);
            var errors = new List<string>();
            foreach (var file in files)
            {
                var lines = File.ReadAllLines(file, Encoding.UTF8)
                    .Where(line => !string.IsNullOrWhiteSpace(line)).Take(4000).ToArray();
                var paragraphs = lines.Select((line, i) => Body(line, i + 1)).ToArray();
                var snapshot = new LocalScanSnapshot("corpus:" + Path.GetFileName(file), 1,
                    new[] { ValidSection() }, paragraphs, Array.Empty<AnnotationProtectedSpan>());
                errors.AddRange(Content(snapshot)
                    .Where(f => f.SeverityLevel == AnnotationSeverityLevel.Error)
                    .Select(f => Path.GetFileName(file) + ": " + f.RuleCode + " " + f.CurrentIssue));
            }
            Assert.True(errors.Count == 0, string.Join(Environment.NewLine, errors.Take(20)));
        }

        // ------------------------------------------------------------ helpers

        private static IReadOnlyList<AnnotationFinding> Content(LocalScanSnapshot snapshot, LocalRulePack? rules = null) =>
            new CanonicalRuleScanner().ScanFormatDetailed(snapshot, rules ?? Bundled).ContentReview.Findings;

        private static LocalScanSnapshot Doc(params LocalParagraphSnapshot[] paragraphs) =>
            new LocalScanSnapshot("content-review", 1, new[] { ValidSection() },
                paragraphs.Select((p, i) => Reindex(p, i + 1)).ToArray(), Array.Empty<AnnotationProtectedSpan>());

        private static LocalScanSnapshot Letter(string placeDate, params object[] body)
        {
            var lines = new List<LocalParagraphSnapshot>
            {
                Header("ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ", 1, 1, true),
                Header("SỞ NỘI VỤ", 1, 1, true),
                Header("Số: 12/SNV-VP", 1, 1),
                Header("V/v triển khai nhiệm vụ", 1, 1),
                Header("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 1, 2, true),
                Header("Độc lập - Tự do - Hạnh phúc", 1, 2, true),
                Header(placeDate, 1, 2),
                Body("Kính gửi: Ủy ban nhân dân các xã, phường")
            };
            foreach (var item in body)
                lines.Add(item as LocalParagraphSnapshot ?? Body((string)item));
            return Doc(lines.ToArray(), headerTable: true);
        }

        private static LocalScanSnapshot Decision(string placeDate, params string[] bases)
        {
            var lines = new List<LocalParagraphSnapshot>
            {
                Header("ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ", 1, 1, true),
                Header("Số: 12/QĐ-UBND", 1, 1),
                Header("CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", 1, 2, true),
                Header("Độc lập - Tự do - Hạnh phúc", 1, 2, true),
                Header(placeDate, 1, 2),
                Body("QUYẾT ĐỊNH", bold: true),
                Body("Về việc ban hành quy chế làm việc", bold: true),
                Body("CHỦ TỊCH ỦY BAN NHÂN DÂN TỈNH QUẢNG TRỊ", bold: true)
            };
            lines.AddRange(bases.Select(b => Body(b)));
            lines.Add(Body("QUYẾT ĐỊNH:", bold: true));
            lines.Add(Body("Điều 1. Ban hành kèm theo Quyết định này Quy chế làm việc."));
            return Doc(lines.ToArray(), headerTable: true);
        }

        private static LocalScanSnapshot Doc(IReadOnlyList<LocalParagraphSnapshot> paragraphs, bool headerTable)
        {
            var indexed = paragraphs.Select((p, i) => Reindex(p, i + 1)).ToArray();
            var tables = headerTable
                ? new[] { new LocalTableSnapshot(1, 1, 2, hasVerticalBorders: false) }
                : Array.Empty<LocalTableSnapshot>();
            return new LocalScanSnapshot("content-review", 1, new[] { ValidSection() }, indexed,
                Array.Empty<AnnotationProtectedSpan>(), tables: tables, regimeCode: "ND30");
        }

        private static LocalScanSnapshot TableDoc(string[][] rows, bool merged = false)
        {
            var paragraphs = new List<LocalParagraphSnapshot> { Body("Kết quả thực hiện như sau:") };
            for (var r = 0; r < rows.Length; r++)
                for (var c = 0; c < rows[r].Length; c++)
                    paragraphs.Add(new LocalParagraphSnapshot(0, rows[r][c], "wdMainTextStory", 1, 0, "Times New Roman",
                        tableIndex: 1, rowIndex: r + 1, cellIndex: c + 1, fontSizePoints: 13, isInTable: true,
                        tableNestingDepth: 1));
            var indexed = paragraphs.Select((p, i) => Reindex(p, i + 1)).ToArray();
            var table = new LocalTableSnapshot(1, rows.Length, rows[0].Length, hasMergedCells: merged,
                hasVerticalBorders: true);
            return new LocalScanSnapshot("content-table", 1, new[] { ValidSection() }, indexed,
                Array.Empty<AnnotationProtectedSpan>(), tables: new[] { table });
        }

        private static LocalParagraphSnapshot Header(string text, int row, int cell, bool bold = false) =>
            new LocalParagraphSnapshot(0, text, "wdMainTextStory", 1, 0, "Times New Roman",
                tableIndex: 1, rowIndex: row, cellIndex: cell, fontSizePoints: 13, bold: bold, alignment: 1,
                isInTable: true, tableNestingDepth: 1);

        private static LocalParagraphSnapshot Body(string text, int index = 0, bool bold = false) =>
            new LocalParagraphSnapshot(index, text, "wdMainTextStory", 1, index * 100, "Times New Roman",
                fontSizePoints: 14, bold: bold, alignment: 3);

        private static LocalParagraphSnapshot Reindex(LocalParagraphSnapshot p, int index) =>
            new LocalParagraphSnapshot(index, p.Text, p.StoryType, p.SectionIndex, index * 100, p.FontName,
                p.TableIndex, p.RowIndex, p.CellIndex, p.FontSizePoints, p.Bold, p.Italic, p.Alignment,
                isInTable: p.IsInTable, tableNestingDepth: p.TableNestingDepth);

        private static LocalSectionSnapshot ValidSection()
        {
            const double pt = 72d / 25.4d;
            return new LocalSectionSnapshot(1, 210 * pt, 297 * pt, 20 * pt, 20 * pt, 30 * pt, 15 * pt, false);
        }

        private static string RepositoryRoot()
        {
            var directory = new DirectoryInfo(AppContext.BaseDirectory);
            while (directory != null && !File.Exists(Path.Combine(directory.FullName, "ChuanHoa.slnx")))
                directory = directory.Parent;
            return directory?.FullName ?? throw new InvalidOperationException("Repository root not found.");
        }

        private static XElement Academic() => new XElement("profile",
            new XAttribute("code", AcademicTypographyAdvisoryProfile.ProfileCode),
            new XAttribute("enabled", "false"), new XAttribute("detectorPolicyVersion", "1"),
            new XElement("enabledRules"), new XElement("autoFixRules"),
            new XElement("thresholds", new XAttribute("headingConfidenceMinimum", ".90"),
                new XAttribute("bodyConfidenceMinimum", ".95"), new XAttribute("captionMaxBlankParagraphs", "1"),
                new XAttribute("mathMinimumSignalCount", "1")));

        private static XElement Content(bool enabled = true, string[]? rules = null, string[]? autoFix = null,
            string weekdayGap = "16") => new XElement("profile",
            new XAttribute("code", ContentReviewAdvisoryProfile.ProfileCode),
            new XAttribute("enabled", enabled.ToString().ToLowerInvariant()),
            new XAttribute("detectorPolicyVersion", "1"),
            new XElement("enabledRules", (rules ?? ContentReviewRuleCodes.All.ToArray())
                .Select(code => new XElement("rule", new XAttribute("code", code)))),
            new XElement("autoFixRules", (autoFix ?? Array.Empty<string>())
                .Select(code => new XElement("rule", new XAttribute("code", code)))),
            new XElement("thresholds", new XAttribute("weekdayMaxGapCharacters", weekdayGap),
                new XAttribute("tableMinimumDataRows", "2"), new XAttribute("percentMinimumMatchedRows", "3"),
                new XAttribute("percentMajorityMinimum", ".8")));

        private static XElement Profiles(params XElement[] profiles) => new XElement("advisoryProfiles", profiles);

        private static LocalRulePack Pack(XElement advisory)
        {
            var root = new XElement("rulePack", new XAttribute("schema", LocalRulePackParser.Schema),
                new XAttribute("packId", "TEST"), new XAttribute("version", "1.0.0"),
                new XAttribute("notBeforeUtc", Now.AddDays(-1).ToString("O")),
                new XAttribute("expiresAtUtc", Now.AddDays(30).ToString("O")),
                new XAttribute("minimumClientReleaseId", "1.0.0.0"),
                new XElement("format", new XAttribute("a4WidthMm", "210"), new XAttribute("a4HeightMm", "297"),
                    new XAttribute("topMinMm", "20"), new XAttribute("topMaxMm", "25"),
                    new XAttribute("bottomMinMm", "20"), new XAttribute("bottomMaxMm", "25"),
                    new XAttribute("leftMinMm", "30"), new XAttribute("leftMaxMm", "35"),
                    new XAttribute("rightMinMm", "15"), new XAttribute("rightMaxMm", "20"),
                    new XAttribute("bodyFontName", "Times New Roman")),
                new XElement("corrections"), new XElement("lexicon"), new XElement("telex"),
                new XElement("hiddenCharacters"), new XElement("capitalizations"),
                new XElement("documentTypeAbbreviations"), advisory);
            return LocalRulePackParser.Parse(Encoding.UTF8.GetBytes(root.ToString(SaveOptions.DisableFormatting)),
                Now, "1.0.0.0");
        }
    }

    internal static class ContentFindingFilters
    {
        public static AnnotationFinding[] OfCode(this IEnumerable<AnnotationFinding> findings, string code) =>
            findings.Where(f => f.RuleCode == code).ToArray();

        public static AnnotationFinding[] OfPrefix(this IEnumerable<AnnotationFinding> findings, string prefix,
            StringComparison comparison) =>
            findings.Where(f => f.RuleCode.StartsWith(prefix, comparison)).ToArray();
    }
}