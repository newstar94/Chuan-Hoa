using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Text;

namespace ChuanHoa.Client.Core.Academic
{
    /// <summary>
    /// Formatting parameters for long technical/academic documents (thuyết minh,
    /// đồ án, luận văn, báo cáo). Unlike the signed NĐ30/HD05 rule packs this is a
    /// user-editable local profile: it never changes administrative-document rules
    /// and is only used by the "Thuyết minh / Đồ án" commands. Ideas ported from
    /// iuh-word-formatter (MIT) and adapted to Word COM, Vietnamese thesis practice
    /// and the existing Chuẩn Hóa heading hierarchy.
    /// </summary>
    [DataContract(Name = "academicFormattingProfile", Namespace = "")]
    public sealed class AcademicFormattingProfile
    {
        public const int CurrentSchemaVersion = 1;

        [DataMember(Name = "schemaVersion", Order = 0)] public int SchemaVersion { get; set; } = CurrentSchemaVersion;
        [DataMember(Name = "id", Order = 1)] public string Id { get; set; } = "custom";
        [DataMember(Name = "name", Order = 2)] public string Name { get; set; } = "Tùy chỉnh";
        [DataMember(Name = "description", Order = 3)] public string Description { get; set; } = string.Empty;
        [DataMember(Name = "source", Order = 4)] public string Source { get; set; } = string.Empty;
        [DataMember(Name = "builtIn", Order = 5)] public bool BuiltIn { get; set; }

        // Page (cm)
        [DataMember(Name = "pageWidthCm", Order = 10)] public double PageWidthCm { get; set; } = 21.0;
        [DataMember(Name = "pageHeightCm", Order = 11)] public double PageHeightCm { get; set; } = 29.7;
        [DataMember(Name = "marginTopCm", Order = 12)] public double MarginTopCm { get; set; } = 3.5;
        [DataMember(Name = "marginBottomCm", Order = 13)] public double MarginBottomCm { get; set; } = 3.0;
        [DataMember(Name = "marginLeftCm", Order = 14)] public double MarginLeftCm { get; set; } = 3.5;
        [DataMember(Name = "marginRightCm", Order = 15)] public double MarginRightCm { get; set; } = 2.0;
        [DataMember(Name = "headerDistanceCm", Order = 16)] public double HeaderDistanceCm { get; set; } = 1.25;
        [DataMember(Name = "footerDistanceCm", Order = 17)] public double FooterDistanceCm { get; set; } = 1.25;

        // Body text
        [DataMember(Name = "fontName", Order = 20)] public string FontName { get; set; } = "Times New Roman";
        [DataMember(Name = "bodySizePt", Order = 21)] public double BodySizePt { get; set; } = 13.0;
        /// <summary>Multiple of single spacing (1.5 = "1.5 lines").</summary>
        [DataMember(Name = "bodyLineSpacing", Order = 22)] public double BodyLineSpacing { get; set; } = 1.5;
        [DataMember(Name = "bodyFirstLineIndentCm", Order = 23)] public double BodyFirstLineIndentCm { get; set; } = 1.0;
        [DataMember(Name = "bodySpaceBeforePt", Order = 24)] public double BodySpaceBeforePt { get; set; } = 0.0;
        [DataMember(Name = "bodySpaceAfterPt", Order = 25)] public double BodySpaceAfterPt { get; set; } = 6.0;
        [DataMember(Name = "bodyJustify", Order = 26)] public bool BodyJustify { get; set; } = true;

        // Headings: level 1 = PHẦN/CHƯƠNG/front and back matter titles.
        [DataMember(Name = "h1", Order = 30)] public AcademicHeadingStyle Heading1 { get; set; } = new AcademicHeadingStyle(14, true, false, true, "center", 0, 12, true);
        [DataMember(Name = "h2", Order = 31)] public AcademicHeadingStyle Heading2 { get; set; } = new AcademicHeadingStyle(13, true, false, false, "left", 6, 6, false);
        [DataMember(Name = "h3", Order = 32)] public AcademicHeadingStyle Heading3 { get; set; } = new AcademicHeadingStyle(13, true, true, false, "left", 6, 6, false);
        [DataMember(Name = "h4", Order = 33)] public AcademicHeadingStyle Heading4 { get; set; } = new AcademicHeadingStyle(13, false, true, false, "left", 6, 6, false);

        // Captions
        [DataMember(Name = "captionSizePt", Order = 40)] public double CaptionSizePt { get; set; } = 12.0;
        [DataMember(Name = "captionBold", Order = 41)] public bool CaptionBold { get; set; } = true;
        [DataMember(Name = "captionItalic", Order = 42)] public bool CaptionItalic { get; set; }
        [DataMember(Name = "figureCaptionAlign", Order = 43)] public string FigureCaptionAlign { get; set; } = "center";
        [DataMember(Name = "tableCaptionAlign", Order = 44)] public string TableCaptionAlign { get; set; } = "center";

        // Tables and images
        [DataMember(Name = "tableFontSizePt", Order = 50)] public double TableFontSizePt { get; set; } = 12.0;
        [DataMember(Name = "denseTableColumns", Order = 51)] public int DenseTableColumns { get; set; } = 6;
        [DataMember(Name = "denseTableFontSizePt", Order = 52)] public double DenseTableFontSizePt { get; set; } = 11.0;
        [DataMember(Name = "tableRepeatHeader", Order = 53)] public bool TableRepeatHeader { get; set; } = true;
        /// <summary>
        /// Forbid every row to break across pages. Off by default: long rows (quality
        /// tables in thuyết minh) then leave large blank areas; the header row is
        /// always kept together.
        /// </summary>
        [DataMember(Name = "tablePreventRowSplit", Order = 54)] public bool TablePreventRowSplit { get; set; }
        [DataMember(Name = "tableRepeatHeaderMinRows", Order = 55)] public int TableRepeatHeaderMinRows { get; set; } = 5;
        [DataMember(Name = "scaleOversizedImages", Order = 56)] public bool ScaleOversizedImages { get; set; } = true;

        // References
        [DataMember(Name = "referenceHangingIndentCm", Order = 60)] public double ReferenceHangingIndentCm { get; set; } = 1.0;

        // Sections and page numbers
        /// <summary>"lowerRoman", "upperRoman" or "arabic"; used for the front matter section.</summary>
        [DataMember(Name = "frontPageNumberFormat", Order = 70)] public string FrontPageNumberFormat { get; set; } = "lowerRoman";
        [DataMember(Name = "mainPageNumberFormat", Order = 71)] public string MainPageNumberFormat { get; set; } = "arabic";
        /// <summary>"footer" or "header".</summary>
        [DataMember(Name = "pageNumberPosition", Order = 72)] public string PageNumberPosition { get; set; } = "footer";
        [DataMember(Name = "pageNumberAlign", Order = 73)] public string PageNumberAlign { get; set; } = "center";
        [DataMember(Name = "pageNumberSizePt", Order = 74)] public double PageNumberSizePt { get; set; } = 13.0;
        [DataMember(Name = "splitSections", Order = 75)] public bool SplitSections { get; set; } = true;

        // Clean-up
        [DataMember(Name = "removeEmptyParagraphs", Order = 80)] public bool RemoveEmptyParagraphs { get; set; } = true;
        [DataMember(Name = "updateTableOfContents", Order = 81)] public bool UpdateTableOfContents { get; set; } = true;
        /// <summary>
        /// Join "CHƯƠNG 1" and its title line with a manual line break so the table
        /// of contents shows one entry "CHƯƠNG 1 TỔNG QUAN" instead of two.
        /// </summary>
        [DataMember(Name = "mergeChapterLabelAndTitle", Order = 82)] public bool MergeChapterLabelAndTitle { get; set; } = true;
        /// <summary>Insert an automatic table of contents under a "MỤC LỤC" title that has none.</summary>
        [DataMember(Name = "insertTableOfContents", Order = 83)] public bool InsertTableOfContents { get; set; } = true;
        [DataMember(Name = "tableOfContentsLevels", Order = 84)] public int TableOfContentsLevels { get; set; } = 3;

        /// <summary>
        /// DataContract deserialization does not run constructors or property
        /// initializers: start from the defaults so a file written by an older
        /// version (missing newer members) still yields sensible values.
        /// </summary>
        [OnDeserializing]
        private void OnDeserializing(StreamingContext context)
        {
            CopyDefaults(this, new AcademicFormattingProfile());
        }

        internal static void CopyDefaults<T>(T target, T defaults)
        {
            foreach (var property in typeof(T).GetProperties())
                if (property.CanRead && property.CanWrite && property.GetIndexParameters().Length == 0)
                    property.SetValue(target, property.GetValue(defaults, null), null);
        }

        public AcademicHeadingStyle HeadingForLevel(int level)
        {
            if (level <= 1) return Heading1;
            if (level == 2) return Heading2;
            if (level == 3) return Heading3;
            return Heading4;
        }

        public double PrintableWidthCm => PageWidthCm - MarginLeftCm - MarginRightCm;

        public AcademicFormattingProfile Clone()
        {
            return Deserialize(Serialize(this));
        }

        /// <summary>
        /// Profiles are files a user may share or edit by hand, so every value is
        /// treated as untrusted and checked against a sane physical range.
        /// </summary>
        public IReadOnlyList<string> Validate()
        {
            var errors = new List<string>();
            void Range(string name, double value, double min, double max)
            {
                if (double.IsNaN(value) || value < min || value > max)
                    errors.Add(string.Format(CultureInfo.InvariantCulture, "{0} = {1} nằm ngoài khoảng {2}–{3}.", name, value, min, max));
            }

            if (SchemaVersion < 1 || SchemaVersion > CurrentSchemaVersion)
                errors.Add("Phiên bản bộ thông số không được hỗ trợ.");
            if (string.IsNullOrWhiteSpace(Id) || Id.Length > 80) errors.Add("Mã bộ thông số không hợp lệ.");
            if (string.IsNullOrWhiteSpace(Name) || Name.Length > 120) errors.Add("Tên bộ thông số không hợp lệ.");
            Range("Khổ rộng (cm)", PageWidthCm, 10, 60);
            Range("Khổ cao (cm)", PageHeightCm, 10, 60);
            Range("Lề trên (cm)", MarginTopCm, 0, 8);
            Range("Lề dưới (cm)", MarginBottomCm, 0, 8);
            Range("Lề trái (cm)", MarginLeftCm, 0, 8);
            Range("Lề phải (cm)", MarginRightCm, 0, 8);
            Range("Khoảng cách header (cm)", HeaderDistanceCm, 0, 5);
            Range("Khoảng cách footer (cm)", FooterDistanceCm, 0, 5);
            if (PrintableWidthCm < 5) errors.Add("Vùng in quá hẹp so với khổ giấy và lề.");
            if (string.IsNullOrWhiteSpace(FontName) || FontName.Length > 64) errors.Add("Tên font không hợp lệ.");
            Range("Cỡ chữ nội dung (pt)", BodySizePt, 6, 30);
            Range("Giãn dòng", BodyLineSpacing, 0.8, 3);
            Range("Thụt đầu dòng (cm)", BodyFirstLineIndentCm, 0, 5);
            Range("Cách trước đoạn (pt)", BodySpaceBeforePt, 0, 72);
            Range("Cách sau đoạn (pt)", BodySpaceAfterPt, 0, 72);
            foreach (var item in new[] { Heading1, Heading2, Heading3, Heading4 })
            {
                if (item == null) { errors.Add("Thiếu cấu hình tiêu đề."); continue; }
                Range("Cỡ chữ tiêu đề (pt)", item.SizePt, 6, 36);
                Range("Cách trước tiêu đề (pt)", item.SpaceBeforePt, 0, 96);
                Range("Cách sau tiêu đề (pt)", item.SpaceAfterPt, 0, 96);
                if (!IsAlign(item.Align)) errors.Add("Căn lề tiêu đề phải là left/center.");
            }
            Range("Cỡ chữ chú thích (pt)", CaptionSizePt, 6, 30);
            if (!IsAlign(FigureCaptionAlign) || !IsAlign(TableCaptionAlign)) errors.Add("Căn lề chú thích phải là left/center.");
            Range("Cỡ chữ trong bảng (pt)", TableFontSizePt, 6, 30);
            Range("Cỡ chữ bảng nhiều cột (pt)", DenseTableFontSizePt, 6, 30);
            if (DenseTableColumns < 2 || DenseTableColumns > 63) errors.Add("Ngưỡng bảng nhiều cột không hợp lệ.");
            if (TableRepeatHeaderMinRows < 2 || TableRepeatHeaderMinRows > 1000) errors.Add("Ngưỡng số dòng lặp tiêu đề không hợp lệ.");
            Range("Lề treo tài liệu tham khảo (cm)", ReferenceHangingIndentCm, 0, 5);
            if (!IsNumberFormat(FrontPageNumberFormat) || !IsNumberFormat(MainPageNumberFormat))
                errors.Add("Kiểu số trang phải là lowerRoman, upperRoman hoặc arabic.");
            if (PageNumberPosition != "footer" && PageNumberPosition != "header")
                errors.Add("Vị trí số trang phải là footer hoặc header.");
            if (PageNumberAlign != "center" && PageNumberAlign != "right" && PageNumberAlign != "left")
                errors.Add("Căn số trang phải là left/center/right.");
            Range("Cỡ chữ số trang (pt)", PageNumberSizePt, 6, 30);
            if (TableOfContentsLevels < 1 || TableOfContentsLevels > 9) errors.Add("Số cấp Mục lục phải từ 1 đến 9.");
            return errors;
        }

        private static bool IsAlign(string? value) => value == "left" || value == "center";

        private static bool IsNumberFormat(string? value) =>
            value == "lowerRoman" || value == "upperRoman" || value == "arabic";

        public static string Serialize(AcademicFormattingProfile profile)
        {
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            var serializer = new DataContractJsonSerializer(typeof(AcademicFormattingProfile));
            using (var stream = new MemoryStream())
            {
                // Indented so the file stays readable and editable by hand.
                using (var writer = JsonReaderWriterFactory.CreateJsonWriter(stream, new UTF8Encoding(false), false, true, "  "))
                {
                    serializer.WriteObject(writer, profile);
                    writer.Flush();
                }
                return Encoding.UTF8.GetString(stream.ToArray());
            }
        }

        /// <summary>Parses and validates a profile; throws <see cref="InvalidDataException"/> when it is unusable.</summary>
        public static AcademicFormattingProfile Deserialize(string json)
        {
            if (string.IsNullOrWhiteSpace(json)) throw new InvalidDataException("Tệp bộ thông số trống.");
            if (json.Length > 256 * 1024) throw new InvalidDataException("Tệp bộ thông số quá lớn.");
            AcademicFormattingProfile? profile;
            try
            {
                var serializer = new DataContractJsonSerializer(typeof(AcademicFormattingProfile));
                using (var stream = new MemoryStream(Encoding.UTF8.GetBytes(json.Trim().TrimStart('﻿'))))
                    profile = serializer.ReadObject(stream) as AcademicFormattingProfile;
            }
            catch (SerializationException exception)
            {
                throw new InvalidDataException("Tệp bộ thông số không đúng định dạng JSON.", exception);
            }
            if (profile == null) throw new InvalidDataException("Tệp bộ thông số không đúng định dạng.");
            profile.Heading1 = profile.Heading1 ?? new AcademicHeadingStyle(14, true, false, true, "center", 0, 12, true);
            profile.Heading2 = profile.Heading2 ?? new AcademicHeadingStyle(13, true, false, false, "left", 6, 6, false);
            profile.Heading3 = profile.Heading3 ?? new AcademicHeadingStyle(13, true, true, false, "left", 6, 6, false);
            profile.Heading4 = profile.Heading4 ?? new AcademicHeadingStyle(13, false, true, false, "left", 6, 6, false);
            profile.Id = profile.Id ?? string.Empty;
            profile.Name = profile.Name ?? string.Empty;
            profile.Description = profile.Description ?? string.Empty;
            profile.Source = profile.Source ?? string.Empty;
            profile.FontName = profile.FontName ?? string.Empty;
            profile.FigureCaptionAlign = profile.FigureCaptionAlign ?? "center";
            profile.TableCaptionAlign = profile.TableCaptionAlign ?? "center";
            profile.FrontPageNumberFormat = profile.FrontPageNumberFormat ?? "lowerRoman";
            profile.MainPageNumberFormat = profile.MainPageNumberFormat ?? "arabic";
            profile.PageNumberPosition = profile.PageNumberPosition ?? "footer";
            profile.PageNumberAlign = profile.PageNumberAlign ?? "center";
            var errors = profile.Validate();
            if (errors.Count > 0) throw new InvalidDataException("Bộ thông số không hợp lệ: " + string.Join(" ", errors));
            return profile;
        }

        /// <summary>
        /// Built-in starting points. They are deliberately described as common
        /// practice: every school or bid package may differ, so "Học từ file mẫu"
        /// is the intended way to match an exact requirement.
        /// </summary>
        public static IReadOnlyList<AcademicFormattingProfile> BuiltIns()
        {
            var thesis = new AcademicFormattingProfile
            {
                Id = "luan_van_pho_bien",
                Name = "Luận văn / Đồ án (mẫu phổ biến)",
                Description = "A4; lề trên 3,5 – dưới 3 – trái 3,5 – phải 2 cm; Times New Roman 13; giãn dòng 1,5; " +
                    "phần đầu số La Mã, từ Mở đầu/Chương 1 số Ả Rập giữa chân trang. Hãy đối chiếu quy định của trường.",
                Source = "Quy định trình bày luận văn thạc sĩ phổ biến tại nhiều cơ sở đào tạo",
                BuiltIn = true
            };

            var technical = new AcademicFormattingProfile
            {
                Id = "thuyet_minh_ky_thuat",
                Name = "Thuyết minh kỹ thuật / BPTC",
                Description = "A4; lề trên 2 – dưới 2 – trái 3 – phải 2 cm; Times New Roman 13; giãn dòng 1,15; " +
                    "PHẦN là tiêu đề cấp 1 sang trang mới; số trang Ả Rập liên tục. Gợi ý mặc định — nên học từ file mẫu.",
                Source = "Mặc định gợi ý của Chuẩn hóa",
                BuiltIn = true,
                MarginTopCm = 2.0,
                MarginBottomCm = 2.0,
                MarginLeftCm = 3.0,
                MarginRightCm = 2.0,
                BodyLineSpacing = 1.15,
                BodyFirstLineIndentCm = 1.0,
                BodySpaceAfterPt = 6.0,
                Heading1 = new AcademicHeadingStyle(14, true, false, true, "center", 0, 12, true),
                Heading2 = new AcademicHeadingStyle(13, true, false, true, "left", 12, 6, false),
                Heading3 = new AcademicHeadingStyle(13, true, false, false, "left", 6, 3, false),
                Heading4 = new AcademicHeadingStyle(13, true, true, false, "left", 6, 3, false),
                FrontPageNumberFormat = "arabic",
                MainPageNumberFormat = "arabic",
                SplitSections = false
            };
            return new[] { thesis, technical };
        }
    }

    [DataContract(Name = "academicHeadingStyle", Namespace = "")]
    public sealed class AcademicHeadingStyle
    {
        public AcademicHeadingStyle()
        {
        }

        public AcademicHeadingStyle(double sizePt, bool bold, bool italic, bool allCaps, string align,
            double spaceBeforePt, double spaceAfterPt, bool pageBreakBefore)
        {
            SizePt = sizePt;
            Bold = bold;
            Italic = italic;
            AllCaps = allCaps;
            Align = align;
            SpaceBeforePt = spaceBeforePt;
            SpaceAfterPt = spaceAfterPt;
            PageBreakBefore = pageBreakBefore;
        }

        [OnDeserializing]
        private void OnDeserializing(StreamingContext context)
        {
            AcademicFormattingProfile.CopyDefaults(this, new AcademicHeadingStyle());
        }

        [DataMember(Name = "sizePt", Order = 1)] public double SizePt { get; set; } = 13;
        [DataMember(Name = "bold", Order = 2)] public bool Bold { get; set; } = true;
        [DataMember(Name = "italic", Order = 3)] public bool Italic { get; set; }
        /// <summary>Applied as the Word "All caps" font effect, never by rewriting the text.</summary>
        [DataMember(Name = "allCaps", Order = 4)] public bool AllCaps { get; set; }
        [DataMember(Name = "align", Order = 5)] public string Align { get; set; } = "left";
        [DataMember(Name = "spaceBeforePt", Order = 6)] public double SpaceBeforePt { get; set; }
        [DataMember(Name = "spaceAfterPt", Order = 7)] public double SpaceAfterPt { get; set; }
        [DataMember(Name = "pageBreakBefore", Order = 8)] public bool PageBreakBefore { get; set; }
    }
}
