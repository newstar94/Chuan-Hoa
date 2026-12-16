using ChuanHoa.Client.Core.Text;

namespace ChuanHoa.Client.Core.Tests;

public sealed class VietnameseTextConversionTests
{
    [Fact]
    public void Tcvn3LowerConvertsToUnicode()
    {
        var source = "V" + (char)0xB8 + "n b" + (char)0xB6 + "n";

        var result = VietnameseLegacyEncodingConverter.Convert(".VnTime", source);

        Assert.True(result.Converted);
        Assert.Equal("Ván bản", result.Text);
        Assert.Equal(0, result.UnmappedCharacters);
    }

    [Fact]
    public void Tcvn3UpperUsesUppercaseMapping()
    {
        var source = "VI" + (char)0xD6 + "T NAM";

        var result = VietnameseLegacyEncodingConverter.Convert(".VnTimeH", source);

        Assert.Equal("VIỆT NAM", result.Text);
    }

    [Fact]
    public void VniCombiningBytesComposeToNfc()
    {
        var source = "Ho" + (char)0xF8;

        var result = VietnameseLegacyEncodingConverter.Convert("VNI-Times", source);

        Assert.Equal("Hò".Normalize(System.Text.NormalizationForm.FormC), result.Text);
        Assert.Equal("Hò", result.Text);
    }

    [Fact]
    public void UnicodeFontAndTextRemainUnchanged()
    {
        const string source = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";

        var result = VietnameseLegacyEncodingConverter.Convert("Times New Roman", source);

        Assert.False(result.Converted);
        Assert.Equal(source, result.Text);
    }

    [Theory]
    [InlineData("hòa thủy khóa", "hoà thuỷ khoá")]
    [InlineData("HÒA THỦY KHÓA", "HOÀ THUỶ KHOÁ")]
    [InlineData("ngoài ra, quyết định chuyển giao", "ngoài ra, quyết định chuyển giao")]
    public void MainVowelStyleUsesOaUyPlacement(string source, string expected)
    {
        Assert.Equal(expected,
            VietnameseTonePlacementNormalizer.Normalize(source, VietnameseTonePlacementStyle.MainVowel));
    }

    [Theory]
    [InlineData("hoà thuỷ khoá", "hòa thủy khóa")]
    [InlineData("HOÀ THUỶ KHOÁ", "HÒA THỦY KHÓA")]
    public void FirstVowelStyleUsesOaUyPlacement(string source, string expected)
    {
        Assert.Equal(expected,
            VietnameseTonePlacementNormalizer.Normalize(source, VietnameseTonePlacementStyle.FirstVowel));
    }

    [Fact]
    public void TonePlacementDoesNotNormalizeIY()
    {
        const string source = "hy vọng, kỷ niệm, lý luận, mỹ thuật, tỷ lệ";

        Assert.Equal(source,
            VietnameseTonePlacementNormalizer.Normalize(source, VietnameseTonePlacementStyle.MainVowel));
        Assert.Equal(source,
            VietnameseTonePlacementNormalizer.Normalize(source, VietnameseTonePlacementStyle.FirstVowel));
    }

    [Theory]
    [InlineData("Đây  là   văn   bản.", "Đây là văn bản.")]
    [InlineData("Hà Nội , ngày 15 tháng 8 .", "Hà Nội, ngày 15 tháng 8.")]
    [InlineData("Công tác:chỉ đạo;điều hành", "Công tác: chỉ đạo; điều hành")]
    [InlineData("Số: 123/QĐ-UBND", "Số: 123/QĐ-UBND")]
    [InlineData("Tỷ lệ 1,5% hoặc 10.000 đồng", "Tỷ lệ 1,5% hoặc 10.000 đồng")]
    [InlineData("Nội dung ( trong ngoặc ) và [ ghi chú ]", "Nội dung (trong ngoặc) và [ghi chú]")]
    [InlineData("Liên hệ:info@chuanhoa.gov.vn hoặc truy cập https://chuanhoa.gov.vn/huong-dan?v=1,2.", "Liên hệ: info@chuanhoa.gov.vn hoặc truy cập https://chuanhoa.gov.vn/huong-dan?v=1,2.")]
    [InlineData("Xem www.example.com/a?x=1 và example.com/tai-lieu.", "Xem www.example.com/a?x=1 và example.com/tai-lieu.")]
    [InlineData("Kính gửi PGS.TS.Nguyễn Văn A và ThS.Trần Thị B.", "Kính gửi PGS.TS. Nguyễn Văn A và ThS. Trần Thị B.")]
    public void CleanWhitespaceAndPunctuationNormalizesProperly(string source, string expected)
    {
        Assert.Equal(expected, VietnameseTypographyCleaner.CleanWhitespaceAndPunctuation(source));
    }

    [Theory]
    [InlineData("Đính kèm DuToan.xlsx và BienBan.docx.", "Đính kèm DuToan.xlsx và BienBan.docx.")]
    [InlineData("Gửi Bản_vẽ.DOCX, rồi xem example.ai hoặc example.io.",
        "Gửi Bản_vẽ.DOCX, rồi xem example.ai hoặc example.io.")]
    [InlineData("Họp xong.Tiếp tục tại example.tech.", "Họp xong. Tiếp tục tại example.tech.")]
    public void CleanWhitespaceAndPunctuationPreservesFileNamesAndDomains(string source, string expected)
    {
        Assert.Equal(expected, VietnameseTypographyCleaner.CleanWhitespaceAndPunctuation(source));
    }

    [Theory]
    [InlineData("Kết thúc trang.\f", "Kết thúc trang.\f")]
    [InlineData("\fĐầu trang mới", "\fĐầu trang mới")]
    [InlineData("Dòng một\vDòng  hai\v", "Dòng một\vDòng hai\v")]
    [InlineData("\tĐoạn thụt  đầu dòng bằng tab", "\tĐoạn thụt đầu dòng bằng tab")]
    [InlineData("(\vxuống dòng\v)", "(\vxuống dòng\v)")]
    [InlineData("  Cắt dấu cách hai đầu  ", "Cắt dấu cách hai đầu")]
    public void CleanWhitespaceAndPunctuationKeepsBreaksAndTabs(string source, string expected)
    {
        Assert.Equal(expected, VietnameseTypographyCleaner.CleanWhitespaceAndPunctuation(source));
    }

    [Fact]
    public void NormalizeQuotationMarksKeepsLineBreaksInsideQuotes()
    {
        Assert.Equal("“\vTrích dẫn\v”", VietnameseTypographyCleaner.NormalizeQuotationMarks("\"\vTrích dẫn\v\""));
    }

    [Theory]
    [InlineData("\"Nội dung văn bản\"", "“Nội dung văn bản”")]
    [InlineData("Báo cáo \" kết quả thực hiện \" năm 2026", "Báo cáo “kết quả thực hiện” năm 2026")]
    [InlineData("\"Cụm từ có quote thiếu", "\"Cụm từ có quote thiếu")]
    public void NormalizeQuotationMarksConvertsToVietnameseCurlyQuotes(string source, string expected)
    {
        Assert.Equal(expected, VietnameseTypographyCleaner.NormalizeQuotationMarks(source));
    }
}
