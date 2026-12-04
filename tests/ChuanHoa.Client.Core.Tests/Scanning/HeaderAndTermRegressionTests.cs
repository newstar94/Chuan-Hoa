using System;
using System.Linq;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Rules;
using ChuanHoa.Client.Core.Scanning;
using Xunit;

/// <summary>Regressions from a real công văn (Tân Châu): 1-Click must not damage the text.</summary>
public sealed class HeaderAndTermRegressionTests
{
    [Fact]
    public void Hyphenated_term_is_never_auto_corrected_by_edit_distance()
    {
        const double pt = 72d / 25.4d;
        var section = new LocalSectionSnapshot(1, 210 * pt, 297 * pt, 20 * pt, 20 * pt, 30 * pt, 15 * pt, false, true);
        var text = "Mua sắm đối với 15 mặt hàng phim x-quang kỹ thuật số, hoá chất xét nghiệm.";
        var p = new LocalParagraphSnapshot(1, text, "wdMainTextStory", 1, 0, "Times New Roman", fontSizePoints: 14);
        var snapshot = new LocalScanSnapshot("sha256:xquang", 1, new[] { section }, new[] { p },
            Array.Empty<AnnotationProtectedSpan>());

        var findings = new LocalDocumentScanner().ScanSpelling(snapshot, BundledRulePack.Load("1.0.0.204")).Findings;

        Assert.DoesNotContain(findings, finding => finding.Expected.Contains("“quang”", StringComparison.Ordinal));
        Assert.Null(new VietnameseLexiconSpellChecker(BundledRulePack.Load("1.0.0.204").Lexicon)
            .FindDeterministicCorrection("x-quang"));
    }

    [Theory]
    [InlineData("Số: 91.3/CV-LR/HCP", "Số: 91.3/CV-LR-HCP")]
    [InlineData("Số: 91/CV-HCP", "Số: 91/CV-HCP")]
    [InlineData("Số 5/QĐ-UBND", "Số: 05/QĐ-UBND")]
    public void Dotted_sub_number_stays_part_of_the_number(string input, string expected)
    {
        Assert.Equal(expected, LocalAdministrativeTextNormalizer.NormalizeCodeNumber(input, false, string.Empty));
    }
}
