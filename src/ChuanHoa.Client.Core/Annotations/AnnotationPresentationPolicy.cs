namespace ChuanHoa.Client.Core.Annotations
{
    internal static class AnnotationPresentationPolicy
    {
        internal const string LatexRecommendationLabel = "[Khuyến nghị LaTeX/Typst]";
        internal const string ContentReviewLabel = "[Rà soát nội dung]";
        internal const string Currency2025Label = "[Thời sự 2025]";

        internal static bool ShouldAnnotate(AnnotationFinding finding)
        {
            return finding.SourceFamily != AnnotationSourceFamily.NotEvaluated &&
                finding.SourceFamily != AnnotationSourceFamily.Unknown &&
                finding.SeverityLevel != AnnotationSeverityLevel.NotEvaluated &&
                finding.SeverityLevel != AnnotationSeverityLevel.Unknown;
        }

        internal static bool ShouldMarkRed(AnnotationFinding finding)
        {
            if (!ShouldAnnotate(finding)) return false;

            // LaTeX/Typst findings are optional publishing recommendations. Red is
            // reserved for mandatory ND30/HD05 findings and local language defects.
            if (finding.SourceFamily == AnnotationSourceFamily.LatexTypst) return false;

            // Content review and 2025 currency findings are report-only. Only a defect
            // proven by calculation (an impossible date, a wrong weekday, a wrong sum or
            // percentage) is an Error and earns the red marker; the rest stay comments.
            if (finding.SourceFamily == AnnotationSourceFamily.ContentReview ||
                finding.SourceFamily == AnnotationSourceFamily.Currency2025)
                return finding.SeverityLevel == AnnotationSeverityLevel.Error;

            return true;
        }

        internal static string CurrentIssue(AnnotationFinding finding)
        {
            switch (finding.SourceFamily)
            {
                case AnnotationSourceFamily.LatexTypst:
                    return LatexRecommendationLabel + " " + finding.CurrentIssue.Trim();
                case AnnotationSourceFamily.ContentReview:
                    return ContentReviewLabel + " " + finding.CurrentIssue.Trim();
                case AnnotationSourceFamily.Currency2025:
                    return Currency2025Label + " " + finding.CurrentIssue.Trim();
                default:
                    return finding.CurrentIssue.Trim();
            }
        }
    }
}
