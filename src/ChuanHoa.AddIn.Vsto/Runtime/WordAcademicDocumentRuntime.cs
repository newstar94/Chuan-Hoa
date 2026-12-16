using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using ChuanHoa.Client.Core.Academic;
using ChuanHoa.Client.Core.Scanning;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    public sealed class AcademicFormatResult
    {
        public AcademicFormatResult(string backupPath, IReadOnlyList<string> changes, IReadOnlyList<string> warnings)
        {
            BackupPath = backupPath ?? string.Empty;
            Changes = changes ?? Array.Empty<string>();
            Warnings = warnings ?? Array.Empty<string>();
        }

        public string BackupPath { get; }
        public IReadOnlyList<string> Changes { get; }
        public IReadOnlyList<string> Warnings { get; }

        public string ToText()
        {
            var builder = new StringBuilder();
            foreach (var change in Changes) builder.Append("✔ ").AppendLine(change);
            foreach (var warning in Warnings) builder.Append("▲ ").AppendLine(warning);
            builder.AppendLine();
            builder.Append("Có thể hoàn tác bằng Ctrl+Z.");
            if (!string.IsNullOrWhiteSpace(BackupPath))
                builder.AppendLine().Append("Bản sao khôi phục: ").Append(BackupPath);
            return builder.ToString();
        }
    }

    /// <summary>
    /// Word side of the "Thuyết minh / Đồ án" document kind (chosen in Thiết lập):
    /// aggregated inspection behind "Kiểm tra thể thức", one-pass formatting by an
    /// <see cref="AcademicFormattingProfile"/> behind "CHUẨN HÓA TOÀN BỘ" (including the
    /// table of contents) and learning a profile from a sample document.
    /// Administrative (NĐ30/HD05) blocks are never touched here.
    /// </summary>
    public sealed class WordAcademicDocumentRuntime
    {
        private const float PointsPerCm = 72f / 2.54f;
        private const string FrontBookmark = "_ChuanHoaAcadFront";
        private const string MainBookmark = "_ChuanHoaAcadMain";
        private const string TocBookmark = "_ChuanHoaAcadToc";
        private readonly Word.Application _application;
        private readonly WordDocumentCapabilityProvider _capabilityProvider;
        private readonly WordDocumentReadRuntime _readRuntime;

        public WordAcademicDocumentRuntime(Word.Application application, WordDocumentReadRuntime readRuntime)
        {
            _application = application ?? throw new ArgumentNullException(nameof(application));
            _readRuntime = readRuntime ?? throw new ArgumentNullException(nameof(readRuntime));
            _capabilityProvider = new WordDocumentCapabilityProvider(application);
        }

        // ------------------------------------------------------------------ inspect

        public AcademicLintReport Inspect(DocumentContext context, Word.Document document, AcademicFormattingProfile profile)
        {
            if (context == null) throw new ArgumentNullException(nameof(context));
            if (document == null) throw new ArgumentNullException(nameof(document));
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            context.RequireSnapshotAnalysis();
            var snapshot = context.LastLocalSnapshot!;
            var structure = Analyze(context, snapshot);
            var lintContext = new AcademicLintContext
            {
                InlineImageWidthsByParagraph = ReadInlineImageWidths(document, snapshot),
                HasTableOfContentsField = CountTablesOfContents(document) > 0,
                CaptionStyleName = ReadStyleName(document, Word.WdBuiltinStyle.wdStyleCaption),
                SectionNumbering = ReadSectionNumbering(document)
            };
            return new AcademicLinter().Lint(snapshot, structure, profile, lintContext);
        }

        // ------------------------------------------------------------------ format

        public AcademicFormatResult Format(DocumentContext context, Word.Document document,
            AcademicFormattingProfile profile, DocumentOperationSession? operation = null)
        {
            if (context == null) throw new ArgumentNullException(nameof(context));
            if (document == null) throw new ArgumentNullException(nameof(document));
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            var errors = profile.Validate();
            if (errors.Count > 0) throw new InvalidOperationException("Bộ thông số không hợp lệ: " + string.Join(" ", errors));
            var capability = _capabilityProvider.Evaluate(document);
            if (!capability.CanReadDocument) throw new InvalidOperationException(capability.Reason);
            if (capability.IsReadOnly || capability.IsProtected || capability.TrackChangesEnabled)
                throw new InvalidOperationException("Tài liệu phải cho phép chỉnh sửa, không bảo vệ và tắt Track Changes.");
            context.RequireSnapshotAnalysis();
            var snapshot = context.LastLocalSnapshot!;
            var structure = Analyze(context, snapshot);
            var administrative = AdministrativeParagraphs(context);

            var changes = new List<string>();
            var warnings = new List<string>();
            if (administrative.Count > 0)
                warnings.Add("Giữ nguyên " + administrative.Count.ToString(CultureInfo.InvariantCulture) +
                    " đoạn thuộc văn bản hành chính (NĐ30/HD05) — muốn chuẩn hóa phần đó, chọn Kiểu tài liệu “Văn bản hành chính” trong Thiết lập.");

            var backup = WordRecoveryCopyManager.Create(_application, document, "academic");
            var previousScreenUpdating = _application.ScreenUpdating;
            var undoStarted = false;
            try
            {
                _application.ScreenUpdating = false;
                if (WordMajorVersion() >= 15)
                {
                    _application.UndoRecord.StartCustomRecord("Chuẩn hóa: định dạng thuyết minh");
                    undoStarted = true;
                }

                operation?.ReportProgress(0, 6, "khổ giấy và style");
                changes.Add(ApplyPageSetup(document, profile));
                ConfigureStyles(document, profile);
                changes.Add("Đã thiết lập style Normal, Heading 1–4, Caption và Mục lục theo " + profile.FontName + ".");

                operation?.ReportProgress(1, 6, "tiêu đề và đoạn văn");
                ApplyParagraphFormats(document, snapshot, structure, profile, administrative, changes);

                operation?.ReportProgress(2, 6, "bảng và hình");
                ApplyTables(document, snapshot, structure, profile, administrative, changes, warnings);
                ApplyImages(document, snapshot, structure, profile, changes);

                operation?.ReportProgress(3, 6, "dòng trống và chương");
                PlaceBookmarks(document, snapshot, structure, profile);
                ApplyStructuralEdits(document, snapshot, structure, profile, administrative, changes);

                operation?.ReportProgress(4, 6, "section và số trang");
                ApplySectionsAndPageNumbers(document, structure, profile, changes, warnings);

                operation?.ReportProgress(5, 6, "mục lục");
                if (profile.UpdateTableOfContents)
                    changes.Add(InsertAndUpdateTableOfContents(document, profile, warnings));
                RemoveOwnBookmarks(document);
            }
            catch (Exception exception)
            {
                if (undoStarted)
                {
                    try { _application.UndoRecord.EndCustomRecord(); }
                    catch (COMException) { }
                    undoStarted = false;
                }
                try
                {
                    object times = 1;
                    document.Undo(ref times);
                }
                catch { /* Word may have nothing left to undo. */ }
                throw new InvalidOperationException(exception.Message + "\nBản sao khôi phục: " + backup, exception);
            }
            finally
            {
                if (undoStarted)
                {
                    try { _application.UndoRecord.EndCustomRecord(); }
                    catch (COMException) { }
                }
                _application.ScreenUpdating = previousScreenUpdating;
            }
            return new AcademicFormatResult(backup, changes.Where(item => !string.IsNullOrWhiteSpace(item)).ToArray(), warnings);
        }

        // ------------------------------------------------------------------ learn

        public AcademicTemplateExtraction LearnFromTemplate(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path))
                throw new FileNotFoundException("Không tìm thấy file mẫu.", path);
            var extension = Path.GetExtension(path).ToLowerInvariant();
            if (extension != ".docx" && extension != ".doc" && extension != ".docm" && extension != ".dotx" && extension != ".dot")
                throw new InvalidOperationException("Chỉ học được từ file Word (.doc, .docx, .dotx).");
            Word.Documents? documents = null;
            Word.Document? sample = null;
            try
            {
                documents = _application.Documents;
                object fileName = path;
                object confirm = false;
                object readOnly = true;
                object addToRecent = false;
                object visible = false;
                sample = documents.Open(ref fileName, ref confirm, ref readOnly, ref addToRecent,
                    Visible: ref visible);
                // The sample is read through the single sanctioned document-read
                // boundary, into a throw-away context that is never stored.
                var context = new DocumentContext(-Environment.TickCount);
                _readRuntime.Prepare(context, DocumentAnalysisScope.SnapshotOnly, sample, false);
                context.RequireSnapshotAnalysis();
                var local = context.LastLocalSnapshot!;
                var structure = new AcademicStructureAnalyzer().Analyze(local, context.LastRolesByParagraphIndex);
                var numbering = ReadSectionNumbering(sample);
                return new AcademicTemplateExtractor().Extract(local, structure,
                    Path.GetFileNameWithoutExtension(path), null, numbering);
            }
            finally
            {
                if (sample != null)
                {
                    try
                    {
                        object save = Word.WdSaveOptions.wdDoNotSaveChanges;
                        sample.Close(ref save);
                    }
                    catch (COMException) { }
                }
                Release(sample);
                Release(documents);
            }
        }

        // ------------------------------------------------------------------ analysis helpers

        private static AcademicDocumentStructure Analyze(DocumentContext context, LocalScanSnapshot snapshot)
        {
            return new AcademicStructureAnalyzer().Analyze(snapshot, context.LastRolesByParagraphIndex);
        }

        private static HashSet<int> AdministrativeParagraphs(DocumentContext context)
        {
            var result = new HashSet<int>();
            foreach (var block in context.LastLogicalBlocks.Where(item => item.IsAdministrative))
                for (var index = block.StartParagraphIndex; index <= block.EndParagraphIndex; index++)
                    result.Add(index);
            return result;
        }

        private static Dictionary<int, double> ReadInlineImageWidths(Word.Document document, LocalScanSnapshot snapshot)
        {
            var starts = snapshot.Paragraphs
                .Where(p => string.Equals(p.StoryType, "wdMainTextStory", StringComparison.Ordinal))
                .OrderBy(p => p.AbsoluteStart).ToList();
            var result = new Dictionary<int, double>();
            Word.InlineShapes? shapes = null;
            try
            {
                shapes = document.InlineShapes;
                var count = shapes.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.InlineShape? shape = null;
                    Word.Range? range = null;
                    try
                    {
                        shape = shapes[index];
                        range = shape.Range;
                        var paragraph = FindParagraph(starts, range.Start);
                        if (paragraph == null) continue;
                        double existing;
                        var width = shape.Width;
                        if (!result.TryGetValue(paragraph.Index, out existing) || width > existing)
                            result[paragraph.Index] = width;
                    }
                    catch (COMException) { }
                    finally { Release(range); Release(shape); }
                }
            }
            finally { Release(shapes); }
            return result;
        }

        private static LocalParagraphSnapshot? FindParagraph(List<LocalParagraphSnapshot> ordered, int position)
        {
            int low = 0, high = ordered.Count - 1;
            LocalParagraphSnapshot? found = null;
            while (low <= high)
            {
                var middle = (low + high) / 2;
                if (ordered[middle].AbsoluteStart <= position)
                {
                    found = ordered[middle];
                    low = middle + 1;
                }
                else high = middle - 1;
            }
            return found != null && position < found.AbsoluteEnd ? found : null;
        }

        private static string? ReadStyleName(Word.Document document, Word.WdBuiltinStyle builtIn)
        {
            Word.Styles? styles = null;
            Word.Style? style = null;
            try
            {
                styles = document.Styles;
                style = styles[builtIn];
                return style.NameLocal;
            }
            catch (COMException) { return null; }
            finally { Release(style); Release(styles); }
        }

        internal static Dictionary<int, AcademicSectionNumbering> ReadSectionNumbering(Word.Document document)
        {
            var result = new Dictionary<int, AcademicSectionNumbering>();
            Word.Sections? sections = null;
            try
            {
                sections = document.Sections;
                var count = sections.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.Section? section = null;
                    Word.HeadersFooters? footers = null;
                    Word.HeaderFooter? footer = null;
                    Word.PageNumbers? numbers = null;
                    try
                    {
                        section = sections[index];
                        footers = section.Footers;
                        footer = footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                        numbers = footer.PageNumbers;
                        var style = numbers.NumberStyle;
                        var format = style == Word.WdPageNumberStyle.wdPageNumberStyleArabic ? "arabic" :
                            style == Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman ? "lowerRoman" :
                            style == Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman ? "upperRoman" : "other";
                        result[index] = new AcademicSectionNumbering(index, SectionHasPageField(section),
                            numbers.RestartNumberingAtSection, numbers.StartingNumber, format);
                    }
                    catch (COMException) { }
                    finally { Release(numbers); Release(footer); Release(footers); Release(section); }
                }
            }
            finally { Release(sections); }
            return result;
        }

        private static bool SectionHasPageField(Word.Section section)
        {
            foreach (var collection in new Func<Word.HeadersFooters>[] { () => section.Footers, () => section.Headers })
            {
                Word.HeadersFooters? items = null;
                try
                {
                    items = collection();
                    foreach (var kind in new[] { Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                        Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage })
                    {
                        Word.HeaderFooter? item = null;
                        try
                        {
                            item = items[kind];
                            if (item.Exists && HasPageField(item)) return true;
                        }
                        catch (COMException) { }
                        finally { Release(item); }
                    }
                }
                finally { Release(items); }
            }
            return false;
        }

        private static bool HasPageField(Word.HeaderFooter headerFooter)
        {
            Word.Range? range = null;
            Word.Fields? fields = null;
            try
            {
                range = headerFooter.Range;
                fields = range.Fields;
                var count = fields.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.Field? field = null;
                    try
                    {
                        field = fields[index];
                        if (field.Type == Word.WdFieldType.wdFieldPage) return true;
                    }
                    finally { Release(field); }
                }
                return false;
            }
            catch (COMException) { return false; }
            finally { Release(fields); Release(range); }
        }

        // ------------------------------------------------------------------ page and styles

        private static string ApplyPageSetup(Word.Document document, AcademicFormattingProfile profile)
        {
            var width = (float)(profile.PageWidthCm * PointsPerCm);
            var height = (float)(profile.PageHeightCm * PointsPerCm);
            var top = (float)(profile.MarginTopCm * PointsPerCm);
            var bottom = (float)(profile.MarginBottomCm * PointsPerCm);
            var left = (float)(profile.MarginLeftCm * PointsPerCm);
            var right = (float)(profile.MarginRightCm * PointsPerCm);
            var landscapeCount = 0;
            Word.Sections? sections = null;
            try
            {
                sections = document.Sections;
                var count = sections.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.Section? section = null;
                    Word.PageSetup? setup = null;
                    try
                    {
                        section = sections[index];
                        setup = section.PageSetup;
                        setup.HeaderDistance = (float)(profile.HeaderDistanceCm * PointsPerCm);
                        setup.FooterDistance = (float)(profile.FooterDistanceCm * PointsPerCm);
                        if (setup.Orientation == Word.WdOrientation.wdOrientLandscape)
                        {
                            // Never flip the author's orientation. A landscape page is
                            // bound on the same physical edge once rotated for reading:
                            // the binding (left) margin goes to the top (same rule as 1-Click).
                            setup.PageWidth = height;
                            setup.PageHeight = width;
                            setup.TopMargin = left;
                            setup.BottomMargin = right;
                            setup.LeftMargin = top;
                            setup.RightMargin = bottom;
                            landscapeCount++;
                            continue;
                        }
                        setup.PageWidth = width;
                        setup.PageHeight = height;
                        setup.TopMargin = top;
                        setup.BottomMargin = bottom;
                        setup.LeftMargin = left;
                        setup.RightMargin = right;
                    }
                    finally { Release(setup); Release(section); }
                }
            }
            finally { Release(sections); }
            return string.Format(CultureInfo.InvariantCulture,
                "Đã đặt khổ {0:0.#}×{1:0.#} cm, lề trên {2:0.##} – dưới {3:0.##} – trái {4:0.##} – phải {5:0.##} cm{6}.",
                profile.PageWidthCm, profile.PageHeightCm, profile.MarginTopCm, profile.MarginBottomCm,
                profile.MarginLeftCm, profile.MarginRightCm,
                landscapeCount > 0 ? " (" + landscapeCount.ToString(CultureInfo.InvariantCulture) + " section trang ngang giữ chiều ngang, gáy ở cạnh trên)" : string.Empty);
        }

        private static void ConfigureStyles(Word.Document document, AcademicFormattingProfile profile)
        {
            var font = profile.FontName;
            // Normal: font family and size only. Alignment, indents and spacing stay
            // direct on body paragraphs so cover layouts that inherit Normal do not move.
            WithStyle(document, Word.WdBuiltinStyle.wdStyleNormal, style =>
            {
                style.Font.Name = font;
                style.Font.Size = (float)profile.BodySizePt;
                style.LanguageID = Word.WdLanguageID.wdVietnamese;
            });
            var headingStyles = new[]
            {
                Word.WdBuiltinStyle.wdStyleHeading1, Word.WdBuiltinStyle.wdStyleHeading2,
                Word.WdBuiltinStyle.wdStyleHeading3, Word.WdBuiltinStyle.wdStyleHeading4
            };
            var outlines = new[]
            {
                Word.WdOutlineLevel.wdOutlineLevel1, Word.WdOutlineLevel.wdOutlineLevel2,
                Word.WdOutlineLevel.wdOutlineLevel3, Word.WdOutlineLevel.wdOutlineLevel4
            };
            for (var level = 1; level <= 4; level++)
            {
                var heading = profile.HeadingForLevel(level);
                var outline = outlines[level - 1];
                WithStyle(document, headingStyles[level - 1], style =>
                {
                    style.Font.Name = font;
                    style.Font.Size = (float)heading.SizePt;
                    style.Font.Bold = heading.Bold ? -1 : 0;
                    style.Font.Italic = heading.Italic ? -1 : 0;
                    style.Font.AllCaps = heading.AllCaps ? -1 : 0;
                    style.Font.Color = Word.WdColor.wdColorAutomatic;
                    style.LanguageID = Word.WdLanguageID.wdVietnamese;
                    style.ParagraphFormat.Alignment = Align(heading.Align);
                    style.ParagraphFormat.SpaceBefore = (float)heading.SpaceBeforePt;
                    style.ParagraphFormat.SpaceAfter = (float)heading.SpaceAfterPt;
                    style.ParagraphFormat.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                    style.ParagraphFormat.LineSpacing = (float)(12 * profile.BodyLineSpacing);
                    style.ParagraphFormat.FirstLineIndent = 0f;
                    style.ParagraphFormat.LeftIndent = 0f;
                    style.ParagraphFormat.KeepWithNext = -1;
                    style.ParagraphFormat.KeepTogether = -1;
                    style.ParagraphFormat.OutlineLevel = outline;
                });
            }
            WithStyle(document, Word.WdBuiltinStyle.wdStyleCaption, style =>
            {
                style.Font.Name = font;
                style.Font.Size = (float)profile.CaptionSizePt;
                style.Font.Bold = profile.CaptionBold ? -1 : 0;
                style.Font.Italic = profile.CaptionItalic ? -1 : 0;
                style.Font.Color = Word.WdColor.wdColorAutomatic;
                style.ParagraphFormat.SpaceBefore = 3f;
                style.ParagraphFormat.SpaceAfter = 6f;
                style.ParagraphFormat.FirstLineIndent = 0f;
                style.ParagraphFormat.LeftIndent = 0f;
            });
            var printable = (float)(profile.PrintableWidthCm * PointsPerCm);
            var tocStyles = new[] { Word.WdBuiltinStyle.wdStyleTOC1, Word.WdBuiltinStyle.wdStyleTOC2, Word.WdBuiltinStyle.wdStyleTOC3 };
            for (var level = 0; level < tocStyles.Length; level++)
            {
                var indent = level * 0.5f * PointsPerCm;
                var bold = level == 0;
                WithStyle(document, tocStyles[level], style =>
                {
                    style.Font.Name = font;
                    style.Font.Size = (float)profile.BodySizePt;
                    style.Font.Bold = bold ? -1 : 0;
                    style.Font.AllCaps = 0;
                    style.ParagraphFormat.LeftIndent = indent;
                    style.ParagraphFormat.FirstLineIndent = 0f;
                    style.ParagraphFormat.SpaceBefore = bold ? 6f : 0f;
                    style.ParagraphFormat.SpaceAfter = 0f;
                    style.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    // Add the right-aligned dotted tab at the printable edge only when
                    // missing; the user's own tab stops are never cleared.
                    AddRightDotTabIfMissing(style.ParagraphFormat.TabStops, printable);
                });
            }
        }

        private static void AddRightDotTabIfMissing(Word.TabStops tabStops, float position)
        {
            try
            {
                var count = tabStops.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.TabStop? existing = null;
                    try
                    {
                        existing = tabStops[index];
                        if (Math.Abs(existing.Position - position) <= 0.5f &&
                            existing.Alignment == Word.WdTabAlignment.wdAlignTabRight) return;
                    }
                    finally { Release(existing); }
                }
                tabStops.Add(position, Word.WdTabAlignment.wdAlignTabRight, Word.WdTabLeader.wdTabLeaderDots);
            }
            finally { Release(tabStops); }
        }

        private static void WithStyle(Word.Document document, Word.WdBuiltinStyle builtIn, Action<Word.Style> action)
        {
            Word.Styles? styles = null;
            Word.Style? style = null;
            try
            {
                styles = document.Styles;
                style = styles[builtIn];
                action(style);
            }
            catch (COMException) { /* A locked or missing built-in style is left as it is. */ }
            finally { Release(style); Release(styles); }
        }

        private static Word.WdParagraphAlignment Align(string value) =>
            string.Equals(value, "center", StringComparison.Ordinal)
                ? Word.WdParagraphAlignment.wdAlignParagraphCenter
                : Word.WdParagraphAlignment.wdAlignParagraphLeft;

        // ------------------------------------------------------------------ paragraphs

        private static void ApplyParagraphFormats(Word.Document document, LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure, AcademicFormattingProfile profile, HashSet<int> administrative,
            List<string> changes)
        {
            var list = structure.Paragraphs;
            var headings = 0;
            var body = 0;
            var captions = 0;
            var references = 0;
            var failures = 0;
            var sectionStarts = SectionStartParagraphs(snapshot);
            var firstContent = list.Where(item => item.Zone != AcademicZone.Cover)
                .Select(item => item.Index).DefaultIfEmpty(0).Min();
            for (var position = 0; position < list.Count; position++)
            {
                var item = list[position];
                if (item.Zone == AcademicZone.Cover || administrative.Contains(item.Index)) continue;
                var previous = position > 0 ? list[position - 1] : null;
                var next = position + 1 < list.Count ? list[position + 1] : null;
                Word.Range? range = null;
                try
                {
                    switch (item.Kind)
                    {
                        case AcademicParagraphKind.Heading:
                        case AcademicParagraphKind.ChapterLabel:
                        case AcademicParagraphKind.ChapterTitle:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            var isTocTitle = string.Equals(KeyUpper(item.Paragraph.Text), "MỤC LỤC", StringComparison.Ordinal);
                            var level = Math.Max(1, Math.Min(4, item.HeadingLevel));
                            var style = profile.HeadingForLevel(level);
                            // The table of contents must not list its own title. A chapter
                            // title line gets its label's style: both are joined later.
                            TrySetStyle(range, isTocTitle ? Word.WdBuiltinStyle.wdStyleNormal : HeadingStyle(level));
                            var format = range.ParagraphFormat;
                            try
                            {
                                format.Alignment = Align(style.Align);
                                format.LeftIndent = 0f;
                                format.FirstLineIndent = 0f;
                                format.SpaceBeforeAuto = 0;
                                format.SpaceAfterAuto = 0;
                                format.SpaceBefore = item.Kind == AcademicParagraphKind.ChapterTitle ? 0f : (float)style.SpaceBeforePt;
                                format.SpaceAfter = item.Kind == AcademicParagraphKind.ChapterLabel ? 0f : (float)style.SpaceAfterPt;
                                format.KeepWithNext = -1;
                                format.KeepTogether = -1;
                                if (isTocTitle) format.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText;
                                var pageBreak = level == 1 && style.PageBreakBefore &&
                                    item.Kind != AcademicParagraphKind.ChapterTitle &&
                                    item.Index != firstContent && !sectionStarts.Contains(item.Index) &&
                                    !(previous != null && previous.Kind == AcademicParagraphKind.PageBreak) &&
                                    item.Index != structure.FrontStartIndex && item.Index != structure.MainStartIndex;
                                format.PageBreakBefore = pageBreak ? -1 : 0;
                            }
                            finally { Release(format); }
                            SetFont(range, profile.FontName, style.SizePt, style.Bold, style.Italic, style.AllCaps,
                                item.Paragraph.HasMathObject == true);
                            headings++;
                            break;
                        }
                        case AcademicParagraphKind.Body:
                        case AcademicParagraphKind.ListItem:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            var format = range.ParagraphFormat;
                            try
                            {
                                if (item.Kind == AcademicParagraphKind.Body)
                                {
                                    if (profile.BodyJustify) format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                                    format.FirstLineIndent = (float)(profile.BodyFirstLineIndentCm * PointsPerCm);
                                }
                                format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                                format.LineSpacing = (float)(12 * profile.BodyLineSpacing);
                                format.SpaceBeforeAuto = 0;
                                format.SpaceAfterAuto = 0;
                                format.SpaceBefore = (float)profile.BodySpaceBeforePt;
                                format.SpaceAfter = (float)profile.BodySpaceAfterPt;
                                format.PageBreakBefore = 0;
                            }
                            finally { Release(format); }
                            SetFontFamilyAndSize(range, profile.FontName, profile.BodySizePt, item.Paragraph.HasMathObject == true);
                            body++;
                            break;
                        }
                        case AcademicParagraphKind.FigureCaption:
                        case AcademicParagraphKind.TableCaption:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            TrySetStyle(range, Word.WdBuiltinStyle.wdStyleCaption);
                            var figure = item.Kind == AcademicParagraphKind.FigureCaption;
                            var format = range.ParagraphFormat;
                            try
                            {
                                format.Alignment = Align(figure ? profile.FigureCaptionAlign : profile.TableCaptionAlign);
                                format.LeftIndent = 0f;
                                format.FirstLineIndent = 0f;
                                format.PageBreakBefore = 0;
                                // A caption above its table or picture keeps with it; one below does not.
                                var above = next != null && (next.Kind == AcademicParagraphKind.TableCell ||
                                    next.Kind == AcademicParagraphKind.Image);
                                format.KeepWithNext = above ? -1 : 0;
                                format.KeepTogether = -1;
                            }
                            finally { Release(format); }
                            SetFont(range, profile.FontName, profile.CaptionSizePt, profile.CaptionBold,
                                profile.CaptionItalic, false, false);
                            captions++;
                            break;
                        }
                        case AcademicParagraphKind.Reference:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            var hanging = (float)(profile.ReferenceHangingIndentCm * PointsPerCm);
                            var format = range.ParagraphFormat;
                            try
                            {
                                format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                                format.LeftIndent = hanging;
                                format.FirstLineIndent = -hanging;
                                format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                                format.LineSpacing = (float)(12 * profile.BodyLineSpacing);
                                format.SpaceBeforeAuto = 0;
                                format.SpaceAfterAuto = 0;
                                format.SpaceBefore = 0f;
                                format.SpaceAfter = (float)profile.BodySpaceAfterPt;
                            }
                            finally { Release(format); }
                            SetFontFamilyAndSize(range, profile.FontName, profile.BodySizePt, false);
                            references++;
                            break;
                        }
                        case AcademicParagraphKind.Image:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            var format = range.ParagraphFormat;
                            try
                            {
                                format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                                format.LeftIndent = 0f;
                                format.FirstLineIndent = 0f;
                                format.PageBreakBefore = 0;
                                // Picture above its caption: keep them on the same page.
                                if (next != null && next.Kind == AcademicParagraphKind.FigureCaption) format.KeepWithNext = -1;
                            }
                            finally { Release(format); }
                            break;
                        }
                        case AcademicParagraphKind.Equation:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            var format = range.ParagraphFormat;
                            try { format.FirstLineIndent = 0f; }
                            finally { Release(format); }
                            break;
                        }
                        case AcademicParagraphKind.TocEntry:
                        case AcademicParagraphKind.ReferenceGroupLabel:
                        {
                            range = ParagraphRange(document, item.Paragraph);
                            SetFontFamilyAndSize(range, profile.FontName, null, false);
                            break;
                        }
                    }
                }
                catch (Exception exception) when (exception is COMException || exception is InvalidOperationException)
                {
                    failures++;
                }
                finally { Release(range); }
            }
            changes.Add(string.Format(CultureInfo.InvariantCulture,
                "Đã gắn Heading Style cho {0} tiêu đề (H1 {1}, H2 {2}, H3 {3}); chuẩn hóa {4} đoạn nội dung, {5} chú thích Hình/Bảng, {6} tài liệu tham khảo (lề treo {7:0.##} cm).",
                headings, structure.CountHeadings(1), structure.CountHeadings(2), structure.CountHeadings(3),
                body, captions, references, profile.ReferenceHangingIndentCm));
            if (failures > 0)
                changes.Add(failures.ToString(CultureInfo.InvariantCulture) + " đoạn Word không cho định dạng (đã bỏ qua).");
        }

        private static Word.WdBuiltinStyle HeadingStyle(int level)
        {
            switch (level)
            {
                case 1: return Word.WdBuiltinStyle.wdStyleHeading1;
                case 2: return Word.WdBuiltinStyle.wdStyleHeading2;
                case 3: return Word.WdBuiltinStyle.wdStyleHeading3;
                default: return Word.WdBuiltinStyle.wdStyleHeading4;
            }
        }

        private static void TrySetStyle(Word.Range range, Word.WdBuiltinStyle builtIn)
        {
            try
            {
                object style = builtIn;
                range.set_Style(ref style);
            }
            catch (COMException) { }
        }

        private static void SetFont(Word.Range range, string fontName, double size, bool bold, bool italic,
            bool allCaps, bool hasMath)
        {
            var font = range.Font;
            try
            {
                if (!hasMath) font.Name = fontName;
                font.Size = (float)size;
                font.Bold = bold ? -1 : 0;
                font.Italic = italic ? -1 : 0;
                font.AllCaps = allCaps ? -1 : 0;
                font.Underline = Word.WdUnderline.wdUnderlineNone;
                font.Color = Word.WdColor.wdColorAutomatic;
            }
            finally { Release(font); }
        }

        private static void SetFontFamilyAndSize(Word.Range range, string fontName, double? size, bool hasMath)
        {
            // Equations keep Cambria Math: only plain paragraphs get the font family.
            if (hasMath && !size.HasValue) return;
            var font = range.Font;
            try
            {
                if (!hasMath) font.Name = fontName;
                if (size.HasValue) font.Size = (float)size.Value;
            }
            finally { Release(font); }
        }

        /// <summary>Range of a main-story paragraph, verified against the snapshot text.</summary>
        private static Word.Range ParagraphRange(Word.Document document, LocalParagraphSnapshot paragraph)
        {
            var range = document.Range(paragraph.AbsoluteStart, paragraph.AbsoluteEnd);
            var text = (range.Text ?? string.Empty).TrimEnd('\r', '\a');
            if (!string.Equals(Normalize(text), Normalize(paragraph.Text), StringComparison.Ordinal))
            {
                Release(range);
                throw new InvalidOperationException("Vị trí đoạn văn đã thay đổi.");
            }
            return range;
        }

        private static string Normalize(string? value) =>
            (value ?? string.Empty).TrimEnd('\r', '\a', '\v').Replace("\u000b", string.Empty);

        private static string KeyUpper(string? text)
        {
            var value = string.Join(" ", (text ?? string.Empty).Split(new[] { ' ', '\t', '\r', '\v', ' ' },
                StringSplitOptions.RemoveEmptyEntries));
            return value.TrimEnd(':', '.').ToUpper(CultureInfo.InvariantCulture);
        }

        private static HashSet<int> SectionStartParagraphs(LocalScanSnapshot snapshot)
        {
            var result = new HashSet<int>();
            LocalParagraphSnapshot? previous = null;
            foreach (var paragraph in snapshot.Paragraphs
                .Where(p => string.Equals(p.StoryType, "wdMainTextStory", StringComparison.Ordinal))
                .OrderBy(p => p.Index))
            {
                if (previous == null || previous.SectionIndex != paragraph.SectionIndex) result.Add(paragraph.Index);
                previous = paragraph;
            }
            return result;
        }

        // ------------------------------------------------------------------ tables and images

        private static void ApplyTables(Word.Document document, LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure, AcademicFormattingProfile profile, HashSet<int> administrative,
            List<string> changes, List<string> warnings)
        {
            var skip = new HashSet<int>(structure.Paragraphs
                .Where(item => item.Paragraph.TableIndex.HasValue &&
                    (item.Zone == AcademicZone.Cover || administrative.Contains(item.Index)))
                .Select(item => item.Paragraph.TableIndex!.Value));
            var known = new HashSet<int>(snapshot.Tables.Where(table => !table.IsNested && table.NestingDepth <= 1 &&
                string.Equals(table.StoryType, "wdMainTextStory", StringComparison.Ordinal)).Select(table => table.Index));
            var formatted = 0;
            var dense = 0;
            var repeated = 0;
            var repeatFailed = 0;
            Word.Tables? tables = null;
            try
            {
                tables = document.Tables;
                var count = tables.Count;
                for (var index = 1; index <= count; index++)
                {
                    if (skip.Contains(index) || !known.Contains(index)) continue;
                    var info = snapshot.Tables.First(table => table.Index == index);
                    Word.Table? table = null;
                    Word.Rows? rows = null;
                    Word.Row? first = null;
                    Word.Range? range = null;
                    Word.ParagraphFormat? format = null;
                    Word.Font? font = null;
                    try
                    {
                        table = tables[index];
                        rows = table.Rows;
                        rows.Alignment = Word.WdRowAlignment.wdAlignRowCenter;
                        var isDense = info.ColumnCount >= profile.DenseTableColumns;
                        range = table.Range;
                        font = range.Font;
                        font.Name = profile.FontName;
                        font.Size = (float)(isDense ? profile.DenseTableFontSizePt : profile.TableFontSizePt);
                        format = range.ParagraphFormat;
                        format.FirstLineIndent = 0f;
                        format.SpaceBeforeAuto = 0;
                        format.SpaceAfterAuto = 0;
                        format.SpaceBefore = 2f;
                        format.SpaceAfter = 2f;
                        format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                        format.PageBreakBefore = 0;
                        if (isDense)
                        {
                            table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
                            dense++;
                        }
                        if (profile.TablePreventRowSplit) rows.AllowBreakAcrossPages = 0;
                        if (profile.TableRepeatHeader && info.RowCount >= profile.TableRepeatHeaderMinRows)
                        {
                            try
                            {
                                first = rows[1];
                                first.HeadingFormat = -1;
                                first.AllowBreakAcrossPages = 0;
                                repeated++;
                            }
                            catch (COMException)
                            {
                                // Vertically merged header cells: Word refuses per-row heading
                                // format. "Lặp Tiêu đề bảng" handles those with a selection.
                                repeatFailed++;
                            }
                        }
                        formatted++;
                    }
                    catch (COMException) { }
                    finally
                    {
                        Release(font); Release(format); Release(range); Release(first); Release(rows); Release(table);
                    }
                }
            }
            finally { Release(tables); }
            if (formatted > 0)
                changes.Add(string.Format(CultureInfo.InvariantCulture,
                    "Đã chuẩn hóa {0} bảng (căn giữa, chữ {1:0.#} pt), lặp tiêu đề {2} bảng dài, thu chữ {3:0.#} pt + vừa khổ cho {4} bảng ≥ {5} cột.",
                    formatted, profile.TableFontSizePt, repeated, profile.DenseTableFontSizePt, dense, profile.DenseTableColumns));
            if (repeatFailed > 0)
                warnings.Add(repeatFailed.ToString(CultureInfo.InvariantCulture) +
                    " bảng có ô gộp ở dòng tiêu đề chưa đặt được lặp tiêu đề — dùng nút “Lặp Tiêu đề bảng”.");
        }

        private static void ApplyImages(Word.Document document, LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure, AcademicFormattingProfile profile, List<string> changes)
        {
            if (!profile.ScaleOversizedImages) return;
            var coverEnd = structure.Paragraphs.Where(item => item.Zone == AcademicZone.Cover)
                .Select(item => item.Paragraph.AbsoluteEnd).DefaultIfEmpty(-1).Max();
            var printable = (float)(profile.PrintableWidthCm * PointsPerCm);
            var scaled = 0;
            Word.InlineShapes? shapes = null;
            try
            {
                shapes = document.InlineShapes;
                var count = shapes.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.InlineShape? shape = null;
                    Word.Range? range = null;
                    Word.Sections? sections = null;
                    Word.Section? section = null;
                    Word.PageSetup? setup = null;
                    try
                    {
                        shape = shapes[index];
                        range = shape.Range;
                        if (range.Start < coverEnd || range.StoryType != Word.WdStoryType.wdMainTextStory) continue;
                        object withinTable = range.get_Information(Word.WdInformation.wdWithInTable);
                        if (withinTable is bool inTable && inTable) continue;
                        sections = range.Sections;
                        section = sections[1];
                        setup = section.PageSetup;
                        var limit = Math.Min(printable, setup.PageWidth - setup.LeftMargin - setup.RightMargin);
                        if (limit > 0f && shape.Width > limit + 1f)
                        {
                            shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                            shape.Width = limit;
                            scaled++;
                        }
                    }
                    catch (COMException) { }
                    finally { Release(setup); Release(section); Release(sections); Release(range); Release(shape); }
                }
            }
            finally { Release(shapes); }
            if (scaled > 0)
                changes.Add("Đã thu nhỏ " + scaled.ToString(CultureInfo.InvariantCulture) + " hình rộng vượt vùng in (giữ tỷ lệ).");
        }

        // ------------------------------------------------------------------ structural edits

        private void PlaceBookmarks(Word.Document document, LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure, AcademicFormattingProfile profile)
        {
            RemoveOwnBookmarks(document);
            void Mark(string name, int? paragraphIndex)
            {
                if (!paragraphIndex.HasValue) return;
                AcademicParagraphInfo? info;
                if (!structure.ByIndex.TryGetValue(paragraphIndex.Value, out info)) return;
                Word.Range? range = null;
                Word.Bookmarks? bookmarks = null;
                Word.Bookmark? bookmark = null;
                try
                {
                    range = document.Range(info.Paragraph.AbsoluteStart, info.Paragraph.AbsoluteStart);
                    bookmarks = document.Bookmarks;
                    bookmark = bookmarks.Add(name, range);
                }
                catch (COMException) { }
                finally { Release(bookmark); Release(bookmarks); Release(range); }
            }
            Mark(FrontBookmark, structure.FrontStartIndex);
            Mark(MainBookmark, structure.MainStartIndex);
            var tocTitle = structure.Paragraphs.FirstOrDefault(item => item.Kind == AcademicParagraphKind.Heading &&
                string.Equals(KeyUpper(item.Paragraph.Text), "MỤC LỤC", StringComparison.Ordinal));
            if (tocTitle != null) Mark(TocBookmark, tocTitle.Index);
        }

        private void RemoveOwnBookmarks(Word.Document document)
        {
            foreach (var name in new[] { FrontBookmark, MainBookmark, TocBookmark })
            {
                Word.Bookmarks? bookmarks = null;
                Word.Bookmark? bookmark = null;
                try
                {
                    bookmarks = document.Bookmarks;
                    bookmarks.ShowHidden = true;
                    if (!bookmarks.Exists(name)) continue;
                    bookmark = bookmarks[name];
                    bookmark.Delete();
                }
                catch (COMException) { }
                finally { Release(bookmark); Release(bookmarks); }
            }
        }

        private static int? BookmarkStart(Word.Document document, string name)
        {
            Word.Bookmarks? bookmarks = null;
            Word.Bookmark? bookmark = null;
            Word.Range? range = null;
            try
            {
                bookmarks = document.Bookmarks;
                bookmarks.ShowHidden = true;
                if (!bookmarks.Exists(name)) return null;
                bookmark = bookmarks[name];
                range = bookmark.Range;
                return range.Start;
            }
            catch (COMException) { return null; }
            finally { Release(range); Release(bookmark); Release(bookmarks); }
        }

        private sealed class StructuralEdit
        {
            public StructuralEdit(int position, string kind, LocalParagraphSnapshot paragraph)
            {
                Position = position;
                Kind = kind;
                Paragraph = paragraph;
            }

            public int Position { get; }
            public string Kind { get; }
            public LocalParagraphSnapshot Paragraph { get; }
        }

        /// <summary>
        /// Text-changing edits run last and from the end of the document backwards, so
        /// every snapshot offset before the current edit stays valid.
        /// </summary>
        private static void ApplyStructuralEdits(Word.Document document, LocalScanSnapshot snapshot,
            AcademicDocumentStructure structure, AcademicFormattingProfile profile, HashSet<int> administrative,
            List<string> changes)
        {
            var edits = new List<StructuralEdit>();
            if (profile.RemoveEmptyParagraphs)
            {
                foreach (var index in AcademicStructureAnalyzer.RemovableEmptyParagraphs(structure, snapshot))
                {
                    if (administrative.Contains(index)) continue;
                    var paragraph = structure.ByIndex[index].Paragraph;
                    edits.Add(new StructuralEdit(paragraph.AbsoluteStart, "delete-empty", paragraph));
                }
            }
            // A manual page break right before a title that will open a new section
            // would leave a blank page once the section break is inserted.
            if (profile.SplitSections)
            {
                foreach (var anchor in new[] { structure.FrontStartIndex, structure.MainStartIndex })
                {
                    if (!anchor.HasValue) continue;
                    var before = structure.Paragraphs.Where(item => item.Index < anchor.Value).Reverse()
                        .SkipWhile(item => item.Kind == AcademicParagraphKind.Empty).FirstOrDefault();
                    if (before != null && before.Kind == AcademicParagraphKind.PageBreak &&
                        !administrative.Contains(before.Index) &&
                        (before.Paragraph.Text ?? string.Empty).Trim('\f', ' ', '\r').Length == 0)
                        edits.Add(new StructuralEdit(before.Paragraph.AbsoluteStart, "delete-page-break", before.Paragraph));
                }
            }
            if (profile.MergeChapterLabelAndTitle)
            {
                var list = structure.Paragraphs;
                for (var position = 0; position + 1 < list.Count; position++)
                {
                    var label = list[position];
                    var title = list[position + 1];
                    if (label.Kind != AcademicParagraphKind.ChapterLabel || title.Kind != AcademicParagraphKind.ChapterTitle ||
                        administrative.Contains(label.Index) || title.Index != label.Index + 1) continue;
                    edits.Add(new StructuralEdit(label.Paragraph.AbsoluteEnd - 1, "merge-label", label.Paragraph));
                }
            }

            var deleted = 0;
            var merged = 0;
            var pageBreaks = 0;
            foreach (var edit in edits.GroupBy(item => item.Position).Select(group => group.First())
                .OrderByDescending(item => item.Position))
            {
                Word.Range? range = null;
                try
                {
                    if (edit.Kind == "merge-label")
                    {
                        range = document.Range(edit.Position, edit.Position + 1);
                        if (!string.Equals(range.Text, "\r", StringComparison.Ordinal)) continue;
                        // Paragraph mark → manual line break: one heading, one TOC entry.
                        range.Text = "\v";
                        merged++;
                        continue;
                    }
                    range = document.Range(edit.Paragraph.AbsoluteStart, edit.Paragraph.AbsoluteEnd);
                    var text = range.Text ?? string.Empty;
                    var expectedEmpty = text.Trim('\r', '\a', ' ', '\t', ' ', '\f').Length == 0;
                    if (!expectedEmpty || !text.EndsWith("\r", StringComparison.Ordinal)) continue;
                    if (edit.Kind == "delete-empty" && text.IndexOf('\f') >= 0) continue;
                    range.Delete();
                    if (edit.Kind == "delete-page-break") pageBreaks++;
                    else deleted++;
                }
                catch (COMException) { }
                finally { Release(range); }
            }
            if (deleted > 0)
                changes.Add("Đã xóa " + deleted.ToString(CultureInfo.InvariantCulture) +
                    " dòng trống thừa (khoảng cách do Spacing Before/After đảm nhận).");
            if (merged > 0)
                changes.Add("Đã nối " + merged.ToString(CultureInfo.InvariantCulture) +
                    " dòng “CHƯƠNG n” với tên chương bằng ngắt dòng (Shift+Enter) để Mục lục hiện một dòng.");
            if (pageBreaks > 0)
                changes.Add("Đã thay " + pageBreaks.ToString(CultureInfo.InvariantCulture) +
                    " ngắt trang thủ công bằng ngắt section.");
        }

        // ------------------------------------------------------------------ sections and page numbers

        private void ApplySectionsAndPageNumbers(Word.Document document, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile, List<string> changes, List<string> warnings)
        {
            var frontStart = BookmarkStart(document, FrontBookmark);
            var mainStart = BookmarkStart(document, MainBookmark);
            var split = profile.SplitSections && mainStart.HasValue && (structure.HasCover || frontStart.HasValue);
            var inserted = 0;
            if (split)
            {
                if (structure.HasCover && frontStart.HasValue && EnsureSectionStartsAt(document, frontStart.Value)) inserted++;
                mainStart = BookmarkStart(document, MainBookmark);
                if (mainStart.HasValue && EnsureSectionStartsAt(document, mainStart.Value)) inserted++;
                frontStart = BookmarkStart(document, FrontBookmark);
                mainStart = BookmarkStart(document, MainBookmark);
            }

            // One character after the bookmark is inside the title whether Word kept
            // the collapsed bookmark before or after the inserted break.
            var frontSection = frontStart.HasValue ? SectionIndexAt(document, frontStart.Value + 1) : (int?)null;
            var mainSection = mainStart.HasValue ? SectionIndexAt(document, mainStart.Value + 1) : (int?)null;
            if (!split || !mainSection.HasValue)
            {
                ApplyContinuousNumbering(document, structure, profile);
                changes.Add("Đã đánh số trang " + FormatName(profile.MainPageNumberFormat) + " liên tục ở " +
                    (profile.PageNumberPosition == "header" ? "đầu" : "chân") + " trang" +
                    (structure.HasCover ? ", trang bìa không hiện số." : "."));
                return;
            }
            if (frontSection.HasValue && frontSection.Value >= mainSection.Value) frontSection = null;
            if (structure.HasCover && frontSection.HasValue && frontSection.Value == 1)
                warnings.Add("Không tách được bìa khỏi phần đầu: phần đầu bắt đầu ngay trang 1.");

            Word.Sections? sections = null;
            try
            {
                sections = document.Sections;
                var count = sections.Count;
                var coverEnd = frontSection ?? mainSection.Value; // sections before this are cover
                for (var index = 1; index <= count; index++)
                {
                    Word.Section? section = null;
                    try
                    {
                        section = sections[index];
                        UnlinkHeadersAndFooters(section, index);
                        section.PageSetup.DifferentFirstPageHeaderFooter = 0;
                        if (structure.HasCover && index < coverEnd)
                        {
                            RemovePageFields(section);
                            continue;
                        }
                        var isFront = frontSection.HasValue && index >= frontSection.Value && index < mainSection.Value;
                        var restart = index == mainSection.Value || (frontSection.HasValue && index == frontSection.Value);
                        EnsurePageNumber(document, section, profile,
                            isFront ? profile.FrontPageNumberFormat : profile.MainPageNumberFormat, restart);
                    }
                    finally { Release(section); }
                }
            }
            finally { Release(sections); }
            changes.Add((inserted > 0 ? "Đã chèn " + inserted.ToString(CultureInfo.InvariantCulture) + " ngắt section; " : string.Empty) +
                "số trang: " + (structure.HasCover ? "bìa không số → " : string.Empty) +
                (frontSection.HasValue ? "phần đầu " + FormatName(profile.FrontPageNumberFormat) + " → " : string.Empty) +
                "nội dung " + FormatName(profile.MainPageNumberFormat) + " bắt đầu lại từ 1.");
        }

        private static string FormatName(string format) =>
            format == "lowerRoman" ? "i, ii, iii" : format == "upperRoman" ? "I, II, III" : "1, 2, 3";

        private static bool EnsureSectionStartsAt(Word.Document document, int position)
        {
            Word.Range? probe = null;
            Word.Sections? sections = null;
            Word.Section? section = null;
            Word.Range? sectionRange = null;
            Word.Range? between = null;
            try
            {
                probe = document.Range(position, position);
                sections = probe.Sections;
                section = sections[1];
                sectionRange = section.Range;
                if (sectionRange.Start == position) return false;
                // Only empty paragraphs or page breaks between the section start and
                // the title: the section already starts there visually.
                between = document.Range(sectionRange.Start, position);
                if ((between.Text ?? string.Empty).Trim('\r', ' ', '\t', '\f', '\u00A0').Length == 0) return false;
                // Word inserts a section break immediately before the range. The break
                // ends up in its own paragraph at the end of the previous section.
                probe.InsertBreak(Word.WdBreakType.wdSectionBreakNextPage);
                FlattenBreakParagraph(document, position);
                return true;
            }
            finally { Release(between); Release(sectionRange); Release(section); Release(sections); Release(probe); }
        }

        /// <summary>
        /// The paragraph that only holds the new section break inherits the title's
        /// Heading style: make it a 1 pt body paragraph so it neither appears in the
        /// table of contents nor pushes an extra blank page.
        /// </summary>
        private static void FlattenBreakParagraph(Word.Document document, int position)
        {
            Word.Range? probe = null;
            Word.Paragraphs? paragraphs = null;
            Word.Paragraph? paragraph = null;
            Word.Range? range = null;
            Word.ParagraphFormat? format = null;
            Word.Font? font = null;
            try
            {
                probe = document.Range(position, position);
                paragraphs = probe.Paragraphs;
                paragraph = paragraphs.First;
                range = paragraph.Range;
                var text = range.Text ?? string.Empty;
                if (text.Trim('\f', '\r').Length != 0) return;
                object normal = Word.WdBuiltinStyle.wdStyleNormal;
                range.set_Style(ref normal);
                format = range.ParagraphFormat;
                format.OutlineLevel = Word.WdOutlineLevel.wdOutlineLevelBodyText;
                format.PageBreakBefore = 0;
                format.KeepWithNext = 0;
                format.SpaceBeforeAuto = 0;
                format.SpaceAfterAuto = 0;
                format.SpaceBefore = 0f;
                format.SpaceAfter = 0f;
                format.FirstLineIndent = 0f;
                format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                format.LineSpacing = 1f;
                font = range.Font;
                font.Size = 1f;
            }
            catch (COMException) { }
            finally { Release(font); Release(format); Release(range); Release(paragraph); Release(paragraphs); Release(probe); }
        }

        private static int SectionIndexAt(Word.Document document, int position)
        {
            Word.Range? probe = null;
            Word.Sections? sections = null;
            Word.Section? section = null;
            try
            {
                probe = document.Range(position, position);
                sections = probe.Sections;
                section = sections[1];
                return section.Index;
            }
            finally { Release(section); Release(sections); Release(probe); }
        }

        private static void UnlinkHeadersAndFooters(Word.Section section, int index)
        {
            if (index <= 1) return;
            foreach (var collection in new Func<Word.HeadersFooters>[] { () => section.Headers, () => section.Footers })
            {
                Word.HeadersFooters? items = null;
                Word.HeaderFooter? primary = null;
                try
                {
                    items = collection();
                    primary = items[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                    if (primary.LinkToPrevious) primary.LinkToPrevious = false;
                }
                catch (COMException) { }
                finally { Release(primary); Release(items); }
            }
        }

        private static void RemovePageFields(Word.Section section)
        {
            foreach (var collection in new Func<Word.HeadersFooters>[] { () => section.Headers, () => section.Footers })
            {
                Word.HeadersFooters? items = null;
                try
                {
                    items = collection();
                    foreach (var kind in new[] { Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                        Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage, Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages })
                    {
                        Word.HeaderFooter? item = null;
                        try
                        {
                            item = items[kind];
                            if (item.Exists) DeletePageFields(item);
                        }
                        catch (COMException) { }
                        finally { Release(item); }
                    }
                }
                finally { Release(items); }
            }
        }

        private static int DeletePageFields(Word.HeaderFooter headerFooter)
        {
            var deleted = 0;
            Word.Range? range = null;
            Word.Fields? fields = null;
            try
            {
                range = headerFooter.Range;
                fields = range.Fields;
                for (var index = fields.Count; index >= 1; index--)
                {
                    Word.Field? field = null;
                    try
                    {
                        field = fields[index];
                        if (field.Type == Word.WdFieldType.wdFieldPage || field.Type == Word.WdFieldType.wdFieldNumPages)
                        {
                            field.Delete();
                            deleted++;
                        }
                    }
                    catch (COMException) { }
                    finally { Release(field); }
                }
            }
            finally { Release(fields); Release(range); }
            return deleted;
        }

        private static void EnsurePageNumber(Word.Document document, Word.Section section,
            AcademicFormattingProfile profile, string numberFormat, bool restartAtOne)
        {
            var useFooter = profile.PageNumberPosition != "header";
            Word.HeadersFooters? target = null;
            Word.HeadersFooters? other = null;
            Word.HeaderFooter? primary = null;
            Word.HeaderFooter? otherPrimary = null;
            Word.PageNumbers? numbers = null;
            Word.Range? range = null;
            Word.Field? field = null;
            try
            {
                target = useFooter ? section.Footers : section.Headers;
                other = useFooter ? section.Headers : section.Footers;
                primary = target[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                otherPrimary = other[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                // One number per page: a PAGE field on the other edge is removed (its
                // text — company or package name — stays).
                if (otherPrimary.Exists) DeletePageFields(otherPrimary);
                numbers = primary.PageNumbers;
                numbers.NumberStyle = numberFormat == "lowerRoman" ? Word.WdPageNumberStyle.wdPageNumberStyleLowercaseRoman :
                    numberFormat == "upperRoman" ? Word.WdPageNumberStyle.wdPageNumberStyleUppercaseRoman :
                    Word.WdPageNumberStyle.wdPageNumberStyleArabic;
                numbers.RestartNumberingAtSection = restartAtOne;
                if (restartAtOne) numbers.StartingNumber = 1;
                if (HasPageField(primary)) return;
                if (!primary.Exists) primary.Exists = true;
                range = primary.Range.Duplicate;
                var existingText = (range.Text ?? string.Empty).Trim('\r', '\a', ' ', '\t');
                if (useFooter)
                {
                    range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    if (existingText.Length > 0)
                    {
                        range.InsertParagraphAfter();
                        range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    }
                }
                else
                {
                    range.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    if (existingText.Length > 0)
                    {
                        range.InsertParagraphBefore();
                        range.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                    }
                }
                range.ParagraphFormat.Alignment = profile.PageNumberAlign == "right"
                    ? Word.WdParagraphAlignment.wdAlignParagraphRight
                    : profile.PageNumberAlign == "left" ? Word.WdParagraphAlignment.wdAlignParagraphLeft
                    : Word.WdParagraphAlignment.wdAlignParagraphCenter;
                range.ParagraphFormat.FirstLineIndent = 0f;
                field = document.Fields.Add(range, Word.WdFieldType.wdFieldPage, PreserveFormatting: true);
                field.Result.Font.Name = profile.FontName;
                field.Result.Font.Size = (float)profile.PageNumberSizePt;
                field.Result.Font.Bold = 0;
                field.Result.Font.Italic = 0;
            }
            finally
            {
                Release(field); Release(range); Release(numbers); Release(otherPrimary); Release(primary);
                Release(other); Release(target);
            }
        }

        private static void ApplyContinuousNumbering(Word.Document document, AcademicDocumentStructure structure,
            AcademicFormattingProfile profile)
        {
            Word.Sections? sections = null;
            try
            {
                sections = document.Sections;
                var count = sections.Count;
                for (var index = 1; index <= count; index++)
                {
                    Word.Section? section = null;
                    try
                    {
                        section = sections[index];
                        EnsurePageNumber(document, section, profile, profile.MainPageNumberFormat, index == 1);
                        if (index == 1 && structure.HasCover)
                        {
                            // The cover is page 1 without a visible number; page 2 shows "2".
                            section.PageSetup.DifferentFirstPageHeaderFooter = -1;
                            Word.HeadersFooters? footers = null;
                            Word.HeadersFooters? headers = null;
                            Word.HeaderFooter? first = null;
                            Word.HeaderFooter? firstHeader = null;
                            try
                            {
                                footers = section.Footers;
                                headers = section.Headers;
                                first = footers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                                firstHeader = headers[Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage];
                                if (first.Exists) DeletePageFields(first);
                                if (firstHeader.Exists) DeletePageFields(firstHeader);
                            }
                            finally { Release(firstHeader); Release(first); Release(headers); Release(footers); }
                        }
                    }
                    finally { Release(section); }
                }
            }
            finally { Release(sections); }
        }

        // ------------------------------------------------------------------ table of contents

        private string InsertAndUpdateTableOfContents(Word.Document document, AcademicFormattingProfile profile,
            List<string> warnings)
        {
            var inserted = false;
            if (profile.InsertTableOfContents && CountTablesOfContents(document) == 0)
            {
                var titleStart = BookmarkStart(document, TocBookmark);
                if (titleStart.HasValue) inserted = TryInsertToc(document, titleStart.Value, profile, warnings);
            }
            var updated = UpdateAllTables(document);
            if (inserted) return "Đã chèn Mục lục tự động (" + profile.TableOfContentsLevels.ToString(CultureInfo.InvariantCulture) +
                " cấp) dưới tiêu đề MỤC LỤC và cập nhật số trang.";
            return updated > 0
                ? "Đã cập nhật " + updated.ToString(CultureInfo.InvariantCulture) + " Mục lục/Danh mục tự động."
                : string.Empty;
        }

        private static bool TryInsertToc(Word.Document document, int titleStart, AcademicFormattingProfile profile,
            List<string> warnings)
        {
            Word.Range? title = null;
            Word.Paragraphs? paragraphs = null;
            Word.Paragraph? paragraph = null;
            Word.Paragraph? next = null;
            Word.Range? nextRange = null;
            Word.Range? target = null;
            Word.TablesOfContents? tocs = null;
            Word.TableOfContents? toc = null;
            try
            {
                title = document.Range(titleStart, titleStart);
                paragraphs = title.Paragraphs;
                paragraph = paragraphs.First;
                next = paragraph.Next();
                if (next != null)
                {
                    nextRange = next.Range;
                    var nextText = (nextRange.Text ?? string.Empty).Trim('\r', ' ', '\t', '\f');
                    // A typed table of contents (lines with dot leaders) is the user's:
                    // do not add a second one under it.
                    if (nextText.IndexOf("....", StringComparison.Ordinal) >= 0 || nextText.IndexOf('…') >= 0)
                    {
                        warnings.Add("Mục lục đang gõ tay: hãy xóa các dòng đó rồi bấm lại để chèn Mục lục tự động.");
                        return false;
                    }
                }
                target = paragraph.Range.Duplicate;
                target.InsertParagraphAfter();
                Release(target);
                target = null;
                Release(next);
                next = paragraph.Next();
                if (next == null) return false;
                Release(nextRange);
                nextRange = next.Range;
                object normal = Word.WdBuiltinStyle.wdStyleNormal;
                nextRange.set_Style(ref normal);
                nextRange.ParagraphFormat.PageBreakBefore = 0;
                target = nextRange.Duplicate;
                target.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                tocs = document.TablesOfContents;
                object useHeadingStyles = true;
                object upper = 1;
                object lower = profile.TableOfContentsLevels;
                object rightAlign = true;
                object includePages = true;
                object hyperlinks = true;
                object hidePageNumbers = true;
                toc = tocs.Add(target, UseHeadingStyles: ref useHeadingStyles, UpperHeadingLevel: ref upper,
                    LowerHeadingLevel: ref lower, RightAlignPageNumbers: ref rightAlign,
                    IncludePageNumbers: ref includePages, UseHyperlinks: ref hyperlinks,
                    HidePageNumbersInWeb: ref hidePageNumbers);
                toc.TabLeader = Word.WdTabLeader.wdTabLeaderDots;
                return true;
            }
            catch (COMException exception)
            {
                warnings.Add("Không chèn được Mục lục tự động: " + exception.Message);
                return false;
            }
            finally
            {
                Release(toc); Release(tocs); Release(target); Release(nextRange); Release(next);
                Release(paragraph); Release(paragraphs); Release(title);
            }
        }

        private static int CountTablesOfContents(Word.Document document)
        {
            Word.TablesOfContents? tocs = null;
            try
            {
                tocs = document.TablesOfContents;
                return tocs.Count;
            }
            catch (COMException) { return 0; }
            finally { Release(tocs); }
        }

        private static int UpdateAllTables(Word.Document document)
        {
            var updated = 0;
            Word.TablesOfContents? tocs = null;
            Word.TablesOfFigures? tofs = null;
            try
            {
                tocs = document.TablesOfContents;
                for (var index = 1; index <= tocs.Count; index++)
                {
                    Word.TableOfContents? toc = null;
                    try
                    {
                        toc = tocs[index];
                        toc.Update();
                        updated++;
                    }
                    catch (COMException) { }
                    finally { Release(toc); }
                }
                tofs = document.TablesOfFigures;
                for (var index = 1; index <= tofs.Count; index++)
                {
                    Word.TableOfFigures? tof = null;
                    try
                    {
                        tof = tofs[index];
                        tof.Update();
                        updated++;
                    }
                    catch (COMException) { }
                    finally { Release(tof); }
                }
            }
            catch (COMException) { }
            finally { Release(tofs); Release(tocs); }
            return updated;
        }

        // ------------------------------------------------------------------ misc

        private int WordMajorVersion()
        {
            var value = _application.Version ?? string.Empty;
            var dot = value.IndexOf('.');
            int major;
            return int.TryParse(dot < 0 ? value : value.Substring(0, dot), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out major) ? major : 0;
        }

        private static void Release(object? value)
        {
            if (value != null && Marshal.IsComObject(value)) Marshal.ReleaseComObject(value);
        }
    }
}
