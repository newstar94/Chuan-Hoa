using System;
using System.Collections.Generic;
using ChuanHoa.Client.Core.Scanning;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    public sealed class DocumentContext
    {
        private readonly Dictionary<string, int> _dropDownSelections =
            new Dictionary<string, int>(StringComparer.Ordinal);
        private int _saveInvalidationDeferralDepth;
        private bool _saveInvalidationPending;

        public DocumentContext(long documentIdentity)
        {
            DocumentIdentity = documentIdentity;
            CreatedAtUtc = DateTimeOffset.UtcNow;
        }

        public long DocumentIdentity { get; }

        /// <summary>
        /// Stable for the lifetime of this open Word document. This deliberately does
        /// not use the snapshot hash, because editing content must not discard words
        /// the user chose to ignore for the current document session.
        /// </summary>
        public string DictionaryScopeId => "word-session:" +
            DocumentIdentity.ToString("X16", System.Globalization.CultureInfo.InvariantCulture);

        public DateTimeOffset CreatedAtUtc { get; }

        public string RegimeCode { get; set; } = "ND30";

        public string DocumentTypeCode { get; set; } = "UNKNOWN";

        public bool RegimeWasSelectedManually { get; set; }

        public bool DocumentTypeWasSelectedManually { get; set; }

        public WordDocumentSnapshot? LastSnapshot { get; private set; }

        public LocalScanSnapshot? LastLocalSnapshot { get; private set; }

        public LocalScanResult? LastFormatScan { get; private set; }

        public LocalScanResult? LastSpellingScan { get; private set; }

        public IReadOnlyList<LogicalDocumentBlock> LastLogicalBlocks { get; private set; } =
            Array.Empty<LogicalDocumentBlock>();

        public IReadOnlyDictionary<int, string> LastRolesByParagraphIndex { get; private set; } =
            new Dictionary<int, string>();

        public DateTimeOffset? LastSnapshotAtUtc { get; private set; }

        /// <summary>
        /// <see cref="SpellingTextFingerprint"/> of the document right after "Sửa
        /// nhanh chính tả" finished. While the words still match it, 1-Click skips
        /// its spelling lane and keeps the spelling annotations already in the
        /// document. Deliberately survives <see cref="ClearReadAnalysis"/>: it
        /// describes the words, not a cached snapshot.
        /// </summary>
        public string? SpellingCheckedTextFingerprint { get; private set; }

        /// <summary>Spelling findings "Sửa nhanh chính tả" left for the user to review.</summary>
        public int SpellingCheckedRemainingFindings { get; private set; }

        public void MarkSpellingChecked(LocalScanSnapshot snapshot, int remainingFindings)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            SpellingCheckedTextFingerprint = SpellingTextFingerprint.Compute(snapshot);
            SpellingCheckedRemainingFindings = Math.Max(0, remainingFindings);
        }

        public bool IsSpellingChecked(LocalScanSnapshot snapshot)
        {
            if (snapshot == null) throw new ArgumentNullException(nameof(snapshot));
            return SpellingCheckedTextFingerprint != null && string.Equals(SpellingCheckedTextFingerprint,
                SpellingTextFingerprint.Compute(snapshot), StringComparison.Ordinal);
        }

        public void ClearSpellingCheck()
        {
            SpellingCheckedTextFingerprint = null;
            SpellingCheckedRemainingFindings = 0;
        }

        public bool SnapshotCapturedFromSavedDocument { get; private set; }

        public string LastCapabilityReasonCode { get; set; } = "ACTIVE_DOCUMENT_REQUIRED";

        public string LastCapabilityReason { get; set; } = "Hãy mở một tài liệu Word.";

        private long _snapshotRevision;

        public long NextSnapshotRevision()
        {
            _snapshotRevision++;
            return _snapshotRevision;
        }

        public void SetAnalysis(
            WordDocumentSnapshot snapshot,
            LocalScanSnapshot localSnapshot,
            LocalScanResult? formatScan,
            LocalScanResult? spellingScan,
            bool capturedFromSavedDocument)
        {
            if (snapshot == null) throw new ArgumentNullException("snapshot");
            if (localSnapshot == null) throw new ArgumentNullException("localSnapshot");
            if (!AnalysisIdentityMatches(snapshot, localSnapshot))
                throw new InvalidOperationException("Dữ liệu đọc tài liệu không đồng nhất.");
            if (formatScan != null && !ScanIdentityMatches(localSnapshot, formatScan, "format"))
                throw new InvalidOperationException("Kết quả kiểm tra thể thức không thuộc dữ liệu tài liệu hiện tại.");
            if (spellingScan != null && !ScanIdentityMatches(localSnapshot, spellingScan, "spelling"))
                throw new InvalidOperationException("Kết quả kiểm tra chính tả không thuộc dữ liệu tài liệu hiện tại.");

            IReadOnlyList<LogicalDocumentBlock> logicalBlocks;
            IReadOnlyDictionary<int, string> roles;
            if (ReferenceEquals(LastLocalSnapshot, localSnapshot))
            {
                logicalBlocks = LastLogicalBlocks;
                roles = LastRolesByParagraphIndex;
            }
            else
            {
                logicalBlocks = new DocumentRoleDetector().DetectBlocks(localSnapshot);
                var detectedRoles = new Dictionary<int, string>();
                foreach (var block in logicalBlocks)
                    foreach (var role in block.Roles)
                        detectedRoles[role.Key] = role.Value;
                roles = detectedRoles;
            }

            // Commit the complete analysis atomically. Validation above must finish
            // before any property changes so a failed build cannot leave a reusable
            // but only partially populated cache behind.
            LastSnapshot = snapshot;
            LastLocalSnapshot = localSnapshot;
            LastFormatScan = formatScan;
            LastSpellingScan = spellingScan;
            LastLogicalBlocks = logicalBlocks;
            LastRolesByParagraphIndex = roles;
            LastSnapshotAtUtc = DateTimeOffset.UtcNow;
            SnapshotCapturedFromSavedDocument = capturedFromSavedDocument;
        }

        public bool CanReuseAnalysis(
            bool documentIsSaved,
            bool requireFormat,
            bool requireSpelling,
            string? formatRulePackId,
            string? formatRulePackVersion,
            int formatDetectorPolicyVersion,
            string? spellingRulePackId,
            string? spellingRulePackVersion)
        {
            if (!documentIsSaved || !SnapshotCapturedFromSavedDocument ||
                LastSnapshot == null || LastLocalSnapshot == null ||
                !AnalysisIdentityMatches(LastSnapshot, LastLocalSnapshot))
                return false;
            if (requireFormat && (LastFormatScan == null ||
                !ScanIdentityMatches(LastLocalSnapshot, LastFormatScan, "format") ||
                !PolicyIdentityMatches(LastFormatScan, formatRulePackId,
                    formatRulePackVersion, formatDetectorPolicyVersion)))
                return false;
            if (requireSpelling && (LastSpellingScan == null ||
                !ScanIdentityMatches(LastLocalSnapshot, LastSpellingScan, "spelling") ||
                !PolicyIdentityMatches(LastSpellingScan, spellingRulePackId,
                    spellingRulePackVersion, 0)))
                return false;
            return true;
        }

        public void ClearReadAnalysis()
        {
            // An explicit clear acknowledges every earlier save invalidation. The
            // caller is about to rebuild the analysis or deliberately discard it.
            _saveInvalidationPending = false;
            LastSnapshot = null;
            LastLocalSnapshot = null;
            LastFormatScan = null;
            LastSpellingScan = null;
            LastLogicalBlocks = Array.Empty<LogicalDocumentBlock>();
            LastRolesByParagraphIndex = new Dictionary<int, string>();
            LastSnapshotAtUtc = null;
            SnapshotCapturedFromSavedDocument = false;
        }

        public void InvalidateReadAnalysisForSave()
        {
            if (_saveInvalidationDeferralDepth > 0)
            {
                _saveInvalidationPending = true;
                return;
            }

            ClearReadAnalysis();
        }

        public IDisposable DeferSaveInvalidation()
        {
            checked { _saveInvalidationDeferralDepth++; }
            return new SaveInvalidationDeferral(this);
        }

        private void EndSaveInvalidationDeferral()
        {
            if (_saveInvalidationDeferralDepth <= 0)
                throw new InvalidOperationException("Save invalidation deferral is not active.");

            _saveInvalidationDeferralDepth--;
            if (_saveInvalidationDeferralDepth == 0 && _saveInvalidationPending)
                ClearReadAnalysis();
        }

        private sealed class SaveInvalidationDeferral : IDisposable
        {
            private DocumentContext? _context;

            public SaveInvalidationDeferral(DocumentContext context)
            {
                _context = context;
            }

            public void Dispose()
            {
                var context = _context;
                if (context == null) return;
                _context = null;
                context.EndSaveInvalidationDeferral();
            }
        }

        public void RequireSnapshotAnalysis()
        {
            if (LastSnapshot == null || LastLocalSnapshot == null ||
                !AnalysisIdentityMatches(LastSnapshot, LastLocalSnapshot))
            {
                throw new InvalidOperationException(
                    "Dữ liệu tài liệu chưa được chuẩn bị cho lệnh hiện tại.");
            }
        }

        public void RequireFormatAnalysis()
        {
            RequireSnapshotAnalysis();
            if (LastFormatScan == null ||
                !ScanIdentityMatches(LastLocalSnapshot!, LastFormatScan, "format"))
                throw new InvalidOperationException("Kết quả kiểm tra thể thức chưa được chuẩn bị.");
        }

        public void RequireSpellingAnalysis()
        {
            RequireSnapshotAnalysis();
            if (LastSpellingScan == null ||
                !ScanIdentityMatches(LastLocalSnapshot!, LastSpellingScan, "spelling"))
                throw new InvalidOperationException("Kết quả kiểm tra chính tả chưa được chuẩn bị.");
        }

        public void RequireFullAnalysis()
        {
            RequireFormatAnalysis();
            RequireSpellingAnalysis();
        }

        private static bool AnalysisIdentityMatches(
            WordDocumentSnapshot snapshot,
            LocalScanSnapshot localSnapshot)
        {
            return string.Equals(snapshot.DocumentFingerprint, localSnapshot.DocumentFingerprint,
                       StringComparison.Ordinal) &&
                snapshot.Revision == localSnapshot.Revision;
        }

        private static bool ScanIdentityMatches(
            LocalScanSnapshot snapshot,
            LocalScanResult scan,
            string expectedLane)
        {
            return string.Equals(scan.Lane, expectedLane, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(scan.DocumentFingerprint, snapshot.DocumentFingerprint,
                    StringComparison.Ordinal) &&
                scan.Revision == snapshot.Revision;
        }

        private static bool PolicyIdentityMatches(
            LocalScanResult scan,
            string? expectedRulePackId,
            string? expectedRulePackVersion,
            int expectedDetectorPolicyVersion)
        {
            return string.Equals(scan.RulePackId, expectedRulePackId, StringComparison.Ordinal) &&
                string.Equals(scan.RulePackVersion, expectedRulePackVersion, StringComparison.Ordinal) &&
                scan.DetectorPolicyVersion == expectedDetectorPolicyVersion;
        }

        public int GetSelection(string controlId)
        {
            int selectedIndex;
            return _dropDownSelections.TryGetValue(controlId, out selectedIndex)
                ? selectedIndex
                : 0;
        }

        public void SetSelection(string controlId, int selectedIndex)
        {
            if (selectedIndex < 0)
            {
                throw new ArgumentOutOfRangeException("selectedIndex");
            }

            _dropDownSelections[controlId] = selectedIndex;
        }
    }
}
