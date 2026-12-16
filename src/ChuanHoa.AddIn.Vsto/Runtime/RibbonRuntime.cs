using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using System.Deployment.Application;
using ChuanHoa.AddIn.Vsto.Ribbon;
using ChuanHoa.Client.Core.Academic;
using ChuanHoa.Client.Core.Annotations;
using ChuanHoa.Client.Core.Scanning;
using ChuanHoa.Client.Core.Text;
using ChuanHoa.Client.Core.Lexicon;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    public sealed class RibbonRuntime : IChuanHoaRibbonRuntime, IDisposable
    {
        private static readonly IReadOnlyList<string> DocumentTypeCodes = new[]
        {
            LocalDocumentTypeCodes.Unknown,
            LocalDocumentTypeCodes.OfficialLetter,
            LocalDocumentTypeCodes.Resolution,
            LocalDocumentTypeCodes.Decision,
            LocalDocumentTypeCodes.Directive,
            LocalDocumentTypeCodes.Circular,
            LocalDocumentTypeCodes.Communique,
            LocalDocumentTypeCodes.Notice,
            LocalDocumentTypeCodes.Guidance,
            LocalDocumentTypeCodes.Program,
            LocalDocumentTypeCodes.Plan,
            LocalDocumentTypeCodes.Option,
            LocalDocumentTypeCodes.Scheme,
            LocalDocumentTypeCodes.Project,
            LocalDocumentTypeCodes.Report,
            LocalDocumentTypeCodes.Proposal,
            LocalDocumentTypeCodes.Regulation,
            LocalDocumentTypeCodes.Invitation,
            LocalDocumentTypeCodes.Telegram,
            LocalDocumentTypeCodes.IntroductionLetter,
            LocalDocumentTypeCodes.Minutes,
            LocalDocumentTypeCodes.LeavePermit,
            LocalDocumentTypeCodes.AuthorizationLetter,
            LocalDocumentTypeCodes.SendingSlip,
            LocalDocumentTypeCodes.TransferSlip,
            LocalDocumentTypeCodes.NotificationSlip,
            LocalDocumentTypeCodes.Conclusion
        };

        private readonly Word.Application _application;
        private readonly DocumentContextStore _contextStore;
        private readonly WordMutationRuntime _wordMutationRuntime;
        private readonly WordDocumentReadRuntime _documentReadRuntime;
        private readonly LocalAccessManager _localAccessManager;
        private readonly WordLocalScanRuntime _localScanRuntime;
        private readonly WordLocalCommandRuntime _localCommandRuntime;
        private readonly WordOneClickRuntime _oneClickRuntime;
        private readonly WordAcademicDocumentRuntime _academicRuntime;
        private readonly AcademicProfileStore _academicProfiles = new AcademicProfileStore();
        // Documents the user marked as "Thuyết minh / Đồ án" in Thiết lập. Keyed by the
        // per-document context, so the choice disappears with the document.
        private readonly ConditionalWeakTable<DocumentContext, object> _academicDocuments =
            new ConditionalWeakTable<DocumentContext, object>();
        private readonly RibbonImageProvider _imageProvider = new RibbonImageProvider();
        private readonly Dictionary<string, Action> _buttonCommands;
        private readonly System.Windows.Forms.Timer _accessRefreshTimer;
        private Office.IRibbonUI? _ribbonUi;
        private Word.Document? _lastActivatedDocument;
        private DocumentContext? _lastUserContext;
        private int _accessRefreshCompleted;
        private int _documentOperationInProgress;
        private DocumentOperationSession? _currentDocumentOperation;
        private bool _disposed;

        public RibbonRuntime(
            Word.Application application,
            DocumentContextStore contextStore,
            WordMutationRuntime wordMutationRuntime)
        {
            _application = application ?? throw new ArgumentNullException("application");
            _contextStore = contextStore ?? throw new ArgumentNullException("contextStore");
            _wordMutationRuntime = wordMutationRuntime ?? throw new ArgumentNullException("wordMutationRuntime");
            var assemblyVersion = typeof(RibbonRuntime).Assembly.GetName().Version;
            _localAccessManager = new LocalAccessManager(assemblyVersion == null ? "1.0.0.0" : assemblyVersion.ToString());
            _documentReadRuntime = new WordDocumentReadRuntime(_application, _localAccessManager);
            _localScanRuntime = new WordLocalScanRuntime(_application, _localAccessManager);
            _academicRuntime = new WordAcademicDocumentRuntime(_application, _documentReadRuntime);
            _localCommandRuntime = new WordLocalCommandRuntime(_application, _localAccessManager,
                TryGetCurrentDocument, TryGetCurrentDocumentFingerprint);
            _oneClickRuntime = new WordOneClickRuntime(_application, _localAccessManager);
            _localAccessManager.CacheStateChanged += OnCacheStateChanged;
            PersonalDictionaryManager.Instance.Changed += OnPersonalDictionaryChanged;
            _accessRefreshTimer = new System.Windows.Forms.Timer { Interval = 500 };
            _accessRefreshTimer.Tick += OnAccessRefreshTimerTick;
            _buttonCommands = new Dictionary<string, Action>(StringComparer.Ordinal)
            {
                { "btnAutoFixAll2026", RunOneClickForSelectedKind },
                { "btnKiemTra", RunFormatScanForSelectedKind },
                { "btnKiemTraChinhTa", RunSpellingScan },
                { "btnSuaTatCaChinhTa", RunQuickFixAllSpelling },
                { "btnSuaLoiDangChon", RunSelectedFindingFix },
                { "btnChuyenDoiUnicode", () => RunLocalCommand("Chuyển đổi Unicode", _localCommandRuntime.ConvertLegacyEncodingToUnicode) },
                { "btnDinhDangTrangGiay", () => RunLocalCommand("Định dạng trang giấy", _localCommandRuntime.FormatPage) },
                { "btnChenTrangNgang", () => RunLocalCommand("Chèn trang ngang", () => _localCommandRuntime.InsertSection(true)) },
                { "btnChenTrangDoc", () => RunLocalCommand("Chèn trang dọc", () => _localCommandRuntime.InsertSection(false)) },
                { "btnXoaTrangThua", () => RunLocalCommand("Xóa trang thừa", _localCommandRuntime.RemoveTrailingBlankParagraphs) },
                { "btnXoaTabKhongLeader", () => RunLocalCommand("Xóa tab stop không có leader", _localCommandRuntime.RemoveLeaderlessTabStops) },
                { "btnDungBoStyleCo15", () => RunAnalysisBackedLocalCommand("Dựng bộ Style cỡ 15", context => _localCommandRuntime.BuildStyleSet(context, 15f)) },
                { "btnDungBoStyleCo14", () => RunAnalysisBackedLocalCommand("Dựng bộ Style cỡ 14", context => _localCommandRuntime.BuildStyleSet(context, 14f)) },
                { "btnDungBoStyleCo13", () => RunAnalysisBackedLocalCommand("Dựng bộ Style cỡ 13", context => _localCommandRuntime.BuildStyleSet(context, 13f)) },
                { "btnCoChu15", () => RunAnalysisBackedLocalCommand("Bộ cỡ chữ 15", context => _localCommandRuntime.ApplyFontSizeSet(context, 15f)) },
                { "btnCoChu14", () => RunAnalysisBackedLocalCommand("Bộ cỡ chữ 14", context => _localCommandRuntime.ApplyFontSizeSet(context, 14f)) },
                { "btnCoChu13", () => RunAnalysisBackedLocalCommand("Bộ cỡ chữ 13", context => _localCommandRuntime.ApplyFontSizeSet(context, 13f)) },
                { "btnKeepWithNext", () => RunLocalCommand("Keep with next", _localCommandRuntime.KeepWithNext) },
                { "btnChenSoTrang", () => RunLocalCommand("Chèn số trang", _localCommandRuntime.InsertPageNumbers) },
                { "btnCoChu", () => RunLocalCommand("Co chữ", () => _localCommandRuntime.SetCharacterSpacing(-0.1f, false), showSuccessNotification: false) },
                { "btnScaleGiam", () => RunLocalCommand("Giảm Scale", () => _localCommandRuntime.SetFontScale(-1, false), showSuccessNotification: false) },
                { "btnScale100", () => RunLocalCommand("Scale 100%", () => _localCommandRuntime.SetFontScale(0, true), showSuccessNotification: false) },
                { "btnScaleTang", () => RunLocalCommand("Tăng Scale", () => _localCommandRuntime.SetFontScale(1, false), showSuccessNotification: false) },
                { "btnParagraph", () => RunLocalCommand("Paragraph", _localCommandRuntime.ShowParagraphDialog, showSuccessNotification: false) },
                { "btnGianChuNormal", () => RunLocalCommand("Giãn chữ bình thường", () => _localCommandRuntime.SetCharacterSpacing(0f, true)) },
                { "btnGianChuRa", () => RunLocalCommand("Giãn chữ", () => _localCommandRuntime.SetCharacterSpacing(0.1f, false)) },
                { "btnLapDongTieuDe", () => RunLocalCommand("Lặp tiêu đề bảng", _localCommandRuntime.RepeatTableHeaders) },
                { "btnChuanHoaBang", () => RunLocalCommand("Căn giữa bảng", _localCommandRuntime.CenterTables) },
                { "btnChuanHoaAnh", () => RunLocalCommand("Căn giữa ảnh", _localCommandRuntime.CenterImages) },
                { "btnCanDinhO", () => RunLocalCommand("Căn đỉnh ô", () => _localCommandRuntime.AlignCurrentCells(false)) },
                { "btnCanGiuaO", () => RunLocalCommand("Căn giữa ô", () => _localCommandRuntime.AlignCurrentCells(true)) },
                { "btnXoaKyTuThuaBangExcel", () => RunLocalCommand("Xóa ký tự thừa", _localCommandRuntime.CleanExcelTableCharacters) },
                { "btnKieuOaUy", () => RunLocalCommand("Kiểu oà, uý", () => _localCommandRuntime.NormalizeTonePlacement(VietnameseTonePlacementStyle.MainVowel)) },
                { "btnKieuOaUy2", () => RunLocalCommand("Kiểu òa, úy", () => _localCommandRuntime.NormalizeTonePlacement(VietnameseTonePlacementStyle.FirstVowel)) },
                { "btnDoiDauThapPhan", () => RunLocalCommand("Dấu phẩy thập phân", _localCommandRuntime.ConvertDecimalSeparators) },
                { "btnNoiDong", () => RunLocalCommand("Nối dòng", _localCommandRuntime.JoinBrokenLines) },
                { "btnTuDienCaNhan", () => _localCommandRuntime.OpenCustomDictionaryDialog() },
                { "btnKiemTraPhienBanMoi", ShowUpdateStatus },
                { "btnGioiThieu", ShowAbout }
            };
        }

        public void AttachRibbon(Office.IRibbonUI ribbonUi)
        {
            ThrowIfDisposed();
            _ribbonUi = ribbonUi ?? throw new ArgumentNullException("ribbonUi");
        }

        public bool IsEnabled(string controlId)
        {
            ThrowIfDisposed();
            if (Volatile.Read(ref _documentOperationInProgress) != 0)
            {
                return false;
            }
            // Office invokes getEnabled repeatedly while opening a document, moving
            // focus and repainting the Ribbon. This callback must therefore be a pure
            // in-memory lookup: it must not touch ActiveDocument, Selection, a lease
            // file, the network or any Word document property. Each explicit command
            // performs its own capability and license checks after the user clicks.
            return _localAccessManager.CanUseCommand(controlId) && (_buttonCommands.ContainsKey(controlId) ||
                string.Equals(controlId, "btnThietLap", StringComparison.Ordinal) ||
                string.Equals(controlId, "ddQuyDinh", StringComparison.Ordinal) ||
                string.Equals(controlId, "ddLoaiVanBan", StringComparison.Ordinal) ||
                string.Equals(controlId, "mnuBoDau", StringComparison.Ordinal) ||
                string.Equals(controlId, "mnuDungBoStyle", StringComparison.Ordinal) ||
                string.Equals(controlId, "mnuThongTinTienIch", StringComparison.Ordinal));
        }

        public int GetSelectedItemIndex(string controlId)
        {
            ThrowIfDisposed();
            // getSelectedItemIndex is also called by Office without a user action.
            // Return only the last user-established selection; never resolve a Word
            // document from this callback.
            return _lastUserContext == null ? 0 : _lastUserContext.GetSelection(controlId);
        }

        public void SelectDropDownItem(string controlId, string selectedId, int selectedIndex)
        {
            ThrowIfDisposed();
            var document = TryGetCurrentDocument();
            var context = document == null ? null : _contextStore.GetOrCreate(document);
            if (context == null)
            {
                return;
            }
            _lastUserContext = context;

            context.SetSelection(controlId, selectedIndex);
            if (string.Equals(controlId, "ddQuyDinh", StringComparison.Ordinal))
            {
                context.RegimeCode = MapRegime(selectedId);
                context.RegimeWasSelectedManually = true;
                context.DocumentTypeCode = "UNKNOWN";
                context.DocumentTypeWasSelectedManually = false;
                context.SetSelection("ddLoaiVanBan", 0);
                context.ClearReadAnalysis();
                Invalidate("ddLoaiVanBan");
            }
            else if (string.Equals(controlId, "ddLoaiVanBan", StringComparison.Ordinal))
            {
                context.DocumentTypeCode = MapDocumentType(selectedIndex);
                context.DocumentTypeWasSelectedManually = true;
                context.ClearReadAnalysis();
            }

            Invalidate(controlId);
        }

        public int GetItemCount(string controlId)
        {
            ThrowIfDisposed();
            return string.Equals(controlId, "ddLoaiVanBan", StringComparison.Ordinal)
                ? DocumentTypeItemCount
                : 0;
        }

        public string GetItemLabel(string controlId, int index)
        {
            ThrowIfDisposed();
            if (!string.Equals(controlId, "ddLoaiVanBan", StringComparison.Ordinal))
            {
                return string.Empty;
            }

            return GetDocumentTypeItemLabel(index);
        }

        internal static int DocumentTypeItemCount => DocumentTypeCodes.Count;

        internal static string GetDocumentTypeItemLabel(int index)
        {
            return index < 0 || index >= DocumentTypeCodes.Count
                ? string.Empty
                : LocalDocumentTypeCodes.GetDisplayName(DocumentTypeCodes[index]);
        }

        public void ExecuteButton(string controlId)
        {
            ThrowIfDisposed();
            if (controlId == "btnThietLap")
            {
                ShowRecognitionSettings();
                return;
            }
            Action command;
            if (!_buttonCommands.TryGetValue(controlId, out command))
            {
                FailClosed(controlId);
                return;
            }

            try { _localAccessManager.RequireCommand(controlId); }
            catch (InvalidOperationException)
            {
                MessageBox.Show("Bộ quy tắc cục bộ chưa sẵn sàng. Hãy khởi động lại Word sau khi cài đặt lại ứng dụng.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            command();
            // GetRulePack starts a background refresh only when the signed local
            // cache is unavailable. Poll the completion flag only for that bounded
            // refresh; a permanently running UI timer would keep waking Word after
            // the user has stopped interacting with the add-in.
            if (_localAccessManager.IsRefreshInProgress ||
                Volatile.Read(ref _accessRefreshCompleted) != 0)
                _accessRefreshTimer.Start();
        }

        private void ShowRecognitionSettings()
        {
            var context = TryGetActiveContext();
            using (var dialog = new Form { Text = "Thiết lập nhận diện", Width = 420, Height = 210,
                FormBorderStyle = FormBorderStyle.FixedDialog, StartPosition = FormStartPosition.CenterScreen,
                MinimizeBox = false, MaximizeBox = false })
            using (var kind = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList })
            using (var regime = new ComboBox { Left = 105, Top = 20, Width = 275, DropDownStyle = ComboBoxStyle.DropDownList })
            using (var type = new ComboBox { Left = 105, Top = 65, Width = 275, DropDownStyle = ComboBoxStyle.DropDownList })
            using (var profile = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList })
            using (var manageProfiles = new Button { Text = "Quản lý…", AutoSize = true })
            {
                kind.Items.AddRange(new object[] { "Văn bản hành chính (theo Quy định)", "Thuyết minh / Đồ án / Luận văn" });
                kind.SelectedIndex = IsAcademicDocument(context) ? 1 : 0;
                regime.Items.AddRange(new object[] { "VB hành chính (NĐ 30)", "Viettel (QĐ 11095)", "VB của Đảng (HD 05)",
                    "VB quy phạm pháp luật (NĐ 78, NĐ 187)" });
                regime.SelectedIndex = Math.Max(0, Math.Min(RegimeItemIds.Length - 1, GetSelectedItemIndex("ddQuyDinh")));
                for (var i = 0; i < DocumentTypeItemCount; i++) type.Items.Add(GetDocumentTypeItemLabel(i));
                type.SelectedIndex = Math.Max(0, Math.Min(type.Items.Count - 1, GetSelectedItemIndex("ddLoaiVanBan")));
                void ReloadProfiles(string? selectId)
                {
                    _academicProfiles.Reload();
                    var target = selectId ?? _academicProfiles.Selected.Id;
                    profile.Items.Clear();
                    foreach (var item in _academicProfiles.All())
                    {
                        var index = profile.Items.Add(new AcademicProfileChoice(item));
                        if (string.Equals(item.Id, target, StringComparison.OrdinalIgnoreCase)) profile.SelectedIndex = index;
                    }
                    if (profile.SelectedIndex < 0 && profile.Items.Count > 0) profile.SelectedIndex = 0;
                }
                ReloadProfiles(null);
                var oldRegime = regime.SelectedIndex;
                var oldType = type.SelectedIndex;
                var save = new Button { Text = "Áp dụng", Left = 205, Top = 115, DialogResult = DialogResult.OK };
                var cancel = new Button { Text = "Hủy", Left = 295, Top = 115, DialogResult = DialogResult.Cancel };
                dialog.Font = new System.Drawing.Font("Segoe UI", 9F);
                dialog.AutoScaleMode = AutoScaleMode.Font;
                dialog.AutoScaleDimensions = new System.Drawing.SizeF(7F, 15F);
                dialog.ClientSize = new System.Drawing.Size(560, 360);
                dialog.BackColor = System.Drawing.SystemColors.Window;
                var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(24),
                    ColumnCount = 3, RowCount = 7 };
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
                layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
                for (var row = 0; row < 6; row++) layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
                var hint = new Label { AutoSize = true, MaximumSize = new System.Drawing.Size(500, 0),
                    Text = "Chọn thủ công khi kết quả nhận diện chưa phù hợp. “Kiểm tra thể thức” và " +
                        "“CHUẨN HÓA TOÀN BỘ” chạy theo Kiểu tài liệu chọn ở đây.",
                    Margin = new Padding(0, 0, 0, 22) };
                layout.Controls.Add(hint, 0, 0); layout.SetColumnSpan(hint, 3);
                Label RowLabel(string text) => new Label { Text = text, AutoSize = true, Margin = new Padding(0, 6, 16, 16) };
                layout.Controls.Add(RowLabel("Kiểu tài liệu"), 0, 1);
                layout.Controls.Add(RowLabel("Quy định"), 0, 2);
                layout.Controls.Add(RowLabel("Loại văn bản"), 0, 3);
                layout.Controls.Add(RowLabel("Bộ thông số"), 0, 4);
                foreach (var combo in new[] { kind, regime, type, profile })
                { combo.Dock = DockStyle.Fill; combo.Margin = new Padding(0, 0, 0, 16); }
                manageProfiles.Margin = new Padding(8, 0, 0, 16);
                layout.Controls.Add(kind, 1, 1); layout.SetColumnSpan(kind, 2);
                layout.Controls.Add(regime, 1, 2); layout.SetColumnSpan(regime, 2);
                layout.Controls.Add(type, 1, 3); layout.SetColumnSpan(type, 2);
                layout.Controls.Add(profile, 1, 4); layout.Controls.Add(manageProfiles, 2, 4);
                var profileNote = new Label { AutoSize = true, MaximumSize = new System.Drawing.Size(500, 0),
                    ForeColor = System.Drawing.SystemColors.GrayText, Margin = new Padding(0, 0, 0, 12),
                    Text = "Bộ thông số quy định lề, font, cỡ chữ, giãn dòng, tiêu đề, chú thích Hình/Bảng và số trang. " +
                        "“Quản lý…” để xem chi tiết hoặc học thông số từ một file mẫu đã trình bày đúng." };
                layout.Controls.Add(profileNote, 1, 5); layout.SetColumnSpan(profileNote, 2);
                void UpdateKindState()
                {
                    var academic = kind.SelectedIndex == 1;
                    regime.Enabled = type.Enabled = !academic;
                    profile.Enabled = manageProfiles.Enabled = profileNote.Enabled = academic;
                }
                kind.SelectedIndexChanged += (_, __) => UpdateKindState();
                UpdateKindState();
                manageProfiles.Click += (_, __) =>
                {
                    AcademicDialogs.ShowProfiles(_academicProfiles, LearnFromTemplateGuarded);
                    ReloadProfiles(null);
                };
                var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft, AutoSize = true };
                foreach (var button in new[] { cancel, save })
                { button.AutoSize = true; button.MinimumSize = new System.Drawing.Size(96, 34); buttons.Controls.Add(button); }
                layout.Controls.Add(buttons, 0, 6); layout.SetColumnSpan(buttons, 3);
                dialog.Controls.Add(layout);
                dialog.AcceptButton = save; dialog.CancelButton = cancel;
                if (dialog.ShowDialog() != DialogResult.OK) return;
                if (kind.SelectedIndex == 1)
                {
                    if (profile.SelectedItem is AcademicProfileChoice choice) _academicProfiles.Select(choice.Profile.Id);
                    SetAcademicDocument(context, true);
                    return;
                }
                SetAcademicDocument(context, false);
                if (regime.SelectedIndex != oldRegime)
                    SelectDropDownItem("ddQuyDinh", RegimeItemIds[regime.SelectedIndex], regime.SelectedIndex);
                if (type.SelectedIndex != oldType)
                    SelectDropDownItem("ddLoaiVanBan", "", type.SelectedIndex);
            }
        }

        private sealed class AcademicProfileChoice
        {
            public AcademicProfileChoice(AcademicFormattingProfile profile) { Profile = profile; }
            public AcademicFormattingProfile Profile { get; }
            public override string ToString() => Profile.Name + (Profile.BuiltIn ? string.Empty : "  (của bạn)");
        }

        private bool IsAcademicDocument(DocumentContext? context)
        {
            return context != null && _academicDocuments.TryGetValue(context, out _);
        }

        private void SetAcademicDocument(DocumentContext? context, bool academic)
        {
            if (context == null) return;
            _academicDocuments.Remove(context);
            if (academic) _academicDocuments.Add(context, new object());
        }

        private void RunOneClickForSelectedKind()
        {
            if (IsAcademicDocument(TryGetActiveContext())) RunAcademicFormat(confirm: true);
            else RunOneClick();
        }

        private void RunFormatScanForSelectedKind()
        {
            if (IsAcademicDocument(TryGetActiveContext())) RunAcademicInspection();
            else RunFormatScan();
        }

        private void RunAcademicInspection()
        {
            AcademicLintReport? report = null;
            RunAnalysisBackedLocalCommand("Kiểm tra thể thức (thuyết minh)", context =>
            {
                var document = TryGetCurrentDocument();
                if (document == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
                report = _academicRuntime.Inspect(context, document, _academicProfiles.Selected);
                return string.Empty;
            });
            // The report opens after the operation lock is released, so the user can
            // start normalization from it.
            if (report != null && AcademicDialogs.ShowReport(report)) RunAcademicFormat(confirm: false);
        }

        private void RunAcademicFormat(bool confirm)
        {
            var profile = _academicProfiles.Selected;
            if (confirm && !AcademicDialogs.ConfirmFormat(profile)) return;
            AcademicFormatResult? result = null;
            RunAnalysisBackedLocalCommand("Chuẩn hóa toàn bộ (thuyết minh)", context =>
            {
                var document = TryGetCurrentDocument();
                if (document == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
                var formatted = _academicRuntime.Format(context, document, profile, _currentDocumentOperation);
                result = formatted;
                return formatted.BackupPath;
            });
            if (result != null)
                AcademicDialogs.ShowResult("Chuẩn hóa toàn bộ hoàn tất",
                    "Bộ thông số: " + profile.Name + "\n\n" + result.ToText(), result.Warnings.Count > 0);
        }

        /// <summary>Opening a sample is a Word operation: serialize it with other commands.</summary>
        private AcademicTemplateExtraction LearnFromTemplateGuarded(string path)
        {
            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
                throw new InvalidOperationException("Ứng dụng đang xử lý tài liệu. Hãy chờ thao tác hiện tại hoàn tất.");
            try { return _academicRuntime.LearnFromTemplate(path); }
            finally
            {
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        public object GetImage(string controlId)
        {
            if (_disposed) return null!;
            try { return _imageProvider.GetImage(controlId); }
            catch (Exception exception)
            {
                Trace.TraceError("ChuanHoa Ribbon image callback failed: {0}", exception);
                return null!;
            }
        }

        public void OnDocumentBeforeClose(Word.Document document)
        {
            if (_disposed || document == null)
            {
                return;
            }

            // Document-scoped dictionary ignores are session-only. Remove the exact
            // stable scope while the COM identity is still valid, then discard the
            // document context so the cache cannot grow for the lifetime of Word.
            var closingContext = _contextStore.GetOrCreate(document);
            PersonalDictionaryManager.Instance.ClearDocumentIgnores(closingContext.DictionaryScopeId);
            _contextStore.Remove(document);
            if (IsSameComDocument(_lastActivatedDocument, document))
                _lastActivatedDocument = null;
            if (ReferenceEquals(_lastUserContext, closingContext))
                _lastUserContext = null;
            InvalidateAll();
        }

        public void OnDocumentBeforeSave(Word.Document document)
        {
            if (_disposed || document == null) return;
            _contextStore.GetOrCreate(document).InvalidateReadAnalysisForSave();
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _ribbonUi = null;
            _lastActivatedDocument = null;
            _lastUserContext = null;
            _localAccessManager.CacheStateChanged -= OnCacheStateChanged;
            PersonalDictionaryManager.Instance.Changed -= OnPersonalDictionaryChanged;
            _imageProvider.Dispose();
            _accessRefreshTimer.Stop();
            _accessRefreshTimer.Tick -= OnAccessRefreshTimerTick;
            _accessRefreshTimer.Dispose();
            _localAccessManager.Dispose();
            _disposed = true;
        }

        private void OnCacheStateChanged(object? sender, EventArgs eventArgs)
        {
            // This callback is raised by a worker thread. The WinForms timer below marshals
            // the Ribbon invalidation back to Word's UI thread.
            Interlocked.Exchange(ref _accessRefreshCompleted, 1);
        }

        private void OnPersonalDictionaryChanged(object? sender, EventArgs eventArgs)
        {
            // Dictionary changes are raised by the modal dialog on Word's UI thread.
            // Cached results and the "already checked" marker both belong to the
            // dictionary version that produced them.
            _contextStore.InvalidateAllForDictionaryChange();
            InvalidateAll();
        }

        private void OnAccessRefreshTimerTick(object? sender, EventArgs eventArgs)
        {
            if (_disposed)
            {
                _accessRefreshTimer.Stop();
                return;
            }
            if (Interlocked.Exchange(ref _accessRefreshCompleted, 0) == 0)
            {
                if (!_localAccessManager.IsRefreshInProgress)
                    _accessRefreshTimer.Stop();
                return;
            }
            // The refreshed lease can unlock every DOCUMENT_TOOLS command, not only
            // the scanners and 1-Click. Refresh the complete Ribbon so newly ported
            // style, Unicode, font-size and tone commands do not remain grey.
            _accessRefreshTimer.Stop();
            InvalidateAll();
        }

        private DocumentContext? TryGetActiveContext()
        {
            try
            {
                var document = TryGetCurrentDocument();
                return document == null ? null : _contextStore.GetOrCreate(document);
            }
            catch (COMException)
            {
                return null;
            }
        }

        private string? TryGetCurrentDocumentFingerprint()
        {
            var context = TryGetActiveContext();
            return context == null ? null : context.DictionaryScopeId;
        }

        private Word.Document? TryGetCurrentDocument()
        {
            try
            {
                var active = _application.ActiveDocument;
                if (active != null)
                {
                    _lastActivatedDocument = active;
                    return active;
                }
            }
            catch (COMException)
            {
            }

            // CaptureStableRibbonCapability holds the same user document through a
            // Modern Comments focus transition. It is an independent safe fallback
            // when Word rejects ActiveDocument and a transient close event has cleared
            // the activation pointer. DocumentBeforeClose clears both references for
            // the exact COM document, so a genuinely closed document is never reused.
            var fallback = _lastActivatedDocument;
            // Do not probe fallback.Windows.Count here. Modern Comments temporarily
            // reports zero windows while focus moves to the Ribbon, even though the
            // document remains open. DocumentBeforeClose is the authoritative event
            // that clears this reference. In particular, a Ribbon getEnabled callback
            // must never destroy the state needed by the command it is enabling.
            return fallback;
        }

        private static bool IsSameComDocument(Word.Document? left, Word.Document right)
        {
            if (left == null) return false;
            if (ReferenceEquals(left, right)) return true;
            IntPtr leftIdentity = IntPtr.Zero;
            IntPtr rightIdentity = IntPtr.Zero;
            try
            {
                leftIdentity = Marshal.GetIUnknownForObject(left);
                rightIdentity = Marshal.GetIUnknownForObject(right);
                return leftIdentity == rightIdentity;
            }
            catch (COMException)
            {
                return false;
            }
            finally
            {
                if (rightIdentity != IntPtr.Zero) Marshal.Release(rightIdentity);
                if (leftIdentity != IntPtr.Zero) Marshal.Release(leftIdentity);
            }
        }

        private void FocusDocumentForCommand(Word.Document document, bool collapseDocumentSelection = false,
            bool allowDocumentStartFallback = false)
        {
            if (document == null) throw new ArgumentNullException(nameof(document));
            var annotations = new WordFindingAnnotationAdapter(_application, document);
            // Document.Activate itself is rejected while Modern Comments owns focus.
            // Selecting the comment's document scope is Word's supported focus hand-off
            // and does not read or scan any unrelated document content.
            if (!annotations.TryFocusDocumentSelection(collapseDocumentSelection) &&
                (!allowDocumentStartFallback || !annotations.TryFocusDocumentStart()))
                throw new InvalidOperationException(
                    "Word đang hoàn tất chuyển tiêu điểm từ khung comment. Hãy thử lại thao tác.");
            _lastActivatedDocument = document;
        }

        private DocumentContext RequireActiveContext()
        {
            var context = TryGetActiveContext();
            if (context == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
            return context;
        }

        private void ShowAbout()
        {
            MessageBox.Show(
                "Chuẩn hóa cho Microsoft Word\nPhiên bản: " +
                typeof(RibbonRuntime).Assembly.GetName().Version +
                "\nNền tảng VSTO, hỗ trợ mục tiêu Word 2010 trở lên.\n\n" +
                _localAccessManager.DescribeStatus(),
                "Thông tin Chuẩn hóa",
                MessageBoxButtons.OK,
                MessageBoxIcon.Information);
        }

        private void ShowUpdateStatus()
        {
            var assemblyVersion = typeof(RibbonRuntime).Assembly.GetName().Version;
            if (!ApplicationDeployment.IsNetworkDeployed)
            {
                MessageBox.Show(
                    "Phiên bản assembly: " + assemblyVersion + "\n" +
                    "Bản đang chạy được nạp trực tiếp từ máy phát triển, nên Word sẽ nhận code mới sau khi đóng hoàn toàn và mở lại.\n" +
                    "Kênh cập nhật ClickOnce chưa hoạt động trong phiên cài đặt này.",
                    "Cập nhật Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            try
            {
                var deployment = ApplicationDeployment.CurrentDeployment;
                var update = deployment.CheckForDetailedUpdate(false);
                var currentVersion = deployment.CurrentVersion;
                var message = update.UpdateAvailable
                    ? "Có phiên bản mới " + update.AvailableVersion + ". Word sẽ nhận bản cập nhật theo chính sách ClickOnce đã cài đặt."
                    : "Bạn đang dùng phiên bản mới nhất trên kênh hiện tại.";
                MessageBox.Show(
                    "Phiên bản hiện tại: " + currentVersion + "\n" + message,
                    "Cập nhật Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (DeploymentDownloadException exception)
            {
                MessageBox.Show(
                    "Không thể kiểm tra cập nhật lúc này.\n\n" + exception.Message,
                    "Cập nhật Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Warning);
            }
            catch (InvalidDeploymentException exception)
            {
                MessageBox.Show(
                    "Cấu hình cập nhật hiện tại không hợp lệ.\n\n" + exception.Message,
                    "Cập nhật Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
        }

        private void RunFormatScan()
        {
            RunLocalScan(false);
        }

        private void RunOneClick()
        {
            var context = TryGetActiveContext();
            if (context == null)
            {
                MessageBox.Show("Hãy mở một tài liệu Word.", "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            var answer = MessageBox.Show(
                "Chuẩn hóa toàn bộ tài liệu? Ứng dụng sẽ tự động Chuẩn hóa lại tài liệu của bạn",
                "Chuẩn hóa toàn bộ", MessageBoxButtons.OKCancel, MessageBoxIcon.Question);
            if (answer != DialogResult.OK) return;

            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
            {
                MessageBox.Show("Ứng dụng đang xử lý tài liệu. Hãy chờ thao tác hiện tại hoàn tất.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                _currentDocumentOperation = new DocumentOperationSession(
                    _application, "Chuẩn hóa toàn bộ", DocumentOperationState.Capturing);
                var activeDocument = TryGetCurrentDocument();
                if (activeDocument == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
                // 1-Click operates on the whole document and does not depend on the
                // current text selection. If Modern Comments cannot map its transient
                // selection back to a comment scope, move to a safe collapsed range at
                // the start of this same document instead of aborting the command.
                FocusDocumentForCommand(activeDocument, true, true);
                // Resolve the context again after the confirmation dialog so this
                // command cannot carry state from a previously active document.
                context = _contextStore.GetOrCreate(activeDocument);
                OneClickResult result;
                int remainingFindingCount;
                LocalAnnotationSummary? formatSummary = null;
                LocalAnnotationSummary? spellingSummary = null;
                // AutoSave can raise DocumentBeforeSave after the full snapshot is
                // committed but before Execute checks it. Preserve that command-owned
                // snapshot across save-only invalidations. Explicit clears after a
                // mutation still take effect immediately and rebuild fresh evidence.
                using (context.DeferSaveInvalidation())
                {
                    _documentReadRuntime.PrepareForOneClick(context, activeDocument, _currentDocumentOperation);
                    result = _oneClickRuntime.Execute(context, activeDocument, _currentDocumentOperation);
                    // Execute has already captured and rescanned the mutated document.
                    // Reuse that exact post-fix evidence for annotation instead of doing a
                    // second full COM capture/scan on large or table-heavy documents.
                    var remainingFormat = _localScanRuntime.ScanAndAnnotate(context, false, activeDocument,
                        _currentDocumentOperation);
                    formatSummary = _localScanRuntime.LastAnnotationSummary;
                    if (result.SpellingAlreadyChecked)
                    {
                        // The spelling comments left by "Sửa nhanh chính tả" are kept.
                        remainingFindingCount = remainingFormat.Findings.Count +
                            context.SpellingCheckedRemainingFindings;
                    }
                    else
                    {
                        var remainingSpelling = _localScanRuntime.ScanAndAnnotate(context, true, activeDocument,
                            _currentDocumentOperation);
                        spellingSummary = _localScanRuntime.LastAnnotationSummary;
                        remainingFindingCount = remainingFormat.Findings.Count + remainingSpelling.Findings.Count;
                    }
                }
                SynchronizeDocumentTypeSelection(context);
                var title = "Chuẩn hóa toàn bộ hoàn tất.\nĐiểm còn lại sau khi sửa: " +
                    remainingFindingCount.ToString(System.Globalization.CultureInfo.CurrentCulture) + ".";
                if (result.SpellingAlreadyChecked)
                    title += "\nChính tả: đã sửa ở bước Sửa nhanh chính tả, giữ nguyên " +
                        context.SpellingCheckedRemainingFindings.ToString(
                            System.Globalization.CultureInfo.CurrentCulture) + " điểm đã đánh dấu.";
                ShowScanCompletion(title, formatSummary, spellingSummary);
            }
            catch (OperationCanceledException)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                context.ClearReadAnalysis();
                MessageBox.Show("Đã hủy trước khi chỉnh sửa tài liệu. Tài liệu chưa bị thay đổi.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception exception)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                MessageBox.Show("Không thể chuẩn hóa toàn bộ.\n\n" + exception.Message,
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                _currentDocumentOperation?.Dispose();
                _currentDocumentOperation = null;
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        private void RunSpellingScan()
        {
            RunLocalScan(true);
        }

        private void RunQuickFixAllSpelling()
        {
            var document = TryGetCurrentDocument();
            if (document == null)
            {
                MessageBox.Show("Hãy mở một tài liệu Word.", "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
            {
                MessageBox.Show("Ứng dụng đang xử lý tài liệu. Hãy chờ thao tác hiện tại hoàn tất.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                _currentDocumentOperation = new DocumentOperationSession(
                    _application, "Sửa nhanh chính tả", DocumentOperationState.Capturing);
                FocusDocumentForCommand(document);
                var context = _contextStore.GetOrCreate(document);
                // Fix on the document exactly as it was read. Annotating before the
                // fixes only to replace those comments afterwards cost a full comment
                // pass, and inserted comment marks that moved the offsets the fixes use.
                _documentReadRuntime.Prepare(context, DocumentAnalysisScope.Spelling, document, false,
                    _currentDocumentOperation);

                var fixedCount = _oneClickRuntime.FixAllSpellingFindings(context, document,
                    _currentDocumentOperation);

                _documentReadRuntime.Prepare(context, DocumentAnalysisScope.Spelling, document, false,
                    _currentDocumentOperation);
                var checkedSnapshot = context.LastLocalSnapshot!;
                var remainingScan = _localScanRuntime.ScanAndAnnotate(context, true, document,
                    _currentDocumentOperation);
                // Comments and highlights do not change the words, so 1-Click can
                // reuse this result while the text stays as it is now.
                context.MarkSpellingChecked(checkedSnapshot, remainingScan.Findings.Count);

                MessageBox.Show(
                    "Sửa nhanh chính tả hoàn tất.",
                    "Sửa nhanh chính tả",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (OperationCanceledException)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                _contextStore.GetOrCreate(document).ClearReadAnalysis();
                MessageBox.Show("Đã hủy trước khi chỉnh sửa tài liệu. Tài liệu chưa bị thay đổi.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception exception)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                MessageBox.Show("Không thể sửa nhanh chính tả.\n\n" + exception.Message,
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                _currentDocumentOperation?.Dispose();
                _currentDocumentOperation = null;
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        private void RunSelectedFindingFix()
        {
            // Resolve the document exactly once. When focus leaves a Modern Comments
            // card for the Ribbon, Word can briefly reject a second ActiveDocument
            // request even though the document remains open.
            var document = TryGetCurrentDocument();
            if (document == null)
            {
                MessageBox.Show("Hãy mở một tài liệu Word.", "Chuẩn hóa",
                    MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            string selectedLane;
            string selectedFindingId;
            string selectedStory;
            int selectedStart;
            int selectedEnd;
            try
            {
                // Capture every selection-dependent value before activating the
                // document window. Activation intentionally leaves the Modern Comment
                // card, so no later stage may query Application.Selection again.
                var annotations = new WordFindingAnnotationAdapter(_application, document);
                if (!annotations.TryGetSelectedFinding(out selectedLane, out selectedFindingId) ||
                    !annotations.TryGetSelectedDocumentRange(out selectedStory, out selectedStart, out selectedEnd))
                    throw new InvalidOperationException(
                        "Hãy bấm vào phần văn bản đang được comment/tô đỏ bởi Chuẩn hóa rồi bấm lại Sửa lỗi đang chọn.");
            }
            catch (COMException)
            {
                MessageBox.Show("Word đang chuyển tiêu điểm từ khung comment. Hãy bấm lại Sửa lỗi đang chọn.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            catch (InvalidOperationException exception)
            {
                MessageBox.Show("Không thể sửa lỗi đang chọn.\n\n" + exception.Message,
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
            {
                MessageBox.Show("Ứng dụng đang xử lý tài liệu. Hãy chờ thao tác hiện tại hoàn tất.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            try
            {
                // Every selection-dependent value and the matching finding were
                // captured above from the user's explicit check. Starting this
                // targeted command in Capturing state incorrectly tells Word that
                // the add-in is reading the whole document, even though no snapshot
                // or scanner is involved. Enter the mutation phase immediately.
                _currentDocumentOperation = new DocumentOperationSession(
                    _application, "Sửa lỗi đang chọn", DocumentOperationState.Mutating);
                var supportedLane = string.Equals(selectedLane, "spelling", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(selectedLane, "format", StringComparison.OrdinalIgnoreCase);
                if (!supportedLane)
                {
                    throw new InvalidOperationException(
                        "Comment đang chọn không thuộc nhóm lỗi Chuẩn hóa hỗ trợ.");
                }
                FocusDocumentForCommand(document, true);
                var context = _contextStore.GetOrCreate(document);
                var scan = string.Equals(selectedLane, "spelling", StringComparison.OrdinalIgnoreCase)
                    ? context.LastSpellingScan
                    : context.LastFormatScan;
                // A selected repair is deliberately targeted. It must use the finding
                // already produced by the user's explicit check and validate only the
                // selected Word range. Never hide a whole-document capture/scan behind
                // this button.
                var selectedFinding = scan == null ? null : scan.Findings.FirstOrDefault(item =>
                    string.Equals(item.FindingId, selectedFindingId, StringComparison.Ordinal));
                if (context.LastLocalSnapshot == null || selectedFinding == null)
                    throw new InvalidOperationException(
                        "Kết quả kiểm tra của lỗi đang chọn không còn trong phiên hiện tại. " +
                        "Hãy bấm Kiểm tra thể thức hoặc Kiểm tra chính tả rồi chọn lại lỗi.");
                var result = _oneClickRuntime.ExecuteSelectedFinding(
                    context, selectedLane, selectedFindingId,
                    selectedStory, selectedStart, selectedEnd, document,
                    _currentDocumentOperation);
                if (!result.Resolved)
                {
                    MessageBox.Show(
                        "Lỗi này cần người dùng quyết định hoặc bổ sung nội dung nên không thể tự sửa an toàn.\n\n" +
                        "Yêu cầu đúng: " + selectedFinding.Expected + "\n\n" +
                        "Comment và phần tô đỏ được giữ nguyên.",
                        "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
            catch (OperationCanceledException)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                _contextStore.GetOrCreate(document).ClearReadAnalysis();
            }
            catch (Exception exception)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                MessageBox.Show("Không thể sửa lỗi đang chọn.\n\n" + exception.Message,
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
            finally
            {
                _currentDocumentOperation?.Dispose();
                _currentDocumentOperation = null;
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        private static void ShowScanCompletion(string title, params LocalAnnotationSummary?[] summaries)
        {
            var lines = new List<string> { title };
            string? reportPath = null;
            foreach (var summary in summaries)
            {
                if (summary == null) continue;
                lines.Add((string.Equals(summary.Lane, "spelling", StringComparison.OrdinalIgnoreCase)
                    ? "Chính tả: " : "Thể thức: ") + summary.Describe());
                if (summary.ReportPath.Length > 0) reportPath = summary.ReportPath;
            }
            if (string.IsNullOrEmpty(reportPath))
            {
                MessageBox.Show(string.Join("\n", lines), "Chuẩn hóa",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            lines.Add(string.Empty);
            lines.Add("Mở báo cáo đầy đủ?");
            if (MessageBox.Show(string.Join("\n", lines), "Chuẩn hóa",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Information) != DialogResult.Yes)
                return;
            try { Process.Start(reportPath); }
            catch (System.ComponentModel.Win32Exception) { }
            catch (System.IO.FileNotFoundException) { }
        }

        private void RunLocalScan(bool spelling)
        {
            var document = TryGetCurrentDocument();
            if (document == null)
            {
                MessageBox.Show("Hãy mở một tài liệu Word.", "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
            {
                MessageBox.Show(
                    "Ứng dụng đang kiểm tra tài liệu. Hãy chờ lần kiểm tra hiện tại hoàn tất.",
                    "Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
                return;
            }

            try
            {
                _currentDocumentOperation = new DocumentOperationSession(
                    _application,
                    spelling ? "Kiểm tra chính tả" : "Kiểm tra thể thức",
                    DocumentOperationState.Capturing);
                FocusDocumentForCommand(document);
                var context = _contextStore.GetOrCreate(document);
                _documentReadRuntime.Prepare(
                    context,
                    spelling ? DocumentAnalysisScope.Spelling : DocumentAnalysisScope.Format,
                    document,
                    true,
                    _currentDocumentOperation);
                var result = _localScanRuntime.ScanAndAnnotate(context, spelling, document,
                    _currentDocumentOperation);
                SynchronizeDocumentTypeSelection(context);
                var nd30Findings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.Nd30);
                var hd05Findings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.Hd05);
                var vbqpplFindings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.Vbqppl);
                var localFindings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.LocalLanguage);
                var latexFindings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.LatexTypst);
                var unknownFindings = result.Findings.Count(f =>
                    f.SourceFamily == AnnotationSourceFamily.Unknown ||
                    f.SourceFamily == AnnotationSourceFamily.NotEvaluated);
                var details = spelling
                    ? "Phát hiện và đánh dấu: " + result.Findings.Count + " lỗi.\n"
                    : "Phát hiện và đánh dấu: " + result.Findings.Count + " điểm cần lưu ý:\n" +
                      "  • NĐ30: " + nd30Findings + ".\n" +
                      "  • HD05: " + hd05Findings + ".\n" +
                      (vbqpplFindings > 0 ? "  • VBQPPL (NĐ 187): " + vbqpplFindings + ".\n" : string.Empty) +
                      "  • Quy tắc ngôn ngữ/local: " + localFindings + ".\n" +
                      "  • Khuyến nghị LaTeX/Typst: " + latexFindings + ".\n" +
                      (unknownFindings > 0 ? "  • Chưa phân loại/chưa đánh giá: " + unknownFindings + ".\n" : string.Empty) +
                      "Heading học thuật nhận diện: " + result.AcademicHeadingCount +
                      " (cấp 1: " + result.HeadingLevel1Count +
                      ", cấp 2: " + result.HeadingLevel2Count +
                      ", cấp 3: " + result.HeadingLevel3Count + ").\n" +
                      (result.AcademicTypographyEnabled
                          ? "AcademicTypography: bật theo gói quy tắc có chữ ký.\n"
                          : "AcademicTypography: tắt theo gói quy tắc có chữ ký.\n") +
                      (result.NotEvaluatedRuleCodes.Count > 0
                          ? "Chưa thể đánh giá: " + string.Join(", ", result.NotEvaluatedRuleCodes) + ".\n"
                          : string.Empty);
                ShowScanCompletion(spelling ? "Kiểm tra chính tả hoàn tất." : "Kiểm tra thể thức hoàn tất.",
                    _localScanRuntime.LastAnnotationSummary);
            }
            catch (OperationCanceledException)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                _contextStore.GetOrCreate(document).ClearReadAnalysis();
                MessageBox.Show(
                    "Đã hủy kiểm tra. Tài liệu chưa bị thay đổi.",
                    "Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception exception)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                MessageBox.Show(
                    "Không thể chạy kiểm tra. Tài liệu chưa bị thay đổi.\n\n" + exception.Message,
                    "Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                _currentDocumentOperation?.Dispose();
                _currentDocumentOperation = null;
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        // Individual Ribbon commands complete quietly. Whole-document scans and
        // normalization report completion in their dedicated handlers.
        private void RunLocalCommand(string title, Func<string> command, bool showSuccessNotification = false)
        {
            if (Interlocked.CompareExchange(ref _documentOperationInProgress, 1, 0) != 0)
            {
                MessageBox.Show("Ứng dụng đang xử lý tài liệu. Hãy chờ thao tác hiện tại hoàn tất.",
                    "Chuẩn hóa", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            var completed = false;
            try
            {
                _currentDocumentOperation = new DocumentOperationSession(
                    _application, title, DocumentOperationState.Mutating);
                _currentDocumentOperation.Transition(DocumentOperationState.Mutating,
                    cancellationEnabled: false);
                var document = TryGetCurrentDocument();
                if (document == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
                FocusDocumentForCommand(document);
                var backup = command();
                completed = true;
                if (showSuccessNotification)
                {
                    var backupMessage = string.IsNullOrWhiteSpace(backup)
                        ? "Có thể hoàn tác bằng Ctrl+Z."
                        : "Có thể hoàn tác bằng Ctrl+Z. Bản sao khôi phục đã được tạo tại:\n" + backup;
                    var successMessage = title switch
                    {
                        "Chuyển đổi Unicode" => "Chuyển đổi Unicode hoàn tất.",
                        "Xóa trang thừa" => "Xóa trang thừa hoàn tất.",
                        _ => title + " hoàn tất."
                    };
                    MessageBox.Show(
                        successMessage,
                        "Chuẩn hóa",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Information);
                }
            }
            catch (Exception exception)
            {
                _currentDocumentOperation?.MarkFailedRecoverable();
                MessageBox.Show(
                    "Không thể thực hiện “" + title + "”.\n\n" + exception.Message,
                    "Chuẩn hóa",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error);
            }
            finally
            {
                if (completed)
                {
                    var context = TryGetActiveContext();
                    if (context != null) context.ClearReadAnalysis();
                }
                _currentDocumentOperation?.Dispose();
                _currentDocumentOperation = null;
                Interlocked.Exchange(ref _documentOperationInProgress, 0);
                InvalidateAll();
            }
        }

        private void RunAnalysisBackedLocalCommand(
            string title,
            Func<DocumentContext, string> command)
        {
            if (command == null) throw new ArgumentNullException(nameof(command));
            RunLocalCommand(title, () =>
            {
                var document = TryGetCurrentDocument();
                if (document == null) throw new InvalidOperationException("Hãy mở một tài liệu Word.");
                var context = _contextStore.GetOrCreate(document);
                _currentDocumentOperation?.Transition(DocumentOperationState.Capturing,
                    "chuẩn bị dữ liệu");
                _documentReadRuntime.Prepare(
                    context,
                    DocumentAnalysisScope.SnapshotOnly,
                    document,
                    true,
                    _currentDocumentOperation);
                SynchronizeDocumentTypeSelection(context);
                _currentDocumentOperation?.Transition(DocumentOperationState.Mutating,
                    cancellationEnabled: false);
                return command(context);
            });
        }

        private static void SynchronizeDocumentTypeSelection(DocumentContext context)
        {
            context.SetSelection("ddLoaiVanBan", MapDocumentTypeIndex(context.DocumentTypeCode));
            // Mirror an automatic regime result (VBQPPL detection) into the regime list.
            if (!context.RegimeWasSelectedManually)
                context.SetSelection("ddQuyDinh", Math.Max(0, Array.IndexOf(RegimeCodes, context.RegimeCode)));
        }

        // Same order as the ddQuyDinh items in Ribbon/ChuanHoaRibbon.xml.
        private static readonly string[] RegimeItemIds = { "iqdND30", "iqdVIETTEL", "iqdDANG", "iqdVBQPPL" };
        private static readonly string[] RegimeCodes =
            { LocalRegimeCodes.Nd30, LocalRegimeCodes.Viettel, LocalRegimeCodes.PartyHd05, LocalRegimeCodes.Vbqppl };

        private static string MapRegime(string selectedId)
        {
            switch (selectedId)
            {
                case "iqdND30":
                    return "ND30";
                case "iqdVIETTEL":
                    return "VIETTEL";
                case "iqdDANG":
                    return "PARTY_HD05";
                case "iqdVBQPPL":
                    return LocalRegimeCodes.Vbqppl;
                default:
                    return "UNKNOWN";
            }
        }

        private static string MapDocumentType(int selectedIndex)
        {
            return selectedIndex >= 0 && selectedIndex < DocumentTypeCodes.Count
                ? DocumentTypeCodes[selectedIndex]
                : LocalDocumentTypeCodes.Unknown;
        }

        private static int MapDocumentTypeIndex(string code)
        {
            for (var index = 0; index < DocumentTypeCodes.Count; index++)
                if (string.Equals(DocumentTypeCodes[index], code, StringComparison.OrdinalIgnoreCase))
                    return index;
            return 0;
        }

        private void FailClosed(string controlId)
        {
            var reason = _wordMutationRuntime.HasAuthorizationKeys
                ? "chưa có implementation đã vượt qua exit gate"
                : "chưa có khóa xác minh authorization production và implementation đã vượt qua exit gate";
            MessageBox.Show(
                "Lệnh " + controlId + " " + reason + " nên đang bị khóa an toàn.",
                "Chuẩn hóa",
                MessageBoxButtons.OK,
                MessageBoxIcon.Warning);
        }

        private void Invalidate(string controlId)
        {
            if (_ribbonUi != null)
            {
                _ribbonUi.InvalidateControl(controlId);
            }
        }

        private void InvalidateAll()
        {
            if (_ribbonUi != null)
            {
                _ribbonUi.Invalidate();
            }
        }

        private void ThrowIfDisposed()
        {
            if (_disposed)
            {
                throw new ObjectDisposedException(GetType().FullName);
            }
        }

    }
}
