using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;
using ChuanHoa.Client.Core.Academic;

namespace ChuanHoa.AddIn.Vsto.Runtime
{
    /// <summary>Modal dialogs of the "Thuyết minh / Đồ án" document kind (no persistent task pane).</summary>
    internal static class AcademicDialogs
    {
        private const string Caption = "Chuẩn hóa – Thuyết minh / Đồ án";

        /// <summary>Shows the aggregated report. Returns true when the user asks to format now.</summary>
        public static bool ShowReport(AcademicLintReport report)
        {
            if (report == null) throw new ArgumentNullException(nameof(report));
            using (var form = CreateForm("Kết quả kiểm tra hồ sơ", 720, 520))
            using (var text = CreateTextBox(report.ToText()))
            using (var format = new Button { Text = "Chuẩn hóa theo bộ thông số", Width = 200, Height = 30, DialogResult = DialogResult.Yes })
            using (var save = new Button { Text = "Lưu báo cáo…", Width = 120, Height = 30 })
            using (var close = new Button { Text = "Đóng", Width = 90, Height = 30, DialogResult = DialogResult.Cancel })
            using (var buttons = CreateButtonBar(format, save, close))
            {
                save.Click += (_, __) => SaveText(form, report.ToText(), "Bao cao kiem tra ho so.txt");
                form.Controls.Add(text);
                form.Controls.Add(buttons);
                form.AcceptButton = close;
                form.CancelButton = close;
                return form.ShowDialog() == DialogResult.Yes;
            }
        }

        public static void ShowResult(string title, string body, bool warning = false)
        {
            MessageBox.Show(body, Caption + " – " + title, MessageBoxButtons.OK,
                warning ? MessageBoxIcon.Warning : MessageBoxIcon.Information);
        }

        public static bool ConfirmFormat(AcademicFormattingProfile profile)
        {
            var message = new StringBuilder()
                .Append("Kiểu tài liệu: Thuyết minh / Đồ án (đổi trong Thiết lập).\n\n")
                .Append("Chuẩn hóa toàn bộ tài liệu theo bộ thông số:\n“").Append(profile.Name).Append("”\n\n")
                .Append(profile.Description).Append("\n\n")
                .Append("Sẽ làm: khổ giấy và lề, gắn Heading 1–4, chú thích Hình/Bảng, lề treo tài liệu tham khảo, ")
                .Append("bảng và hình, xóa dòng trống thừa, chia section số trang")
                .Append(profile.SplitSections ? " (bìa không số → phần đầu La Mã → nội dung từ 1)" : " liên tục")
                .Append(", cập nhật Mục lục.\n\n")
                .Append("Trang bìa và phần văn bản hành chính được giữ nguyên. Một bản sao khôi phục được tạo trước khi sửa; ")
                .Append("có thể hoàn tác bằng Ctrl+Z.")
                .ToString();
            return MessageBox.Show(message, Caption, MessageBoxButtons.OKCancel, MessageBoxIcon.Question) == DialogResult.OK;
        }

        /// <summary>Lets the user pick, learn or open profiles. Returns true when the selection changed.</summary>
        public static bool ShowProfiles(AcademicProfileStore store, Func<string, AcademicTemplateExtraction> learn)
        {
            if (store == null) throw new ArgumentNullException(nameof(store));
            var changed = false;
            using (var form = CreateForm("Bộ thông số thuyết minh / đồ án", 760, 500))
            using (var list = new ListBox { Dock = DockStyle.Left, Width = 280, IntegralHeight = false, Font = new Font("Segoe UI", 9.5f) })
            using (var details = CreateTextBox(string.Empty))
            using (var select = new Button { Text = "Dùng bộ này", Width = 120, Height = 30 })
            using (var learnButton = new Button { Text = "Học từ file mẫu…", Width = 140, Height = 30 })
            using (var open = new Button { Text = "Mở thư mục", Width = 110, Height = 30 })
            using (var close = new Button { Text = "Đóng", Width = 90, Height = 30, DialogResult = DialogResult.Cancel })
            using (var buttons = CreateButtonBar(select, learnButton, open, close))
            {
                void Reload(string? selectId)
                {
                    store.Reload();
                    list.Items.Clear();
                    var current = store.Selected.Id;
                    foreach (var profile in store.All())
                        list.Items.Add(new ProfileItem(profile, string.Equals(profile.Id, current, StringComparison.OrdinalIgnoreCase)));
                    var target = selectId ?? current;
                    for (var index = 0; index < list.Items.Count; index++)
                        if (string.Equals(((ProfileItem)list.Items[index]).Profile.Id, target, StringComparison.OrdinalIgnoreCase))
                            list.SelectedIndex = index;
                    if (list.SelectedIndex < 0 && list.Items.Count > 0) list.SelectedIndex = 0;
                    if (store.LoadWarnings.Count > 0)
                        details.Text = "Bỏ qua tệp lỗi:\r\n" + string.Join("\r\n", store.LoadWarnings);
                }

                list.SelectedIndexChanged += (_, __) =>
                {
                    var item = list.SelectedItem as ProfileItem;
                    if (item == null) return;
                    details.Text = Describe(item.Profile);
                };
                select.Click += (_, __) =>
                {
                    var item = list.SelectedItem as ProfileItem;
                    if (item == null) return;
                    store.Select(item.Profile.Id);
                    changed = true;
                    Reload(item.Profile.Id);
                };
                learnButton.Click += (_, __) =>
                {
                    var learned = LearnInteractive(form, store, learn);
                    if (learned != null)
                    {
                        changed = true;
                        Reload(learned);
                    }
                };
                open.Click += (_, __) =>
                {
                    try
                    {
                        Directory.CreateDirectory(store.Folder);
                        Process.Start(new ProcessStartInfo { FileName = store.Folder, UseShellExecute = true });
                    }
                    catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                        exception is System.ComponentModel.Win32Exception)
                    {
                        MessageBox.Show(form, "Không mở được thư mục:\n" + store.Folder + "\n\n" + exception.Message, Caption,
                            MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    }
                };
                form.Controls.Add(details);
                form.Controls.Add(list);
                form.Controls.Add(buttons);
                form.CancelButton = close;
                Reload(null);
                form.ShowDialog();
            }
            return changed;
        }

        /// <summary>Asks for a sample file, learns a profile, saves and selects it. Returns the new id or null.</summary>
        public static string? LearnInteractive(IWin32Window? owner, AcademicProfileStore store,
            Func<string, AcademicTemplateExtraction> learn)
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "Chọn file mẫu đã trình bày đúng (quy định của trường, mẫu thuyết minh đạt yêu cầu…)",
                Filter = "Tài liệu Word (*.docx;*.doc;*.dotx)|*.docx;*.doc;*.dotx;*.docm;*.dot",
                CheckFileExists = true,
                Multiselect = false
            })
            {
                if ((owner == null ? dialog.ShowDialog() : dialog.ShowDialog(owner)) != DialogResult.OK) return null;
                AcademicTemplateExtraction extraction;
                var previous = Cursor.Current;
                try
                {
                    Cursor.Current = Cursors.WaitCursor;
                    extraction = learn(dialog.FileName);
                }
                catch (Exception exception) when (!(exception is OutOfMemoryException))
                {
                    MessageBox.Show("Không học được từ file mẫu.\n\n" + exception.Message, Caption,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return null;
                }
                finally { Cursor.Current = previous; }

                var preview = "Đã đọc từ “" + Path.GetFileName(dialog.FileName) + "”:\n\n• " +
                    string.Join("\n• ", extraction.Notes) + "\n\nLưu thành bộ thông số và dùng ngay?";
                if (MessageBox.Show(preview, Caption, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes)
                    return null;
                try
                {
                    var path = store.Save(extraction.Profile);
                    store.Select(extraction.Profile.Id);
                    MessageBox.Show("Đã lưu bộ thông số tại:\n" + path +
                        "\n\nCó thể sửa tệp JSON này bằng Notepad hoặc gửi cho người khác dùng chung.", Caption,
                        MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return extraction.Profile.Id;
                }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException ||
                    exception is InvalidDataException)
                {
                    MessageBox.Show("Không lưu được bộ thông số.\n\n" + exception.Message, Caption,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return null;
                }
            }
        }

        private static string Describe(AcademicFormattingProfile profile)
        {
            var builder = new StringBuilder();
            builder.Append(profile.Name).Append(profile.BuiltIn ? "  (có sẵn)" : "  (của bạn)").Append("\r\n");
            if (!string.IsNullOrWhiteSpace(profile.Description)) builder.Append(profile.Description).Append("\r\n");
            builder.Append("\r\n");
            builder.AppendFormat(System.Globalization.CultureInfo.InvariantCulture,
                "Khổ {0:0.#}×{1:0.#} cm — lề trên {2:0.##}, dưới {3:0.##}, trái {4:0.##}, phải {5:0.##} cm\r\n",
                profile.PageWidthCm, profile.PageHeightCm, profile.MarginTopCm, profile.MarginBottomCm,
                profile.MarginLeftCm, profile.MarginRightCm);
            builder.AppendFormat(System.Globalization.CultureInfo.InvariantCulture,
                "Nội dung: {0} {1:0.#} pt, giãn dòng {2:0.##}, thụt {3:0.##} cm, cách sau {4:0.#} pt{5}\r\n",
                profile.FontName, profile.BodySizePt, profile.BodyLineSpacing, profile.BodyFirstLineIndentCm,
                profile.BodySpaceAfterPt, profile.BodyJustify ? ", căn đều" : string.Empty);
            for (var level = 1; level <= 4; level++)
            {
                var heading = profile.HeadingForLevel(level);
                builder.AppendFormat(System.Globalization.CultureInfo.InvariantCulture,
                    "Heading {0}: {1:0.#} pt{2}{3}{4}, căn {5}{6}\r\n", level, heading.SizePt,
                    heading.Bold ? ", đậm" : string.Empty, heading.Italic ? ", nghiêng" : string.Empty,
                    heading.AllCaps ? ", IN HOA" : string.Empty, heading.Align == "center" ? "giữa" : "trái",
                    heading.PageBreakBefore ? ", sang trang mới" : string.Empty);
            }
            builder.AppendFormat(System.Globalization.CultureInfo.InvariantCulture,
                "Chú thích: {0:0.#} pt; bảng {1:0.#} pt (≥ {2} cột: {3:0.#} pt); lề treo TLTK {4:0.##} cm\r\n",
                profile.CaptionSizePt, profile.TableFontSizePt, profile.DenseTableColumns, profile.DenseTableFontSizePt,
                profile.ReferenceHangingIndentCm);
            builder.Append("Số trang: ").Append(profile.SplitSections
                ? "bìa không số → phần đầu " + profile.FrontPageNumberFormat + " → nội dung " + profile.MainPageNumberFormat + " từ 1"
                : "liên tục " + profile.MainPageNumberFormat).Append(", ")
                .Append(profile.PageNumberPosition == "header" ? "đầu trang" : "chân trang").Append(' ')
                .Append(profile.PageNumberAlign).Append("\r\n");
            if (!string.IsNullOrWhiteSpace(profile.Source)) builder.Append("Nguồn: ").Append(profile.Source);
            return builder.ToString();
        }

        private static Form CreateForm(string title, int width, int height) => new Form
        {
            Text = Caption + " – " + title,
            Width = width,
            Height = height,
            StartPosition = FormStartPosition.CenterScreen,
            MinimizeBox = false,
            MaximizeBox = true,
            ShowInTaskbar = false,
            Font = new Font("Segoe UI", 9f)
        };

        private static TextBox CreateTextBox(string text) => new TextBox
        {
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            Dock = DockStyle.Fill,
            Font = new Font("Segoe UI", 10f),
            Text = (text ?? string.Empty).Replace("\r\n", "\n").Replace("\n", "\r\n"),
            BackColor = SystemColors.Window
        };

        private static FlowLayoutPanel CreateButtonBar(params Button[] buttons)
        {
            var panel = new FlowLayoutPanel
            {
                Dock = DockStyle.Bottom,
                FlowDirection = FlowDirection.RightToLeft,
                Height = 46,
                Padding = new Padding(8)
            };
            foreach (var button in buttons.Reverse()) panel.Controls.Add(button);
            return panel;
        }

        private static void SaveText(IWin32Window owner, string text, string fileName)
        {
            using (var dialog = new SaveFileDialog { Filter = "Văn bản (*.txt)|*.txt", FileName = fileName })
            {
                if (dialog.ShowDialog(owner) != DialogResult.OK) return;
                try { File.WriteAllText(dialog.FileName, text, new UTF8Encoding(true)); }
                catch (Exception exception) when (exception is IOException || exception is UnauthorizedAccessException)
                {
                    MessageBox.Show(owner, "Không lưu được báo cáo.\n\n" + exception.Message, Caption,
                        MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            }
        }

        private sealed class ProfileItem
        {
            public ProfileItem(AcademicFormattingProfile profile, bool selected)
            {
                Profile = profile;
                Selected = selected;
            }

            public AcademicFormattingProfile Profile { get; }
            public bool Selected { get; }
            public override string ToString() => (Selected ? "✔ " : "   ") + Profile.Name;
        }
    }
}
