# Kiểu tài liệu “Thuyết minh / Đồ án” (v1.0.0.206)

Nguồn ý tưởng: [TraiKhoaX/iuh-word-formatter](https://github.com/TraiKhoaX/iuh-word-formatter) (MIT, Python + python-docx).
Chuẩn Hóa không chép code của repo này: các ý tưởng được viết lại bằng C#, chạy trên Word COM, dùng lại
`HeadingDetector`, snapshot, sao lưu và Undo sẵn có của Chuẩn Hóa.

## Cách dùng (Ribbon giữ nguyên, không thêm nút)

1. **Thiết lập** → *Kiểu tài liệu*: chọn “Thuyết minh / Đồ án / Luận văn”; chọn *Bộ thông số*.
   “Quản lý…” mở danh sách bộ thông số (xem chi tiết, **Học từ file mẫu…**, mở thư mục JSON).
   Lựa chọn gắn với từng tài liệu đang mở; tài liệu mới mở mặc định là “Văn bản hành chính”.
2. **Kiểm tra thể thức**: với kiểu thuyết minh, hiện báo cáo tổng hợp theo nhóm lỗi (không sửa tài liệu);
   từ báo cáo có thể bấm “Chuẩn hóa theo bộ thông số”.
3. **CHUẨN HÓA TOÀN BỘ**: với kiểu thuyết minh, định dạng toàn bộ theo bộ thông số, gồm chèn/cập nhật Mục lục.
   Với kiểu “Văn bản hành chính”, hai nút trên chạy như cũ (NĐ30/HD05…).

## Đối chiếu

| Tính năng iuh-word-formatter | Áp dụng trong Chuẩn Hóa |
|---|---|
| Chia vùng Bìa → Phần mở đầu → Chương 1 | `AcademicStructureAnalyzer`: Bìa → Phần đầu → Nội dung → Kết luận → Tài liệu tham khảo → Phụ lục; nhận “CHƯƠNG n” đứng riêng một dòng, PHẦN I–VIII của thuyết minh BPTC, “LỜI MỞ ĐẦU” đặt trước MỤC LỤC vẫn là phần đầu |
| Gắn Heading 1–3 cho tiêu đề gõ tay | Cấp tiêu đề theo chương (CHƯƠNG → H1, 1.1 → H2, 1.1.1 → H3) hoặc theo PHẦN → I. → 1. → 1.1 của thuyết minh |
| 3 section, số La Mã/Ả Rập | Chèn ngắt section trước phần đầu/nội dung, bìa không số, phần đầu i/ii hoặc I/II, nội dung bắt đầu lại từ 1; đoạn chứa ngắt section thu về 1 pt để không đẩy trang trắng và không vào Mục lục |
| Cập nhật Mục lục qua Word | Chèn Mục lục tự động dưới tiêu đề MỤC LỤC nếu chưa có (không chèn chồng lên mục lục gõ tay), cập nhật mọi TOC/Danh mục |
| Chú thích Hình/Bảng | Style Caption (lập được Danh mục hình/bảng), tên bảng “dính” với bảng, hình “dính” với chú thích; kiểm tra trùng/nhảy số Hình/Bảng |
| Lề treo tài liệu tham khảo | Có; nhãn nhóm “Tiếng Việt/Tiếng Anh” không bị lề treo |
| Bảng ≥ 6 cột giảm cỡ chữ, lặp tiêu đề | Có; mặc định KHÔNG cấm cắt mọi dòng (dòng dài trong thuyết minh để lại khoảng trắng lớn), chỉ giữ dòng tiêu đề |
| Ảnh tràn lề | Thu theo vùng in của section, giữ tỷ lệ |
| Xóa dòng Enter trống | Có; giữ đoạn mang ngắt section, đoạn neo hình/đường kẻ, đoạn ngăn hai bảng liền nhau |
| Word Linter | “Kiểm tra thể thức” (kiểu thuyết minh): báo cáo tổng hợp theo nhóm lỗi, không comment từng đoạn (tránh treo Word với file lớn) |
| Học thông số từ file mẫu | Đọc mẫu ở chế độ chỉ đọc qua `WordDocumentReadRuntime.Prepare` (đúng ranh giới đọc tài liệu duy nhất), lấy giá trị phổ biến nhất theo vai trò đoạn |
| Preset JSON | `%AppData%\ChuanHoa\BoThongSo\*.json`, kiểm tra miền giá trị trước khi dùng; tên tệp chỉ gồm chữ, số và “_” |
| Trang bìa IUH, danh sách 19 khoa | Không áp dụng (đặc thù IUH); trang bìa luôn được giữ nguyên |

## Nguyên tắc an toàn

- Không đổi chữ trong tài liệu. Ngoại lệ có ghi trong kết quả: xóa đoạn trống, thay ngắt trang thủ công trước phần đầu/nội dung bằng ngắt section, nối “CHƯƠNG n” với tên chương bằng ngắt dòng (Shift+Enter) để Mục lục chỉ có một dòng. IN HOA tiêu đề dùng hiệu ứng All caps, không sửa chữ.
- Đoạn thuộc khối văn bản hành chính (NĐ30/HD05) và trang bìa không bị định dạng.
- Style Normal chỉ đổi font và cỡ chữ; căn lề, thụt dòng, giãn cách đặt trực tiếp cho đoạn nội dung để bố cục bìa không xô lệch.
- Tab stop người dùng tự đặt không bị xóa.
- Một bản sao khôi phục và một bản ghi Undo cho mỗi lần định dạng.
- Gói quy tắc có chữ ký NĐ30/HD05 không thay đổi; bộ thông số thuyết minh là dữ liệu cục bộ, do người dùng sửa được.

## Bộ thông số có sẵn

- **Luận văn / Đồ án (mẫu phổ biến)**: A4; lề trên 3,5 – dưới 3 – trái 3,5 – phải 2 cm; Times New Roman 13; giãn dòng 1,5; phần đầu số La Mã, nội dung số Ả Rập giữa chân trang. Cần đối chiếu quy định của từng trường.
- **Thuyết minh kỹ thuật / BPTC**: gợi ý mặc định (lề 2/2/3/2 cm, giãn dòng 1,15, PHẦN sang trang mới, số trang liên tục). Nên dùng “Học từ file mẫu” với một thuyết minh đã đạt.

## Trạng thái kiểm chứng

| Hạng mục | Trạng thái |
|---|---|
| Client.Core biên dịch netstandard2.0 (warnings-as-errors) | PASS |
| `dotnet test ChuanHoa.slnx` trên Windows (gồm 12 test Academic) | PASS — 738/738 |
| `tools/vsto/validate_vsto_source.py` | PASS |
| `tools/validation/validate_product_decision_consistency.py` | PASS — Ribbon không đổi (7 nhóm, 40 nút, 45 control) |
| Biên dịch VSTO thật (net48 + Word PIA, MSBuild VS 18) | PASS — không cảnh báo; bước ký manifest ClickOnce bỏ qua khi kiểm tra |
| Cài vào Word và chạy thử | CHƯA CHẠY — cần publish và thử theo danh sách dưới |

## Cần thử trên Word

1. Một đồ án có bìa, LỜI CAM ĐOAN, MỤC LỤC gõ tay, CHƯƠNG 1 xuống dòng tên chương, hình/bảng, TÀI LIỆU THAM KHẢO.
2. Một thuyết minh BPTC 100+ trang chia PHẦN I–VIII (thời gian chạy, không treo Word).
3. Tài liệu có trang ngang (gáy ở cạnh trên), bảng có ô gộp ở dòng tiêu đề.
4. “Học từ file mẫu” với một file .doc cũ và một file .docx.
5. Ctrl+Z một lần sau khi định dạng phải trả lại toàn bộ.
